#!/usr/bin/env python3
"""
Mail Merge Desktop App (PySimpleGUI)
- Select an Excel file (.xlsx/.xls)
- Map columns: To, CC, BCC, Subject, Row attachments, Include flag
- Provide a Jinja2 template for body (HTML or plain text)
- Select global attachments (applied to all rows)
- Enter SMTP server (auto-guess from sender email domain) and credentials
- Dry-run preview mode, logging, rate-limited sends
"""

import os
import threading
import time
import mimetypes
import traceback
from email.message import EmailMessage
from email.utils import make_msgid
import smtplib
import PySimpleGUI as sg
import pandas as pd
from jinja2 import Environment, StrictUndefined
from pathlib import Path

# ---------- Helpers ----------

def guess_smtp_from_email(email):
    # Very simple domain heuristics
    domain = email.split('@')[-1].lower() if '@' in email else ''
    if domain.endswith('gmail.com'):
        return ('smtp.gmail.com', 587)
    if domain.endswith('outlook.com') or domain.endswith('hotmail.com') or domain.endswith('live.com') or domain.endswith('office365.com') or domain.endswith('microsoft.com'):
        return ('smtp.office365.com', 587)
    if domain.endswith('yahoo.com'):
        return ('smtp.mail.yahoo.com', 587)
    # default fallback
    return ('smtp.example.com', 587)

def read_excel_preview(path, sheet_name=None, header=0):
    # Return dataframe
    if sheet_name:
        df = pd.read_excel(path, sheet_name=sheet_name, header=header, engine='openpyxl')
    else:
        df = pd.read_excel(path, header=header, engine='openpyxl')
    return df

def attach_files_to_message(msg: EmailMessage, file_paths):
    for fp in file_paths:
        fp = fp.strip()
        if not fp:
            continue
        if not os.path.isfile(fp):
            raise FileNotFoundError(f"Attachment not found: {fp}")
        ctype, encoding = mimetypes.guess_type(fp)
        if ctype is None:
            ctype = 'application/octet-stream'
        maintype, subtype = ctype.split('/', 1)
        with open(fp, 'rb') as f:
            data = f.read()
        filename = os.path.basename(fp)
        msg.add_attachment(data, maintype=maintype, subtype=subtype, filename=filename)

def build_email_from_row(sender_email, row, mappings, template_env, subject_template, body_template, global_attachments):
    # Render subject and body using Jinja2 and the row dict
    context = {k: (("" if pd.isna(v) else v) ) for k, v in row.items()}
    # StrictUndefined used so missing variables raise error
    subj = template_env.from_string(subject_template).render(**context)
    body = template_env.from_string(body_template).render(**context)
    msg = EmailMessage()
    msg['From'] = sender_email
    msg['To'] = context.get(mappings['to']) if mappings.get('to') else ''
    if mappings.get('cc'):
        msg['Cc'] = context.get(mappings['cc']) if mappings.get('cc') else ''
    if mappings.get('bcc'):
        # don't put Bcc in headers; store separately
        pass
    msg['Subject'] = subj
    # Simple detection: if body contains HTML tags, set content as html
    if "<html" in body.lower() or "</p>" in body.lower() or "<br" in body.lower():
        cid = make_msgid()
        msg.set_content(sg.utils.strip_html(body) if hasattr(sg.utils, 'strip_html') else "This message contains HTML content. Enable HTML view.")
        msg.add_alternative(body, subtype='html')
    else:
        msg.set_content(body)
    # Attach global attachments
    if global_attachments:
        attach_files_to_message(msg, global_attachments)
    # Row-level attachments
    if mappings.get('row_attachments'):
        raw = context.get(mappings['row_attachments']) or ''
        # allow comma-separated paths
        paths = [p.strip() for p in str(raw).split(',') if p.strip()]
        if paths:
            attach_files_to_message(msg, paths)
    return msg

def parse_emails_field(field_value):
    """Field may be comma-separated emails or a single string; return list"""
    if field_value is None:
        return []
    s = str(field_value)
    if not s.strip():
        return []
    parts = [p.strip() for p in s.split(',') if p.strip()]
    return parts

# ---------- Sending Thread ----------

class MailMergeSender(threading.Thread):
    def __init__(self, *, df, mappings, sender_email, password, smtp_host, smtp_port,
                 subject_template, body_template, global_attachments, dry_run,
                 pause_seconds, max_emails, log_fn, stop_event):
        super().__init__(daemon=True)
        self.df = df
        self.mappings = mappings
        self.sender_email = sender_email
        self.password = password
        self.smtp_host = smtp_host
        self.smtp_port = smtp_port
        self.subject_template = subject_template
        self.body_template = body_template
        self.global_attachments = global_attachments or []
        self.dry_run = dry_run
        self.pause_seconds = pause_seconds
        self.max_emails = max_emails
        self.log_fn = log_fn
        self.stop_event = stop_event
        self.template_env = Environment(undefined=StrictUndefined, autoescape=False)

    def run(self):
        sent = 0
        total = min(len(self.df), self.max_emails)
        server = None
        try:
            if not self.dry_run:
                # setup SMTP
                self.log_fn(f"Connecting to SMTP {self.smtp_host}:{self.smtp_port} ...")
                if self.smtp_port == 465:
                    server = smtplib.SMTP_SSL(self.smtp_host, self.smtp_port, timeout=30)
                else:
                    server = smtplib.SMTP(self.smtp_host, self.smtp_port, timeout=30)
                    server.ehlo()
                    server.starttls()
                    server.ehlo()
                server.login(self.sender_email, self.password)
                self.log_fn("SMTP login successful.")
            else:
                self.log_fn("Dry-run: not connecting to SMTP server.")

            for idx, (_, row) in enumerate(self.df.iterrows()):
                if self.stop_event.is_set():
                    self.log_fn("Send stopped by user.")
                    break
                if idx >= self.max_emails:
                    self.log_fn(f"Reached max_emails limit ({self.max_emails}). Stopping.")
                    break

                # If a column mapped as 'include_flag' exists, skip rows where it's falsy/No
                inc_flag = self.mappings.get('include_flag')
                if inc_flag:
                    val = row.get(inc_flag)
                    if pd.isna(val):
                        include = False
                    else:
                        s = str(val).strip().lower()
                        include = s not in ('0', 'false', 'no', 'n', '')
                    if not include:
                        self.log_fn(f"Row {idx+1}: skipped by include flag.")
                        continue

                try:
                    msg = build_email_from_row(self.sender_email, row, self.mappings, self.template_env,
                                               self.subject_template, self.body_template, self.global_attachments)
                except Exception as e:
                    self.log_fn(f"Row {idx+1}: template rendering failed: {e}")
                    continue

                to_list = parse_emails_field(msg['To'])
                cc_list = parse_emails_field(msg.get('Cc', ''))
                bcc_list = parse_emails_field(row.get(self.mappings.get('bcc'), '')) if self.mappings.get('bcc') else []
                all_recipients = to_list + cc_list + bcc_list

                if not all_recipients:
                    self.log_fn(f"Row {idx+1}: no recipients found, skipping.")
                    continue

                if self.dry_run:
                    self.log_fn(f"Row {idx+1} DRY-RUN: To={to_list} Cc={cc_list} Bcc={bcc_list} Subject={msg['Subject']}")
                    # Optionally print a small preview
                else:
                    # send via SMTP
                    server.send_message(msg, from_addr=self.sender_email, to_addrs=all_recipients)
                    self.log_fn(f"Row {idx+1}: sent to {all_recipients} (Subject: {msg['Subject']})")
                sent += 1
                # rate limit pause
                time.sleep(self.pause_seconds)
        except Exception as e:
            self.log_fn("Error during sending: " + str(e))
            self.log_fn(traceback.format_exc())
        finally:
            if server:
                try:
                    server.quit()
                except Exception:
                    pass
            self.log_fn(f"Finished. Sent {sent} messages (attempted {min(len(self.df), self.max_emails)} rows).")

# ---------- GUI ----------

def main():
    sg.theme('DefaultNoMoreNagging')

    layout = [
        [sg.Text("Excel file:"), sg.Input(key='-EXCEL_PATH-'), sg.FileBrowse(file_types=(("Excel Files", "*.xlsx;*.xls"),)) , sg.Button('Load Sheet')],
        [sg.Text("Sheet:"), sg.Combo(values=[], key='-SHEETS-', size=(40,1)), sg.Text("Header row index:"), sg.Input('0', key='-HEADER-', size=(4,1)), sg.Button('Reload')],
        [sg.Text("Preview rows:"), sg.Slider(range=(1,100), orientation='h', size=(40,15), key='-PREVIEW_ROWS-', default_value=5)],
        [sg.Frame("Column mapping (choose from loaded columns)", [
            [sg.Text("To (required):"), sg.Combo(values=[], key='-COL_TO-', size=(30,1))],
            [sg.Text("CC (optional):"), sg.Combo(values=[], key='-COL_CC-', size=(30,1))],
            [sg.Text("BCC (optional):"), sg.Combo(values=[], key='-COL_BCC-', size=(30,1))],
            [sg.Text("Row attachments (optional):"), sg.Combo(values=[], key='-COL_ATTACH-', size=(30,1))],
            [sg.Text("Include flag (optional):"), sg.Combo(values=[], key='-COL_INCLUDE-', size=(30,1)), sg.Text("(rows with No/False/empty will be skipped)")],
        ])],
        [sg.Frame("SMTP / Sender", [
            [sg.Text("Sender email:"), sg.Input(key='-SENDER-'), sg.Text("Password:"), sg.Input(password_char='*', key='-PASS-', size=(20,1))],
            [sg.Text("SMTP host:"), sg.Input(key='-SMTP_HOST-', size=(25,1)), sg.Text("Port:"), sg.Input('587', key='-SMTP_PORT-', size=(6,1)), sg.Button('Guess')],
        ])],
        [sg.Frame("Template", [
            [sg.Text("Subject template:" )],
            [sg.Input(key='-SUBJECT_TEMPLATE-', size=(80,1))],
            [sg.Text("Body template (Jinja2). Use {{column_name}} placeholders.")],
            [sg.Multiline(key='-BODY_TEMPLATE-', size=(80,12))],
            [sg.Button('Insert sample template'), sg.Button('Preview selected row')]
        ])],
        [sg.Frame("Attachments & Options", [
            [sg.Text("Global attachments (applied to all):"), sg.Input(key='-GLOBAL_ATTACH-', enable_events=True'), sg.FilesBrowse(key='-GLOBAL_ATTACH_BROWSE-')],
            [sg.Checkbox('Dry-run (don\'t send)', default=True, key='-DRYRUN-'), sg.Text("Pause between sends (sec):"), sg.Input('1', key='-PAUSE-', size=(4,1)), sg.Text("Max emails:"), sg.Input('100', key='-MAX_EMAILS-', size=(4,1))],
        ])],
        [sg.Button('Send'), sg.Button('Stop'), sg.Button('Save Log'), sg.Button('Exit')],
        [sg.Frame("Log / Preview", [[sg.Multiline(key='-LOG-', size=(100,15), autoscroll=True, disabled=False)]])]
    ]

    window = sg.Window('Mail Merge Desktop', layout, finalize=True)

    df = None
    current_sheets = []
    send_thread = None
    stop_event = threading.Event()

    def log(s):
        window['-LOG-'].update(str(s) + '\n', append=True)

    while True:
        event, values = window.read(timeout=100)
        if event == sg.WIN_CLOSED or event == 'Exit':
            if send_thread and send_thread.is_alive():
                stop_event.set()
                send_thread.join(timeout=5)
            break
        if event == 'Load Sheet':
            path = values['-EXCEL_PATH-']
            if not path:
                sg.popup("Select an Excel file first.")
                continue
            try:
                xls = pd.ExcelFile(path, engine='openpyxl')
                current_sheets = xls.sheet_names
                window['-SHEETS-'].update(values=current_sheets)
                window['-SHEETS-'].update(value=current_sheets[0] if current_sheets else '')
                # Load default sheet
                header = int(values.get('-HEADER-', 0) or 0)
                df = read_excel_preview(path, sheet_name=current_sheets[0], header=header)
                cols = list(df.columns.astype(str))
                for k in ['-COL_TO-', '-COL_CC-', '-COL_BCC-', '-COL_ATTACH-', '-COL_INCLUDE-']:
                    window[k].update(values=cols)
                log(f"Loaded sheet '{current_sheets[0]}' with {len(df)} rows and columns: {cols}")
            except Exception as e:
                sg.popup_error("Failed to load Excel: " + str(e))
                log(traceback.format_exc())
        if event == 'Reload':
            path = values['-EXCEL_PATH-']
            sheet = values['-SHEETS-']
            try:
                header = int(values.get('-HEADER-', 0) or 0)
                if not sheet:
                    df = read_excel_preview(path, header=header)
                else:
                    df = read_excel_preview(path, sheet_name=sheet, header=header)
                cols = list(df.columns.astype(str))
                for k in ['-COL_TO-', '-COL_CC-', '-COL_BCC-', '-COL_ATTACH-', '-COL_INCLUDE-']:
                    window[k].update(values=cols)
                log(f"Reloaded sheet '{sheet}' with {len(df)} rows. Columns: {cols}")
            except Exception as e:
                sg.popup_error("Failed to reload: " + str(e))
                log(traceback.format_exc())
        if event == 'Guess':
            sender = values.get('-SENDER-', '')
            host, port = guess_smtp_from_email(sender)
            window['-SMTP_HOST-'].update(host)
            window['-SMTP_PORT-'].update(str(port))
            log(f"Guessed SMTP {host}:{port} from sender {sender}")
        if event == 'Insert sample template':
            sample = ("Hello {{first_name}} {{last_name}},\n\n"
                      "This is a sample email for {{company}}.\n\n"
                      "Best,\nYour Team\n")
            window['-BODY_TEMPLATE-'].update(sample)
            window['-SUBJECT_TEMPLATE-'].update("Hello {{first_name}} - Sample Mail")
        if event == 'Preview selected row':
            if df is None:
                sg.popup("Load a sheet first.")
                continue
            try:
                # preview first row or selected number of rows
                n = int(values.get('-PREVIEW_ROWS-', 5))
                selected_row = df.iloc[0]
                mappings = {
                    'to': values.get('-COL_TO-'),
                    'cc': values.get('-COL_CC-'),
                    'bcc': values.get('-COL_BCC-'),
                    'row_attachments': values.get('-COL_ATTACH-'),
                    'include_flag': values.get('-COL_INCLUDE-')
                }
                body = values.get('-BODY_TEMPLATE-', '')
                subject = values.get('-SUBJECT_TEMPLATE-', '')
                template_env = Environment(undefined=StrictUndefined, autoescape=False)
                msg = build_email_from_row(values.get('-SENDER-',''), selected_row, mappings, template_env, subject, body, [])
                preview_text = f"To: {msg.get('To')}\nCc: {msg.get('Cc')}\nSubject: {msg.get('Subject')}\n\n{(msg.get_body(preferencelist=('html','plain')).get_content() if msg.get_body() else '')}"
                sg.popup_scrolled(preview_text, title="Preview (first row)")
            except Exception as e:
                sg.popup_error("Preview failed: " + str(e))
                log(traceback.format_exc())
        if event == '-GLOBAL_ATTACH_BROWSE-':
            # update input with selected files
            files = values['-GLOBAL_ATTACH_BROWSE-']
            window['-GLOBAL_ATTACH-'].update(files)
        if event == 'Send':
            if df is None:
                sg.popup("Load an Excel sheet first.")
                continue
            sender = values.get('-SENDER-','').strip()
            password = values.get('-PASS-','')
            smtp_host = values.get('-SMTP_HOST-','').strip()
            smtp_port = int(values.get('-SMTP_PORT-', 587) or 587)
            if not sender or not password:
                proceed = sg.popup_yes_no("No sender/password entered. Are you sure you want to proceed? (You must enter credentials to actually send.)")
                if proceed != 'Yes':
                    continue
            # mappings
            mappings = {
                'to': values.get('-COL_TO-'),
                'cc': values.get('-COL_CC-'),
                'bcc': values.get('-COL_BCC-'),
                'row_attachments': values.get('-COL_ATTACH-'),
                'include_flag': values.get('-COL_INCLUDE-')
            }
            subject_template = values.get('-SUBJECT_TEMPLATE-', '')
            body_template = values.get('-BODY_TEMPLATE-', '')
            global_attach_raw = values.get('-GLOBAL_ATTACH-', '')
            global_attachments = [p.strip() for p in str(global_attach_raw).split(';') if p.strip()] if global_attach_raw else []
            # FilesBrowse gives semicolon-separated on Windows; accept comma too
            if ';' in global_attach_raw:
                global_attachments = [p.strip() for p in global_attach_raw.split(';') if p.strip()]
            elif ',' in global_attach_raw:
                global_attachments = [p.strip() for p in global_attach_raw.split(',') if p.strip()]
            else:
                if global_attach_raw.strip():
                    global_attachments = [global_attach_raw.strip()]

            dry_run = values.get('-DRYRUN-', True)
            pause_seconds = float(values.get('-PAUSE-', 1) or 1)
            max_emails = int(values.get('-MAX_EMAILS-', 100) or 100)
            max_emails = min(max_emails, 100)  # enforce 100 max as requested

            # basic validation
            if not mappings['to']:
                sg.popup_error("Please map a column to 'To' addresses.")
                continue
            if not subject_template:
                if not sg.popup_yes_no("No subject template provided. Continue?") == 'Yes':
                    continue
            if not body_template:
                if not sg.popup_yes_no("No body template provided. Continue?") == 'Yes':
                    continue

            # Start sending thread
            stop_event.clear()
            sender_thread = MailMergeSender(df=df,
                                           mappings=mappings,
                                           sender_email=sender,
                                           password=password,
                                           smtp_host=smtp_host,
                                           smtp_port=smtp_port,
                                           subject_template=subject_template,
                                           body_template=body_template,
                                           global_attachments=global_attachments,
                                           dry_run=dry_run,
                                           pause_seconds=pause_seconds,
                                           max_emails=max_emails,
                                           log_fn=log,
                                           stop_event=stop_event)
            sender_thread.start()
            send_thread = sender_thread
            log("Send thread started.")
        if event == 'Stop':
            if send_thread and send_thread.is_alive():
                stop_event.set()
                log("Stop requested; waiting for thread to exit...")
            else:
                log("No active send in progress.")
        if event == 'Save Log':
            log_text = values.get('-LOG-', '')
            fname = sg.popup_get_file('Save log as', save_as=True, default_extension='.txt', file_types=(("Text Files", "*.txt"),))
            if fname:
                try:
                    with open(fname, 'w', encoding='utf-8') as f:
                        f.write(log_text)
                    log(f"Saved log to {fname}")
                    sg.popup("Saved log.")
                except Exception as e:
                    sg.popup_error("Failed to save log: " + str(e))
                    log(traceback.format_exc())

    window.close()

if __name__ == '__main__':
    main()