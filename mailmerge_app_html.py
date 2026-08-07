#!/usr/bin/env python3
"""
Mail Merge Desktop App (PySimpleGUI) with HTML editor + preview
Save as: mailmerge_app_html.py
Dependencies: pandas, openpyxl, PySimpleGUI, Jinja2
Install: pip install -r requirements.txt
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
import re
import tempfile
import webbrowser

# ---------- Helpers ----------

def guess_smtp_from_email(email):
    domain = email.split('@')[-1].lower() if '@' in email else ''
    if domain.endswith('gmail.com'):
        return ('smtp.gmail.com', 587)
    if domain.endswith(('outlook.com','hotmail.com','live.com','office365.com','microsoft.com')):
        return ('smtp.office365.com', 587)
    if domain.endswith('yahoo.com'):
        return ('smtp.mail.yahoo.com', 587)
    return ('smtp.example.com', 587)

def read_excel_preview(path, sheet_name=None, header=0):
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

def is_html(text):
    if not text:
        return False
    # crude detection: presence of tags
    return bool(re.search(r'<\/?>', text)) or bool(re.search(r'<\w+.*?>', text))

def strip_tags(html):
    if not html:
        return ''
    return re.sub(r'<[^>]+>', '', html)

def parse_emails_field(field_value):
    if field_value is None:
        return []
    s = str(field_value)
    if not s.strip():
        return []
    parts = [p.strip() for p in re.split('[,;]', s) if p.strip()]
    return parts

def build_email_from_row(sender_email, row, mappings, template_env, subject_template, body_template, global_attachments):
    context = {k: (('' if pd.isna(v) else v) ) for k, v in row.items()}
    subj = template_env.from_string(subject_template or '').render(**context)
    body = template_env.from_string(body_template or '').render(**context)
    msg = EmailMessage()
    msg['From'] = sender_email
    to_val = context.get(mappings['to']) if mappings.get('to') else ''
    msg['To'] = to_val
    if mappings.get('cc'):
        cc_val = context.get(mappings['cc']) if mappings.get('cc') else ''
        if cc_val:
            msg['Cc'] = cc_val
    # Bcc intentionally not placed in headers
    msg['Subject'] = subj

    if is_html(body):
        # plain fallback:
        plain = strip_tags(body)
        msg.set_content(plain or 'This message contains HTML content.')
        msg.add_alternative(body, subtype='html')
    else:
        msg.set_content(body or '')

    # Attach global attachments
    if global_attachments:
        attach_files_to_message(msg, global_attachments)
    # Row-level attachments
    if mappings.get('row_attachments'):
        raw = context.get(mappings['row_attachments']) or ''
        paths = [p.strip() for p in re.split('[,;]', str(raw)) if p.strip()]
        if paths:
            attach_files_to_message(msg, paths)
    return msg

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
                bcc_col = self.mappings.get('bcc')
                bcc_list = parse_emails_field(row.get(bcc_col, '')) if bcc_col else []
                all_recipients = to_list + cc_list + bcc_list

                if not all_recipients:
                    self.log_fn(f"Row {idx+1}: no recipients found, skipping.")
                    continue

                if self.dry_run:
                    self.log_fn(f"Row {idx+1} DRY-RUN: To={to_list} Cc={cc_list} Bcc={bcc_list} Subject={msg['Subject']}")
                else:
                    server.send_message(msg, from_addr=self.sender_email, to_addrs=all_recipients)
                    self.log_fn(f"Row {idx+1}: sent to {all_recipients} (Subject: {msg['Subject']})")
                sent += 1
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

# ---------- GUI & HTML Editor ----------

def open_html_editor(initial_html: str):
    """Open a modal window to edit HTML. Returns the edited HTML (or None if canceled)."""
    layout = [
        [sg.Text("HTML Editor — edit your template. Preview opens in your default browser.")],
        [sg.Multiline(initial_html, size=(100,30), key='-HTML_BODY-')],
        [sg.Button('Preview in browser'), sg.Button('Load from file'), sg.Button('Save to file'),
         sg.Button('Insert into template'), sg.Button('Cancel')]
    ]
    win = sg.Window("HTML Editor", layout, modal=True, finalize=True)
    result_html = None
    while True:
        ev, vals = win.read()
        if ev == sg.WIN_CLOSED or ev == 'Cancel':
            break
        if ev == 'Preview in browser':
            html = vals['-HTML_BODY-']
            tmp = tempfile.NamedTemporaryFile(delete=False, suffix='.html', mode='w', encoding='utf-8')
            tmp.write(html)
            tmp.flush()
            tmp.close()
            webbrowser.open('file://' + tmp.name)
        if ev == 'Load from file':
            fname = sg.popup_get_file("Select HTML file to load", file_types=(("HTML Files","*.html;*.htm"),))
            if fname:
                try:
                    with open(fname, 'r', encoding='utf-8') as f:
                        content = f.read()
                    win['-HTML_BODY-'].update(content)
                except Exception as e:
                    sg.popup_error("Failed to load file: " + str(e))
        if ev == 'Save to file':
            fname = sg.popup_get_file("Save HTML as", save_as=True, default_extension='.html', file_types=(("HTML Files","*.html;*.htm"),))
            if fname:
                try:
                    with open(fname, 'w', encoding='utf-8') as f:
                        f.write(vals['-HTML_BODY-'])
                    sg.popup("Saved.")
                except Exception as e:
                    sg.popup_error("Save failed: " + str(e))
        if ev == 'Insert into template':
            result_html = vals['-HTML_BODY-']
            break
    win.close()
    return result_html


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
            [sg.Text("Subject template:")],
            [sg.Input(key='-SUBJECT_TEMPLATE-', size=(80,1))],
            [sg.Text("Body template (Jinja2). Use {{column_name}} placeholders.")],
            [sg.Multiline(key='-BODY_TEMPLATE-', size=(80,12))],
            [sg.Button('Insert sample template'), sg.Button('HTML Editor'), sg.Button('Preview selected row')]
        ])],
        [sg.Frame("Attachments & Options", [
            [sg.Text("Global attachments (applied to all):"), sg.Input(key='-GLOBAL_ATTACH-'), sg.FilesBrowse(key='-GLOBAL_ATTACH_BROWSE-')],
            [sg.Checkbox('Dry-run (don\'t send)', default=True, key='-DRYRUN-'), sg.Text("Pause between sends (sec):"), sg.Input('1', key='-PAUSE-', size=(4,1)), sg.Text("Max emails:"), sg.Input('100', key='-MAX_EMAILS-', size=(4,1))],
        ])],
        [sg.Button('Send'), sg.Button('Stop'), sg.Button('Save Log'), sg.Button('Exit')],
        [sg.Frame("Log / Preview", [[sg.Multiline(key='-LOG-', size=(100,15), autoscroll=True)]])]
    ]

    window = sg.Window('Mail Merge Desktop (HTML Editor)', layout, finalize=True)
    df = None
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
                sheets = xls.sheet_names
                window['-SHEETS-'].update(values=sheets)
                window['-SHEETS-'].update(value=sheets[0] if sheets else '')
                header = int(values.get('-HEADER-', 0) or 0)
                df = read_excel_preview(path, sheet_name=sheets[0], header=header)
                cols = list(df.columns.astype(str))
                for k in ['-COL_TO-', '-COL_CC-', '-COL_BCC-', '-COL_ATTACH-', '-COL_INCLUDE-']:
                    window[k].update(values=cols)
                log(f"Loaded sheet '{sheets[0]}' with {len(df)} rows and columns: {cols}")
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
            sample = ("<p>Hello {{first_name}} {{last_name}},</p>\n\n"
                      "<p>This is a <strong>sample HTML</strong> email for {{company}}.</p>\n\n"
                      "<p>Best,<br/>Your Team</p>\n")
            window['-BODY_TEMPLATE-'].update(sample)
            window['-SUBJECT_TEMPLATE-'].update("Hello {{first_name}} - Sample Mail")

        if event == 'HTML Editor':
            current = values.get('-BODY_TEMPLATE-', '')
            edited = open_html_editor(current)
            if edited is not None:
                window['-BODY_TEMPLATE-'].update(edited)
                log("HTML template updated from editor.")

        if event == 'Preview selected row':
            if df is None or df.shape[0] == 0:
                sg.popup("Load a sheet with at least one row first.")
                continue
            try:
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
                to_str = msg.get('To','')
                cc_str = msg.get('Cc','')
                subj = msg.get('Subject','')
                body_preview = ''
                if is_html(body):
                    tmp = tempfile.NamedTemporaryFile(delete=False, suffix='.html', mode='w', encoding='utf-8')
                    alt = None
                    for part in msg.iter_parts():
                        ctype = part.get_content_type()
                        if ctype == 'text/html':
                            try:
                                alt = part.get_content()
                            except Exception:
                                alt = None
                            break
                    html_to_open = alt if alt else body
                    tmp.write(html_to_open)
                    tmp.flush()
                    tmp.close()
                    webbrowser.open('file://' + tmp.name)
                    body_preview = f"(HTML preview opened in your browser)\n\nPlain text fallback:\n{strip_tags(body)}"
                else:
                    body_preview = msg.get_content()
                sg.popup_scrolled(f"To: {to_str}\nCc: {cc_str}\nSubject: {subj}\n\n{body_preview}", title="Preview (first row)")
            except Exception as e:
                sg.popup_error("Preview failed: " + str(e))
                log(traceback.format_exc())

        if event == '-GLOBAL_ATTACH_BROWSE-':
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
            global_attachments = []
            if global_attach_raw:
                if ';' in global_attach_raw:
                    global_attachments = [p.strip() for p in global_attach_raw.split(';') if p.strip()]
                elif ',' in global_attach_raw:
                    global_attachments = [p.strip() for p in global_attach_raw.split(',') if p.strip()]
                else:
                    global_attachments = [global_attach_raw.strip()]

            dry_run = values.get('-DRYRUN-', True)
            pause_seconds = float(values.get('-PAUSE-', 1) or 1)
            max_emails = int(values.get('-MAX_EMAILS-', 100) or 100)
            max_emails = min(max_emails, 100)

            if not mappings['to']:
                sg.popup_error("Please map a column to 'To' addresses.")
                continue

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
