#!/usr/bin/env python3
"""
mailmerge_app_html.py - minimal entrypoint for MailMergeApp.

Reads templates/template.html and prints a simple merged output.
"""

import sys
import os
import argparse


def get_base_path():
    # When PyInstaller bundles the app, data files are extracted to sys._MEIPASS
    if getattr(sys, 'frozen', False):
        return getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))
    return os.path.dirname(os.path.abspath(__file__))


def load_template(name='template.html'):
    base = get_base_path()
    path = os.path.join(base, 'templates', name)
    with open(path, 'r', encoding='utf-8') as f:
        return f.read()


def render(template, context):
    # Very small placeholder replacement for demonstration.
    for k, v in context.items():
        template = template.replace('{{'+k+'}}', v)
    return template


def main():
    parser = argparse.ArgumentParser(description='MailMergeApp minimal runner')
    parser.add_argument('--name', default='World', help='Name to merge into template')
    args = parser.parse_args()
    try:
        tmpl = load_template()
    except Exception as e:
        print('Error loading template:', e, file=sys.stderr)
        return 2
    out = render(tmpl, {'name': args.name})
    print(out)
    return 0


if __name__ == '__main__':
    sys.exit(main())
