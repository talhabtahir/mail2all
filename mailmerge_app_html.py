#!/usr/bin/env python3
"""
MailMerge Application - HTML Version
"""

from flask import Flask, render_template, request, send_file
import os

app = Flask(__name__)
app.config['TEMPLATES_AUTO_RELOAD'] = True


@app.route('/')
def index():
    """Main application page"""
    return render_template('index.html')


@app.route('/merge', methods=['POST'])
def merge_emails():
    """Handle email merge operations"""
    data = request.get_json()
    # Implementation placeholder
    return {'status': 'success', 'message': 'Email merge completed'}


@app.route('/health')
def health():
    """Health check endpoint"""
    return {'status': 'healthy'}


if __name__ == '__main__':
    app.run(debug=False, host='127.0.0.1', port=5000)
