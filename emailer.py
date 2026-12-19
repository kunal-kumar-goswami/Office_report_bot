"""Send emails with the account in the .env file."""

import os
import smtplib
from email.message import EmailMessage

from dotenv import load_dotenv

load_dotenv()

EMAIL_ADDRESS = os.getenv('EMAIL_ADDRESS', '')
EMAIL_APP_PASSWORD = os.getenv('EMAIL_APP_PASSWORD', '')
SMTP_HOST = 'smtp.gmail.com'
SMTP_PORT = 465


def send_email(to, subject, body, attachment=None):
    """Send an email from the account in .env, with an optional PDF attachment."""
    message = EmailMessage()
    message['From'] = EMAIL_ADDRESS
    message['To'] = to
    message['Subject'] = subject
    message.set_content(body)

    if attachment is not None:
        message.add_attachment(
            attachment.read_bytes(),
            maintype='application',
            subtype='pdf',
            filename=attachment.name,
        )

    with smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT) as server:
        server.login(EMAIL_ADDRESS, EMAIL_APP_PASSWORD)
        server.send_message(message)


if __name__ == '__main__':
    send_email(EMAIL_ADDRESS, 'Hello from Python', 'This email was sent by Python.')
    print('Email sent.')
