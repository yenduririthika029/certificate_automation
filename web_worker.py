"""Runs send_certificates.py for the website, answering its questions for you."""
import builtins
import os
import smtplib
import sys

mode, event = sys.argv[1], sys.argv[2]      # mode: PDF, TEST, SEND or RETRY
sys.argv = [sys.argv[0], event]             # certificate_automation reads this

import send_certificates as sender

sender.SENDER_EMAIL = os.environ.get("CERT_SENDER") or sender.SENDER_EMAIL
sender.SUBJECT = os.environ.get("CERT_SUBJECT") or sender.SUBJECT

body = os.environ.get("CERT_BODY")
if body:
    # Only {name} is a placeholder; any other { } is ordinary text
    body = body.replace("{", "{{").replace("}", "}}")
    sender.BODY = body.replace("{{name}}", "{name}")

# RETRY is a normal SEND: people already emailed are skipped automatically,
# and CERT_ONLY (optional) limits it to one register number.
answer = {"PDF": "", "RETRY": "SEND"}.get(mode, mode)
builtins.input = lambda prompt="": answer
sender.getpass = lambda prompt="": os.environ.get("CERT_PASSWORD", "")

try:
    sender.main()
except smtplib.SMTPAuthenticationError:
    sys.exit("Gmail rejected the login. Check the sender address and "
             "the App Password.")
