import csv
import os
import smtplib
import time
from collections import Counter
from datetime import datetime
from email.message import EmailMessage
from getpass import getpass

import comtypes.client

from certificate_automation import (
    BASE_DIR, OUTPUT_DIR, REPORT_DIR,
    clean_filename, read_participants, is_valid_email,
)

# ===== EDIT THESE =====
SENDER_EMAIL = "yenduri.rithika4950@gmail.com"
SUBJECT = "Your Certificate for the event"
BODY = """Dear participant,

Please find your certificate attached.

Regards,
Organising Team
"""
# ======================

PDF_DIR = OUTPUT_DIR.parent / "pdf"
SENT_LOG = REPORT_DIR / "sent_log.csv"        # register, email, time, name
FAILED_LOG = REPORT_DIR / "failed_log.csv"    # register, email, reason, time, name


def stamp():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def log_row(path, row):
    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    with open(path, "a", newline="", encoding="utf-8") as f:
        csv.writer(f).writerow(row)


def find_pptx(person):
    serial = person["serial"]
    options = [serial]
    if isinstance(serial, float) and serial.is_integer():
        options = [int(serial), serial]
    for s in options:
        stem = f"{clean_filename(s)}_{clean_filename(person['name'])}"
        # The second name is used when two people share a serial number
        for name in (stem, f"{stem}_{clean_filename(person['register'])}"):
            path = OUTPUT_DIR / f"{name}.pptx"
            if path.exists():
                return path
    return None


def make_pdfs(participants):
    PDF_DIR.mkdir(parents=True, exist_ok=True)
    powerpoint = None          # only started when a PDF is really needed
    results = []
    try:
        for person in participants:
            pptx = find_pptx(person)
            if pptx is None:
                print("No certificate found for:", person["name"])
                continue
            pdf = PDF_DIR / (pptx.stem + ".pdf")
            if pdf.exists() and pdf.stat().st_mtime >= pptx.stat().st_mtime:
                results.append((person, pdf))
                print("PDF ready:", pdf.name)
                continue
            try:
                if powerpoint is None:
                    powerpoint = comtypes.client.CreateObject(
                        "PowerPoint.Application")
                deck = powerpoint.Presentations.Open(str(pptx), WithWindow=False)
                try:
                    deck.SaveAs(str(pdf), 32)  # 32 = PDF
                finally:
                    deck.Close()
            except Exception as error:
                print("PDF FAILED:", person["name"], error)
                continue
            results.append((person, pdf))
            print("PDF created:", pdf.name)
    finally:
        if powerpoint is not None:
            powerpoint.Quit()
    return results


def build_email(person, pdf, to_address):
    message = EmailMessage()
    message["From"] = SENDER_EMAIL
    message["To"] = to_address
    message["Subject"] = SUBJECT
    message.set_content(BODY.format(name=person["name"]))
    message.add_attachment(pdf.read_bytes(), maintype="application",
                           subtype="pdf", filename=pdf.name)
    return message


def already_sent():
    if not SENT_LOG.exists():
        return set()
    with open(SENT_LOG, newline="", encoding="utf-8") as f:
        return {(row[0], row[1]) for row in csv.reader(f) if len(row) >= 2}


def main():
    everyone = read_participants()

    # CERT_ONLY = one register number (used by the row-level Retry button)
    only = os.environ.get("CERT_ONLY", "").strip()
    participants = ([p for p in everyone if p["register"] == only]
                    if only else everyone)
    if only and not participants:
        print("No participant has register number", only)
        return

    results = make_pdfs(participants)
    print(f"\n{len(results)} PDFs saved in {PDF_DIR}")

    choice = input("\nType TEST (one email to yourself), SEND (everyone), "
                   "or press Enter to stop: ").strip()
    if choice not in ("TEST", "SEND") or not results:
        return

    password = getpass("Gmail App Password (typing stays hidden): ").replace(" ", "")

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
        server.login(SENDER_EMAIL, password)

        if choice == "TEST":
            person, pdf = results[0]
            server.send_message(build_email(person, pdf, SENDER_EMAIL))
            print("Test email sent to", SENDER_EMAIL)
            return

        done = already_sent()
        # Duplicates are judged across the whole sheet, not just this run
        counts = Counter(p["register"] for p in everyone if p["register"])

        for person, pdf in results:
            key = (person["register"], person["email"])
            if key in done:
                continue
            if not is_valid_email(person["email"]) or counts[person["register"]] > 1:
                reason = ("Invalid email" if not is_valid_email(person["email"])
                          else "Duplicate register number")
                log_row(FAILED_LOG, [*key, "Skipped: " + reason, stamp(),
                                     person["name"]])
                print("SKIPPED (check email/duplicate):", person["name"])
                continue
            try:
                server.send_message(build_email(person, pdf, person["email"]))
            except Exception as error:
                log_row(FAILED_LOG, [*key, str(error)[:200], stamp(),
                                     person["name"]])
                print("FAILED:", person["name"], error)
                continue
            log_row(SENT_LOG, [*key, stamp(), person["name"]])
            done.add(key)
            print("Sent:", person["name"], "->", person["email"])
            time.sleep(2)


if __name__ == "__main__":
    main()
