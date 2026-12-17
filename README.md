# CertifyGrid (Certificate Desk)

A website for your certificate scripts. Your laptop is the server.

## Setup (Windows, with Python and Microsoft PowerPoint)

1. Unzip, and copy your existing `events` folder into `certificate_website`
   (or create events from the website). Copy your `reports` folder too, so
   people already emailed are not emailed again.
2. Double-click `start.bat`, or run:

       py -m pip install -r requirements.txt
       py app.py

3. Open http://127.0.0.1:5000. If the page does not load at first, refresh.

Keep the black window open while you use the site.

## Spreadsheet (.csv or .xlsx)

Columns (header spelling is flexible, order does not matter):

| Column          | Also accepted                          | Required |
|-----------------|----------------------------------------|----------|
| Student Name    | Name                                   | yes      |
| Register Number | Reg No, Register No                    | yes      |
| Mail ID         | Email ID, Email                        | yes      |
| S.No            | Serial Number, Sl No                   | optional |

The page checks the file the moment you choose it: missing columns, blank
rows, invalid or duplicate emails and duplicate register numbers are listed
before anything is saved. A `.csv` is stored as `participants.xlsx`.

## Certificate template (.pptx)

Put these fields in any text box (they may sit in groups or tables):

    {{Student Name}}   {{Register Number}}   {{S.No}}

Older templates still work: if the file has no `{{ }}` fields, the generator
uses the old exact-text boxes (`Varsha K` and `ISE, 2ND year`) and works out
branch and year from the register number, exactly as before.

## Order of work

1. Pick or create an event, choose the spreadsheet and template, **Save files**.
2. **Generate PPTX & PDFs** (PDFs need PowerPoint; close it first).
3. Check a few certificates in the preview (← / → keys, or click a row).
4. Open *Mail settings*, **Test SMTP Mail** to yourself, then **Generate & Email
   All**. A summary shows who will be emailed and who is excluded.
5. *Dispatch & Delivery Log* shows Sent / Failed, a Retry button per row,
   **Retry Failed**, and **Export CSV**.

The Gmail App Password is passed to the sending script and never written to disk.

## Use from a phone or another computer on the same Wi-Fi

    py app.py --lan

It prints an address and an access code. Allow Python if Windows Firewall asks
(Private networks). The connection is not encrypted, so use only a Wi-Fi you
trust, never public or open Wi-Fi. It is not reachable from the internet.

## Files

- `app.py` - backend (Flask): pages, parsing, previews, downloads, log export
- `participants_io.py` - NEW: shared spreadsheet reader and template field filler
- `certificate_automation.py` - generates PPTX files (now also reads `{{fields}}`)
- `send_certificates.py` - makes PDFs and emails; now writes `sent_log.csv`
  (with time) and `failed_log.csv`
- `web_worker.py` - answers the email script's questions (adds RETRY)
- `check.py` - unchanged
- `templates/`, `static/` - the new interface

Fonts load from Google Fonts when online and fall back to system fonts offline.
