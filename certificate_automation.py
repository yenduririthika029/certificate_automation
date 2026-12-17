from pathlib import Path
from collections import Counter
import csv
import re
import shutil
import sys
from datetime import datetime

from openpyxl import load_workbook
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

import os

from participants_io import (
    LEGACY_NAME_TEXT, LEGACY_DETAILS_TEXT, is_valid_email,
    parse_participants, template_tokens, fill_tokens,
)


# ==========================================
# 1. PROJECT FILE LOCATIONS
# ==========================================

BASE_DIR = Path(__file__).resolve().parent

# Everything typed after the command is the event name,
# so names with spaces also work.
EVENT = (" ".join(sys.argv[1:]) if len(sys.argv) > 1
         else input("Event name: ")).strip()

if (not EVENT or EVENT in (".", "..")
        or any(c in EVENT for c in '<>:"/\\|?*')):
    sys.exit("Invalid event name. Use letters, numbers, "
             "spaces, - or _ only.")

# If "escape room" is typed but the folder is "escape_room"
if (not (BASE_DIR / "events" / EVENT).is_dir()
        and (BASE_DIR / "events" / EVENT.replace(" ", "_")).is_dir()):
    EVENT = EVENT.replace(" ", "_")

EVENTS_DIR = BASE_DIR / "events" / EVENT
EXCEL_FILE = EVENTS_DIR / "participants.xlsx"
TEMPLATE_FILE = EVENTS_DIR / "certificate_template.pptx"

# Each event keeps its own certificates
CURRENT_DIR = BASE_DIR / "output" / EVENT
OUTPUT_DIR = CURRENT_DIR / "pptx"
EVENT_MARKER = CURRENT_DIR / "event.txt"

# Reports and sent lists are kept for each event
REPORT_DIR = BASE_DIR / "reports" / EVENT

for needed in (EXCEL_FILE, TEMPLATE_FILE):
    if not needed.is_file():
        sys.exit(f"File not found: {needed}")

# When the email script loads this file, make sure
# the certificates belong to the same event
if __name__ != "__main__":
    if (not EVENT_MARKER.exists()
            or EVENT_MARKER.read_text(encoding="utf-8") != EVENT):
        sys.exit(f"First run: py certificate_automation.py {EVENT}")


# ==========================================
# 2. CERTIFICATE TEMPLATE TEXT
# ==========================================

# Templates can use {{Student Name}}, {{Register Number}} and {{S.No}}.
# Older templates without {{ }} fields still work: these two texts must
# then match the existing text in your PPTX exactly.
NAME_TEMPLATE_TEXT = LEGACY_NAME_TEXT
DETAILS_TEMPLATE_TEXT = LEGACY_DETAILS_TEXT


# ==========================================
# 3. BRANCH AND YEAR INFORMATION
# ==========================================

BRANCH_MAP = {
    "ETMC": "M&C",
    "ETCS": "CSE",
    "ETIS": "ISE",
    "ETEC": "ECE"
}

YEAR_MAP = {
    "26": "1ST year",
    "25": "2ND year",
    "24": "3RD year",
    "23": "4TH year"
}


# ==========================================
# 4. HELPER FUNCTIONS
# ==========================================

def clean_filename(text):
    """Make a name safe to use in a filename."""

    text = re.sub(r'[<>:"/\\|?*]', "", str(text))
    text = re.sub(r"\s+", "_", text.strip())

    return text[:60]


def get_text_from_shape(shape):
    """Read all text from a PowerPoint shape."""

    if not shape.has_text_frame:
        return ""

    return "\n".join(
        paragraph.text
        for paragraph in shape.text_frame.paragraphs
    )


def replace_shape_text(shape, old_text, new_text):
    """
    Replace exact text while retaining the formatting
    of the first existing text run.
    """

    if not shape.has_text_frame:
        return False

    current_text = get_text_from_shape(shape)

    if current_text.strip() != old_text:
        return False

    paragraphs = shape.text_frame.paragraphs
    runs = [
        run
        for paragraph in paragraphs
        for run in paragraph.runs
    ]

    if runs:
        runs[0].text = new_text

        for run in runs[1:]:
            run.text = ""

    else:
        paragraphs[0].text = new_text

    return True


def replace_in_shapes(shapes, old_text, new_text):
    """Search ordinary and grouped PowerPoint shapes."""

    replaced = False

    for shape in shapes:

        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            if replace_in_shapes(
                shape.shapes, old_text, new_text
            ):
                replaced = True

        elif replace_shape_text(
            shape, old_text, new_text
        ):
            replaced = True

    return replaced


def identify_details(register_number):
    """Identify branch and year using register number."""

    reg = str(register_number).strip().upper()

    if len(reg) < 4:
        return None, None

    year_code = reg[:2]

    branch_code = None

    for code in BRANCH_MAP:
        if code in reg:
            branch_code = code
            break

    year = YEAR_MAP.get(year_code)
    branch = BRANCH_MAP.get(branch_code)

    return branch, year


# ==========================================
# 5. READ PARTICIPANT EXCEL FILE
# ==========================================

def read_participants():

    if not EXCEL_FILE.exists():
        raise FileNotFoundError(
            f"{EXCEL_FILE.name} was not found."
        )

    # Accepts S.No / Serial Number, Student Name / Name,
    # Register Number and Mail ID / Email ID headers
    parsed = parse_participants(EXCEL_FILE.read_bytes(), EXCEL_FILE.name)

    if parsed["errors"]:
        raise ValueError(" ".join(parsed["errors"]))

    return [
        {
            "serial": row["serial"],
            "register": row["register"],
            "name": row["name"],
            "email": row["email"],
        }
        for row in parsed["rows"]
    ]


# ==========================================
# 6. GENERATE INDIVIDUAL CERTIFICATES
# ==========================================

def generate_certificates(participants):

    report_rows = []

    register_counts = Counter(
        p["register"] for p in participants
        if p["register"]
    )
    email_counts = Counter(
        p["email"].lower() for p in participants
        if p["email"]
    )

    # {{Student Name}} style template, or the older exact-text template?
    token_mode = bool(
        template_tokens(Presentation(TEMPLATE_FILE))
    )
    use_serial = os.environ.get("CERT_USE_SNO", "1") != "0"

    print(
        "Template style: "
        + ("{{fields}}" if token_mode else "exact text boxes")
    )

    generated = 0

    for participant in participants:

        name = participant["name"]
        register = participant["register"]
        email = participant["email"]
        serial = participant["serial"]

        branch, year = identify_details(register)

        issues = []
        filename = ""

        if not name:
            issues.append("Missing name")

        if not register:
            issues.append("Missing register number")

        if not token_mode and (not branch or not year):
            issues.append("Unknown branch or year")

        if not is_valid_email(email):
            issues.append("Missing or invalid email")

        if register and register_counts[register] > 1:
            issues.append("Duplicate register number")

        if email and email_counts[email.lower()] > 1:
            issues.append("Duplicate email")

        certificate_status = "Not generated"

        if name and register and (token_mode or (branch and year)):

            presentation = Presentation(TEMPLATE_FILE)

            if token_mode:

                filled = fill_tokens(presentation, {
                    "name": name,
                    "register": register,
                    "serial": serial if use_serial else "",
                })

                name_found = "name" in filled
                details_found = True
                missing_text = "{{Student Name}}"

            else:

                details = f"{branch}, {year}"
                name_found = False
                details_found = False

                for slide in presentation.slides:

                    if replace_in_shapes(
                        slide.shapes,
                        NAME_TEMPLATE_TEXT,
                        name
                    ):
                        name_found = True

                    if replace_in_shapes(
                        slide.shapes,
                        DETAILS_TEMPLATE_TEXT,
                        details
                    ):
                        details_found = True

                missing_text = ""

            if not name_found or not details_found:

                if token_mode:
                    issues.append(
                        "Template text not found: " + missing_text
                    )
                else:
                    missing = []

                    if not name_found:
                        missing.append("name placeholder")

                    if not details_found:
                        missing.append("branch/year placeholder")

                    issues.append(
                        "Template text not found: "
                        + ", ".join(missing)
                    )

                presentation = None

            else:

                filename = (
                    f"{clean_filename(serial)}_"
                    f"{clean_filename(name)}.pptx"
                )

                output_path = OUTPUT_DIR / filename

                if output_path.exists():
                    output_path = OUTPUT_DIR / (
                        f"{output_path.stem}_{clean_filename(register)}.pptx"
                    )
                    filename = output_path.name
                    issues.append("Repeated serial number")

                try:
                    presentation.save(output_path)

                    certificate_status = "Generated"
                    generated += 1

                except OSError as error:
                    filename = ""
                    issues.append(f"Could not save file: {error}")

        report_rows.append({
            "Serial Number": serial,
            "Register Number": register,
            "Name": name,
            "Email": email,
            "Branch": branch or "Unknown",
            "Year": year or "Unknown",
            "Certificate": certificate_status,
            "Issues": "; ".join(issues) if issues else "None",
            "Filename": filename
        })

        print(
            f"{name or 'Unknown participant'}: "
            f"{certificate_status}"
        )

    return report_rows, generated


# ==========================================
# 7. SAVE PARTICIPANT REVIEW REPORT
# ==========================================

def save_report(report_rows):

    if not report_rows:
        return

    report_file = REPORT_DIR / "participant_review.csv"

    try:
        write_report(report_file, report_rows)

    except PermissionError:
        report_file = REPORT_DIR / (
            "participant_review_"
            + datetime.now().strftime("%H%M%S") + ".csv"
        )
        print("\nparticipant_review.csv is open in another program.")
        write_report(report_file, report_rows)

    print(f"\nReview report saved: {report_file}")


def write_report(report_file, report_rows):

    with open(
        report_file,
        "w",
        newline="",
        encoding="utf-8-sig"
    ) as file:

        writer = csv.DictWriter(
            file,
            fieldnames=report_rows[0].keys()
        )

        writer.writeheader()
        writer.writerows(report_rows)


# ==========================================
# 8. MAIN PROGRAM
# ==========================================

def main():

    print("\n================================")
    print("     CERTIFICATE AUTOMATION")
    print("================================\n")

    participants = read_participants()

    # Remove the previous certificates of this event
    if CURRENT_DIR.exists():
        try:
            shutil.rmtree(CURRENT_DIR)
        except OSError:
            sys.exit(
                "Could not clear the old certificates. "
                "Close PowerPoint and any open PDFs, then run again."
            )

    OUTPUT_DIR.mkdir(parents=True)
    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    EVENT_MARKER.write_text(EVENT, encoding="utf-8")

    print(f"Participants found: {len(participants)}")
    print("\nGenerating certificates...\n")

    report_rows, generated = generate_certificates(
        participants
    )

    save_report(report_rows)

    print("\n================================")
    print("          COMPLETED")
    print("================================")

    print(f"Total participants: {len(participants)}")
    print(f"Certificates generated: {generated}")
    print(
        f"Certificates folder: {OUTPUT_DIR}"
    )
    print(
        f"Review report folder: {REPORT_DIR}"
    )

    print("\nPlease inspect the certificates and report.")


if __name__ == "__main__":
    main()