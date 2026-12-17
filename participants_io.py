"""
Shared helpers: read participant spreadsheets (.csv / .xlsx) and inspect or
fill PowerPoint templates.

Safe to import from anywhere - it does not read sys.argv or touch the disk.
"""
import csv
import io
import re
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

# ---------- spreadsheet columns ----------

# Accepted header spellings (compared after normalise()).
ALIASES = {
    "serial": {"s no", "sno", "sl no", "slno", "serial number", "serial no",
               "serial"},
    "register": {"register number", "register no", "reg no", "reg number",
                 "registration number", "registration no"},
    "name": {"name", "student name", "participant name"},
    "email": {"email id", "mail id", "email", "email address", "e mail",
              "e mail id"},
}
LABELS = {"serial": "S.No", "name": "Student Name",
          "register": "Register Number", "email": "Mail ID"}
REQUIRED = ("name", "register", "email")        # S.No is optional

# Text boxes the older version of the template used (exact text match)
LEGACY_NAME_TEXT = "Varsha K"
LEGACY_DETAILS_TEXT = "ISE, 2ND year"


def normalise(text):
    return re.sub(r"[^a-z0-9]+", " ", str(text).lower()).strip()


def is_valid_email(email):
    """Basic email format check."""
    if not email:
        return False
    email = str(email).strip()
    if email.count("@") != 1 or " " in email:
        return False
    local, domain = email.split("@")
    if not local or "." not in domain:
        return False
    return not (domain.startswith(".") or domain.endswith("."))


def _text(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def read_table(data, filename):
    """Return every row of a .csv or .xlsx file as a list of lists."""
    ext = Path(filename or "").suffix.lower()
    if ext == ".csv":
        try:
            text = data.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = data.decode("latin-1")
        try:
            dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel
        return [list(row) for row in csv.reader(io.StringIO(text), dialect)]
    if ext in (".xlsx", ".xlsm"):
        try:
            book = load_workbook(io.BytesIO(data), read_only=True,
                                 data_only=True)
        except Exception:
            raise ValueError("The participant file is not a valid .xlsx file.")
        try:
            return [list(row) for row in book.active.iter_rows(values_only=True)]
        finally:
            book.close()
    raise ValueError("Upload a .csv or .xlsx file.")


def parse_participants(data, filename):
    """
    Read and validate a participant sheet.

    Returns {"columns", "rows", "errors", "warnings", "blank"}:
      columns   field -> header found in the file (None if missing)
      rows      one dict per participant: line, serial, name, register,
                email, issues
      errors    problems that stop the file being used
      warnings  problems worth a look (invalid emails, duplicates, ...)
    """
    table = read_table(data, filename)
    result = {"columns": {k: None for k in LABELS}, "rows": [],
              "errors": [], "warnings": [], "blank": 0}

    header_at = next((i for i, row in enumerate(table)
                      if any(_text(c) for c in row)), None)
    if header_at is None:
        result["errors"].append("The file is empty.")
        return result

    positions = {}
    for column, value in enumerate(table[header_at]):
        key = normalise(value)
        for field, names in ALIASES.items():
            if key in names and field not in positions:
                positions[field] = column
                result["columns"][field] = _text(value)

    missing = [LABELS[f] for f in REQUIRED if f not in positions]
    if missing:
        result["errors"].append("Missing column(s): " + ", ".join(missing))
        return result

    skipped = 0
    for offset, row in enumerate(table[header_at + 1:], start=1):
        def cell(field):
            at = positions.get(field)
            return _text(row[at]) if at is not None and at < len(row) else ""

        if not any(_text(c) for c in row):
            result["blank"] += 1
            continue
        name, register, email = cell("name"), cell("register"), cell("email")
        if not name and not register:
            skipped += 1
            continue
        serial = cell("serial")
        if serial.isdigit():
            serial = int(serial)
        result["rows"].append({"line": offset, "serial": serial or offset,
                               "name": name, "register": register,
                               "email": email, "issues": []})

    registers = Counter(r["register"] for r in result["rows"] if r["register"])
    emails = Counter(r["email"].lower() for r in result["rows"] if r["email"])
    for r in result["rows"]:
        if not r["name"]:
            r["issues"].append("Missing name")
        if not r["register"]:
            r["issues"].append("Missing register number")
        if not is_valid_email(r["email"]):
            r["issues"].append("Missing or invalid email")
        if r["register"] and registers[r["register"]] > 1:
            r["issues"].append("Duplicate register number")
        if r["email"] and emails[r["email"].lower()] > 1:
            r["issues"].append("Duplicate email")

    def count(text):
        return sum(1 for r in result["rows"] if text in r["issues"])

    if result["blank"]:
        result["warnings"].append(f"{result['blank']} blank row(s) ignored.")
    if skipped:
        result["warnings"].append(
            f"{skipped} row(s) without a name or register number ignored.")
    for text, label in (("Missing name", "missing a name"),
                        ("Missing register number", "missing a register number"),
                        ("Missing or invalid email", "with a missing or invalid email"),
                        ("Duplicate register number", "with a duplicate register number"),
                        ("Duplicate email", "sharing an email address")):
        if count(text):
            result["warnings"].append(f"{count(text)} row(s) {label}.")
    if not result["rows"]:
        result["errors"].append("The file has no participant rows.")
    return result


# ---------- PowerPoint templates ----------

TOKEN_RE = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")
TOKEN_FIELDS = {"student name": "name", "name": "name",
                "register number": "register", "register no": "register",
                "reg no": "register", "s no": "serial", "sno": "serial",
                "serial number": "serial"}


def iter_frames(shapes):
    """Every text frame on a slide, including groups and table cells."""
    for shape in shapes:
        try:
            kind = shape.shape_type
        except NotImplementedError:
            kind = None
        if kind == MSO_SHAPE_TYPE.GROUP:
            yield from iter_frames(shape.shapes)
            continue
        if shape.has_text_frame:
            yield shape.text_frame
        if getattr(shape, "has_table", False) and shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    yield cell.text_frame


def _paragraph_text(paragraph):
    return "".join(run.text for run in paragraph.runs)


def template_tokens(presentation):
    """Ordered, de-duplicated {{...}} tokens found in a template."""
    found = []
    for slide in presentation.slides:
        for frame in iter_frames(slide.shapes):
            for paragraph in frame.paragraphs:
                for match in TOKEN_RE.finditer(_paragraph_text(paragraph)):
                    token = "{{" + match.group(1) + "}}"
                    if token not in found:
                        found.append(token)
    return found


def fill_paragraph(paragraph, values):
    """Replace {{tokens}} in a paragraph, keeping the first run's format."""
    runs = paragraph.runs
    full = "".join(run.text for run in runs)
    if "{{" not in full:
        return set()
    done = set()

    def substitute(match):
        field = TOKEN_FIELDS.get(normalise(match.group(1)))
        if field is None:
            return match.group(0)
        done.add(field)
        return str(values.get(field, ""))

    new = TOKEN_RE.sub(substitute, full)
    if done:
        runs[0].text = new
        for run in runs[1:]:
            run.text = ""
    return done


def fill_tokens(presentation, values):
    """Fill every recognised token; returns the set of fields filled."""
    done = set()
    for slide in presentation.slides:
        for frame in iter_frames(slide.shapes):
            for paragraph in frame.paragraphs:
                done |= fill_paragraph(paragraph, values)
    return done


def inspect_template(data):
    """Describe a .pptx template for the website."""
    presentation = Presentation(io.BytesIO(data))
    tokens = [{"token": t,
               "field": TOKEN_FIELDS.get(normalise(t.strip("{}")))}
              for t in template_tokens(presentation)]
    legacy = {"name": False, "details": False}
    for slide in presentation.slides:
        for frame in iter_frames(slide.shapes):
            text = "\n".join(p.text for p in frame.paragraphs).strip()
            legacy["name"] |= text == LEGACY_NAME_TEXT
            legacy["details"] |= text == LEGACY_DETAILS_TEXT
    width, height = presentation.slide_width, presentation.slide_height
    ratio = width / height if height else 0
    aspect = ("16:9" if abs(ratio - 16 / 9) < 0.03 else
              "4:3" if abs(ratio - 4 / 3) < 0.03 else f"{ratio:.2f}:1")
    return {"slides": len(presentation.slides), "aspect": aspect,
            "tokens": tokens, "legacy": legacy}
