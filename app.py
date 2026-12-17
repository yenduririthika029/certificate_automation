"""
Certificate website - the server runs on your laptop.

    py app.py          only this laptop   -> http://127.0.0.1:5000
    py app.py --lan    same Wi-Fi devices, protected by an access code
"""
import csv
import io
import os
import re
import secrets
import socket
import subprocess
import sys
import threading
import zipfile
from pathlib import Path

from flask import (Flask, Response, abort, jsonify, redirect, render_template,
                   request, send_file, session)
from openpyxl import Workbook
from pptx import Presentation

from participants_io import inspect_template, parse_participants, read_table

BASE_DIR = Path(__file__).resolve().parent
EVENTS = BASE_DIR / "events"
LAN = "--lan" in sys.argv
ACCESS_CODE = f"{secrets.randbelow(10**8):08d}"
BLOCKING = re.compile(r"invalid email|Duplicate register|Missing (name|register)")

app = Flask(__name__)
app.secret_key = secrets.token_bytes(32)
app.config.update(MAX_CONTENT_LENGTH=25 * 1024 * 1024,
                  SESSION_COOKIE_SAMESITE="Strict")

# One job at a time: PowerPoint and the output folders are shared
job = {"running": False, "action": "", "event": "", "log": [], "ok": None}
lock = threading.Lock()
failed_logins = 0


# ---------- protection ----------

@app.before_request
def protect():
    if not LAN and request.host.split(":")[0] not in ("127.0.0.1", "localhost"):
        abort(403)
    # Stops other websites from posting to this server behind your back
    if (request.method == "POST" and request.path.startswith("/api/")
            and request.headers.get("X-Requested-With") != "certificates"):
        abort(403)
    if LAN and request.path != "/login" and not session.get("ok") \
            and not request.path.startswith("/static/"):
        return redirect("/login")


@app.route("/login", methods=["GET", "POST"])
def login():
    global failed_logins
    error = ""
    if request.method == "POST":
        if failed_logins >= 10:
            error = "Too many wrong codes. Restart the server on the laptop."
        elif secrets.compare_digest(
                request.form.get("code", "").encode(), ACCESS_CODE.encode()):
            session["ok"] = True
            failed_logins = 0
            return redirect("/")
        else:
            failed_logins += 1
            error = "Wrong code."
    return render_template("login.html", error=error)


# ---------- helpers ----------

def error(message, status=400):
    return jsonify(error=message), status


def list_events():
    if not EVENTS.is_dir():
        return []
    return sorted(p.name for p in EVENTS.iterdir() if p.is_dir())


def need_event(name):
    if name not in list_events():
        abort(404)
    return name


def read_csv(path):
    if not path.exists():
        return []
    with open(path, newline="", encoding="utf-8-sig") as f:
        return list(csv.reader(f))


def is_generated(event):
    marker = BASE_DIR / "output" / event / "event.txt"
    return marker.exists() and marker.read_text(encoding="utf-8") == event


def run_job(action, event, command, extra_env=None):
    """Start one of the Python scripts and collect what it prints."""
    with lock:
        if job["running"]:
            return error("Another task is still running. Please wait.", 409)
        job.update(running=True, action=action, event=event, log=[], ok=None)

    env = {**os.environ, "PYTHONIOENCODING": "utf-8", **(extra_env or {})}

    def work():
        ok = False
        try:
            process = subprocess.Popen(
                [sys.executable, "-u", *command], cwd=BASE_DIR, env=env,
                stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT, encoding="utf-8", errors="replace")
            for line in process.stdout:
                job["log"].append(line.rstrip())
            ok = process.wait() == 0
        except Exception as problem:
            job["log"].append(f"Could not run: {problem}")
        finally:
            job.update(running=False, ok=ok)

    threading.Thread(target=work, daemon=True).start()
    return jsonify(started=True)


# ---------- pages and data ----------

@app.get("/")
def home():
    source = (BASE_DIR / "send_certificates.py").read_text(encoding="utf-8")

    def default(name):
        found = re.search(rf'^{name} = "(.*)"', source, re.M)
        return found.group(1) if found else ""

    body = re.search(r'^BODY = """(.*?)"""', source, re.M | re.S)
    return render_template("index.html", sender=default("SENDER_EMAIL"),
                           subject=default("SUBJECT"),
                           body=body.group(1) if body else "")


@app.get("/api/events")
def events():
    return jsonify(list_events())


def clean_filename(text):
    """Same rule as certificate_automation.clean_filename."""
    text = re.sub(r'[<>:"/\\|?*]', "", str(text))
    return re.sub(r"\s+", "_", text.strip())[:60]


def sheet_summary(parsed):
    return {"columns": parsed["columns"], "errors": parsed["errors"],
            "warnings": parsed["warnings"], "row_count": len(parsed["rows"])}


def build_students(event):
    """One record per participant, with certificate and delivery status."""
    output = BASE_DIR / "output" / event
    reports = BASE_DIR / "reports" / event
    generated = is_generated(event)

    sent = {(r[0], r[1]): (r[2] if len(r) > 2 else "")
            for r in read_csv(reports / "sent_log.csv") if len(r) >= 2}
    failed = {(r[0], r[1]): (r[2], r[3] if len(r) > 3 else "")
              for r in read_csv(reports / "failed_log.csv") if len(r) >= 3}

    sheet, base = None, []
    report = sorted(reports.glob("participant_review*.csv"),
                    key=lambda p: p.stat().st_mtime)
    data = read_csv(report[-1]) if generated and report else []
    if data:
        for row in (dict(zip(data[0], r)) for r in data[1:]):
            issues = [] if row.get("Issues", "None") == "None" \
                else [i.strip() for i in row["Issues"].split(";")]
            base.append({"sno": row.get("Serial Number", ""),
                         "name": row.get("Name", ""),
                         "register": row.get("Register Number", ""),
                         "email": row.get("Email", ""), "issues": issues,
                         "certificate": row.get("Certificate", ""),
                         "filename": row.get("Filename", "")})
    else:
        try:
            sheet = parse_participants(
                (EVENTS / event / "participants.xlsx").read_bytes(),
                "participants.xlsx")
        except (OSError, ValueError) as problem:
            sheet = {"rows": [], "errors": [str(problem)]}
        for row in sheet["rows"]:
            base.append({"sno": row["serial"], "name": row["name"],
                         "register": row["register"], "email": row["email"],
                         "issues": row["issues"], "certificate": "",
                         "filename": ""})

    students = []
    for i, row in enumerate(base):
        stem = Path(row["filename"]).stem if row["filename"] else None
        if not stem:
            stem = f"{clean_filename(row['sno'])}_{clean_filename(row['name'])}"
            if not (output / "pptx" / f"{stem}.pptx").exists():
                stem += "_" + clean_filename(row["register"])
        has_pptx = generated and (output / "pptx" / f"{stem}.pptx").is_file()
        has_pdf = generated and (output / "pdf" / f"{stem}.pdf").is_file()
        key = (row["register"], row["email"])
        error, when = "", ""
        if key in sent:
            status, when = "Mailed", sent[key]
        elif key in failed:
            status = "Failed"
            error, when = failed[key]
        elif generated and row["certificate"] != "Generated":
            status, error = "Failed", "; ".join(row["issues"]) or "Not generated"
        elif has_pdf:
            status = "PDF Rendered"
        else:
            status = "Ready"
        students.append({
            "index": i, "sno": str(row["sno"]), "name": row["name"],
            "register": row["register"], "email": row["email"],
            "issues": row["issues"], "status": status, "error": error,
            "time": when, "stem": stem,
            "pptx": f"{stem}.pptx" if has_pptx else "",
            "pdf": f"{stem}.pdf" if has_pdf else "",
            "sendable": (generated and row["certificate"] == "Generated"
                         and not BLOCKING.search("; ".join(row["issues"])))})
    return students, sheet


@app.get("/api/events/<event>")
def event_details(event):
    need_event(event)
    folder = EVENTS / event
    inputs = [folder / "participants.xlsx",
              folder / "certificate_template.pptx"]
    output = BASE_DIR / "output" / event
    generated = is_generated(event)

    students, sheet = build_students(event)
    try:
        parsed = parse_participants(inputs[0].read_bytes(), inputs[0].name)
        sheet_info = sheet_summary(parsed)
    except (OSError, ValueError) as problem:
        sheet_info = {"columns": {}, "errors": [str(problem)],
                      "warnings": [], "row_count": 0}
    try:
        template = inspect_template(inputs[1].read_bytes())
    except Exception:
        template = None

    stale = (generated and all(p.exists() for p in inputs)
             and max(p.stat().st_mtime for p in inputs)
             > (output / "event.txt").stat().st_mtime)

    return jsonify(
        has_excel=inputs[0].exists(), has_template=inputs[1].exists(),
        generated=generated, stale=stale, students=students,
        sheet=sheet_info, template=template,
        pptx=len(list((output / "pptx").glob("*.pptx"))),
        pdf=len(list((output / "pdf").glob("*.pdf"))))


def read_upload(storage, kind):
    """Validate an uploaded file; returns (stored bytes, problem or None)."""
    data = storage.read()
    if kind == "excel":
        try:
            parsed = parse_participants(data, storage.filename)
        except ValueError as problem:
            return data, str(problem)
        if parsed["errors"]:
            return data, " ".join(parsed["errors"])
        return data, None
    try:
        Presentation(io.BytesIO(data))
    except Exception:
        return data, "The template is not a valid .pptx file."
    return data, None


@app.post("/api/parse")
def parse_only():
    """Check files in the browser before anything is saved."""
    out = {}
    excel, template = request.files.get("excel"), request.files.get("template")
    if excel:
        data = excel.read()
        try:
            parsed = parse_participants(data, excel.filename)
        except ValueError as problem:
            parsed = {"columns": {}, "rows": [], "errors": [str(problem)],
                      "warnings": []}
        out["sheet"] = {**sheet_summary(parsed), "filename": excel.filename,
                        "rows": [{"index": i, "sno": str(r["serial"]),
                                  "name": r["name"], "register": r["register"],
                                  "email": r["email"], "issues": r["issues"]}
                                 for i, r in enumerate(parsed["rows"])]}
    if template:
        try:
            out["template"] = {**inspect_template(template.read()),
                               "filename": template.filename}
        except Exception:
            out["template"] = {"error": "The template is not a valid .pptx file.",
                               "filename": template.filename}
    if not out:
        return error("Choose a file to check.")
    return jsonify(out)


@app.post("/api/upload")
def upload():
    name = request.form.get("event", "").strip()
    if (not name or name.endswith(".") or len(name) > 60
            or any(c in name for c in '<>:"/\\|?*') or not name.isprintable()):
        return error("Invalid event name. Use letters, numbers, spaces, - or _.")
    if job["running"]:
        return error("Wait for the current task to finish.", 409)

    excel = request.files.get("excel")
    template = request.files.get("template")
    folder = EVENTS / name
    if not folder.is_dir() and not (excel and template):
        return error("A new event needs both the spreadsheet and the template.")
    if not (excel or template):
        return error("Choose a file to upload.")

    files = []
    if excel:
        data, problem = read_upload(excel, "excel")
        if problem:
            return error(problem)
        if excel.filename.lower().endswith(".csv"):
            # Stored as .xlsx so the generator and mailer need no changes
            book = Workbook()
            for row in read_table(data, excel.filename):
                book.active.append(row)
            memory = io.BytesIO()
            book.save(memory)
            data = memory.getvalue()
        files.append(("participants.xlsx", data))
    if template:
        data, problem = read_upload(template, "template")
        if problem:
            return error(problem)
        files.append(("certificate_template.pptx", data))

    folder.mkdir(parents=True, exist_ok=True)
    try:
        for filename, data in files:
            (folder / filename).write_bytes(data)
    except PermissionError:
        return error("Close the file in Excel/PowerPoint and upload again.")
    return jsonify(event=name)


@app.post("/api/events/<event>/<action>")
def run(event, action):
    need_event(event)
    form = request.get_json(silent=True) or {}
    if action == "generate":
        extra = {"CERT_USE_SNO": "1" if form.get("use_sno", True) else "0"}
        return run_job(action, event, ["certificate_automation.py", event], extra)

    if action not in ("check", "pdf", "test", "send", "retry"):
        abort(404)
    if not is_generated(event):
        return error("Generate the certificates first.")
    if action == "check":
        return run_job(action, event, ["check.py", event])

    extra = {}
    if action in ("test", "send", "retry"):
        if not form.get("password") or not form.get("sender"):
            return error("Enter the sender address and Gmail App Password.")
        extra = {"CERT_SENDER": form["sender"].strip(),
                 "CERT_SUBJECT": " ".join(form.get("subject", "").split()),
                 "CERT_BODY": form.get("body", ""),
                 "CERT_PASSWORD": form["password"]}
        if action == "retry" and form.get("register"):
            extra["CERT_ONLY"] = str(form["register"])[:100]
    return run_job(action, event,
                   ["web_worker.py", action.upper(), event], extra)


@app.get("/api/job")
def job_status():
    return jsonify(job)


def csv_cell(value):
    """Stop spreadsheet programs running text that starts with = + - @."""
    value = str(value)
    return "'" + value if value[:1] in ("=", "+", "-", "@") else value


@app.get("/download/<event>/<kind>")
def download(event, kind):
    need_event(event)
    if kind == "log.csv":
        students, _ = build_students(event)
        memory = io.StringIO()
        writer = csv.writer(memory)
        writer.writerow(["S.No", "Student Name", "Register Number", "Mail ID",
                         "Timestamp", "Status", "Reason"])
        for s in students:
            writer.writerow([csv_cell(v) for v in (
                s["sno"], s["name"], s["register"], s["email"], s["time"],
                s["status"], s["error"])])
        return Response("\ufeff" + memory.getvalue(), mimetype="text/csv",
                        headers={"Content-Disposition":
                                 f'attachment; filename="{clean_filename(event)}_delivery_log.csv"'})
    if kind not in ("pptx", "pdf") or not is_generated(event):
        abort(404)
    memory = io.BytesIO()
    with zipfile.ZipFile(memory, "w", zipfile.ZIP_DEFLATED) as archive:
        for path in sorted((BASE_DIR / "output" / event / kind).glob(f"*.{kind}")):
            archive.write(path, path.name)
    memory.seek(0)
    return send_file(memory, as_attachment=True,
                     download_name=f"{event}_{kind}.zip")


@app.get("/files/<event>/<kind>/<path:name>")
def one_file(event, kind, name):
    """A single certificate, for the preview (PDF) or download (PPTX)."""
    need_event(event)
    if kind not in ("pptx", "pdf") or not is_generated(event):
        abort(404)
    folder = (BASE_DIR / "output" / event / kind).resolve()
    path = (folder / name).resolve()
    if folder not in path.parents or path.suffix != f".{kind}" or not path.is_file():
        abort(404)
    if kind == "pdf":
        return send_file(path, mimetype="application/pdf")
    return send_file(path, as_attachment=True)


if __name__ == "__main__":
    EVENTS.mkdir(exist_ok=True)
    print("\nCertificate website is running. Press Ctrl+C to stop.")
    print("On this laptop:  http://127.0.0.1:5000")
    if LAN:
        probe = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        try:
            probe.connect(("10.255.255.255", 1))
            print(f"Same Wi-Fi:      http://{probe.getsockname()[0]}:5000")
        except OSError:
            print("Could not detect the Wi-Fi address; run ipconfig.")
        finally:
            probe.close()
        print(f"Access code:     {ACCESS_CODE}")
    app.run(host="0.0.0.0" if LAN else "127.0.0.1", port=5000, threaded=True)
