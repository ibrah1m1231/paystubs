#!/usr/bin/env python3
"""Local web app exposing the payroll tools, each as a one-button upload:

  W2 workers
  0. All-in-one              (paystub PDF -> combined paystub + time card PDF,
                              plus the week added as a tab of the time cards workbook)
  1. Paystub -> Time Cards   (paystub PDF  -> multi-sheet .xlsx)
  2. Time Card -> PDF        (timecard .xlsx -> per-employee PDF)
  3. Combine Paystubs + Time Cards (two PDFs -> merged PDF, one employee/page)

  Cash workers
  4. Cash paystubs PDF or Weekly Pay .xlsx -> combined paystub + time card PDF,
     plus the week added as a tab of the cash time cards workbook

Uploads and outputs live in per-run temp folders. The running time-cards
workbooks are saved by storage.py (a private GitHub repo, or a local folder).
"""
import hmac
import json
import os
import re
import subprocess
import sys
import tempfile
import uuid
import webbrowser
from threading import Timer

from flask import (Flask, Response, jsonify, render_template, request, send_file,
                   send_from_directory)

from storage import StorageError, get_store

BASE = os.path.dirname(os.path.abspath(__file__))
SKILLS = os.path.join(BASE, "skills")
WORK = os.path.join(tempfile.gettempdir(), "paystub_tools_work")
os.makedirs(WORK, exist_ok=True)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 64 * 1024 * 1024  # 64 MB


@app.before_request
def require_password():
    """Optional login: set APP_PASSWORD (any username works) to lock the site,
    since it now keeps payroll workbooks."""
    pw = os.environ.get("APP_PASSWORD")
    if not pw or request.path == "/health":
        return None
    auth = request.authorization
    if auth and auth.password and hmac.compare_digest(auth.password, pw):
        return None
    return Response("Password required.", 401,
                    {"WWW-Authenticate": 'Basic realm="Payroll Tools"'})


def run_dir():
    d = os.path.join(WORK, uuid.uuid4().hex)
    os.makedirs(d, exist_ok=True)
    return d


def save_upload(file_storage, dest_dir):
    name = os.path.basename(file_storage.filename or "upload")
    path = os.path.join(dest_dir, name)
    file_storage.save(path)
    return path


BOOKS = {"w2": "W2 Time Cards.xlsx", "cash": "Cash Time Cards.xlsx"}
STORE = get_store()


def book_tabs(data):
    import io
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True)
    tabs = list(wb.sheetnames)
    wb.close()
    return tabs


def add_to_book(d, cards_xlsx, kind):
    """Add this week's time cards as a new tab of the running workbook that
    the website keeps (see storage.py), save it back, and return
    (path_of_updated_copy, info)."""
    name = BOOKS[kind]
    out_dir, in_dir = os.path.join(d, "out"), os.path.join(d, "book_in")
    os.makedirs(out_dir, exist_ok=True)
    os.makedirs(in_dir, exist_ok=True)
    cmd = [sys.executable, os.path.join(SKILLS, "timecard_book.py"), "--cards", cards_xlsx]
    try:
        current = STORE.get(name)
    except StorageError as e:
        raise RuntimeError(f"Couldn't open the saved workbook, so nothing was added: {e}")
    if current:
        src = os.path.join(in_dir, name)
        with open(src, "wb") as fh:
            fh.write(current)
        cmd += ["--book", src]
    out = os.path.join(out_dir, name)
    cmd += ["--out", out]
    proc = subprocess.run(cmd, capture_output=True, text=True)
    if proc.returncode != 0 or not os.path.isfile(out):
        raise RuntimeError((proc.stderr or proc.stdout or "Adding the week tab failed").strip())
    info = json.loads(proc.stdout.strip().splitlines()[-1])
    with open(out, "rb") as fh:
        data = fh.read()
    try:
        STORE.put(name, data, f"{'Replace' if info['replaced'] else 'Add'} week {info['tab']} "
                              f"({', '.join(info['employees'])})")
        info["saved"], info["save_error"] = True, None
    except StorageError as e:
        info["saved"], info["save_error"] = False, str(e)
    info["persistent"] = STORE.persistent
    return out, info


def book_kind(kind):
    if kind not in BOOKS:
        return None
    return BOOKS[kind]


@app.route("/api/book/<kind>")
def book_info(kind):
    name = book_kind(kind)
    if not name:
        return jsonify(error="Not found"), 404
    res = {"name": name, "storage": STORE.kind, "where": STORE.where(),
           "persistent": STORE.persistent, "exists": False, "tabs": []}
    try:
        data = STORE.get(name)
    except StorageError as e:
        res["error"] = str(e)
        return jsonify(res)
    if data:
        res["exists"] = True
        try:
            res["tabs"] = book_tabs(data)
        except Exception as e:
            res["error"] = f"The saved workbook couldn't be read: {e}"
    return jsonify(res)


@app.route("/api/book/<kind>/download")
def book_download(kind):
    name = book_kind(kind)
    if not name:
        return jsonify(error="Not found"), 404
    try:
        data = STORE.get(name)
    except StorageError as e:
        return jsonify(error=str(e)), 502
    if not data:
        return jsonify(error="No workbook saved yet."), 404
    d = run_dir()
    path = os.path.join(d, name)
    with open(path, "wb") as fh:
        fh.write(data)
    return send_file(path, as_attachment=True, download_name=name,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/api/book/<kind>/upload", methods=["POST"])
def book_upload(kind):
    """Replace the saved workbook with an uploaded one (e.g. to carry on an
    older workbook)."""
    name = book_kind(kind)
    if not name:
        return jsonify(error="Not found"), 404
    f = request.files.get("book")
    if not f or not f.filename or not f.filename.lower().endswith(".xlsx"):
        return jsonify(error="Please choose a .xlsx workbook."), 400
    data = f.read()
    try:
        tabs = book_tabs(data)
    except Exception as e:
        return jsonify(error=f"That file couldn't be opened as a workbook: {e}"), 400
    try:
        STORE.put(name, data, f"Replace with uploaded {os.path.basename(f.filename)}")
    except StorageError as e:
        return jsonify(error=str(e)), 502
    return jsonify(ok=True, tabs=tabs)


@app.route("/api/book/<kind>/reset", methods=["POST"])
def book_reset(kind):
    name = book_kind(kind)
    if not name:
        return jsonify(error="Not found"), 404
    try:
        STORE.delete(name, "Start a new workbook")
    except StorageError as e:
        return jsonify(error=str(e)), 502
    return jsonify(ok=True)


def file_url(d, path):
    rel = os.path.relpath(path, d).replace(os.sep, "/")
    return f"/api/download/{os.path.basename(d)}/{rel}"


@app.route("/api/download/<rid>/<path:fname>")
def download(rid, fname):
    if not re.fullmatch(r"[0-9a-f]{32}", rid):
        return jsonify(error="Not found"), 404
    return send_from_directory(os.path.join(WORK, rid), fname, as_attachment=True)


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/paystub-to-timecards", methods=["POST"])
def paystub_to_timecards():
    if "pdf" not in request.files:
        return jsonify(error="Please choose a paystubs PDF."), 400
    d = run_dir()
    pdf = save_upload(request.files["pdf"], d)
    out = os.path.join(d, os.path.splitext(os.path.basename(pdf))[0] + "-timecards.xlsx")
    cmd = [sys.executable, os.path.join(SKILLS, "generate_timecards.py"),
           "--pdf", pdf, "--out", out]

    # optional days-off: JSON file upload OR pasted JSON text
    daysoff_path = None
    if request.files.get("daysoff") and request.files["daysoff"].filename:
        daysoff_path = save_upload(request.files["daysoff"], d)
    elif (request.form.get("daysoff_text") or "").strip():
        try:
            parsed = json.loads(request.form["daysoff_text"])
            daysoff_path = os.path.join(d, "daysoff.json")
            with open(daysoff_path, "w") as fh:
                json.dump(parsed, fh)
        except Exception as e:
            return jsonify(error=f"Days-off JSON is invalid: {e}"), 400
    if daysoff_path:
        cmd += ["--daysoff", daysoff_path]

    proc = subprocess.run(cmd, capture_output=True, text=True)
    if proc.returncode != 0 or not os.path.isfile(out):
        return jsonify(error=(proc.stderr or proc.stdout or "Generation failed").strip()), 500
    return send_file(out, as_attachment=True,
                     download_name=os.path.basename(out),
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/api/timecard-to-pdf", methods=["POST"])
def timecard_to_pdf():
    if "xlsx" not in request.files:
        return jsonify(error="Please choose a timecard .xlsx file."), 400
    d = run_dir()
    xlsx = save_upload(request.files["xlsx"], d)
    out = os.path.join(d, os.path.splitext(os.path.basename(xlsx))[0] + "-timecards.pdf")
    skip = request.form.get("skip_sheet", "Staff Schedule")
    cmd = [sys.executable, os.path.join(SKILLS, "timecard_to_pdf.py"),
           xlsx, out, "--skip-sheet", skip]
    proc = subprocess.run(cmd, capture_output=True, text=True)
    if proc.returncode != 0 or not os.path.isfile(out):
        return jsonify(error=(proc.stderr or proc.stdout or "Conversion failed").strip()), 500
    return send_file(out, as_attachment=True,
                     download_name=os.path.basename(out),
                     mimetype="application/pdf")


@app.route("/api/combine", methods=["POST"])
def combine():
    if "paystubs" not in request.files or "timecards" not in request.files:
        return jsonify(error="Please choose both a paystubs PDF and a time cards PDF."), 400
    d = run_dir()
    ps = save_upload(request.files["paystubs"], d)
    tc = save_upload(request.files["timecards"], d)
    out = os.path.join(d, "W2 Paystubs with Time Cards.pdf")
    cmd = [sys.executable, os.path.join(SKILLS, "combine.py"),
           "--paystubs", ps, "--timecards", tc, "--out", out]
    proc = subprocess.run(cmd, capture_output=True, text=True)
    if proc.returncode != 0 or not os.path.isfile(out):
        return jsonify(error=(proc.stderr or proc.stdout or "Combine failed").strip()), 500
    return send_file(out, as_attachment=True,
                     download_name=os.path.basename(out),
                     mimetype="application/pdf")


@app.route("/api/chain", methods=["POST"])
def chain():
    """One-step chain: paystubs PDF -> time cards (.xlsx) -> time cards PDF ->
    combined PDF (paystub on top, matching time card below, one per page).

    Only a paystubs PDF is required; days-off is optional (same as tool 1)."""
    if "pdf" not in request.files or not request.files["pdf"].filename:
        return jsonify(error="Please choose a paystubs PDF."), 400
    d = run_dir()
    pdf = save_upload(request.files["pdf"], d)
    stem = os.path.splitext(os.path.basename(pdf))[0]
    xlsx = os.path.join(d, stem + "-timecards.xlsx")
    tc_pdf = os.path.join(d, stem + "-timecards.pdf")
    out = os.path.join(d, "W2 Paystubs with Time Cards.pdf")

    # Step 1: paystubs PDF -> time cards .xlsx (with optional days-off)
    gen_cmd = [sys.executable, os.path.join(SKILLS, "generate_timecards.py"),
               "--pdf", pdf, "--out", xlsx]
    daysoff_path = None
    if request.files.get("daysoff") and request.files["daysoff"].filename:
        daysoff_path = save_upload(request.files["daysoff"], d)
    elif (request.form.get("daysoff_text") or "").strip():
        try:
            parsed = json.loads(request.form["daysoff_text"])
            daysoff_path = os.path.join(d, "daysoff.json")
            with open(daysoff_path, "w") as fh:
                json.dump(parsed, fh)
        except Exception as e:
            return jsonify(error=f"Days-off JSON is invalid: {e}"), 400
    if daysoff_path:
        gen_cmd += ["--daysoff", daysoff_path]
    proc = subprocess.run(gen_cmd, capture_output=True, text=True)
    if proc.returncode != 0 or not os.path.isfile(xlsx):
        msg = (proc.stderr or proc.stdout or "Time card generation failed").strip()
        return jsonify(error=f"Step 1 (make time cards): {msg}"), 500

    # Step 2: time cards .xlsx -> time cards PDF
    skip = request.form.get("skip_sheet", "Staff Schedule")
    pdf_cmd = [sys.executable, os.path.join(SKILLS, "timecard_to_pdf.py"),
               xlsx, tc_pdf, "--skip-sheet", skip]
    proc = subprocess.run(pdf_cmd, capture_output=True, text=True)
    if proc.returncode != 0 or not os.path.isfile(tc_pdf):
        msg = (proc.stderr or proc.stdout or "Time card PDF conversion failed").strip()
        return jsonify(error=f"Step 2 (time cards to PDF): {msg}"), 500

    # Step 3: combine original paystubs PDF + time cards PDF
    comb_cmd = [sys.executable, os.path.join(SKILLS, "combine.py"),
                "--paystubs", pdf, "--timecards", tc_pdf, "--out", out]
    proc = subprocess.run(comb_cmd, capture_output=True, text=True)
    if proc.returncode != 0 or not os.path.isfile(out):
        msg = (proc.stderr or proc.stdout or "Combine failed").strip()
        return jsonify(error=f"Step 3 (combine): {msg}"), 500

    # Step 4: add this week's time cards as a new tab of the running workbook
    try:
        book, info = add_to_book(d, xlsx, "w2")
    except RuntimeError as e:
        return jsonify(error=f"Step 4 (time cards workbook): {e}"), 500
    final = os.path.join(d, "out", f"W2 Paystubs with Time Cards {info['tab']}.pdf")
    os.replace(out, final)
    return jsonify(pdf={"name": os.path.basename(final), "url": file_url(d, final)},
                   book={"name": os.path.basename(book), "url": file_url(d, book), **info})


def daysoff_file(d):
    """Optional days-off JSON (uploaded file or pasted text) -> path, or None.
    Raises ValueError if pasted JSON is invalid."""
    if request.files.get("daysoff") and request.files["daysoff"].filename:
        return save_upload(request.files["daysoff"], d)
    text = (request.form.get("daysoff_text") or "").strip()
    if not text:
        return None
    try:
        parsed = json.loads(text)
    except Exception as e:
        raise ValueError(f"Days-off JSON is invalid: {e}")
    path = os.path.join(d, "daysoff.json")
    with open(path, "w") as fh:
        json.dump(parsed, fh)
    return path


@app.route("/api/xlsx-sheets", methods=["POST"])
def xlsx_sheets():
    """List the tabs of an uploaded workbook (for the cash week picker)."""
    f = request.files.get("xlsx")
    if not f or not f.filename:
        return jsonify(error="Please choose a .xlsx file."), 400
    d = run_dir()
    path = save_upload(f, d)
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True)
        names = list(wb.sheetnames)
        wb.close()
    except Exception as e:
        return jsonify(error=f"Couldn't read that workbook: {e}"), 400
    return jsonify(sheets=names)


@app.route("/api/cash", methods=["POST"])
def cash():
    """Cash workers: paystubs PDF OR Weekly Pay .xlsx -> one PDF with each
    selected employee's paystub on top and a matching time card below."""
    f = request.files.get("file")
    if not f or not f.filename:
        return jsonify(error="Please choose a cash paystubs PDF or a Weekly Pay .xlsx."), 400
    ext = os.path.splitext(f.filename)[1].lower()
    if ext not in (".pdf", ".xlsx", ".xlsm"):
        return jsonify(error="Please choose a .pdf or .xlsx file."), 400
    d = run_dir()
    src = save_upload(f, d)
    out = os.path.join(d, "Cash Paystubs with Time Cards.pdf")
    cmd = [sys.executable, os.path.join(SKILLS, "cash.py"),
           "--input", src, "--out", out, "--workdir", os.path.join(d, "work"),
           "--names", request.form.get("names", "")]
    sheet = (request.form.get("sheet") or "").strip()
    if sheet and ext != ".pdf":
        cmd += ["--sheet", sheet]
    rate = (request.form.get("rate") or "").strip()
    if rate:
        cmd += ["--rate", rate]
    try:
        dpath = daysoff_file(d)
    except ValueError as e:
        return jsonify(error=str(e)), 400
    if dpath:
        cmd += ["--daysoff", dpath]
    proc = subprocess.run(cmd, capture_output=True, text=True)
    if proc.returncode != 0 or not os.path.isfile(out):
        return jsonify(error=(proc.stderr or proc.stdout or "Cash paystubs failed").strip()), 500
    try:
        book, info = add_to_book(d, os.path.join(d, "work", "cash-timecards.xlsx"), "cash")
    except RuntimeError as e:
        return jsonify(error=f"Time cards workbook: {e}"), 500
    final = os.path.join(d, "out", f"Cash Paystubs with Time Cards {info['tab']}.pdf")
    os.replace(out, final)
    return jsonify(pdf={"name": os.path.basename(final), "url": file_url(d, final)},
                   book={"name": os.path.basename(book), "url": file_url(d, book), **info})


@app.route("/health")
def health():
    return jsonify(status="ok")


def open_browser(port):
    try:
        webbrowser.open(f"http://127.0.0.1:{port}/")
    except Exception:
        pass


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "5000"))
    if os.environ.get("NO_BROWSER") != "1":
        Timer(1.2, open_browser, args=[port]).start()
    print(f"\n  Payroll Tools running at  http://127.0.0.1:{port}/\n  Press Ctrl+C to stop.\n")
    app.run(host="127.0.0.1", port=port, debug=False)
