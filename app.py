"""
Bill Scanner: phone se bill ki photo lo, Gemini (vision AI) use printed ya
haath se likha hua waisa hi padhta hai, aur har bill Excel ki apni sheet me
usi layout me aata hai, (Excel me photo nahi, sirf bill ka data).

Run:
    pip install -r requirements.txt
    .env file me GEMINI_API_KEY dalo
    python app.py
Phir browser me http://localhost:5000 kholo.
"""

import os
import hmac
import io
import csv
import json
import uuid
import base64
import threading
import time
from decimal import Decimal, ROUND_HALF_UP
from datetime import datetime, timedelta, timezone

from dotenv import load_dotenv
from flask import Flask, request, render_template, send_file, send_from_directory, jsonify
from PIL import Image, ImageOps
import openpyxl
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from checks import apply_checks, find_checks, parse

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
EXPORT_DIR = os.path.join(BASE_DIR, "exports")
EXCEL_PATH = os.path.join(EXPORT_DIR, "bills.xlsx")
DATA_JSON = os.path.join(EXPORT_DIR, "bills_data.json")

os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(EXPORT_DIR, exist_ok=True)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024  # 16 MB

FIXED_PREFIX_COLS = ["S.No", "Scan Date/Time"]
FIXED_SUFFIX_COLS = ["Other Details", "Raw OCR Text", "Image File"]

load_dotenv(os.path.join(BASE_DIR, ".env"), encoding="utf-8-sig")
MODEL = os.environ.get("GEMINI_MODEL", "gemini-3.5-flash-lite")
LOCK = threading.Lock()
IST = timezone(timedelta(hours=5, minutes=30))  # server kahin bhi ho, India ka time
BACKUP_MODELS = ["gemini-3.8-flash", "gemini-3.6-flash"]
BUSY = (429, 500, 503, 504)

PROMPT = """Transcribe this bill/receipt photo into a spreadsheet grid that mirrors the paper.
It may be printed, handwritten, or both, in any language or script.

Rules:
- Copy every character exactly as written. Do not translate, correct spelling, fix
  arithmetic, reformat dates or numbers, or add anything that is not on the paper.
- If something cannot be read, write [?] in its place. Never guess a number or name.
- Keep the same rows, columns, order and empty spaces as the paper. Use merged cells
  for headings or lines that span several columns.
- Mark bold, struck-out, alignment, larger text and ruled borders as they appear.

Reply with only JSON:
{"widths":[column widths in characters],
 "rows":[[{"text":"","colspan":1,"rowspan":1,"align":"left|center|right",
           "bold":false,"strike":false,"border":false,"size":11}]]}
To stay fast, write compact JSON on as few lines as possible, and leave out any key
whose value is the default (colspan 1, rowspan 1, align left, false, size 11).
For line item rows only, also add "role" to these cells: "uom" (unit; its column may be headed UOM or UOC), "mtr" (quantity
in metres), "mtn" (quantity in metric tons), "qty" (a single quantity column), "price"
(unit price/rate), "taxable" (taxable value). On each "taxable" cell add "uom" with the
unit that applies to that row, taken from the unit column or heading (e.g. MTR or MTN).
Still copy every value exactly as written; never calculate or correct it.
As in an HTML table, do not repeat cells already covered by a rowspan or colspan."""


def load_store():
    if os.path.exists(DATA_JSON):
        with open(DATA_JSON, "r", encoding="utf-8") as f:
            return {"records": json.load(f).get("records", [])}
    return {"records": []}


def save_store(store):
    with open(DATA_JSON, "w", encoding="utf-8") as f:
        json.dump(store, f, ensure_ascii=False, indent=2)


def read_bill(image_path):
    """Photo -> grid (dict)."""
    from google import genai
    from google.genai import types

    img = Image.open(image_path).convert("RGB")
    img.thumbnail((1600, 1600))

    client = genai.Client(api_key=os.environ["GEMINI_API_KEY"],
                          http_options=types.HttpOptions(timeout=30000))
    def ask(model):
        return client.models.generate_content(
        model=model,
        contents=[img, PROMPT],
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            thinking_config=types.ThinkingConfig(  # sabse kam sochna = jaldi jawab
                thinking_level="minimal" if "lite" in model else "low"),
        ),
        )

    response, used = with_retry(ask)
    candidate = response.candidates[0] if response.candidates else None
    if candidate and candidate.finish_reason == types.FinishReason.MAX_TOKENS:
        raise ValueError("The bill is too long, photograph it in two parts")
    text = response.text
    if not text:
        raise ValueError("Gemini returned no answer")
    grid = json.loads(text[text.index("{"):text.rindex("}") + 1])
    if not grid.get("rows"):
        raise ValueError("No bill text found in the photo")
    if used != MODEL:
        grid["backup_model"] = used
    return grid


def with_retry(ask):
    """Server busy ho to ruk kar dobara, phir backup model."""
    from google.genai import errors

    busy = None
    for model in [MODEL] + [m for m in BACKUP_MODELS if m != MODEL]:
        start = time.time()
        try:
            response = ask(model)
            print(f"{model}: {time.time() - start:.1f} sec")
            return response, model
        except errors.APIError as e:
            print(f"{model}: {time.time() - start:.1f} sec, error {e.code}")
            if e.code in BUSY:
                busy = e
            elif not (e.code == 404 and model != MODEL):
                raise  # galat key waghera: retry se theek nahi hoga
        except Exception as e:
            if "Timeout" not in type(e).__name__:
                raise
            print(f"{model}: {time.time() - start:.1f} sec, timeout")
    if busy and busy.code == 429:
        raise ValueError("Free limit reached, tap 'Read again' later")
    raise ValueError("Google\'s server is busy, tap \'Read again\' later")


def place_cells(rows):
    """HTML-table jaisi rows -> (row, col, cell, rowspan, colspan)."""
    taken = set()
    for r, row in enumerate(rows, start=1):
        c = 1
        for cell in row:
            while (r, c) in taken:
                c += 1
            rs = max(1, int(cell.get("rowspan") or 1))
            cs = max(1, int(cell.get("colspan") or 1))
            taken.update((r + y, c + x) for y in range(rs) for x in range(cs))
            yield r, c, cell, rs, cs
            c += cs


def write_sheet(ws, record):
    grid = record.get("grid") or {}
    thin = Side(style="thin")
    last_col = last_row = 0
    cells = list(place_cells(grid.get("rows", [])))
    for r, c, cell, rs, cs in cells:
        target = ws.cell(r, c)
        target.value = ILLEGAL_CHARACTERS_RE.sub("", str(cell.get("text") or ""))
        target.data_type = "s"  # hamesha text: 007, dates, "=..." jaise likhe waise
        target.font = Font(bold=bool(cell.get("bold")), strike=bool(cell.get("strike")),
                           size=cell.get("size") or 11)
        align = cell.get("align")
        target.alignment = Alignment(
            horizontal=align if align in ("left", "center", "right") else None,
            vertical="top", wrap_text=True)
        if cell.get("border"):
            for y in range(rs):
                for x in range(cs):
                    ws.cell(r + y, c + x).border = Border(thin, thin, thin, thin)
        if rs > 1 or cs > 1:
            ws.merge_cells(start_row=r, start_column=c,
                           end_row=r + rs - 1, end_column=c + cs - 1)
        last_col = max(last_col, c + cs - 1)
        last_row = max(last_row, r + rs - 1)

    apply_checks(ws.parent, ws, cells, last_row, last_col)

    widths = grid.get("widths") or []
    for n in range(1, last_col + 1):
        width = widths[n - 1] if n <= len(widths) else 14
        ws.column_dimensions[get_column_letter(n)].width = min(max(float(width), 4), 60)


def rebuild_excel(store):
    wb = openpyxl.Workbook()
    for n, record in enumerate(store["records"], start=1):
        ws = wb.active if n == 1 else wb.create_sheet()
        ws.title = f"Bill {n}"
        write_sheet(ws, record)
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = "portrait"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_options.horizontalCentered = True
    wb.save(EXCEL_PATH)


# ---------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------

@app.before_request
def require_password():
    """APP_PASSWORD set ho to pehle login (username kuch bhi)."""
    password = os.environ.get("APP_PASSWORD")
    if not password:
        return None
    auth = request.authorization
    given = (auth.password or "") if auth else ""
    if hmac.compare_digest(given.encode(), password.encode()):
        return None
    return "Password required", 401, {"WWW-Authenticate": 'Basic realm="Bill Scanner"'}


@app.route("/")
@app.route("/pc")
def index():
    return render_template("index.html")


@app.route("/api/table")
def api_table():
    records = load_store()["records"]
    for record in records:
        cells = list(place_cells((record.get("grid") or {}).get("rows", [])))
        notes = {(i["row"], i["col"]): i["note"] for i in find_checks(cells) if i["note"]}
        for r, c, cell, _, _ in cells:
            if (r, c) in notes:
                cell["flag"] = notes[(r, c)]
    return jsonify({"total": len(records), "records": records[::-1]})


@app.route("/scan", methods=["POST"])
def scan():
    file = request.files.get("image")
    if file is None or not file.filename:
        return jsonify({"error": "No image received"}), 400

    fname = f"{uuid.uuid4().hex}.jpg"
    fpath = os.path.join(UPLOAD_DIR, fname)
    try:
        ImageOps.exif_transpose(Image.open(file.stream)).convert("RGB").save(fpath, quality=92)
    except Exception:
        return jsonify({"error": "Cannot open this photo, use JPG or PNG"}), 400

    grid, warning = None, ""
    if not os.environ.get("GEMINI_API_KEY"):
        warning = "GEMINI_API_KEY is missing in .env, so only the photo was saved."
    else:
        try:
            grid = read_bill(fpath)
            warning = backup_note(grid)
        except Exception as e:
            warning = f"Could not read the text ({e}). Only the photo was saved."

    record = {
        "scan_time": datetime.now(IST).strftime("%d-%m-%Y %I:%M:%S %p"),
        "image_file": fname,
        "grid": grid,
    }
    with LOCK:
        store = load_store()
        store["records"].append(record)
        save_store(store)  # Excel download ke waqt banti hai, scan fast rehta hai

    return jsonify({"success": True, "warning": warning, "record": record})


def backup_note(grid):
    used = grid.get("backup_model")
    return f"Read by backup model ({used}), check amounts carefully." if used else ""


@app.route("/retry/<image_file>", methods=["POST"])
def retry(image_file):
    if not from_our_page():
        return jsonify({"error": "Not allowed"}), 403
    path = os.path.join(UPLOAD_DIR, os.path.basename(image_file))
    if not os.path.isfile(path):
        return jsonify({"error": "Photo not found"}), 404
    try:
        grid = read_bill(path)
    except Exception as e:
        return jsonify({"error": f"Could not read the text: {e}"}), 502
    with LOCK:
        store = load_store()
        for record in store["records"]:
            if record.get("image_file") == image_file:
                record["grid"] = grid
                save_store(store)
                return jsonify({"success": True, "warning": backup_note(grid)})
    return jsonify({"error": "This bill was deleted"}), 404


@app.route("/download")
def download():
    with LOCK:
        store = load_store()
        if not store["records"]:
            return "No bills scanned yet", 404
        try:
            rebuild_excel(store)
        except PermissionError:
            return "bills.xlsx is open, close it and download again", 500
    return send_file(EXCEL_PATH, as_attachment=True, download_name="bills.xlsx")


def csv_safe(value):
    text = str(value if value is not None else "")
    # Excel CSV me "=..." ko formula na samjhe
    if text.startswith(("=", "+", "-", "@", "\t", "\r")) and not parse(text):
        return "'" + text
    return text


def write_csv_rows(writer, record):
    """Bill jaisa layout; Taxable Value formula wali, farak Remark column me."""
    cells = list(place_cells((record.get("grid") or {}).get("rows", [])))
    if not cells:
        writer.writerow(["Text could not be read"])
        return
    checks = {(i["row"], i["col"]): i for i in find_checks(cells)}
    n_rows = max(r + rs - 1 for r, _, _, rs, _ in cells)
    n_cols = max(c + cs - 1 for _, c, _, _, cs in cells)
    table = [[""] * n_cols for _ in range(n_rows)]
    remarks = [[] for _ in range(n_rows)]
    for r, c, cell, _, _ in cells:
        text = cell.get("text") or ""
        item = checks.get((r, c))
        if item:
            if item["qty"]:
                total = item["qty"][1][0] * item["price"][1][0]
                text = str(total.quantize(Decimal("0.01"), ROUND_HALF_UP))
            if item["note"]:
                remarks[r - 1].append(item["note"].replace("\n", "; "))
        table[r - 1][c - 1] = text
    has_remarks = any(remarks)
    for row, notes in zip(table, remarks):
        writer.writerow([csv_safe(v) for v in row] +
                        ([csv_safe(" | ".join(notes))] if has_remarks else []))


def send_csv(numbered, filename):
    out = io.StringIO()
    writer = csv.writer(out)
    for number, record in numbered:
        if len(numbered) > 1:
            writer.writerow([f"Bill {number}", record.get("scan_time", "")])
        write_csv_rows(writer, record)
        if len(numbered) > 1:
            writer.writerow([])
    data = io.BytesIO(out.getvalue().encode("utf-8-sig"))  # Hindi text bhi sahi khule
    return send_file(data, mimetype="text/csv", as_attachment=True, download_name=filename)


@app.route("/download.csv")
def download_all_csv():
    records = load_store()["records"]
    if not records:
        return "No bills scanned yet", 404
    return send_csv(list(enumerate(records, start=1)), "bills.csv")


@app.route("/download/<image_file>.csv")
def download_one_csv(image_file):
    for number, record in enumerate(load_store()["records"], start=1):
        if record.get("image_file") == image_file:
            return send_csv([(number, record)], f"bill_{number}.csv")
    return "Bill not found", 404


def remove_bills(match):
    with LOCK:
        store = load_store()
        removed = [r for r in store["records"] if match(r)]
        store["records"] = [r for r in store["records"] if not match(r)]
        save_store(store)
        for record in removed:
            path = os.path.join(UPLOAD_DIR, os.path.basename(record.get("image_file", "")))
            if os.path.isfile(path):
                os.remove(path)
        if os.path.isfile(EXCEL_PATH):
            try:
                os.remove(EXCEL_PATH)  # deleted bill purani file me na reh jaye
            except PermissionError:
                pass
    return len(removed)


def from_our_page():
    # Doosri website is app par delete request na bhej sake
    return request.headers.get("X-Requested-With") == "bill-scanner"


@app.route("/delete/<image_file>", methods=["POST"])
def delete_one(image_file):
    if not from_our_page():
        return jsonify({"error": "Not allowed"}), 403
    if not remove_bills(lambda r: r.get("image_file") == image_file):
        return jsonify({"error": "This bill is already deleted"}), 404
    return jsonify({"success": True})


@app.route("/delete-all", methods=["POST"])
def delete_all():
    if not from_our_page():
        return jsonify({"error": "Not allowed"}), 403
    return jsonify({"success": True, "deleted": remove_bills(lambda r: True)})


@app.route("/uploads/<fname>")
def uploaded_file(fname):
    return send_from_directory(UPLOAD_DIR, fname)


if __name__ == "__main__":
    if not os.environ.get("GEMINI_API_KEY"):
        print("GEMINI_API_KEY is missing in .env: bill text will not be read.")
    port = int(os.environ.get("PORT", 5000))
    debug_mode = os.environ.get("FLASK_DEBUG", "0") == "1"
    app.run(host="0.0.0.0", port=port, debug=debug_mode)