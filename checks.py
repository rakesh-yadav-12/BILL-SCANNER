"""Taxable Value = (MTR ya MTN) x Unit Price, aur har farak/edit ko red dikhana."""
import re
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

RED = PatternFill(start_color="FFFF6666", end_color="FFFF6666", fill_type="solid")
NUMBER = re.compile(r"^(₹|Rs\.?|INR)?\s*(-?\d[\d,]*(?:\.\d+)?|-?\.\d+)\s*(/-|[A-Za-z.]+)?$", re.I)


def parse(text):
    """'1,23,456.50/-' -> (Decimal, excel number format). Samajh na aaye to None."""
    m = NUMBER.match(str(text or "").strip())
    if not m:
        return None
    prefix, raw, suffix = m.groups()
    try:
        value = Decimal(raw.replace(",", ""))
    except InvalidOperation:
        return None
    places = len(raw.split(".")[1]) if "." in raw else 0
    tail = "." + "0" * places if places else ""
    lit = lambda t: f'"{t}"' if t else ""

    def wrap(body):
        return lit(prefix) + body + lit(suffix)

    if "," not in raw:
        fmt = wrap("0" + tail)
    elif re.search(r"\d,\d\d,\d{3}", raw):  # Indian lakh/crore commas
        fmt = (f"[>=10000000]{wrap(chr(35)*2 + chr(92)+',' + '##' + chr(92)+',' + '##' + chr(92)+',' + '##0' + tail)};"
               f"[>=100000]{wrap('##' + chr(92)+',' + '##' + chr(92)+',' + '##0' + tail)};"
               f"{wrap('##,##0' + tail)}")
    else:
        fmt = wrap("#,##0" + tail)
    return value, fmt


def quantity_role(uom):
    u = re.sub(r"[^A-Z]", "", str(uom or "").upper())
    if u in ("MTN", "MT", "TON", "TONS", "TONNE", "METRICTON"):
        return "mtn"
    if u in ("MTR", "MTRS", "M", "METER", "METERS", "METRE", "METRES", "RMT"):
        return "mtr"
    return None


def find_checks(cells):
    """cells: [(row, col, cell, rowspan, colspan)] -> har line item ka check."""
    rows = {}
    for r, c, cell, _, _ in cells:
        if cell.get("role"):
            rows.setdefault(r, {})[cell["role"]] = (c, cell)

    result = []
    for r, found in rows.items():
        if "taxable" not in found:
            continue
        col, cell = found["taxable"]
        uom = cell.get("uom") or (found["uom"][1].get("text") if "uom" in found else "")
        kind = quantity_role(uom)
        if not kind:
            continue  # NOS, KG waghera par yeh rule nahi lagta
        qty = found.get(kind) or found.get("qty")
        price = found.get("price")
        item = {"row": r, "col": col, "note": "", "qty": None, "price": None}
        q = parse(qty[1].get("text")) if qty else None
        p = parse(price[1].get("text")) if price else None
        written = parse(cell.get("text"))
        if not (q and p):
            item["note"] = f"{kind.upper()} ya Unit Price saaf nahi, photo se check karo"
        else:
            total = (q[0] * p[0]).quantize(Decimal("0.01"), ROUND_HALF_UP)
            item.update(qty=(qty[0], q), price=(price[0], p),
                        fmt=written[1] if written else "0.00")
            if not written or abs(written[0] - total) >= Decimal("0.005"):
                item["note"] = (f"Bill par likha: {cell.get('text') or '(khali)'}\n"
                                f"{kind.upper()} x Unit Price = {total}")
        result.append(item)
    return result


def apply_checks(wb, ws, cells, n_rows, n_cols):
    """Formula lagao, farak red karo, aur baad ke har edit ko bhi red karo."""
    checked = {}
    for item in find_checks(cells):
        r, col = item["row"], item["col"]
        target = ws.cell(r, col)
        if item["qty"]:
            refs = []
            for c, (value, fmt) in (item["qty"], item["price"]):
                source = ws.cell(r, c)
                source.value, source.number_format = float(value), fmt
                refs.append(source.coordinate)
            target.value = f"=ROUND({refs[0]}*{refs[1]},2)"
            target.number_format = item["fmt"]
        if item["note"]:
            target.fill = RED
            target.comment = Comment(item["note"], "Bill Scanner")
        checked[target.coordinate] = True

    # Hidden sheet me asli values; inse alag hua to cell red
    orig = wb.create_sheet(f"_orig {ws.title}")
    orig.sheet_state = "hidden"
    for r in range(1, n_rows + 1):
        for c in range(1, n_cols + 1):
            source = ws.cell(r, c)
            ref = source.coordinate
            if source.__class__.__name__ == "MergedCell":
                continue
            if source.value not in (None, ""):
                orig[ref] = source.value
                if isinstance(source.value, str):
                    orig[ref].data_type = "s"
    last = f"{get_column_letter(max(n_cols, 1))}{max(n_rows, 1)}"
    saved = f"'{orig.title}'!A1"
    rule = (f'IF(_xlfn.ISFORMULA(A1),IFERROR(_xlfn.FORMULATEXT(A1)<>{saved},TRUE),'
            f'NOT(EXACT(A1&"",{saved}&"")))')
    ws.conditional_formatting.add(f"A1:{last}", FormulaRule(formula=[rule], fill=RED))
