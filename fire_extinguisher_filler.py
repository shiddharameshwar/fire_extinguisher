"""
Fire Extinguisher Report Filler - Streamlit web app.

- Reads the extinguisher register (Excel) and lets you map its columns.
- Filters by Status, Supervisor Name and Store Code (or New Store Code).
- Edits Make, Serial No, Remarks and the inspection / refill / due dates.
- Fills the blank checklist PDF for each store. The column and row positions
  are read from the uploaded PDF itself, so 17-column and 21-column versions
  both work. Stores with more rows than fit on one page get extra pages.
- Download one PDF, or a ZIP with one PDF per store.

Run:
    pip install -r requirements.txt
    streamlit run fire_extinguisher_filler.py
"""

import calendar
import io
import math
import re
import zipfile
import datetime as dt

import pandas as pd
import pymupdf  # PyMuPDF
import streamlit as st

st.set_page_config(page_title="Fire Extinguisher Report Filler", page_icon="🧯", layout="wide")

DEFAULT_INK_HEX = "#00008C"  # dark blue, so filled text stands out from the printed form
FONT = "helv"

# Fields the user can edit in the table.
DATE_FIELDS = ["refilled", "hpt", "inspection", "next_due"]
TEXT_FIELDS = [
    "make", "serial", "extinguisher_id", "location", "weight", "pressure",
    "seal_pin", "physical", "access", "overall", "remarks", "inspected_by",
]
EDIT_FIELDS = TEXT_FIELDS + DATE_FIELDS
CORE_FIELDS = ["make", "serial", "remarks", "refilled", "inspection", "next_due"]

FIELD_LABELS = {
    "make": "Make",
    "serial": "Cylinder Serial No.",
    "extinguisher_id": "Extinguisher ID",
    "location": "Location",
    "weight": "Weight (Kg)",
    "pressure": "Pressure Status",
    "seal_pin": "Seal & Pin",
    "physical": "Physical Condition",
    "access": "Accessibility",
    "overall": "Overall Status (OK / Not OK)",
    "remarks": "Remarks",
    "inspected_by": "Inspected By",
    "refilled": "Last Refilling Date",
    "hpt": "HPT Date",
    "inspection": "Date of Inspection",
    "next_due": "Next Due Date",
}

# Register column matching rules (normalized, lowercase header text).
COLUMN_RULES = {
    "store_code": lambda n: n == "store code",
    "new_store_code": lambda n: n == "new store code",
    "store_name": lambda n: n == "store name",
    "format": lambda n: n == "format",
    "make": lambda n: n == "make",
    "extinguisher_id": lambda n: n.startswith("extinguisher id"),
    "location": lambda n: n == "location",
    "type": lambda n: n.startswith("type"),
    "capacity": lambda n: n.startswith("capacity"),
    "weight": lambda n: n.startswith("weight"),
    "serial": lambda n: n == "sl no",
    "mfg_date": lambda n: n.startswith("mfg"),
    "refilled": lambda n: n.startswith("refill") or n.startswith("last refill"),
    "hpt": lambda n: n.startswith("hpt"),
    "inspection": lambda n: n.startswith("date of inspection") or n.startswith("servic"),
    "pressure": lambda n: n.startswith("pressure"),
    "seal_pin": lambda n: n.startswith("seal"),
    "physical": lambda n: n.startswith("physical"),
    "access": lambda n: n.startswith("accessib"),
    "overall": lambda n: n.startswith("overall status"),
    "next_due": lambda n: n.startswith("next test") or n.startswith("next due"),
    "remarks": lambda n: n.startswith("remark"),
    "inspected_by": lambda n: n.startswith("inspected by"),
    "supervisor": lambda n: n.startswith("supervisor"),
    "status": lambda n: n == "status",
}
# A register "Status" column is the filter. "Overall Status" is the PDF field.


# ---------------------------------------------------------------------------
# Cleaning helpers
# ---------------------------------------------------------------------------
def norm_header(name) -> str:
    return re.sub(r"\s+", " ", str(name).replace("\xa0", " ")).strip().lower()


def clean_text(value) -> str:
    """Trim spaces; turn whole-number floats such as 1975.0 into '1975'."""
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return re.sub(r"\s+", " ", str(value).replace("\xa0", " ")).strip()


def to_date(value):
    """Real Excel dates are used as they are. Text dates: ISO (2026-03-01) is year-month-day,
    anything else is treated as day-first (01/03/2026 = 1 March)."""
    if value is None or (not isinstance(value, (dt.date, pd.Timestamp)) and pd.isna(value)):
        return None
    if isinstance(value, (dt.date, pd.Timestamp)):
        return pd.Timestamp(value).date()
    text = str(value).strip()
    dayfirst = not re.match(r"^\d{4}-\d{2}-\d{2}", text)
    ts = pd.to_datetime(text, errors="coerce", dayfirst=dayfirst)
    return None if pd.isna(ts) else ts.date()


def fmt_date(d) -> str:
    return d.strftime("%d-%m-%Y") if d else ""


def hex_to_rgb(hex_color: str) -> tuple:
    h = hex_color.lstrip("#")
    return tuple(int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))


def _kg(text: str):
    """'4 KG' -> 4.0, '4.5KG' -> 4.5, anything else -> None."""
    m = re.search(r"(\d+(?:\.\d+)?)\s*KG", str(text), re.IGNORECASE)
    return float(m.group(1)) if m else None


def clean_type(type_text: str, capacity_text: str) -> tuple:
    """Return (cleaned type, note). 'ABC 4KG' with Capacity '4 KG' becomes 'ABC'.
    Only stripped when the capacity in the Type text matches the Capacity column,
    so conflicting values are left alone and reported."""
    m = re.match(r"^(ABC|CO2|BC|DCP)\s+(\d+(?:\.\d+)?)\s*KG$", type_text.strip(), re.IGNORECASE)
    if not m:
        return type_text, ""
    base = m.group(1).upper()
    if _kg(capacity_text) == float(m.group(2)):
        return base, f"Type '{type_text}' -> '{base}' (capacity was already in Capacity column)"
    return type_text, f"Check: Type says {m.group(2)} KG but Capacity is '{capacity_text}'"


def read_headers(file_bytes: bytes) -> list:
    return [str(c) for c in pd.read_excel(io.BytesIO(file_bytes), dtype=object, nrows=0).columns]


def detect_columns(cols: list) -> dict:
    """Automatic match of register headers to fields. None = not found."""
    normed = [norm_header(c) for c in cols]
    idx = {}
    for key, rule in COLUMN_RULES.items():
        matches = [i for i, n in enumerate(normed) if rule(n)]
        idx[key] = matches[0] if matches else None
    return idx


@st.cache_data(show_spinner="Reading register...")
def load_register(file_bytes: bytes, manual: tuple = ()):
    """Return (clean DataFrame, stats dict).

    manual: tuple of (field, column_name) pairs chosen in the sidebar. A pair with
    column_name "(none)" means the field is left blank. Store Code or New Store Code is needed.
    """
    raw = pd.read_excel(io.BytesIO(file_bytes), dtype=object)
    cols = list(raw.columns)
    idx = detect_columns(cols)
    for field, colname in manual:
        idx[field] = None if colname == "(none)" else cols.index(colname)
    # Registers with no separate serial column: the Extinguisher ID is the serial number.
    if idx["serial"] is None and idx["extinguisher_id"] is not None:
        idx["serial"] = idx["extinguisher_id"]

    if idx["store_code"] is None and idx["new_store_code"] is None:
        raise ValueError(f"No store code column found. Columns found: {cols}")

    # Status: a column named "Status"; otherwise the column right after Supervisor Name.
    if idx["status"] is None and idx["supervisor"] is not None and idx["supervisor"] + 1 < len(cols):
        idx["status"] = idx["supervisor"] + 1

    def col(key):
        i = idx.get(key)
        if i is None:
            return pd.Series([""] * len(raw), index=raw.index, dtype=object)
        return raw.iloc[:, i]

    # If the file has no "Store Code" column, use "New Store Code" for the store code too.
    store_code_source = "store_code" if idx["store_code"] is not None else "new_store_code"

    df = pd.DataFrame(
        {
            "store_code": col(store_code_source).map(clean_text),
            "new_store_code": col("new_store_code").map(clean_text),
            "store_name": col("store_name").map(clean_text),
            "format": col("format").map(clean_text),
            "supervisor": col("supervisor").map(clean_text),
            "status": col("status").map(clean_text),
        }
    )
    for field in TEXT_FIELDS + ["type", "capacity"]:      # type/capacity are read-only
        df[field] = col(field).map(clean_text)

    # Clean Type text (capacity written into Type), only where it agrees with Capacity.
    cleaned_notes = []
    if idx["type"] is not None:
        new_types = []
        for pos, (t, cap) in enumerate(zip(df["type"], df["capacity"])):
            new_t, note = clean_type(t, cap)
            new_types.append(new_t)
            if note:
                cleaned_notes.append({"row": pos + 2, "store": df["store_code"].iloc[pos], "note": note})
        df["type"] = new_types
    for field in DATE_FIELDS + ["mfg_date"]:               # mfg_date is read-only
        df[field] = col(field).map(to_date)

    df["status"] = df["status"].replace("", "(blank)")

    # Drop rows with no store code (cannot be placed on a report).
    rows_before = len(df)
    df = df[df["store_code"] != ""]
    no_code = rows_before - len(df)

    # Remove exact duplicate rows, but only where a serial number exists, so
    # blank-serial rows are never silently dropped.
    dup_mask = df.duplicated(keep="first") & (df["serial"] != "")
    dupes = int(dup_mask.sum())
    df = df[~dup_mask].reset_index(drop=True)
    df["row_id"] = df.index

    stats = {
        "raw_rows": rows_before,
        "no_code_rows": no_code,
        "duplicates_removed": dupes,
        "cleaning_notes": cleaned_notes,
    }
    return df, stats


def build_corrected_register(frame: pd.DataFrame) -> bytes:
    """Excel file with every cleaned value and every edit made in this app (the permanent copy)."""
    out = pd.DataFrame(
        {
            "Store Code": frame["store_code"],
            "Store Name": frame["store_name"],
            "Format": frame["format"],
            "Supervisor Name": frame["supervisor"],
            "Status": frame["status"],
            "Extinguisher ID": frame["extinguisher_id"],
            "Location": frame["location"],
            "Type": frame["type"],
            "Capacity": frame["capacity"],
            "Weight (Kg)": frame["weight"],
            "Cylinder Serial No.": frame["serial"],
            "Make": frame["make"],
            "Mfg. Date": frame["mfg_date"],
            "Last Refilling Date": frame["refilled"],
            "HPT Date": frame["hpt"],
            "Date of Inspection": frame["inspection"],
            "Pressure Status": frame["pressure"],
            "Seal & Pin": frame["seal_pin"],
            "Physical Condition": frame["physical"],
            "Accessibility": frame["access"],
            "Overall Status": frame["overall"],
            "Remarks": frame["remarks"],
            "Inspected By": frame["inspected_by"],
            "Next Due Date": frame["next_due"],
        }
    )
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl", datetime_format="DD-MM-YYYY", date_format="DD-MM-YYYY") as xw:
        out.to_excel(xw, sheet_name="Register", index=False)
        ws = xw.sheets["Register"]
        ws.freeze_panes = "A2"
        for col_cells in ws.columns:
            width = max(len(str(c.value)) if c.value is not None else 0 for c in col_cells[:200])
            ws.column_dimensions[col_cells[0].column_letter].width = min(max(10, width + 2), 40)
    return buf.getvalue()


def build_groups(df: pd.DataFrame, key_col: str) -> dict:
    groups = {}
    for key, g in df.groupby(key_col, sort=True):
        if not key:
            continue
        groups[key] = {
            "store_code": key,
            "store_name": next((n for n in g["store_name"] if n), ""),
            "format": next((f for f in g["format"] if f), ""),
            "rows": g.to_dict("records"),
        }
    return groups


# ---------------------------------------------------------------------------
# Template analysis: read the table grid and column headers from the PDF itself
# ---------------------------------------------------------------------------
@st.cache_data(show_spinner=False)
def clean_template(template_bytes: bytes) -> bytes:
    """Remove the template's built-in form fields so typed text is not covered by empty boxes."""
    doc = pymupdf.open(stream=template_bytes, filetype="pdf")
    for page in doc:
        for widget in list(page.widgets() or []):
            page.delete_widget(widget)
    out = doc.tobytes(garbage=3, deflate=True)
    doc.close()
    return out


def _cluster(values, tol=0.6):
    """Merge values that are within tol points of each other (one line drawn twice)."""
    out = []
    for v in sorted(values):
        if not out or v - out[-1] > tol:
            out.append(v)
    return out


def _header_field_for(text: str, index: int):
    """Map one column's header text to a PDF field name. Returns None if unknown."""
    t = re.sub(r"[^a-z0-9 ]+", " ", text.lower())
    t = re.sub(r"\s+", " ", t).strip()
    if t.startswith("sl no") or t == "sl no":
        return "sl_no" if index == 0 else "serial"
    rules = [
        ("cylinder", "serial"),
        ("serial", "serial"),
        ("new store code", None),
        ("store code", "store_code"),
        ("extinguisher", "extinguisher_id"),
        ("location", "location"),
        ("type", "type"),
        ("capacity", "capacity"),
        ("weight", "weight"),
        ("make", "make"),
        ("mfg", "mfg_date"),
        ("refill", "refilled"),
        ("hpt", "hpt"),
        ("inspection", "inspection"),
        ("serviced", "inspection"),
        ("pressure", "pressure"),
        ("seal", "seal_pin"),
        ("physical", "physical"),
        ("access", "access"),
        ("overall", "overall"),
        ("remark", "remarks"),
        ("inspected", "inspected_by"),
        ("next test", "next_due"),
        ("next due", "next_due"),
    ]
    for key, field in rules:
        if key in t:
            return field
    return None


@st.cache_data(show_spinner=False)
def analyze_template(clean_bytes: bytes) -> dict:
    """Read the table grid, column headers and header-field positions from the blank PDF.

    Returns a layout dict:
      cols:      list of (x0, x1) for each table column
      rows:      list of (top, bottom) for each data row on one page
      fields:    {field name: column index}
      header:    {"store_name"|"format"|"date": (x, baseline, right_limit)}
      headers:   list of the header text for each column (shown in the app)
    """
    doc = pymupdf.open(stream=clean_bytes, filetype="pdf")
    page = doc[0]

    verticals, horizontals = [], []  # (x, y0, y1) and (y, x0, x1)
    for dr in page.get_drawings():
        for it in dr["items"]:
            if it[0] == "l":
                a, b = it[1], it[2]
                if abs(a.x - b.x) < 0.6 and abs(a.y - b.y) > 5:
                    verticals.append((a.x, min(a.y, b.y), max(a.y, b.y)))
                elif abs(a.y - b.y) < 0.6 and abs(a.x - b.x) > 5:
                    horizontals.append((a.y, min(a.x, b.x), max(a.x, b.x)))
            elif it[0] == "re":
                r = it[1]
                if r.width < 0.6 and r.height > 5:
                    verticals.append((r.x0, r.y0, r.y1))
                elif r.height < 0.6 and r.width > 5:
                    horizontals.append((r.y0, r.x0, r.x1))
                elif r.width > 5 and r.height > 5:
                    verticals += [(r.x0, r.y0, r.y1), (r.x1, r.y0, r.y1)]
                    horizontals += [(r.y0, r.x0, r.x1), (r.y1, r.x0, r.x1)]

    if not verticals or not horizontals:
        doc.close()
        raise ValueError("The blank PDF has no table lines that the app can read. Upload the blank checklist PDF.")

    # The table is made of the longest vertical lines.
    longest = max(y1 - y0 for _, y0, y1 in verticals)
    tbl = [v for v in verticals if (v[2] - v[1]) >= 0.6 * longest]
    left = min(x for x, _, _ in tbl)
    tright = max(x for x, _, _ in tbl)
    top = min(y0 for _, y0, _ in tbl)
    bottom = max(y1 for _, _, y1 in tbl)

    xs = _cluster([x for x, _, _ in tbl])
    cols = [(xs[i], xs[i + 1]) for i in range(len(xs) - 1)]

    hs = _cluster([
        y for y, x0, x1 in horizontals
        if x0 <= left + 2 and x1 >= tright - 2 and top - 0.6 <= y <= bottom + 0.6
    ])
    if len(hs) < 3 or len(cols) < 2:
        doc.close()
        raise ValueError("Could not read the table rows or columns from the blank PDF.")

    header_bottom = hs[1]                       # first line below the column headers
    rows = [(hs[i], hs[i + 1]) for i in range(1, len(hs) - 1)]

    words = page.get_text("words")
    doc.close()

    # Column header text: words in the header band, grouped by column.
    header_words = [
        w for w in words
        if w[1] >= top - 1 and w[3] <= header_bottom + 1 and left <= (w[0] + w[2]) / 2 <= tright
    ]
    headers = []
    for i, (x0, x1) in enumerate(cols):
        in_col = sorted(
            [w for w in header_words if x0 <= (w[0] + w[2]) / 2 < x1],
            key=lambda w: (round(w[1]), w[0]),
        )
        headers.append(" ".join(w[4] for w in in_col))

    fields = {}
    for i, text in enumerate(headers):
        field = _header_field_for(text, i)
        if field and field not in fields:
            fields[field] = i

    # Header fields printed above the table ("Store Name:", "Store Format:", "Date:").
    def find_label(text, prev=None):
        for k, w in enumerate(words):
            if w[4] == text and w[3] <= top + 1:
                if prev is None or (k > 0 and words[k - 1][4] == prev):
                    return w
        return None

    lab_code = find_label("Code:", "Store")
    lab_name = find_label("Name:", "Store")
    lab_format = find_label("Format:", "Store")
    lab_date = find_label("Date:")
    header = {}

    def baseline_of(w):
        return w[3] - 2.0

    if lab_code:
        limit = (lab_name[0] - 6) if lab_name else ((lab_format[0] - 6) if lab_format else tright - 3)
        header["store_code"] = (lab_code[2] + 5, baseline_of(lab_code), limit)

    def baseline(w):
        return w[3] - 2.0

    baseline_of = baseline

    if lab_name:
        limit = (lab_format[0] - 6) if lab_format else ((lab_date[0] - 6) if lab_date else tright - 3)
        header["store_name"] = (lab_name[2] + 5, baseline(lab_name), limit)
    if lab_format:
        limit = (lab_date[0] - 6) if lab_date else tright - 3
        header["format"] = (lab_format[2] + 5, baseline(lab_format), limit)
    if lab_date:
        header["date"] = (lab_date[2] + 5, baseline(lab_date), tright - 3)

    return {
        "cols": cols,
        "rows": rows,
        "fields": fields,
        "header": header,
        "headers": headers,
    }


# ---------------------------------------------------------------------------
# PDF filling
# ---------------------------------------------------------------------------
def fit_text(text: str, max_width: float, max_size: float, min_size: float = 4.0):
    """Shrink the font to fit, then cut text if it still does not fit."""
    size = max_size
    while size > min_size and pymupdf.get_text_length(text, fontname=FONT, fontsize=size) > max_width:
        size -= 0.5
    t = text
    while t and pymupdf.get_text_length(t, fontname=FONT, fontsize=size) > max_width:
        t = t[:-1]
    return size, t


def put_header(page: pymupdf.Page, text: str, spec: tuple, ink: tuple) -> None:
    if not text or not spec:
        return
    x, baseline, right = spec
    size, t = fit_text(text, right - x - 2, 9.0)
    page.insert_text((x, baseline), t, fontsize=size, fontname=FONT, color=ink)


def put_cell(page: pymupdf.Page, text: str, col: tuple, row: tuple, ink: tuple) -> None:
    """Centre the text in its cell, shrinking it so it stays inside the cell borders."""
    if not text:
        return
    x0, x1 = col
    top, bottom = row
    size, t = fit_text(text, (x1 - x0) - 3, 7.5)
    width = pymupdf.get_text_length(t, fontname=FONT, fontsize=size)
    x = (x0 + x1) / 2 - width / 2
    y = (top + bottom) / 2 + size * 0.35
    page.insert_text((x, y), t, fontsize=size, fontname=FONT, color=ink)


def fill_store_pdf(template_bytes: bytes, layout: dict, store: dict, report_date: dt.date, ink: tuple) -> bytes:
    """Build one PDF for a store. Adds pages when the store has more rows than fit on one page."""
    clean = clean_template(template_bytes)
    tpl = pymupdf.open(stream=clean, filetype="pdf")
    out = pymupdf.open()
    rows = store["rows"]
    per_page = len(layout["rows"])
    n_pages = max(1, math.ceil(len(rows) / per_page))

    for p in range(n_pages):
        out.insert_pdf(tpl, from_page=0, to_page=0)
        page = out[-1]

        put_header(page, store["store_code"], layout["header"].get("store_code"), ink)
        put_header(page, store["store_name"], layout["header"].get("store_name"), ink)
        put_header(page, store["format"], layout["header"].get("format"), ink)
        # "Date:" on the form is left blank on purpose. report_date is still used in file names.

        chunk = rows[p * per_page:(p + 1) * per_page]
        for k, row in enumerate(chunk):
            values = {
                "sl_no": str(p * per_page + k + 1),
                "store_code": store["store_code"],
                "extinguisher_id": row["extinguisher_id"],
                "location": row["location"],
                "type": row["type"],
                "capacity": row["capacity"],
                "weight": row["weight"],
                "serial": row["serial"],
                "make": row["make"],
                "mfg_date": fmt_date(row["mfg_date"]),
                "refilled": fmt_date(row["refilled"]),
                "hpt": fmt_date(row["hpt"]),
                "inspection": fmt_date(row["inspection"]),
                "pressure": row["pressure"],
                "seal_pin": row["seal_pin"],
                "physical": row["physical"],
                "access": row["access"],
                "overall": row["overall"],
                "remarks": row["remarks"],
                "inspected_by": row["inspected_by"],
                "next_due": fmt_date(row["next_due"]),
            }
            for field, text in values.items():
                if field in layout["fields"]:
                    col_index = layout["fields"][field]
                    put_cell(page, text, layout["cols"][col_index], layout["rows"][k], ink)

    result = out.tobytes(garbage=3, deflate=True)
    out.close()
    tpl.close()
    return result


def render_first_page(pdf_bytes: bytes, zoom: float = 1.3) -> bytes:
    with pymupdf.open(stream=pdf_bytes, filetype="pdf") as doc:
        pix = doc[0].get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
        return pix.tobytes("png")


def safe_name(text: str) -> str:
    return re.sub(r"[^A-Za-z0-9_-]+", "_", text).strip("_") or "store"


def make_zip(files: dict) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in files.items():
            z.writestr(name, data)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Edit helpers
# ---------------------------------------------------------------------------
def norm_cell(value, is_date: bool) -> str:
    """Comparable string for a cell value, used to detect what the user changed."""
    if is_date:
        d = to_date(value)
        return d.isoformat() if d else ""
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return ""
    return str(value).strip()


def apply_overrides(frame: pd.DataFrame) -> pd.DataFrame:
    if not st.session_state.overrides:
        return frame
    frame = frame.copy()
    for rid, values in st.session_state.overrides.items():
        mask = frame["row_id"] == rid
        for field, value in values.items():
            frame.loc[mask, field] = value
    return frame


# ===========================================================================
# UI
# ===========================================================================
st.title("🧯 Fire Extinguisher Report Filler")
st.caption("Filter the register, edit the details, then generate one fire extinguisher checklist PDF per store.")

st.sidebar.header("1. Files")
excel_file = st.sidebar.file_uploader("Extinguisher register (.xlsx)", type=["xlsx", "xls"], key="register")
template_file = st.sidebar.file_uploader("Blank checklist PDF", type=["pdf"], key="template")

if excel_file is None or template_file is None:
    st.info("Upload the register Excel file and the blank checklist PDF in the sidebar to start.")
    st.stop()

template_bytes = template_file.getvalue()
try:
    layout = analyze_template(clean_template(template_bytes))
except ValueError as e:
    st.error(str(e))
    st.stop()

rows_per_page = len(layout["rows"])
st.sidebar.success(
    f"Checklist read: {len(layout['cols'])} columns, {rows_per_page} rows per page."
)
with st.sidebar.expander("Columns found in the checklist"):
    st.write([h for h in layout["headers"] if h])
unmapped = [f for f in ["make", "serial", "refilled", "inspection", "next_due"] if f not in layout["fields"]]
if unmapped:
    st.sidebar.warning("The checklist has no column for: " + ", ".join(FIELD_LABELS[f] for f in unmapped))

headers = read_headers(excel_file.getvalue())
auto = detect_columns(headers)

st.sidebar.header("2. Column mapping")
st.sidebar.caption("Auto-detected from your register. Change any that are wrong; choose (none) to skip.")
MAP_FIELDS = [
    ("store_code", "Store Code"),
    ("new_store_code", "New Store Code"),
    ("store_name", "Store Name"),
    ("format", "Format"),
    ("supervisor", "Supervisor Name"),
    ("status", "Status"),
]
manual = []
for field, label in MAP_FIELDS:
    options = ["(none)"] + headers
    default = auto[field]
    index = (default + 1) if default is not None else 0
    chosen_col = st.sidebar.selectbox(label, options, index=index, key=f"map_{field}")
    manual.append((field, chosen_col))

try:
    df, stats = load_register(excel_file.getvalue(), tuple(manual))
except ValueError as e:
    st.error(str(e))
    st.write("Columns in your file:", headers)
    st.stop()

if "overrides" not in st.session_state:
    st.session_state.overrides = {}  # {row_id: {field: edited value}}
df = apply_overrides(df)

st.sidebar.header("3. PDF settings")
report_date = st.sidebar.date_input("Report date (printed on PDF)", value=dt.date.today(), format="DD-MM-YYYY")
ink_hex = st.sidebar.color_picker("Text colour on PDF", DEFAULT_INK_HEX)
ink = hex_to_rgb(ink_hex)
code_type = st.sidebar.radio("Store code type", ["Store Code", "New Store Code"], horizontal=True)
key_col = "store_code" if code_type == "Store Code" else "new_store_code"

# --- Filters ---------------------------------------------------------------
st.subheader("Filters")
f1, f2, f3 = st.columns(3)

supervisors = sorted(s for s in df["supervisor"].unique() if s)
sel_supervisors = f1.multiselect("Supervisor Name", supervisors, default=supervisors)

statuses = sorted(df["status"].unique())
default_status = [s for s in statuses if s.lower() == "active"] or statuses
sel_statuses = f2.multiselect("Status", statuses, default=default_status)

supervisor_mask = df["supervisor"].isin(sel_supervisors) if supervisors else True
base = df[supervisor_mask & df["status"].isin(sel_statuses)]
base = base[base[key_col] != ""]
name_lookup = base.groupby(key_col)["store_name"].first().to_dict()
code_options = sorted(base[key_col].unique())
sel_codes = f3.multiselect(
    f"Store Code ({code_type})",
    code_options,
    format_func=lambda k: f"{k} - {name_lookup.get(k, '')}",
    help="Leave empty to include all stores that match the other filters.",
)

filtered = base[base[key_col].isin(sel_codes)] if sel_codes else base
if filtered.empty:
    st.warning("No rows match the current filters.")
    st.stop()

# --- Edit table ------------------------------------------------------------
st.subheader("Edit extinguisher details")
st.caption(
    "Fill blank Make, Cylinder Serial No., Remarks and the Last Refilling, Date of Inspection and "
    "Next Due dates. Other columns are optional. Edits are kept when you change filters."
)
st.markdown("**Location for the selected rows**")
loc_col1, loc_col2 = st.columns([3, 1])
bulk_location = loc_col1.text_input(
    "Type a location, then press Apply to set it on every row in the current selection",
    key="bulk_location",
    max_chars=80,
    placeholder="e.g. Ground floor, near billing counter",
)
if loc_col2.button("Apply location", key="apply_location", disabled=not bulk_location.strip()):
    for rid in filtered["row_id"]:
        st.session_state.overrides.setdefault(int(rid), {})["location"] = bulk_location.strip()
    st.rerun()

show_blank_only = st.checkbox("Show only rows with a blank core field", value=True)

view = filtered[["row_id", key_col, "store_name"] + EDIT_FIELDS].rename(columns={key_col: "store"})
view = view.reset_index(drop=True)
if show_blank_only:
    core_text = ["make", "serial", "remarks"] + (["location"] if "location" in layout["fields"] else [])
    blank = (view[core_text] == "").any(axis=1) | view[["refilled", "inspection", "next_due"]].isna().any(axis=1)
    view = view[blank].reset_index(drop=True)

if view.empty:
    st.info("No blank core fields in the current selection.")
else:
    column_config = {
        "row_id": None,  # hidden helper column
        "store": st.column_config.TextColumn("Store"),
        "store_name": st.column_config.TextColumn("Store Name"),
    }
    for f in TEXT_FIELDS:
        column_config[f] = st.column_config.TextColumn(FIELD_LABELS[f], max_chars=120 if f == "remarks" else 40)
    for f in DATE_FIELDS:
        column_config[f] = st.column_config.DateColumn(FIELD_LABELS[f], format="DD-MM-YYYY")

    edited = st.data_editor(
        view,
        key="fill_editor",
        hide_index=True,
        num_rows="fixed",
        use_container_width=True,
        disabled=["row_id", "store", "store_name"],
        column_config=column_config,
    )

    # Save only the cells the user changed in this run.
    for field in EDIT_FIELDS:
        is_date = field in DATE_FIELDS
        before = view[field].map(lambda v: norm_cell(v, is_date))
        after = edited[field].map(lambda v: norm_cell(v, is_date))
        for pos in after.index[before.values != after.values]:
            rid = int(edited.at[pos, "row_id"])
            if is_date:
                value = to_date(edited.at[pos, field])
            else:
                value = after.at[pos]
            st.session_state.overrides.setdefault(rid, {})[field] = value
    filtered = apply_overrides(filtered)

groups = build_groups(filtered, key_col)
chosen = list(groups.values())

# --- Summary --------------------------------------------------------------
total_ext = sum(len(s["rows"]) for s in chosen)
total_pages = sum(max(1, math.ceil(len(s["rows"]) / rows_per_page)) for s in chosen)

m1, m2, m3, m4 = st.columns(4)
m1.metric("Stores selected", len(chosen))
m2.metric("Extinguishers", total_ext)
m3.metric("PDF pages to create", total_pages)
m4.metric("Duplicate rows removed", stats["duplicates_removed"])

with st.expander("Stores in this selection", expanded=False):
    summary = pd.DataFrame(
        [
            {
                code_type: s["store_code"],
                "Store Name": s["store_name"],
                "Format": s["format"],
                "Extinguishers": len(s["rows"]),
                "Pages": max(1, math.ceil(len(s["rows"]) / rows_per_page)),
                "Supervisor": filtered.loc[filtered[key_col] == s["store_code"], "supervisor"].iloc[0],
            }
            for s in chosen
        ]
    )
    st.dataframe(summary, hide_index=True, use_container_width=True)

with st.expander("Data check", expanded=False):
    st.write(
        f"Rows in register: {stats['raw_rows']}. "
        f"Rows without a store code (skipped): {stats['no_code_rows']}. "
        f"Exact duplicates removed: {stats['duplicates_removed']}. "
        "Rows with a blank serial number are kept."
    )
    if stats["cleaning_notes"]:
        st.markdown("**Automatic cleaning and items to check**")
        st.dataframe(pd.DataFrame(stats["cleaning_notes"]), hide_index=True, use_container_width=True)
    blank_mfg = int(df["mfg_date"].isna().sum())
    blank_loc = int((df["location"] == "").sum())
    if blank_mfg or blank_loc:
        st.write(
            f"Still blank in the register: Mfg. Date on {blank_mfg} rows, Location on {blank_loc} rows. "
            "Fill them in the table above or with the Location option."
        )

st.download_button(
    "⬇ Download corrected register (.xlsx)",
    data=build_corrected_register(df),
    file_name=f"Register_corrected_{report_date.strftime('%d%m%Y')}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    key="register_dl",
)

# --- Generate -------------------------------------------------------------
st.subheader("Generate PDFs")
if st.button("Generate PDFs", type="primary"):
    results = {}
    progress = st.progress(0.0, text="Generating...")
    for i, store in enumerate(chosen, start=1):
        fname = (
            f"FireExt_{safe_name(store['store_code'])}_{safe_name(store['store_name'])}_"
            f"{report_date.strftime('%d%m%Y')}.pdf"
        )
        results[fname] = fill_store_pdf(template_bytes, layout, store, report_date, ink)
        progress.progress(i / len(chosen), text=f"Generated {i} of {len(chosen)}")
    progress.empty()
    st.session_state.results = results

results = st.session_state.get("results", {})
if results:
    st.success(f"Generated {len(results)} PDF file(s).")

    if len(results) == 1:
        name, data = next(iter(results.items()))
        st.download_button("⬇ Download PDF", data=data, file_name=name, mime="application/pdf")
    else:
        st.download_button(
            f"⬇ Download all {len(results)} PDFs (ZIP)",
            data=make_zip(results),
            file_name=f"FireExtinguisher_Reports_{report_date.strftime('%d%m%Y')}.zip",
            mime="application/zip",
        )

    st.markdown("#### Preview and single-store download")
    pick = st.selectbox("Choose a store PDF", list(results.keys()))
    st.image(render_first_page(results[pick]), caption=f"First page of {pick}", use_container_width=True)
    st.download_button(
        "⬇ Download this PDF",
        data=results[pick],
        file_name=pick,
        mime="application/pdf",
        key="single_dl",
    )
    st.caption("If you change any filter, edit, colour or date, click Generate PDFs again.")
