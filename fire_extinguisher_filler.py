"""
Fire Extinguisher Report Filler - Streamlit web app.

- Reads the extinguisher register (Excel).
- Filters by Status, Supervisor Name and Store Code (or New Store Code).
- Edit Make, Model, Serial No, Remarks, Refilled / Serviced / Next Test Due dates.
- Choose the text colour and report date for the PDF.
- Fills the Fire Extinguisher Details PDF for each store
  (stores with more than 17 extinguishers get extra pages automatically).
- Download one PDF, or a ZIP with one PDF per store.

Run:
    pip install -r requirements.txt
    streamlit run fire_extinguisher_filler.py
"""

import calendar
import hashlib
import io
import math
import re
import zipfile
import datetime as dt

import pandas as pd
import pymupdf  # PyMuPDF
import streamlit as st

st.set_page_config(page_title="Fire Extinguisher Report Filler", page_icon="🧯", layout="wide")

# ---------------------------------------------------------------------------
# Template layout (PDF points, origin top-left, A4 landscape 842 x 595).
# Measured from the FIRE_EXTINGUISHER_CHECKLIST template.
# ---------------------------------------------------------------------------
ROWS_PER_PAGE = 17

# Top/bottom edges of the 17 data rows (18 edges).
ROW_EDGES = [
    181.1, 196.9, 212.6, 228.4, 244.0, 259.6, 275.4, 291.1, 306.9,
    322.4, 338.1, 353.9, 369.6, 385.1, 400.9, 416.4, 432.4, 447.9,
]

# Left/right edges of each data column.
COLS = {
    "make": (141.1, 195.6),
    "model": (195.6, 249.6),
    "serial": (249.6, 307.4),
    "type": (307.4, 369.6),
    "capacity": (369.6, 443.6),
    "refilled": (443.6, 528.4),
    "serviced": (528.4, 612.9),
    "next_due": (612.9, 686.9),
    "remarks": (686.9, 781.1),
}

# Header fields: (x_start, baseline_y, right_limit) placed after each printed label.
HDR_STORE_CODE = (135.0, 141.5, 249.0)
HDR_STORE_NAME = (310.0, 141.5, 527.0)
HDR_FORMAT = (598.0, 141.5, 685.0)
HDR_DATE = (715.0, 141.5, 779.0)

DEFAULT_INK_HEX = "#00008C"  # dark blue, so filled text stands out from the printed form
FONT = "helv"

TEXT_FIELDS = ["make", "model", "serial", "remarks"]
DATE_FIELDS = ["refilled", "serviced", "next_due"]
EDIT_FIELDS = TEXT_FIELDS + DATE_FIELDS

# Register column matching rules (normalized, lowercase header text).
COLUMN_RULES = {
    "store_code": lambda n: n == "store code",
    "new_store_code": lambda n: n == "new store code",
    "store_name": lambda n: n == "store name",
    "format": lambda n: n == "format",
    "make": lambda n: n == "make",
    "model": lambda n: n == "model",
    "type": lambda n: n.startswith("type"),
    "capacity": lambda n: n.startswith("capacity"),
    "serial": lambda n: n == "sl no",
    "refilled": lambda n: n.startswith("refill"),
    "serviced": lambda n: n.startswith("servis"),
    "next_due": lambda n: n.startswith("next test"),
    "remarks": lambda n: n.startswith("remark"),
    "supervisor": lambda n: n.startswith("supervisor"),
    "status": lambda n: n == "status",
}


# ---------------------------------------------------------------------------
# Cleaning helpers
# ---------------------------------------------------------------------------
def norm_header(name) -> str:
    return re.sub(r"\s+", " ", str(name).replace("\xa0", " ")).strip().lower()


def clean_text(value) -> str:
    """Trim spaces; turn whole-number floats such as 1975.0 into '1975'."""
    if value is None or pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return re.sub(r"\s+", " ", str(value).replace("\xa0", " ")).strip()


def to_date(value):
    if value is None or pd.isna(value):
        return None
    ts = pd.to_datetime(value, errors="coerce", dayfirst=True)
    return None if pd.isna(ts) else ts.date()


def fmt_date(d) -> str:
    return d.strftime("%d-%m-%Y") if d else ""


def hex_to_rgb(hex_color: str) -> tuple:
    h = hex_color.lstrip("#")
    return tuple(int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))


@st.cache_data(show_spinner="Reading register...")
def load_register(file_bytes: bytes):
    """Return (clean DataFrame, stats dict). Store Code or New Store Code may be missing."""
    raw = pd.read_excel(io.BytesIO(file_bytes), dtype=object)
    cols = list(raw.columns)
    normed = [norm_header(c) for c in cols]

    idx = {}
    for key, rule in COLUMN_RULES.items():
        matches = [i for i, n in enumerate(normed) if rule(n)]
        idx[key] = matches[0] if matches else None

    if idx["store_code"] is None and idx["new_store_code"] is None:
        raise ValueError(f"No store code column found. Columns found: {cols}")
    if idx["supervisor"] is None:
        raise ValueError(f"No 'Supervisor Name' column found. Columns found: {cols}")

    # Status: use a column named "Status"; otherwise the column right after Supervisor Name.
    if idx["status"] is None and idx["supervisor"] + 1 < len(cols):
        idx["status"] = idx["supervisor"] + 1

    def col(key):
        i = idx[key]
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
            "make": col("make").map(clean_text),
            "model": col("model").map(clean_text),
            "type": col("type").map(clean_text),
            "capacity": col("capacity").map(clean_text),
            "serial": col("serial").map(clean_text),
            "refilled": col("refilled").map(to_date),
            "serviced": col("serviced").map(to_date),
            "next_due": col("next_due").map(to_date),
            "remarks": col("remarks").map(clean_text),
            "supervisor": col("supervisor").map(clean_text),
            "status": col("status").map(clean_text),
        }
    )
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

    stats = {"raw_rows": rows_before, "no_code_rows": no_code, "duplicates_removed": dupes}
    return df, stats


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


def add_months(d: dt.date, months: int) -> dt.date:
    month_index = d.month - 1 + months
    year = d.year + month_index // 12
    month = month_index % 12 + 1
    return dt.date(year, month, min(d.day, calendar.monthrange(year, month)[1]))


# ---------------------------------------------------------------------------
# PDF filling
# ---------------------------------------------------------------------------
def fit_text(text: str, max_width: float, max_size: float, min_size: float = 5.0):
    """Shrink the font to fit, then cut text if it still does not fit."""
    size = max_size
    while size > min_size and pymupdf.get_text_length(text, fontname=FONT, fontsize=size) > max_width:
        size -= 0.5
    t = text
    while t and pymupdf.get_text_length(t, fontname=FONT, fontsize=size) > max_width:
        t = t[:-1]
    return size, t


def put_header(page: pymupdf.Page, text: str, spec: tuple, ink: tuple) -> None:
    if not text:
        return
    x, baseline, right = spec
    size, t = fit_text(text, right - x - 2, 9.0)
    page.insert_text((x + 1, baseline), t, fontsize=size, fontname=FONT, color=ink)


def put_cell(page: pymupdf.Page, text: str, col: tuple, top: float, bottom: float, ink: tuple) -> None:
    if not text:
        return
    x0, x1 = col
    size, t = fit_text(text, (x1 - x0) - 5, 8.0)
    baseline = (top + bottom) / 2 + size * 0.35
    page.insert_text((x0 + 2.5, baseline), t, fontsize=size, fontname=FONT, color=ink)


def fill_store_pdf(template_bytes: bytes, store: dict, report_date: dt.date, ink: tuple) -> bytes:
    """Build one PDF for a store. Adds pages when the store has more than 17 extinguishers."""
    tpl = pymupdf.open(stream=template_bytes, filetype="pdf")
    out = pymupdf.open()
    rows = store["rows"]
    n_pages = max(1, math.ceil(len(rows) / ROWS_PER_PAGE))

    for p in range(n_pages):
        out.insert_pdf(tpl, from_page=0, to_page=0)
        page = out[-1]

        put_header(page, store["store_code"], HDR_STORE_CODE, ink)
        put_header(page, store["store_name"], HDR_STORE_NAME, ink)
        put_header(page, store["format"], HDR_FORMAT, ink)
        put_header(page, fmt_date(report_date), HDR_DATE, ink)

        chunk = rows[p * ROWS_PER_PAGE:(p + 1) * ROWS_PER_PAGE]
        for k, row in enumerate(chunk):
            top, bottom = ROW_EDGES[k], ROW_EDGES[k + 1]
            values = {
                "make": row["make"],
                "model": row["model"],
                "serial": row["serial"],
                "type": row["type"],
                "capacity": row["capacity"],
                "refilled": fmt_date(row["refilled"]),
                "serviced": fmt_date(row["serviced"]),
                "next_due": fmt_date(row["next_due"]),
                "remarks": row["remarks"],
            }
            for field, text in values.items():
                put_cell(page, text, COLS[field], top, bottom, ink)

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

df, stats = load_register(excel_file.getvalue())
template_bytes = template_file.getvalue()

if "overrides" not in st.session_state:
    st.session_state.overrides = {}  # {row_id: {field: edited value}}
df = apply_overrides(df)

st.sidebar.header("2. PDF settings")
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

base = df[df["supervisor"].isin(sel_supervisors) & df["status"].isin(sel_statuses)]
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
    "Fill blank Make, Model, Serial No and Remarks, and set the Refilled, Serviced and Next Test Due dates. "
    "Edits are kept when you change filters."
)
show_blank_only = st.checkbox("Show only rows with a blank field", value=True)

view = filtered[["row_id", key_col, "store_name"] + EDIT_FIELDS].rename(columns={key_col: "store"})
view = view.reset_index(drop=True)
if show_blank_only:
    blank = (view[TEXT_FIELDS] == "").any(axis=1) | view[DATE_FIELDS].isna().any(axis=1)
    view = view[blank].reset_index(drop=True)

if view.empty:
    st.info("No blank fields in the current selection.")
else:
    edited = st.data_editor(
        view,
        key="fill_editor",
        hide_index=True,
        num_rows="fixed",
        use_container_width=True,
        disabled=["row_id", "store", "store_name"],
        column_config={
            "row_id": None,  # hidden helper column
            "store": st.column_config.TextColumn("Store"),
            "store_name": st.column_config.TextColumn("Store Name"),
            "make": st.column_config.TextColumn("Make", max_chars=40),
            "model": st.column_config.TextColumn("Model", max_chars=40),
            "serial": st.column_config.TextColumn("Serial No", max_chars=40),
            "remarks": st.column_config.TextColumn("Remarks", max_chars=120),
            "refilled": st.column_config.DateColumn("Refilled On Date", format="DD-MM-YYYY"),
            "serviced": st.column_config.DateColumn("Serviced On Date", format="DD-MM-YYYY"),
            "next_due": st.column_config.DateColumn("Next Test Due On Date", format="DD-MM-YYYY"),
        },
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
total_pages = sum(max(1, math.ceil(len(s["rows"]) / ROWS_PER_PAGE)) for s in chosen)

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
                "Pages": max(1, math.ceil(len(s["rows"]) / ROWS_PER_PAGE)),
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

# --- Generate -------------------------------------------------------------
st.subheader("Generate PDFs")

# Every setting and every row that goes into the PDFs. If any of them changes,
# the PDFs already generated are out of date, so they are removed.
settings_sig = hashlib.md5(
    (
        repr((report_date.isoformat(), ink_hex, key_col))
        + filtered.astype(str).to_csv(index=False)
    ).encode("utf-8")
).hexdigest()
if st.session_state.get("results_sig") != settings_sig:
    st.session_state.pop("results", None)
    st.session_state.pop("results_sig", None)

if st.button("Generate PDFs", type="primary"):
    results = {}
    progress = st.progress(0.0, text="Generating...")
    for i, store in enumerate(chosen, start=1):
        fname = (
            f"FireExt_{safe_name(store['store_code'])}_{safe_name(store['store_name'])}_"
            f"{report_date.strftime('%d%m%Y')}.pdf"
        )
        results[fname] = fill_store_pdf(template_bytes, store, report_date, ink)
        progress.progress(i / len(chosen), text=f"Generated {i} of {len(chosen)}")
    progress.empty()
    st.session_state.results = results
    st.session_state.results_sig = settings_sig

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
    st.caption("Any change to filters, edits, colour or date clears these files. Click Generate PDFs again.")
