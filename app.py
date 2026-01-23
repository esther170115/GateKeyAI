import streamlit as st
import pandas as pd
import numpy as np
import io
import math
import re
import csv
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from copy import copy

# -------------------------------------------------
# Streamlit page config
# -------------------------------------------------
st.set_page_config(page_title="GateKey AI", page_icon="🔐", layout="wide")

# -------------------------------------------------
# CSS (clean, modern look)
# -------------------------------------------------
st.markdown(
    """
    <style>
      /* page width */
      .block-container {padding-top: 1.6rem; padding-bottom: 3rem; max-width: 1100px;}
      /* hero */
      .hero {
        background: radial-gradient(1200px 300px at 10% -10%, #eef6ff 0%, rgba(0,0,0,0) 60%);
        padding: 1.2rem 1.2rem 0.8rem 1.2rem; border-radius: 14px; margin-bottom: 1rem;
      }
      .app-title {font-size: 2.1rem; font-weight: 800; margin: 0; letter-spacing: .2px;}
      .tagline {color:#6b7280; margin-top:.25rem}
      .badge {display:inline-block; background:#eef2ff; color:#3730a3; padding:.18rem .55rem; border-radius:9999px; font-size:.78rem; font-weight:600; margin-right:.4rem}
      /* section cards */
      .card {border:1px solid rgba(0,0,0,.06); background:#ffffff; border-radius:14px; padding:1rem 1.2rem; margin: .6rem 0 1rem}
      .card h3 {font-size:1.05rem; font-weight:700; margin:.2rem 0 .3rem}
      .card p {margin: 0;} /* tighter text spacing inside card */
      .muted {color:#6b7280}
      /* output chip */
      .chip {display:inline-block; background:#f3f4f6; border:1px solid #e5e7eb; padding:.35rem .6rem; border-radius:8px; font-family: ui-monospace, SFMono-Regular, Menlo, monospace; font-size:.85rem}
      /* success spacing */
      .stSuccess {margin-top:.2rem}

      /* 🔧 tighten space between description and file uploader */
      div[data-testid="stFileUploader"] {
        margin-top: -0.2rem !important;
      }
    </style>
    """,
    unsafe_allow_html=True,
)

# -------------------------------------------------
# Constants (robust paths)
# -------------------------------------------------
APP_DIR = Path(__file__).resolve().parent

# ✅ CyrusOne template CSV file (same folder as app.py in your repo)
CYRUSONE_TEMPLATE_PATH = APP_DIR / "cyrusone_visitors_template.csv"


# -------------------------------------------------
# CyrusOne header helpers
# -------------------------------------------------
def _clean_header(h: str) -> str:
    # remove BOM + trim
    return str(h).replace("\ufeff", "").strip()


def get_cyrusone_headers(template_csv_path) -> list[str]:
    """
    Read CyrusOne header row from template CSV.
    Falls back to known headers if template missing.
    """
    fallback = [
        "First Name(required)",
        "Middle Name(optional)",
        "Last Name(required)",
        "Suffix(optional)",
        "Preferred Name(optional)",
        "Company(required)",
        "Email(optional)",
        "Mobile Phone(optional)",
    ]
    try:
        p = Path(template_csv_path)
        if p.exists():
            cols = list(pd.read_csv(str(p), nrows=0).columns)
            return [_clean_header(c) for c in cols]
        return fallback
    except Exception:
        return fallback


# ✅ Always match template header order
CYRUSONE_HEADERS = get_cyrusone_headers(CYRUSONE_TEMPLATE_PATH)

# ✅ RC template file (same folder as app.py in your repo)
RC_TEMPLATE_PATH = APP_DIR / "RC import template.xlsx"
RC_ADDVISITOR_SHEET = "AddVisitor"
RC_HELP_SHEET = "Help (How to fill up, Examples)"

# Map pretty labels -> internal keys your converters expect
FORMAT_LABELS = [
    "SGP AirTrunk (AT)",
    "SGP Digital Realty SIN12 (DRT) - Shopee",
    "Equinix DCs (EQ)",
    "USA Equinix DCs (US EQ)",
    "SGP Racks Central (RC)",
    "USA CyrusOne Dallas-Allen",
]
LABEL_TO_KEY = {
    "SGP AirTrunk (AT)": "AT",
    "SGP Digital Realty SIN12 (DRT) - Shopee": "SG DRT",
    "USA Equinix DCs (US EQ)": "US EQ",
    "Equinix DCs (EQ)": "EQ (SG4 / SG5 / DA11 / DC15)",
    "SGP Racks Central (RC)": "RC",
    "USA CyrusOne Dallas-Allen": "CyrusOne",
}

# -------------------------------------------------
# Helpers
# -------------------------------------------------
def safe_company_name(df: pd.DataFrame) -> str:
    co_series = df.get("company full name")
    if co_series is not None:
        co_series = co_series.dropna()
        if not co_series.empty:
            return str(co_series.iloc[0])
    return "UnknownCompany"


def first_word_company(name: str) -> str:
    if not name or not isinstance(name, str):
        return "UnknownCompany"
    return name.strip().split()[0]


def sanitize_df(df: pd.DataFrame) -> pd.DataFrame:
    return df.replace({pd.NA: None, np.nan: None, np.inf: None, -np.inf: None})


def write_row(ws, r, row_values, cell_fmt):
    for c, val in enumerate(row_values):
        is_blank = (
            val is None
            or (isinstance(val, float) and (math.isnan(val) or math.isinf(val)))
        )
        if is_blank:
            ws.write_blank(r, c, None, cell_fmt)
        else:
            ws.write(r, c, val, cell_fmt)


def safe_sheet_name(name: str) -> str:
    name = re.sub(r'[:\\/?*\[\]]', '_', str(name))
    return name[:31] if len(name) > 31 else name


def clean_phone(x, target_len=8):
    if pd.isna(x):
        return ""
    if isinstance(x, (int, np.integer)):
        s = str(int(x))
    elif isinstance(x, float):
        if np.isnan(x) or np.isinf(x):
            return ""
        s = str(int(x))
    else:
        s = re.sub(r"\D+", "", str(x))
    if target_len and len(s) > target_len:
        s = s[-target_len:]
    return s


def full_name_from(df: pd.DataFrame) -> pd.Series:
    if "full name as per nric" in df.columns:
        return df["full name as per nric"]
    first = df.get("first name as per nric", "")
    last = df.get("middle and last name as per nric", "")
    return (first.fillna("").astype(str) + " " + last.fillna("").astype(str)).str.strip()


def as_str_or_blank(series: pd.Series | None, length: int) -> pd.Series:
    if series is None:
        return pd.Series([""] * length)
    return series.apply(lambda x: "" if pd.isna(x) else str(x))


def build_cyrusone_upload_csv_bytes(df_out: pd.DataFrame) -> bytes:
    """
    CyrusOne portal can be strict:
    - remove BOM / trim headers
    - trim required fields
    - CRLF line endings
    - UTF-8 (no BOM)

    NOTE: Excel may show CSV "in one cell" depending on your delimiter settings,
    but the portal should still read it correctly.
    """
    df2 = df_out.copy()

    # Clean headers
    df2.columns = [_clean_header(c) for c in df2.columns]

    # Ensure columns are exactly in template order
    df2 = df2.reindex(columns=CYRUSONE_HEADERS)

    required_cols = ["First Name(required)", "Last Name(required)", "Company(required)"]
    for col in required_cols:
        if col in df2.columns:
            df2[col] = df2[col].fillna("").astype(str).str.strip()

    # Drop rows where required fields become empty after stripping
    if all(c in df2.columns for c in required_cols):
        df2 = df2[df2[required_cols].apply(lambda r: all(r.values), axis=1)]

    sio = io.StringIO()
    df2.fillna("").to_csv(
        sio,
        index=False,
        sep=",",
        lineterminator="\r\n",  # important for strict parsers
        quoting=csv.QUOTE_MINIMAL,
    )
    return sio.getvalue().encode("utf-8")


# -------------------------------------------------
# RC template helpers
# -------------------------------------------------
def get_addvisitor_headers(template_path) -> list[str]:
    wb = load_workbook(str(template_path))
    if RC_ADDVISITOR_SHEET not in wb.sheetnames:
        raise ValueError(
            f"RC template missing '{RC_ADDVISITOR_SHEET}'. Found: {wb.sheetnames}"
        )

    ws = wb[RC_ADDVISITOR_SHEET]
    headers = []
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=c).value
        headers.append("" if v is None else str(v).strip())

    while headers and headers[-1] == "":
        headers.pop()

    return headers


def build_rc_output_from_template(rc_df: pd.DataFrame, template_path) -> io.BytesIO:
    wb = load_workbook(str(template_path))

    if RC_ADDVISITOR_SHEET not in wb.sheetnames:
        raise ValueError(
            f"Template missing '{RC_ADDVISITOR_SHEET}'. Found: {wb.sheetnames}"
        )
    if RC_HELP_SHEET not in wb.sheetnames:
        raise ValueError(
            f"Template missing '{RC_HELP_SHEET}'. Found: {wb.sheetnames}"
        )

    ws = wb[RC_ADDVISITOR_SHEET]

    style_wb = load_workbook(str(template_path))
    style_ws = style_wb[RC_ADDVISITOR_SHEET]
    style_row = 2 if style_ws.max_row >= 2 else 1

    if ws.max_row >= 2:
        ws.delete_rows(2, ws.max_row - 1)

    for i, row_vals in enumerate(rc_df.itertuples(index=False, name=None), start=2):
        for j, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=i, column=j, value=("" if val is None else val))

            src = style_ws.cell(row=style_row, column=j)
            cell._style = copy(src._style)
            cell.number_format = src.number_format
            cell.font = copy(src.font)
            cell.fill = copy(src.fill)
            cell.border = copy(src.border)
            cell.alignment = copy(src.alignment)
            cell.protection = copy(src.protection)

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out


# -------------------------------------------------
# RC preset(s)
# -------------------------------------------------
RC_PRESETS = {
    "Fill in Column I : Purpose of Visit*": {
        "Visitor Category": "Visitor Access",
        "Visitor Email": "liangwy@sea.com",
        "Designation (E.g. Supervisor, Engineer) (UDF)": "Contractor",
        "Purpose of Visit (UDF)": "access + relocation",
        "Level (UDF)": "3,4",
        "Location (UDF)": "All Halls",
        "Rack ID (E.g. 71A01, 71A02) (UDF)": "31A10",
        "Host (UDF)": "Esther",
    }
}

# -------------------------------------------------
# XLSX output helper
# UPDATED:
# - CyrusOne: no border, no center align, fixed col width = 7.88
# -------------------------------------------------
def build_xlsxwriter_output(converted_df: pd.DataFrame, sheet: str, format_type: str) -> io.BytesIO:
    output = io.BytesIO()
    with pd.ExcelWriter(
        output,
        engine="xlsxwriter",
        engine_kwargs={"options": {"nan_inf_to_errors": True}},
    ) as writer:
        converted_df.to_excel(writer, index=False, sheet_name=sheet)
        wb = writer.book
        ws = writer.sheets[sheet]

        if format_type == "CyrusOne":
            header_fmt = wb.add_format(
                {"bold": False, "font_name": "Calibri", "font_size": 11}
            )
            cell_fmt = wb.add_format({"font_name": "Calibri", "font_size": 11})
        else:
            header_fmt = wb.add_format(
                {
                    "bold": True,
                    "border": 1,
                    "align": "center",
                    "valign": "vcenter",
                    "bg_color": "#548135",
                    "font_color": "white",
                }
            )
            cell_fmt = wb.add_format(
                {"border": 1, "align": "center", "valign": "vcenter"}
            )

        for col_idx, col_name in enumerate(converted_df.columns):
            ws.write(0, col_idx, col_name, header_fmt)

        for r, row in enumerate(converted_df.itertuples(index=False, name=None), start=1):
            write_row(ws, r, row, cell_fmt)

        if format_type == "CyrusOne":
            for i in range(len(converted_df.columns)):
                ws.set_column(i, i, 7.88)
        else:
            for i, col in enumerate(converted_df.columns):
                data_max = (
                    converted_df[col].astype(str).map(len).max()
                    if not converted_df.empty
                    else 0
                )
                ws.set_column(i, i, max(len(col), data_max) + 2)

        ws.set_default_row(18)

    output.seek(0)
    return output


def split_df_by_limit(df: pd.DataFrame, limit: int = 50) -> list[pd.DataFrame]:
    if df is None or df.empty:
        return []
    return [df.iloc[i : i + limit].copy() for i in range(0, len(df), limit)]


# -------------------------------------------------
# Converters
# -------------------------------------------------
def convert_to_at_dc(df: pd.DataFrame):
    df = df.copy()
    df.columns = df.columns.str.strip().str.lower()
    df = df.dropna(how="all")
    df = df[df["first name as per nric"].notna()]
    try:
        df_out = pd.DataFrame(
            {
                "First Name": df["first name as per nric"],
                "Last Name": df["middle and last name as per nric"],
                "Email Address": ["liangwy@sea.com"] * len(df),
                "Company": df["company full name"],
                "Other IC Number": df["ic (last 3 digits and suffix) 123a"],
            }
        )
        company_name = first_word_company(safe_company_name(df))
        return sanitize_df(df_out), company_name
    except KeyError as e:
        st.error(f"❌ Missing expected column: {e}")
        return None, None


def convert_to_sg_drt_dc(df: pd.DataFrame):
    df = df.copy()
    df.columns = df.columns.str.strip().str.lower()
    df = df.dropna(how="all")
    df = df[df["first name as per nric"].notna()]
    try:
        df_out = pd.DataFrame(
            {
                "First Name": df["first name as per nric"],
                "Last Name": df["middle and last name as per nric"],
                "Email Address": ["liangwy@sea.com"] * len(df),
            }
        )
        company_name = first_word_company(safe_company_name(df))
        return sanitize_df(df_out), company_name
    except KeyError as e:
        st.error(f"❌ Missing expected column (SG DRT): {e}")
        return None, None


def convert_to_us_drt_dc(df: pd.DataFrame):
    raw = df.dropna(how="all").copy()
    if raw.shape[1] < 6:
        st.error("❌ US DRT sheet too narrow — expected ≥ 6 columns (need C/E/F).")
        return None, None

    company = raw.iloc[:, 2]  # C
    first = raw.iloc[:, 4]  # E
    last = raw.iloc[:, 5]  # F

    mask = first.notna() & (first.astype(str).str.strip() != "")
    first = first[mask].astype(str).str.strip()
    last = last[mask].fillna("").astype(str).str.strip()
    company = company[mask].fillna("").astype(str).str.strip()

    df_out = pd.DataFrame(
        {"First Name": first, "Last Name": last, "Email Address": ["liangwy@sea.com"] * mask.sum()}
    )

    company_name = first_word_company(company.iloc[0] if not company.empty else "UnknownCompany")
    return sanitize_df(df_out), company_name


def convert_to_eq(df: pd.DataFrame):
    df = df.copy()
    df.columns = df.columns.str.strip().str.lower()
    df = df.dropna(how="all")
    df = df[df["first name as per nric"].notna()]
    try:
        df_out = pd.DataFrame(
            {
                "Legal First Name": df["first name as per nric"],
                "Legal Last Name": df["middle and last name as per nric"],
                "Company": df["company full name"],
                "Email (Optional)": ["liangwy@sea.com"] * len(df),
                "Country Code (Optional)": ["" for _ in range(len(df))],
                "Mobile Phone (Optional)": ["" for _ in range(len(df))],
            }
        )
        company_name = first_word_company(safe_company_name(df))
        return sanitize_df(df_out), company_name
    except KeyError as e:
        st.error(f"❌ Missing expected column: {e}")
        return None, None


def convert_to_us_eq(df: pd.DataFrame):
    raw = df.dropna(how="all").copy()
    if raw.shape[1] < 6:
        st.error("❌ US EQ sheet too narrow — expected ≥ 6 columns (need C/E/F).")
        return None, None

    company = raw.iloc[:, 2]
    first = raw.iloc[:, 4]
    last = raw.iloc[:, 5]

    mask = first.notna() & (first.astype(str).str.strip() != "")
    first = first[mask].astype(str).str.strip()
    last = last[mask].fillna("").astype(str).str.strip()
    company = company[mask].fillna("").astype(str).str.strip()

    if first.empty:
        st.error("❌ US EQ: no valid rows found (check columns C, E, F).")
        return None, None

    df_out = pd.DataFrame(
        {
            "Legal First Name": first,
            "Legal Last Name": last,
            "Company": company,
            "Email (Optional)": ["liangwy@sea.com"] * len(first),
            "Country Code (Optional)": ["" for _ in range(len(first))],
            "Mobile Phone (Optional)": ["" for _ in range(len(first))],
        }
    )

    company_name = first_word_company(company.iloc[0] if not company.empty else "UnknownCompany")
    return sanitize_df(df_out), company_name


def convert_to_rc(df: pd.DataFrame, template_path, preset_name="Fill in Column I : Purpose of Visit*"):
    df = df.copy()
    df.columns = df.columns.str.strip().str.lower()
    df = df.dropna(how="all")

    initial_names = full_name_from(df)
    mask = initial_names.notna() & (initial_names.astype(str).str.strip() != "")
    df = df[mask].copy()

    preset = RC_PRESETS.get(preset_name, RC_PRESETS["Fill in Column I : Purpose of Visit*"])
    addvisitor_headers = get_addvisitor_headers(template_path)

    length = len(df)
    name_series = full_name_from(df).fillna("").astype(str).str.strip()

    nric_raw = as_str_or_blank(df.get("ic (last 3 digits and suffix) 123a"), length).astype(str).str.strip()
    nric_last4 = nric_raw.apply(lambda x: x[-4:] if x else "")

    mobile = df.get("mobile number", pd.Series([""] * length)).apply(clean_phone)
    plates = (
        as_str_or_blank(df.get("vehicle plate number"), length)
        .str.replace(";", ",", regex=False)
        .str.strip()
    )
    company = as_str_or_blank(df.get("company full name"), length)

    visitor_category = [preset["Visitor Category"]] + [""] * (length - 1)
    purpose_of_visit = [""] * length

    base = pd.DataFrame(
        {
            "Visitor Category": visitor_category,
            "Visitor Name": name_series,
            "Last 4 char of NRIC/Passport": nric_last4,
            "Visitor Email": [preset["Visitor Email"]] * length,
            "Visitor Contact No": mobile,
            "Visitor Vehicle Number": plates,
            "Visitor Company*": company,
            "Designation (E.g. Supervisor, Engineer)*": [preset["Designation (E.g. Supervisor, Engineer) (UDF)"]] * length,
            "Purpose of Visit*": purpose_of_visit,
            "Level*": [preset["Level (UDF)"]] * length,
            "Location*": [preset["Location (UDF)"]] * length,
            "Rack ID (E.g. 71A01, 71A02)*": [preset["Rack ID (E.g. 71A01, 71A02) (UDF)"]] * length,
            "Host*": [preset["Host (UDF)"]] * length,
        }
    )

    df_out = base.reindex(columns=addvisitor_headers, fill_value="")
    company_name = first_word_company(safe_company_name(df))
    return sanitize_df(df_out), company_name


def convert_to_cyrusone(df: pd.DataFrame):
    raw = df.dropna(how="all").copy()
    if raw.shape[1] not in [11, 13]:
        st.error("❌ CyrusOne expects 11-column or 13-column sheet.")
        return None, None

    company = raw.iloc[:, 2]  # C
    first = raw.iloc[:, 4]  # E
    last = raw.iloc[:, 5]  # F

    mask = (
        first.notna() & (first.astype(str).str.strip() != "")
        & last.notna() & (last.astype(str).str.strip() != "")
        & company.notna() & (company.astype(str).str.strip() != "")
    )

    first = first[mask].astype(str).str.strip()
    last = last[mask].astype(str).str.strip()
    company = company[mask].astype(str).str.strip()

    if first.empty:
        st.error("❌ CyrusOne: no valid rows found (check columns C, E, F).")
        return None, None

    df_out = pd.DataFrame({h: [""] * len(first) for h in CYRUSONE_HEADERS})

    if "First Name(required)" in df_out.columns:
        df_out["First Name(required)"] = first
    if "Last Name(required)" in df_out.columns:
        df_out["Last Name(required)"] = last
    if "Company(required)" in df_out.columns:
        df_out["Company(required)"] = company

    company_name = company.iloc[0] if not company.empty else "UnknownCompany"
    company_name = first_word_company(company_name)
    return sanitize_df(df_out), company_name


# -------------------------------------------------
# Header / Hero
# -------------------------------------------------
st.markdown(
    """
    <div class="hero">
      <div class="badge">Data Centre</div>
      <div class="badge">Format Converter</div>
      <h1 class="app-title">🔐 GateKey AI - Esther</h1>
      <p class="tagline">Convert your visitor list into the exact format each DC requires — fast, consistent, and export-ready.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# -------------------------------------------------
# App UI
# -------------------------------------------------
with st.container():
    st.markdown(
        '<div class="card"><h3>1) Upload</h3><p class="muted">Upload the original visitor list (.xlsx)</p></div>',
        unsafe_allow_html=True,
    )
    uploaded_file = st.file_uploader("", type=["xlsx"], label_visibility="collapsed")

with st.container():
    st.markdown(
        '<div class="card"><h3>2) Choose Target Format</h3><p class="muted">Select the DC template to convert to.</p></div>',
        unsafe_allow_html=True,
    )
    format_label = st.selectbox(" ", FORMAT_LABELS, label_visibility="collapsed")
    format_type = LABEL_TO_KEY[format_label]

rc_preset_name = None
if format_type == "RC":
    st.markdown('<div class="card"><h3>RC Options</h3></div>', unsafe_allow_html=True)
    rc_preset_name = st.selectbox(
        "RC defaults",
        list(RC_PRESETS.keys()),
        index=list(RC_PRESETS.keys()).index("Fill in Column I : Purpose of Visit*"),
    )

# -------------------------------------------------
# Convert
# -------------------------------------------------
if uploaded_file and format_type:
    xls = pd.ExcelFile(uploaded_file)

    sheet_name = None
    for s in xls.sheet_names:
        if s.strip().lower() == "visitor list":
            sheet_name = s
            break

    if sheet_name is None:
        for s in xls.sheet_names:
            if "visitor" in s.strip().lower():
                sheet_name = s
                break

    if sheet_name is None:
        sheet_name = xls.sheet_names[0]

    df = pd.read_excel(xls, sheet_name=sheet_name)

    if format_type == "AT":
        converted_df, company_name = convert_to_at_dc(df)
    elif format_type == "SG DRT":
        converted_df, company_name = convert_to_sg_drt_dc(df)
    elif format_type == "US DRT":
        converted_df, company_name = convert_to_us_drt_dc(df)
    elif format_type == "EQ (SG4 / SG5 / DA11 / DC15)":
        converted_df, company_name = convert_to_eq(df)
    elif format_type == "US EQ":
        converted_df, company_name = convert_to_us_eq(df)
    elif format_type == "RC":
        try:
            converted_df, company_name = convert_to_rc(
                df, RC_TEMPLATE_PATH, preset_name=rc_preset_name
            )
        except Exception as e:
            st.error(f"❌ RC template error: {e}")
            converted_df, company_name = None, None
    elif format_type == "CyrusOne":
        converted_df, company_name = convert_to_cyrusone(df)
    else:
        converted_df, company_name = None, None

    if converted_df is not None:
        date_str = datetime.today().strftime("%Y%m%d")

        # ✅ RC: output from template (keeps Help sheet)
        if format_type == "RC":
            try:
                output = build_rc_output_from_template(converted_df, RC_TEMPLATE_PATH)
            except Exception as e:
                st.error(f"❌ Failed to generate RC template output: {e}")
                output = None

            if output is not None:
                fname = f"Upload RC {company_name} {date_str}.xlsx"
                mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

                st.markdown(
                    '<div class="card"><h3>3) Download</h3>'
                    f'<p class="muted">Filename preview: <span class="chip">{fname}</span></p></div>',
                    unsafe_allow_html=True,
                )
                st.success("✅ Conversion completed!")
                st.download_button(
                    "📥 Download Converted Excel", data=output, file_name=fname, mime=mime
                )

            st.stop()

        # -------------------------
        # Non-RC formats: export (with EQ split > 50)
        # -------------------------
        if format_type == "SG DRT":
            sheet = "SG DRT"
            stem = f"Upload SG DRT {company_name} {date_str}"
        elif format_type == "US DRT":
            sheet = "US DRT"
            stem = f"Upload US DRT {company_name} {date_str}"
        elif format_type == "EQ (SG4 / SG5 / DA11 / DC15)":
            sheet = "EQ"
            stem = f"Upload EQ {company_name} {date_str}"
        elif format_type == "US EQ":
            sheet = "US EQ"
            stem = f"Upload US EQ {company_name} {date_str}"
        elif format_type == "CyrusOne":
            sheet = "cyrusone_visitors_template"
            stem = f"Upload CyrusOne {company_name} {date_str}"
        elif format_type == "AT":
            sheet = "AT"
            stem = f"Upload AT {company_name} {date_str}"
        else:
            sheet = safe_sheet_name(format_type)
            stem = f"Upload {format_type} {company_name} {date_str}"

        file_ext = ".xlsx"
        mime_xlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

        # ✅ CyrusOne special-case: provide BOTH XLSX + CSV
        if format_type == "CyrusOne":
            sheet_name = "cyrusone_visitors_template"
            output_xlsx = build_xlsxwriter_output(
                converted_df, sheet=sheet_name, format_type="CyrusOne"
            )
            output_csv_bytes = build_cyrusone_upload_csv_bytes(converted_df)

            fname_xlsx = f"{stem}.xlsx"
            fname_csv = f"{stem}.csv"

            st.markdown(
                '<div class="card"><h3>3) Download</h3>'
                f'<p class="muted">Tab name: <span class="chip">{sheet_name}</span><br>'
                f'Filename preview: <span class="chip">{fname_xlsx}</span> / <span class="chip">{fname_csv}</span></p></div>',
                unsafe_allow_html=True,
            )
            st.success("✅ Conversion completed!")

            st.download_button(
                "📥 Download CyrusOne (Excel - for viewing)",
                data=output_xlsx,
                file_name=fname_xlsx,
                mime=mime_xlsx,
                key="dl_cyrusone_xlsx",
            )

            st.download_button(
                "📥 Download CyrusOne (CSV - upload to portal)",
                data=output_csv_bytes,
                file_name=fname_csv,
                mime="text/csv",
                key="dl_cyrusone_csv",
            )

            st.stop()

        # ✅ Split rule for EQ only (EQ + US EQ)
        SPLIT_LIMIT = 50
        should_split = (
            format_type in ["EQ (SG4 / SG5 / DA11 / DC15)", "US EQ"]
            and len(converted_df) > SPLIT_LIMIT
        )

        if should_split:
            chunks = split_df_by_limit(converted_df, SPLIT_LIMIT)

            st.markdown(
                '<div class="card"><h3>3) Download</h3>'
                f'<p class="muted">EQ limit: {SPLIT_LIMIT} per upload. '
                f'Detected <b>{len(converted_df)}</b> visitors → generating <b>{len(chunks)}</b> files.</p></div>',
                unsafe_allow_html=True,
            )
            st.success("✅ Conversion completed!")

            for idx, chunk_df in enumerate(chunks, start=1):
                output = build_xlsxwriter_output(chunk_df, sheet=sheet, format_type=format_type)

                start_no = (idx - 1) * SPLIT_LIMIT + 1
                end_no = min(idx * SPLIT_LIMIT, len(converted_df))

                fname = f"{stem} ({start_no}-{end_no}){file_ext}"

                st.download_button(
                    f"📥 Download Converted Excel ({start_no}-{end_no})",
                    data=output,
                    file_name=fname,
                    mime=mime_xlsx,
                    key=f"dl_{format_type}_{idx}",
                )

        else:
            output = build_xlsxwriter_output(converted_df, sheet=sheet, format_type=format_type)
            fname = f"{stem}{file_ext}"

            st.markdown(
                '<div class="card"><h3>3) Download</h3>'
                f'<p class="muted">Filename preview: <span class="chip">{fname}</span></p></div>',
                unsafe_allow_html=True,
            )
            st.success("✅ Conversion completed!")
            st.download_button(
                "📥 Download Converted Excel",
                data=output,
                file_name=fname,
                mime=mime_xlsx,
            )

else:
    st.markdown(
        '<div class="card"><span class="muted">👋 Start by uploading a file and selecting a target format.</span></div>',
        unsafe_allow_html=True,
    )
