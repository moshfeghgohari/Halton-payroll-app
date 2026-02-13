# app.py
import streamlit as st
import pandas as pd
import re
import sys
from datetime import datetime
from pathlib import Path
from io import BytesIO
from openpyxl import load_workbook

st.set_page_config(page_title="Halton Biweekly Payroll", layout="wide")

# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------

TEMPLATE_COLUMNS = [
    "Hrs Worked", "No Piece",
    "REPL_MRT Install",
    "Wire Run < 25', Wire Fix >12'",
    "Wire Run >25'",
    "Wire Fix <4'",
    "Wire Fix 4'-12'",
    " TC Outside REPL_T",
    "Radio Retrofit w appt",
    "Radio Retrofit - Commercial",
    "DK Weekday",
    "DK Saturday",
    "BCV",
    "Minor Plumbing 1-3 fitting",
    "Normal Plumbing 4-6 fitting",
    "Minor Carpentry",
    "Normal Carpentry w Panel",
    "Shadow",
    "Reg Pay",
    "Piece",
    "Bonus",
    "KM's",
]

def ensure_datetime(series):
    return pd.to_datetime(series, errors="coerce")

def workday_8am(dt_series):
    return dt_series.dt.normalize() + pd.Timedelta(hours=8)

def find_host_order_col(columns):
    for c in columns:
        if str(c).strip().lower().startswith("host order"):
            return c
    return "Host order #"

def extract_bcv_qty(value):
    v = str(value or "").upper().strip()
    m = re.search(r"_QTY(\d+)", v)
    qty = int(m.group(1)) if m else 1
    v = re.sub(r"_QTY\d+", "", v)
    if "20MM" in v: item = "12MM-20MM"
    elif "25MM" in v: item = "25MM"
    elif v in {"NO", ""}: item = "NO"
    else: item = v
    return item, (0 if item == "NO" else qty)

def load_clevest_filelike(filelike):
    # filelike is a BytesIO or UploadedFile
    try:
        # try reading as text CSV
        filelike.seek(0)
        df = pd.read_csv(filelike, encoding='utf-8')
    except Exception:
        try:
            filelike.seek(0)
            df = pd.read_csv(filelike, encoding='latin1')
        except Exception as e:
            raise ValueError(f"Unable to read Clevest CSV: {e}")

    rename = {}
    if "Worker" in df.columns:
        rename["Worker"] = "Installer"
    else:
        raise ValueError("CSV must contain 'Worker' column.")
    if "Completion Date/Time" in df.columns:
        rename["Completion Date/Time"] = "Completion_dt"
    else:
        raise ValueError("CSV must contain 'Completion Date/Time' column.")

    host_col = find_host_order_col(df.columns)
    rename[host_col] = "HostOrder"

    if "MAINTTYPE" in df.columns:           rename["MAINTTYPE"] = "MAINTTYPE"
    if "HLTLM_WIRE_ADDER" in df.columns:    rename["HLTLM_WIRE_ADDER"] = "WIRE_ADDER"
    if "HLTLM_WIRE_LENGTH" in df.columns:   rename["HLTLM_WIRE_LENGTH"] = "WIRE_LENGTH"
    if "CARP DONE?" in df.columns:          rename["CARP DONE?"] = "CARP"
    if "PLUMBING DONE?" in df.columns:      rename["PLUMBING DONE?"] = "PLUMB"
    if "BCV INSTALLER?" in df.columns:      rename["BCV INSTALLER?"] = "BCV"

    df = df.rename(columns=rename)

    required = ["Installer","Completion_dt","HostOrder"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f"CSV missing columns: {missing}")

    df["Completion_dt"] = ensure_datetime(df["Completion_dt"])
    if "WIRE_LENGTH" in df.columns:
        df["WIRE_LENGTH"] = pd.to_numeric(df["WIRE_LENGTH"], errors="coerce")

    for c in ["MAINTTYPE","WIRE_ADDER","CARP","PLUMB","BCV"]:
        if c in df.columns:
            df[c] = df[c].fillna("").astype(str).str.strip()
            df[c] = df[c].replace({"": "NO", "00": "NO", "0": "NO"})

    return df

def load_template_rates_filelike(filelike):
    filelike.seek(0)
    wb = load_workbook(filename=filelike, data_only=True)
    ws = wb[wb.sheetnames[0]]

    header_row = None
    for r in range(1, ws.max_row + 1):
        vals = [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
        if "No Piece" in [str(v) for v in vals if v is not None]:
            header_row = r
            break
    if header_row is None:
        raise ValueError("Could not locate a header row containing 'No Piece' in the template.")

    headers = [str(ws.cell(row=header_row, column=c).value).strip() if ws.cell(row=header_row, column=c).value else ""
               for c in range(1, ws.max_column + 1)]

    rate_row = header_row + 1
    rate_dict = {}
    for c, h in enumerate(headers, start=1):
        val = ws.cell(row=rate_row, column=c).value
        try:
            rate_dict[h] = float(val)
        except Exception:
            pass

    filtered = {k: v for k, v in rate_dict.items() if k in TEMPLATE_COLUMNS}
    if "No Piece" not in filtered:
        raise ValueError("Template must provide a numeric 'No Piece' base hourly rate in the rates row.")
    return filtered

def load_piece_table_filelike(filelike):
    try:
        filelike.seek(0)
        return pd.read_excel(filelike, engine="openpyxl")
    except Exception:
        return None

def classify_row_to_template_columns(row):
    out = {}
    if row.get("MAINTTYPE") in {"REPL_MRT","REPL_MR"}:
        out["REPL_MRT Install"] = out.get("REPL_MRT Install", 0) + 1
    if row.get("MAINTTYPE") == "REPL_T":
        out[" TC Outside REPL_T"] = out.get(" TC Outside REPL_T", 0) + 1
    if row.get("WIRE_ADDER") == "NEW_WIRE_SECTION":
        length = row.get("WIRE_LENGTH") or 0
        if pd.notna(length) and float(length) < 25:
            out["Wire Run < 25', Wire Fix >12'"] = out.get("Wire Run < 25', Wire Fix >12'", 0) + 1
        elif pd.notna(length) and float(length) >= 25:
            out["Wire Run >25'"] = out.get("Wire Run >25'", 0) + 1
    if row.get("WIRE_ADDER") == "WIRE_FIXED":
        length = row.get("WIRE_LENGTH") or 0
        if pd.notna(length) and float(length) < 4:
            out["Wire Fix <4'"] = out.get("Wire Fix <4'", 0) + 1
        elif pd.notna(length) and 4 <= float(length) < 12:
            out["Wire Fix 4'-12'"] = out.get("Wire Fix 4'-12'", 0) + 1
        elif pd.notna(length) and float(length) >= 12:
            out["Wire Run < 25', Wire Fix >12'"] = out.get("Wire Run < 25', Wire Fix >12'", 0) + 1

    pl = str(row.get("PLUMB","")).upper()
    if pl.startswith("MINOR"):
        out["Minor Plumbing 1-3 fitting"] = out.get("Minor Plumbing 1-3 fitting", 0) + 1
    elif pl.startswith("NORMAL"):
        out["Normal Plumbing 4-6 fitting"] = out.get("Normal Plumbing 4-6 fitting", 0) + 1

    cp = str(row.get("CARP","")).upper()
    if cp == "MINOR":
        out["Minor Carpentry"] = out.get("Minor Carpentry", 0) + 1
    elif cp == "NORMAL":
        out["Normal Carpentry w Panel"] = out.get("Normal Carpentry w Panel", 0) + 1

    bcv_item, bcv_qty = extract_bcv_qty(row.get("BCV",""))
    if bcv_qty > 0:
        out["BCV"] = out.get("BCV", 0) + bcv_qty

    return out

def compute_daily_hours(clev_pp):
    df = clev_pp.dropna(subset=["Completion_dt"]).copy()
    df["Date"] = df["Completion_dt"].dt.date
    df["Start08"] = workday_8am(df["Completion_dt"])
    df["Last_of_day"] = df.groupby(["Installer","Date"])["Completion_dt"].transform("max")
    df["Hours_day"] = ((df["Last_of_day"] - df["Start08"]).dt.total_seconds() / 3600.0).clip(lower=0)
    daily = (df[["Installer","Date","Hours_day"]]
             .drop_duplicates(["Installer","Date"])
             .sort_values(["Installer","Date"]))
    return daily

def compute_daily_piece_counts(clev_pp):
    clev_pp["Date"] = clev_pp["Completion_dt"].dt.date
    rows = []
    for _, r in clev_pp.iterrows():
        inc = classify_row_to_template_columns(r)
        for col, k in inc.items():
            rows.append({"Installer": r["Installer"], "Date": r["Date"], "Column": col, "Count": k})
    if not rows:
        return pd.DataFrame(columns=["Installer","Date","Column","Count"])
    df = pd.DataFrame(rows)
    per_day = df.groupby(["Installer","Date","Column"], as_index=False)["Count"].sum()
    return per_day

def build_installer_sheet(installer, dates, rate_dict, hours_day_df, piece_day_df):
    base_rate = rate_dict.get("No Piece", 0.0)
    sheet_rows = []
    rate_row = {col: rate_dict.get(col, "") for col in TEMPLATE_COLUMNS}
    sheet_rows.append(rate_row)
    h_map = hours_day_df.set_index("Date")["Hours_day"].to_dict()
    day_piece = piece_day_df.pivot_table(index="Date", columns="Column", values="Count", aggfunc="sum").fillna(0)
    for d in dates:
        row = {col: 0 for col in TEMPLATE_COLUMNS}
        row["Hrs Worked"] = round(float(h_map.get(d, 0.0)), 2)
        if d in day_piece.index:
            for col in day_piece.columns:
                if col in row:
                    row[col] = int(day_piece.loc[d, col])
        row["Reg Pay"] = round(row["Hrs Worked"] * base_rate, 2)
        piece_total = 0.0
        for col, rate in rate_dict.items():
            if col in {"Hrs Worked","No Piece","Reg Pay","Piece","Bonus","Shadow","KM's"}:
                continue
            cnt = row.get(col, 0)
            piece_total += float(rate) * float(cnt)
        row["Piece"] = round(piece_total, 2)
        row["Bonus"] = round(max(row["Piece"] - row["Reg Pay"], 0.0), 2)
        sheet_rows.append(row)
    total = {col: 0 for col in TEMPLATE_COLUMNS}
    total["Hrs Worked"] = round(sum(r["Hrs Worked"] for r in sheet_rows[1:]), 2)
    total["Reg Pay"]   = round(sum(r["Reg Pay"]   for r in sheet_rows[1:]), 2)
    total["Piece"]     = round(sum(r["Piece"]     for r in sheet_rows[1:]), 2)
    total["Bonus"]     = round(sum(r["Bonus"]     for r in sheet_rows[1:]), 2)
    for col in rate_dict.keys():
        if col not in {"No Piece","Reg Pay","Piece","Bonus","Hrs Worked"}:
            total[col] = sum(r.get(col, 0) for r in sheet_rows[1:])
    sheet_rows.append(total)
    df_out = pd.DataFrame(sheet_rows, columns=TEMPLATE_COLUMNS)
    df_out.insert(0, "Date", ["Rates"] + [str(d) for d in dates] + ["Total"])
    df_out.insert(0, "Installer", [installer] * len(df_out))
    return df_out

# ---------------------------------------------------------------------------
# Streamlit UI and orchestration
# ---------------------------------------------------------------------------

st.title("Halton Biweekly Payroll Generator")

st.markdown("Upload the **Clevest CSV**, the **Piece rate Table.xlsx**, and the **Halton - Payroll Sheet Example.xlsx** template. Then pick the pay period and click Generate.")

col1, col2 = st.columns(2)
with col1:
    clev_file = st.file_uploader("Clevest CSV", type=["csv"], help="CSV exported from Clevest")
    piece_file = st.file_uploader("Piece rate Table.xlsx", type=["xlsx"], help="Optional piece table")
with col2:
    template_file = st.file_uploader("Halton - Payroll Sheet Example.xlsx", type=["xlsx"], help="Template with rates row")
    st.write("")

start_date = st.date_input("Pay period start")
end_date = st.date_input("Pay period end")

if st.button("Generate report"):
    try:
        if not clev_file:
            st.error("Please upload the Clevest CSV.")
            st.stop()
        if not template_file:
            st.error("Please upload the Template Excel file.")
            st.stop()

        # Read inputs
        clev_buf = BytesIO(clev_file.getvalue())
        clev = load_clevest_filelike(clev_buf)

        # Filter to pay window
        clev_pp = clev[(clev["Completion_dt"].dt.date >= start_date) &
                       (clev["Completion_dt"].dt.date <= end_date)].copy()
        if clev_pp.empty:
            st.error("No Clevest records found within the specified pay period.")
            st.stop()

        template_buf = BytesIO(template_file.getvalue())
        rate_dict = load_template_rates_filelike(template_buf)

        piece_df = None
        if piece_file:
            piece_buf = BytesIO(piece_file.getvalue())
            piece_df = load_piece_table_filelike(piece_buf)

        daily_hours = compute_daily_hours(clev_pp)
        per_day_piece = compute_daily_piece_counts(clev_pp)
        all_dates = pd.date_range(start_date, end_date, freq="D").date

        # Build workbook in memory
        out_buf = BytesIO()
        with pd.ExcelWriter(out_buf, engine="openpyxl") as w:
            summary_rows = []
            for installer in sorted(clev_pp["Installer"].unique()):
                h = daily_hours[daily_hours["Installer"] == installer][["Installer","Date","Hours_day"]]
                p = per_day_piece[per_day_piece["Installer"] == installer][["Installer","Date","Column","Count"]]
                sheet_df = build_installer_sheet(installer, all_dates, rate_dict, h, p)
                sheet_df.to_excel(w, sheet_name=installer[:31], index=False)
                total_row = sheet_df.iloc[-1]
                hours_total = float(total_row["Hrs Worked"])
                reg_pay     = float(total_row["Reg Pay"])
                piece_pay   = float(total_row["Piece"])
                bonus_pay   = float(total_row["Bonus"])
                summary_rows.append({
                    "Employee": installer,
                    "Hours worked": round(hours_total, 2),
                    "Regular Pay": round(reg_pay, 2),
                    "Piece": round(piece_pay, 2),
                    "Bonus": round(bonus_pay, 2),
                })
            summary_df = pd.DataFrame(summary_rows, columns=["Employee","Hours worked","Regular Pay","Piece","Bonus"])
            if not summary_df.empty:
                grand = {
                    "Employee": "Grand Total",
                    "Hours worked": round(summary_df["Hours worked"].sum(), 2),
                    "Regular Pay": round(summary_df["Regular Pay"].sum(), 2),
                    "Piece": round(summary_df["Piece"].sum(), 2),
                    "Bonus": round(summary_df["Bonus"].sum(), 2),
                }
                summary_df = pd.concat([summary_df, pd.DataFrame([grand])], ignore_index=True)
            summary_df.to_excel(w, sheet_name="Summary", index=False)

        out_buf.seek(0)
        st.success("Payroll workbook created successfully.")
        st.download_button("Download payroll workbook", data=out_buf, file_name=f"Halton_Payroll_{start_date}_{end_date}.xlsx")
    except Exception as e:
        st.error(f"Error: {e}")
