"""Buyer–Seller dashboard. Workbooks stay in the current Streamlit session."""
from datetime import date, datetime
from io import BytesIO
import re

import pandas as pd
import streamlit as st
from openpyxl import load_workbook

FIELDS = ("Shape", "Color", "Quality", "Seller", "Buyer", "Pointer", "Sieve", "Size (mm)")
BUYER_HIDE = {"Id", "ID", "Price", "Terms", "Days Seller", "Amt", "Seller", "Broker"}
NUMERIC = {"Price", "price sold", "Amt", "Buyer Amt", "Misc Exp", "Profit",
           "Total Receivable", "Sel Wt", "Terms", "Days Seller", "Days Buyer"}


def parse_day(value):
    if isinstance(value, (date, datetime)):
        return pd.Timestamp(value).normalize()
    if isinstance(value, str):
        value = value.strip()
        return pd.to_datetime(value, errors="coerce", dayfirst=not bool(re.match(r"^\d{4}", value)))
    return pd.NaT


def read_data(source):
    source.seek(0)
    book = load_workbook(source, read_only=True, data_only=True)
    try:
        if "DATA" not in book.sheetnames:
            raise ValueError("Choose a workbook with a sheet named DATA.")
        rows = iter(book["DATA"].values)
        names = [str(v).strip() if v is not None else "" for v in next(rows, ())]
        if not any(names):
            raise ValueError("Put your column headings in row 1 of DATA.")
        if len(set(filter(bool, names))) != sum(bool(n) for n in names):
            raise ValueError("Please make the headings in DATA unique.")
        df = pd.DataFrame(rows, columns=names)
        df = df.loc[:, df.columns != ""].dropna(how="all").reset_index(drop=True)
        if "Date" in df:
            df["Date"] = pd.array([parse_day(v) for v in df["Date"]], dtype="datetime64[us]")
        for col in df.columns:
            if col in NUMERIC:
                numbers = pd.to_numeric(df[col], errors="coerce")
                if not (df[col].notna() & numbers.isna()).any():
                    df[col] = numbers
            if df[col].dtype == object:
                df[col] = df[col].map(lambda x: str(x).strip() if pd.notna(x) else None)
        return df
    finally:
        book.close()


def sieve_label(value):
    if pd.isna(value):
        return None
    label = re.sub(r"\s*([+-])\s*", r" \1", str(value)).strip()
    return label or None


def filter_values(data, column):
    if column == "Sieve":
        return data[column].map(sieve_label)
    return data[column]


def select_rows(data, view, selections, logic, period):
    eligible = pd.Series(True, index=data.index)
    if view != "All":
        eligible &= data[view].fillna("").astype(str).str.strip().ne("")
    masks = [filter_values(data, k).isin([sieve_label(x) for x in v] if k == "Sieve" else v) for k, v in selections.items() if v]
    if period:
        masks.append(data["Date"].between(*map(pd.Timestamp, period)))
    if masks:
        tests = pd.concat(masks, axis=1)
        eligible &= tests.all(axis=1) if logic == "AND" else tests.any(axis=1)
    columns = data.columns[:14] if view == "Seller" else data.columns
    hidden = {"Profit"}
    if view == "Buyer":
        hidden |= BUYER_HIDE
    elif view == "Seller":
        hidden.add("Id Buyer")
    result = data.loc[eligible, [c for c in columns if c not in hidden]].copy()
    if "Date" in result:
        result["Date"] = result["Date"].dt.strftime("%d-%m-%Y").fillna("")
    return result


def excel_bytes(frame):
    buffer = BytesIO()
    options = {"strings_to_formulas": False, "strings_to_urls": False}
    with pd.ExcelWriter(buffer, engine="xlsxwriter", engine_kwargs={"options": options}) as writer:
        frame.to_excel(writer, sheet_name="DATA", index=False, freeze_panes=(1, 0))
        writer.sheets["DATA"].set_column(0, len(frame.columns)-1, 18)
    return buffer.getvalue()


def csv_bytes(frame):
    safe = frame.copy()
    for col in safe:
        if not pd.api.types.is_numeric_dtype(safe[col]):
            safe[col] = safe[col].map(lambda v: "'" + v if isinstance(v, str)
                                      and v.lstrip().startswith(("=", "+", "-", "@")) else v)
    return safe.to_csv(index=False).encode("utf-8-sig")


def cards(frame, view):
    count = (len(frame)+7)//8
    page = 1
    if count > 1:
        page = st.number_input(f"Page (1–{count})", 1, count, step=1)
    for idx, row in frame.iloc[(page-1)*8:page*8].iterrows():
        values = {k: str(v) for k, v in row.items() if pd.notna(v) and str(v).strip()}
        party = "Buyer" if view == "Buyer" else "Seller"
        title = values.get(party) or values.get("Buyer") or f"Record {idx+1}"
        with st.container(border=True):
            st.text(title)
            details = "  ·  ".join(values[k] for k in ("Date", "Shape", "Color", "Quality", "Sieve") if k in values)
            if details:
                st.text(details)
            amount = "Buyer Amt" if view == "Buyer" else "Amt"
            if amount in values:
                st.text(f"{amount}   {values[amount]}")
            with st.expander("Record details"):
                for key, value in values.items():
                    st.text(f"{key}   {value}")


def main():
    st.set_page_config(page_title="Buyer–Seller", page_icon="💎", layout="wide")
    st.subheader("💎 Buyer–Seller")
    file = st.file_uploader("Open Excel workbook", type=["xlsx", "xlsm"])
    if file is None:
        st.caption("Select a workbook from Files. Use the DATA sheet with headings in row 1. "
                   "Save after recalculating formulas in Excel. Convert older .xls files to .xlsx first.")
        st.info("This dashboard sends the workbook to the Streamlit server for processing.")
        return
    try:
        data = read_data(file)
    except ValueError as exc:
        st.error(str(exc))
        return
    except Exception:
        st.error("Could not read this file. Save an unencrypted .xlsx copy and try again.")
        return
    if data.empty:
        st.info("No records in DATA.")
        return
    view = st.radio("View", ["All"] + [c for c in ("Buyer", "Seller") if c in data], horizontal=True)
    selected = {}
    period = None
    with st.expander("Filters"):
        with st.form("filters"):
            logic = st.radio("Match", ["AND", "OR"], horizontal=True)
            for col in FIELDS:
                if col in data:
                    selected[col] = st.multiselect(col, filter_values(data, col).dropna().unique().tolist())
            if "Date" in data:
                today = date.today()
                use_dates = st.checkbox("Filter by date")
                dates = st.date_input("Date range", (today.replace(day=1), today), format="DD-MM-YYYY")
                if use_dates:
                    if len(dates) != 2:
                        st.warning("Select both dates and apply again.")
                        st.form_submit_button("Apply filters")
                        return
                    period = dates
            st.form_submit_button("Apply filters", type="primary")
    result = select_rows(data, view, selected, logic, period)
    st.caption(f"{len(result):,} of {len(data):,} records · {sum(bool(v) for v in selected.values()) + int(bool(period))} active filters")
    if result.empty:
        st.info("No matching records. Change the filters or view.")
        return
    with st.expander("Export matching records"):
        name = st.text_input("File name", "buyer_seller").strip() or "buyer_seller"
        if st.checkbox("Prepare downloads"):
            st.download_button("Save Excel", excel_bytes(result), name + ".xlsx",
                               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            st.download_button("Save CSV", csv_bytes(result), name + ".csv", "text/csv")
    if st.radio("Display", ["Cards", "Table"], horizontal=True) == "Cards":
        cards(result, view)
    else:
        st.dataframe(result, hide_index=True, width='stretch')


if __name__ == "__main__":
    main()
