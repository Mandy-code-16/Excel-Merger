"""QA/QC Excel merger. Run with streamlit run app.py."""
from io import BytesIO
from pathlib import Path
import re
import datetime as dt
import pandas as pd
import streamlit as st
import xlsxwriter

SOURCE = "Source_File"
MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def output_name(value):
    name = re.sub(r"(?i)\.(xlsx|xls)$", "", value.strip()).strip(" .")
    if not name or re.search(r'[<>:"/\\|?*\x00-\x1f]', name):
        raise ValueError("Enter a valid file name without a folder path.")
    return name + ".xlsx"


def read_first(upload, limit=None):
    upload.seek(0)
    engine = "xlrd" if upload.name.lower().endswith(".xls") else "openpyxl"
    try:
        return pd.read_excel(upload, sheet_name=0, engine=engine, nrows=limit,
                             dtype=object, keep_default_na=False)
    except Exception as error:
        raise ValueError(f"Cannot read {upload.name}. Check the file type and password protection. {error}") from error


def production_date(value):
    # Preserve Excel timestamps. Accept unambiguous text dates without guessing day/month.
    if isinstance(value, str):
        text = value.strip().replace("/", "-")
        if re.fullmatch(r"\d{4}-\d{2}-\d{2}(?:[ T]\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?)?", text):
            try:
                return dt.datetime.fromisoformat(text)
            except ValueError:
                pass
    return value


def merge(files, notify=lambda fraction, label: None):
    if not files:
        raise ValueError("Choose at least one Excel file.")
    headers, layout = [], [SOURCE]
    for i, item in enumerate(files):
        notify(i / len(files) * .12, f"Checking headers: {item.name}")
        sample = read_first(item, 1)
        fields = list(sample.columns) if not sample.empty else []
        headers.append(fields)
        layout.extend(c for c in fields if c not in layout)
    # Keep an existing source column without overwriting the uploaded file name.
    old = "Original_Source_File"
    while old in layout:
        old = "Original_" + old
    if any(SOURCE in fields for fields in headers):
        layout.append(old)
    if len(layout) > 16384:
        raise ValueError("Too many columns for one Excel worksheet.")
    width = len(layout)
    pos = {key: j for j, key in enumerate(layout)}
    date_cols = {j for j, key in enumerate(layout) if str(key).strip().upper() == "PRODUCTION_DATE"}
    target = BytesIO()
    options = dict(constant_memory=True, strings_to_formulas=False,
                   strings_to_urls=False, strings_to_numbers=False)
    stats, preview, count = [], [], 0
    with xlsxwriter.Workbook(target, options) as book:
        sheet = book.add_worksheet("Merged_Data")
        head = book.add_format(dict(bold=True, font_color="white", bg_color="#194961", valign="vcenter"))
        dates = book.add_format({"num_format": "yyyy-mm-dd"})
        times = book.add_format({"num_format": "hh:mm:ss"})
        stamps = book.add_format({"num_format": "yyyy-mm-dd hh:mm:ss"})
        sheet.freeze_panes(1, 1)
        sheet.set_row(0, 24)
        sheet.write_row(0, 0, [str(k) for k in layout], head)
        for j, key in enumerate(layout):
            sheet.set_column(j, j, 32 if j == 0 else min(45, max(21, len(str(key)) + 4)))
        for i, (item, fields) in enumerate(zip(files, headers)):
            label = f"{i+1}/{len(files)} • {item.name}"
            notify(.12 + .85 * i / len(files), f"Reading {label}")
            if not fields:
                stats.append((item.name, 0, 0, "Skipped: empty"))
                continue
            frame = read_first(item)
            if count + len(frame) > 1048575:
                raise ValueError("Excel allows 1,048,575 data rows plus the header. Merge fewer files.")
            mapping = [pos[old if key == SOURCE else key] for key in frame.columns]
            stats.append((item.name, len(frame), len(fields), "Merged"))
            for k, values in enumerate(frame.itertuples(index=False, name=None)):
                if k % 5000 == 0:
                    notify(.12 + .85 * (i + k / len(frame)) / len(files), f"Writing {label}")
                row = [None] * width
                row[0] = Path(item.name).name
                for j, value in zip(mapping, values):
                    row[j] = value
                for j in date_cols:
                    row[j] = production_date(row[j])
                count += 1
                if len(preview) < 20:
                    preview.append([
                        '' if v is None or v is pd.NaT else
                        v.strftime('%Y-%m-%d') if j in date_cols and isinstance(v, dt.date) else str(v)
                        for j, v in enumerate(row)
                    ])
                for j, v in enumerate(row):
                    if v is None or v is pd.NaT or (isinstance(v, str) and not v):
                        continue
                    fmt = None
                    if isinstance(v, dt.datetime):
                        fmt = dates if j in date_cols or v.time() == dt.time() else stamps
                    elif isinstance(v, dt.date):
                        fmt = dates
                    elif isinstance(v, dt.time):
                        fmt = times
                    elif not isinstance(v, str) and pd.isna(v):
                        continue
                    if sheet.write(count, j, v, fmt) != 0:
                        raise ValueError(f"Unable to write {item.name}, row {k+2}, column {layout[j]}. Check field length.")
            del frame
        if count == 0:
            raise ValueError("All first worksheets are empty. No data to merge.")
        sheet.autofilter(0, 0, count, width - 1)
        notify(.98, "Preparing the Excel download…")
    return target.getvalue(), stats, count, layout, preview


def clear():
    st.session_state.upload_key += 1
    st.session_state.pop("merged_result", None)


def invalidate():
    st.session_state.pop("merged_result", None)


def main():
    st.set_page_config(page_title="QA/QC Excel Merger", layout="wide")
    st.title("Excel Merger")
    st.caption("The first worksheet of each file is appended in upload order. Columns match by header name. The first column records the source file.")
    st.session_state.setdefault("upload_key", 0)
    files = st.file_uploader("Excel files", type=["xlsx", "xls"], accept_multiple_files=True,
                             key=f'files_{st.session_state.upload_key}', on_change=invalidate)
    if files:
        st.caption(f"{len(files)} files selected · {sum(f.size for f in files)/1048576:.2f} MB")
        if len({f.name for f in files}) != len(files):
            st.warning("Repeated file names detected. All selected files will be included.")
    name = st.text_input("Output file name", value="Merged_Data.xlsx")
    try:
        filename = output_name(name)
    except ValueError as exc:
        st.warning(str(exc))
        filename = None
    left, right = st.columns(2)
    start = left.button("Merge files", type="primary", disabled=not files or not filename, use_container_width=True)
    right.button("Clear files", on_click=clear, disabled=not files, use_container_width=True)
    if start:
        invalidate()
        progress = st.progress(0, text="Reading files…")
        try:
            st.session_state.merged_result = merge(files, lambda n, msg: progress.progress(n, text=msg))
        except Exception as exc:
            st.error(f"Merge failed. No partial file was saved. {exc}")
        finally:
            progress.empty()
    if "merged_result" in st.session_state:
        data, stats, count, layout, preview = st.session_state.merged_result
        used = sum(n > 0 for _, n, _, _ in stats)
        st.success(f"Merged {used} of {len(stats)} files · {count:,} rows · {len(layout):,} columns")
        if filename:
            st.download_button("Download Excel", data, file_name=filename, mime=MIME, type="primary")
        st.dataframe(pd.DataFrame(stats, columns=["File", "Rows", "Input columns", "Status"]), hide_index=True)
        with st.expander("Preview first 20 rows"):
            st.dataframe(pd.DataFrame(preview, columns=[str(c) for c in layout]), hide_index=True)


if __name__ == "__main__":
    main()
