import csv
import io
import json
from pathlib import PureWindowsPath
from zipfile import BadZipFile, ZIP_DEFLATED, ZipFile

import pandas as pd
import streamlit as st
from openpyxl.utils.exceptions import InvalidFileException

from sheetclean import clean_data, read_data, write_excel


MIB = 1024 * 1024
MAX_FILE_MIB = 16
MAX_BATCH_MIB = 32
MAX_BATCH_CELLS = 1_100_000
MAX_EXPANDED_XLSX_MIB = 64
PREVIEW_ROWS = 100


def process_batch(files, *, trim_spaces, remove_duplicates, on_file=None):
    results = []
    errors = []
    used_names = set()
    remaining_bytes = MAX_BATCH_MIB * MIB
    remaining_cells = MAX_BATCH_CELLS
    for index, uploaded in enumerate(files):
        name = PureWindowsPath(uploaded.name)
        if on_file is not None:
            on_file(index, name.name)
        try:
            payload = uploaded.getvalue()
            if len(payload) > MAX_FILE_MIB * MIB:
                raise ValueError(f"The file exceeds {MAX_FILE_MIB} MiB. Split it and try again.")
            if len(payload) > remaining_bytes:
                raise ValueError(
                    f"This file would exceed the {MAX_BATCH_MIB} MiB batch limit. "
                    "Upload it in a separate batch."
                )
            original = read_data(
                io.BytesIO(payload),
                name.suffix.lower(),
                cell_limit=remaining_cells,
                expanded_xlsx_limit=MAX_EXPANDED_XLSX_MIB * MIB,
            )
            cells = (len(original) + 1) * len(original.columns)
            if cells > remaining_cells:
                raise ValueError("This file exceeds the remaining batch cell limit. Split the batch.")
            cleaned, report = clean_data(
                original, trim_spaces=trim_spaces, remove_duplicates=remove_duplicates
            )
            output = io.BytesIO()
            write_excel(cleaned, output)
            csv_output = io.BytesIO()
            # Quote every field so even a lone carriage return survives an LF-delimited export.
            cleaned.to_csv(csv_output, index=False, encoding="utf-8-sig",
                           lineterminator="\n", quoting=csv.QUOTE_ALL)
        except pd.errors.EmptyDataError:
            errors.append((name.name, "The CSV is empty. Add a header row and try again."))
        except pd.errors.ParserError:
            errors.append((name.name, "Could not read the CSV. Check delimiters, quotes, and column counts."))
        except (BadZipFile, InvalidFileException):
            errors.append((name.name, "Could not open the XLSX file. Open it in Excel and save a new .xlsx copy."))
        except ValueError as error:
            errors.append((name.name, str(error)))
        except Exception:
            errors.append((name.name, "Processing failed. Check the file or save a new copy and upload it again."))
        else:
            remaining_bytes -= len(payload)
            remaining_cells -= cells
            stem = name.stem or "sheet"
            unique = stem
            number = 2
            while unique.casefold() in used_names:
                unique = f"{stem}_{number}"
                number += 1
            used_names.add(unique.casefold())
            results.append((
                name.name, unique, cleaned.head(PREVIEW_ROWS).copy(), report,
                output.getvalue(), original.head(PREVIEW_ROWS).copy(), csv_output.getvalue(),
            ))
    return results, errors


def make_zip(results):
    output = io.BytesIO()
    with ZipFile(output, "w", compression=ZIP_DEFLATED) as archive:
        for _, stem, _, report, excel, _, full_csv in results:
            archive.writestr(f"{stem}_cleaned.xlsx", excel)
            archive.writestr(f"{stem}_cleaned.csv", full_csv)
            archive.writestr(f"{stem}_report.json", report_json(report))
    return output.getvalue()


def report_json(report):
    return json.dumps(report, indent=2, ensure_ascii=False)


def clear_results():
    st.session_state.pop("batch_results", None)


def show_preview(label, preview, total_rows):
    st.write(f"{label} · Showing {len(preview):,} of {total_rows:,} rows")
    st.dataframe(preview, hide_index=True, width="stretch")


st.set_page_config(page_title="SheetClean", page_icon="📊", layout="wide")
st.title("📊 SheetClean")
st.caption("V0.6 · Clean CSV and Excel files on this computer.")
st.subheader("1. Choose files")

files = st.file_uploader(
    "Upload one or more CSV or XLSX files",
    type=["csv", "xlsx"],
    accept_multiple_files=True,
    max_upload_size=MAX_FILE_MIB,
    help=(
        f"Up to {MAX_FILE_MIB} MiB per file, {MAX_BATCH_MIB} MiB and "
        f"{MAX_BATCH_CELLS:,} cells per batch (including headers). "
        f"XLSX files may expand to at most {MAX_EXPANDED_XLSX_MIB} MiB."
    ),
    on_change=clear_results,
)
st.caption(
    "Drag files here or browse. XLSX processing uses the first worksheet. "
    "Your original files stay unchanged."
)
if files:
    st.caption(f"{len(files):,} selected · {sum(file.size for file in files) / MIB:.2f} MiB")

st.subheader("2. Choose cleaning options")
trim_spaces = st.checkbox("Trim spaces from headers and cells", value=True, on_change=clear_results)
remove_duplicates = st.checkbox("Remove identical rows", value=True, on_change=clear_results)

if st.button("Clean files", type="primary", disabled=not files):
    clear_results()
    progress = st.progress(0, text="Preparing files…")

    def show_progress(index, name):
        progress.progress(index / len(files), text=f"Processing {index + 1} of {len(files)}: {name}")

    results, errors = process_batch(
        files, trim_spaces=trim_spaces, remove_duplicates=remove_duplicates,
        on_file=show_progress,
    )
    archive = None
    if results:
        progress.progress(1.0, text="Preparing downloads…")
        archive = make_zip(results)
    st.session_state.batch_results = results, errors, archive
    progress.empty()

if "batch_results" in st.session_state:
    results, errors, archive = st.session_state.batch_results
    st.subheader("3. Review and download")
    st.markdown("#### Batch summary")
    st.write(f"Total files: {len(results) + len(errors)} · Successful: {len(results)} · Failed: {len(errors)}")
    status_rows = [{"File": result[0], "Status": "Successful"} for result in results]
    status_rows.extend({"File": name, "Status": "Failed"} for name, _ in errors)
    st.table(pd.DataFrame(status_rows, columns=["File", "Status"]), hide_index=True)
    summary = f"Processed {len(results):,} of {len(results) + len(errors):,} files."
    if errors:
        if results:
            st.warning(summary + f" {len(errors):,} failed. Downloads include successful files only.")
        else:
            st.error(summary + " Review the errors below and try again.")
        for name, message in errors:
            st.error(f"{name}: {message}")
    else:
        st.success(summary + " Your downloads are ready.")

    if archive is not None:
        st.download_button(
            "Download all results (ZIP)", archive, "sheetclean_results.zip",
            "application/zip", type="primary", on_click="ignore",
        )
        st.caption("The ZIP contains the full CSV, Excel file, and JSON report for each successful file.")

    for index, (name, stem, cleaned, report, excel, original, full_csv) in enumerate(results):
        st.subheader(name)
        before, after, duplicates = st.columns(3)
        before.metric("Original rows", report["original_rows"])
        after.metric("Cleaned rows", report["cleaned_rows"])
        duplicates.metric("Duplicates removed", report["duplicates_removed"])
        with st.expander("Preview before and after"):
            st.caption(f"The CSV download in each preview contains up to {PREVIEW_ROWS} data rows.")
            before_tab, after_tab = st.tabs(["Before cleaning", "After cleaning"])
            with before_tab:
                show_preview("Original data", original, report["original_rows"])
            with after_tab:
                show_preview("Cleaned data", cleaned, report["cleaned_rows"])
        csv_column, excel_column, report_column = st.columns(3)
        with csv_column:
            st.download_button(
                "Download full CSV (.csv)", full_csv, f"{stem}_cleaned.csv",
                "text/csv", key=f"csv_{index}", on_click="ignore",
            )
        with excel_column:
            st.download_button(
                "Download Excel (.xlsx)", excel, f"{stem}_cleaned.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"excel_{index}", on_click="ignore",
            )
        with report_column:
            st.download_button(
                "Download report (.json)", report_json(report), f"{stem}_report.json",
                "application/json", key=f"report_{index}", on_click="ignore",
            )
