import argparse
import csv
import io
import json
from pathlib import Path
from zipfile import BadZipFile, ZipFile

import pandas as pd
from openpyxl.utils.exceptions import InvalidFileException


def load_file(path: Path) -> pd.DataFrame:
    """读取 Excel 或 CSV 文件。"""

    return read_data(path, path.suffix.lower())


def check_cell_budget(rows, cell_limit):
    """Estimate the rectangular table size before building a DataFrame."""
    width = 0
    height = 0
    for row in rows:
        height += 1
        width = max(width, len(row))
        if height * width > cell_limit:
            raise ValueError(
                "This file exceeds the remaining batch cell limit. "
                "Split the table or process it in a separate batch."
            )


def read_data(source, suffix, *, cell_limit=None, expanded_xlsx_limit=None):
    if suffix == ".xlsx":
        if expanded_xlsx_limit is not None:
            with ZipFile(source) as archive:
                if sum(entry.file_size for entry in archive.infolist()) > expanded_xlsx_limit:
                    raise ValueError(
                        "The XLSX expands beyond the workbook size limit. Split the workbook."
                    )
            source.seek(0)
        with pd.ExcelFile(source, engine="openpyxl") as excel:
            sheet = excel.book.worksheets[0]
            if cell_limit is not None:
                # Read actual rows instead of trusting the XLSX dimension metadata.
                sheet.reset_dimensions()
                check_cell_budget(sheet.iter_rows(values_only=True), cell_limit)
            data = pd.read_excel(excel, dtype=str, keep_default_na=False)
            if len(data.columns) == 0:
                raise ValueError("The first worksheet is empty. Add a header row and try again.")
            for row_index, row in enumerate(excel.book.worksheets[0].iter_rows(min_row=2)):
                if row_index >= len(data):
                    break
                for column_index, cell in enumerate(row[:len(data.columns)]):
                    value, mask = cell.value, getattr(cell, "number_format", None)
                    if type(value) is int and value >= 0 and mask and set(mask) == {"0"}:
                        data.iat[row_index, column_index] = str(value).zfill(len(mask))
            return data

    if suffix == ".csv":
        for encoding in ("utf-8-sig", "gb18030"):
            try:
                if hasattr(source, "seek"):
                    source.seek(0)
                if cell_limit is not None:
                    text = io.TextIOWrapper(source, encoding=encoding, newline="")
                    try:
                        check_cell_budget(csv.reader(text), cell_limit)
                    except csv.Error as error:
                        raise ValueError("Could not check CSV size. Check quoting and field lengths.") from error
                    finally:
                        text.detach()
                    source.seek(0)
                return pd.read_csv(
                    source,
                    dtype=str,
                    keep_default_na=False,
                    encoding=encoding
                )
            except UnicodeDecodeError:
                continue

        raise ValueError("Could not decode the CSV. Save it as UTF-8 and try again.")

    raise ValueError("Only CSV and XLSX files are supported.")

def clean_data(df: pd.DataFrame, *, trim_spaces=True, remove_duplicates=True):
    """清理空格并删除重复数据。"""

    original_rows = len(df)

    cleaned = df.copy()

    if trim_spaces:
        cleaned.columns = [str(column).strip() for column in cleaned.columns]
        if not cleaned.columns.is_unique:
            raise ValueError("Trimming would create duplicate column names. Rename the headers or turn off trimming.")

        for column in cleaned.columns:
            cleaned[column] = cleaned[column].map(
                lambda value: value.strip() if isinstance(value, str) else value
            )

    if remove_duplicates:
        cleaned = cleaned.drop_duplicates().reset_index(drop=True)

    report = {
        "original_rows": original_rows,
        "cleaned_rows": len(cleaned),
        "duplicates_removed": original_rows - len(cleaned)
    }

    return cleaned, report

def write_excel(data, destination):
    """Export strings as text, including values that begin with an equals sign."""
    with pd.ExcelWriter(destination, engine="openpyxl") as writer:
        data.to_excel(writer, index=False)
        for row in writer.book.worksheets[0].iter_rows():
            for cell in row:
                if cell.data_type in ("f", "e"):
                    cell.data_type = "s"


def main():
    parser = argparse.ArgumentParser(
        description="SheetClean - Excel/CSV Data Cleaner"
    )

    parser.add_argument(
        "input",
        help="输入文件路径"
    )

    args = parser.parse_args()
    source = Path(args.input)

    if not source.is_file():
        parser.error("输入文件不存在")

    if source.suffix.lower() not in (".csv", ".xlsx"):
        parser.error("仅支持 CSV 和 XLSX 文件")

    output_dir = source.parent / "sheetclean_output"
    output_dir.mkdir(exist_ok=True)

    try:
        df = load_file(source)
        cleaned, report = clean_data(df)

        output_file = output_dir / f"{source.stem}_cleaned.xlsx"
        report_file = output_dir / f"{source.stem}_report.json"

        if output_file.exists() or report_file.exists():
            raise FileExistsError(
                "输出文件已存在，请先备份或移走旧结果"
            )

        write_excel(cleaned, output_file)

        report_file.write_text(
            json.dumps(
                report,
                indent=2,
                ensure_ascii=False
            ),
            encoding="utf-8"
        )

        print("\n清理完成！")
        print(f"原始行数：{report['original_rows']}")
        print(f"清理后行数：{report['cleaned_rows']}")
        print(f"删除重复行：{report['duplicates_removed']}")
        print(f"Excel 文件：{output_file}")
        print(f"处理报告：{report_file}")

    except (OSError, ValueError, BadZipFile, InvalidFileException) as error:
        print(f"处理失败：{error}")
        raise SystemExit(1)


if __name__ == "__main__":
    main()

