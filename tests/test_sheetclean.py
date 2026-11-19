import codecs
import csv
import io
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

import pandas as pd
from openpyxl import Workbook, load_workbook
from streamlit.runtime.media_file_manager import MediaFileManager
from streamlit.testing.v1 import AppTest

from sheetclean import clean_data, read_data

ROOT = Path(__file__).resolve().parents[1]
CSV = b"id,name\n001, Alice \n001,Alice\n002,=1+1\n"


def clean_and_capture_downloads(ui):
    downloads = {}
    original_add = MediaFileManager.add

    def capture(manager, data, mimetype, coordinates, file_name=None, **kwargs):
        if file_name:
            downloads[file_name] = data
        return original_add(manager, data, mimetype, coordinates, file_name, **kwargs)

    with patch.object(MediaFileManager, "add", capture):
        ui.button[0].click().run()
    return downloads


class SheetCleanTests(unittest.TestCase):
    def test_batch_summary_matches_each_file(self):
        for successes, failures in ((2, 0), (1, 1), (0, 2)):
            with self.subTest(successes=successes, failures=failures):
                ui = AppTest.from_file(str(ROOT / "app.py"), default_timeout=20).run()
                expected = []
                for index in range(successes):
                    name = f"good{index}.csv"
                    ui.file_uploader[0].upload(name, CSV, "text/csv")
                    expected.append({"File": name, "Status": "Successful"})
                for index in range(failures):
                    name = f"bad{index}.xlsx"
                    ui.file_uploader[0].upload(name, b"broken")
                    expected.append({"File": name, "Status": "Failed"})
                ui.run()
                ui.button[0].click().run()
                self.assertFalse(ui.exception)
                self.assertIn(f"Total files: 2 · Successful: {successes} · Failed: {failures}",
                              [item.value for item in ui.markdown])
                self.assertEqual(ui.table[0].value.to_dict("records"), expected)
                ui.checkbox[0].uncheck().run()
                self.assertFalse(ui.table)

    def test_cleaning_options(self):
        source = read_data(io.BytesIO(CSV), ".csv")
        for trim in (False, True):
            for dedupe in (False, True):
                with self.subTest(trim=trim, dedupe=dedupe):
                    result, report = clean_data(source, trim_spaces=trim, remove_duplicates=dedupe)
                    self.assertEqual(result.iloc[0, 1], "Alice" if trim else " Alice ")
                    self.assertEqual(report["cleaned_rows"], 2 if trim and dedupe else 3)

    def test_encoding(self):
        data = read_data(io.BytesIO("id,name\n001,张三\n".encode("gb18030")), ".csv")
        self.assertEqual(data.iloc[0].tolist(), ["001", "张三"])
        with self.assertRaisesRegex(ValueError, "UTF-8"):
            read_data(io.BytesIO(b"id\n\xff\n"), ".csv")

    def test_empty_csv_and_header_only(self):
        with self.assertRaises(pd.errors.EmptyDataError):
            read_data(io.BytesIO(b""), ".csv")
        self.assertTrue(read_data(io.BytesIO(b"id,name\n"), ".csv").empty)

    def test_trim_collision(self):
        data = read_data(io.BytesIO(b"id, id\n001,002\n"), ".csv")
        with self.assertRaisesRegex(ValueError, "duplicate column names"):
            clean_data(data)
        self.assertEqual(clean_data(data, trim_spaces=False)[0].columns.tolist(), ["id", " id"])

    def test_excel_padding_and_empty_sheet(self):
        book = Workbook()
        stream = io.BytesIO()
        book.save(stream)
        stream.seek(0)
        with self.assertRaisesRegex(ValueError, "worksheet is empty"):
            read_data(stream, ".xlsx")
        book.active.append(["text", "formatted"])
        book.active.append(["001", 7])
        book.active["B2"].number_format = "00000"
        stream = io.BytesIO()
        book.save(stream)
        stream.seek(0)
        self.assertEqual(read_data(stream, ".xlsx").iloc[0].tolist(), ["001", "00007"])

    def test_mixed_upload_and_downloads(self):
        ui = AppTest.from_file(str(ROOT / "app.py"), default_timeout=20).run()
        ui.file_uploader[0].upload("bad.xlsx", b"test").upload(
            "customers.csv", CSV, "text/csv"
        ).upload("CUSTOMERS.csv", CSV, "text/csv").run()
        downloads = clean_and_capture_downloads(ui)
        self.assertFalse(ui.exception)
        self.assertEqual(len(ui.error), 1)
        self.assertIn("bad.xlsx: Could not open", ui.error[0].value)
        self.assertEqual(len(ui.get("download_button")), 7)
        self.assertIn("Processed 2 of 3 files", ui.warning[0].value)
        self.assertEqual([tab.label for tab in ui.tabs[:2]], ["Before cleaning", "After cleaning"])
        self.assertEqual(ui.dataframe[0].value.iloc[0, 1], " Alice ")
        self.assertEqual(ui.dataframe[1].value.iloc[0, 1], "Alice")
        with ZipFile(io.BytesIO(downloads.pop("sheetclean_results.zip"))) as archive:
            self.assertEqual(set(archive.namelist()), {
                "customers_cleaned.xlsx", "customers_report.json",
                "CUSTOMERS_2_cleaned.xlsx", "CUSTOMERS_2_report.json",
                "customers_cleaned.csv", "CUSTOMERS_2_cleaned.csv",
            })
            self.assertEqual(len(archive.namelist()), 6)
            self.assertEqual(len(downloads), 6)
            for name, data in downloads.items():
                self.assertEqual(archive.read(name), data.encode() if isinstance(data, str) else data)
            report = json.loads(archive.read("customers_report.json"))
            self.assertEqual(report, dict(original_rows=3, cleaned_rows=2, duplicates_removed=1))
            sheet = load_workbook(io.BytesIO(archive.read("customers_cleaned.xlsx"))).active
            self.assertEqual(sheet["A2"].value, "001")
            self.assertEqual(sheet["B3"].value, "=1+1")
            self.assertEqual(sheet["B3"].data_type, "s")

    def test_full_csv_preserves_text_and_matches_zip(self):
        rows = [
            ["id", "value"], ["001", "=1+1"], ["002", '中文, "quoted"'],
            ["003", "first\nlast"], ["004", "first\r\nlast"], ["005", "first\rlast"],
        ]
        source = io.StringIO(newline="")
        csv.writer(source).writerows(rows + [rows[-1]])
        book = Workbook()
        book.active.append(["id", "value"])
        book.active.append(["009", "工作表"])
        workbook = io.BytesIO()
        book.save(workbook)
        ui = AppTest.from_file(str(ROOT / "app.py"), default_timeout=20).run()
        ui.file_uploader[0].upload("names.csv", source.getvalue().encode(), "text/csv").upload(
            "NAMES.xlsx", workbook.getvalue()
        ).upload("empty.csv", b"", "text/csv").run()
        downloads = clean_and_capture_downloads(ui)
        self.assertFalse(ui.exception)
        self.assertIn("Processed 2 of 3 files", ui.warning[0].value)
        self.assertIn("empty.csv", ui.error[0].value)
        with ZipFile(io.BytesIO(downloads["sheetclean_results.zip"])) as archive:
            for filename, expected in (("names_cleaned.csv", rows),
                                       ("NAMES_2_cleaned.csv", [["id", "value"], ["009", "工作表"]])):
                data = downloads[filename]
                self.assertEqual(archive.read(filename), data)
                self.assertTrue(data.startswith(codecs.BOM_UTF8))
                text = data.decode("utf-8-sig")
                self.assertEqual(text.splitlines(keepends=True)[0], '"id","value"\n')
                self.assertEqual(list(csv.reader(io.StringIO(text, newline=""))), expected)
            self.assertFalse(any(name.startswith("empty") for name in archive.namelist()))

    def test_two_large_csv_downloads_are_complete(self):
        ui = AppTest.from_file(str(ROOT / "app.py"), default_timeout=120).run()
        for label in ("first", "second"):
            records = "".join(f"{i:06},{label}\n" for i in range(60000))
            ui.file_uploader[0].upload(f"{label}.csv", ("id,label\n" + records).encode(), "text/csv")
        ui.run()
        downloads = clean_and_capture_downloads(ui)
        self.assertFalse(ui.exception)
        self.assertIn("Processed 2 of 2 files", ui.success[0].value)
        self.assertEqual([len(frame.value) for frame in ui.dataframe], [100] * 4)
        with ZipFile(io.BytesIO(downloads["sheetclean_results.zip"])) as archive:
            for label in ("first", "second"):
                name = f"{label}_cleaned.csv"
                data = downloads[name]
                self.assertEqual(archive.read(name), data)
                reader = csv.reader(io.StringIO(data.decode("utf-8-sig"), newline=""))
                self.assertEqual(next(reader), ["id", "label"])
                for index in range(60000):
                    self.assertEqual(next(reader), [f"{index:06}", label])
                self.assertIsNone(next(reader, None))

    def test_cli_refuses_to_overwrite(self):
        with tempfile.TemporaryDirectory() as temporary:
            source = Path(temporary) / "input.csv"
            source.write_bytes(CSV)
            command = [sys.executable, str(ROOT / "sheetclean.py"), str(source)]
            subprocess.run(command, check=True, capture_output=True)
            outputs = {path: path.read_bytes() for path in source.parent.glob("sheetclean_output/*")}
            self.assertEqual(len(outputs), 2)
            result = subprocess.run(command, capture_output=True)
            self.assertEqual(result.returncode, 1)
            for path, data in outputs.items():
                self.assertEqual(path.read_bytes(), data)
            self.assertEqual(source.read_bytes(), CSV)


    def test_cell_budget_boundaries(self):
        csv_data = b'id,name\n001,"first\nlast"\n'
        self.assertEqual(read_data(io.BytesIO(csv_data), ".csv", cell_limit=4).shape, (1, 2))
        with self.assertRaisesRegex(ValueError, "batch cell limit"):
            read_data(io.BytesIO(csv_data), ".csv", cell_limit=3)

        book = Workbook()
        book.active.append(["id", "name"])
        book.active.append(["001", "Alice"])
        stream = io.BytesIO()
        book.save(stream)
        payload = stream.getvalue()
        with ZipFile(io.BytesIO(payload)) as archive:
            expanded = sum(entry.file_size for entry in archive.infolist())
        for budget, expanded_budget, message in (
            (3, expanded, "batch cell limit"),
            (4, expanded - 1, "workbook size limit"),
        ):
            with self.assertRaisesRegex(ValueError, message):
                read_data(io.BytesIO(payload), ".xlsx",
                          cell_limit=budget, expanded_xlsx_limit=expanded_budget)
        data = read_data(io.BytesIO(payload), ".xlsx",
                         cell_limit=4, expanded_xlsx_limit=expanded)
        self.assertEqual(data.iloc[0].tolist(), ["001", "Alice"])

    def test_batch_limits_keep_successful_downloads(self):
        from types import SimpleNamespace
        import app

        def upload(name, payload):
            return SimpleNamespace(name=name, getvalue=lambda: payload)

        # Small artificial units exercise exact boundaries through the normal batch handler.
        for batch_bytes, cell_limit, message in (
            (12, 6, "batch limit"),
            (24, 4, "batch cell limit"),
        ):
            with self.subTest(batch_bytes=batch_bytes, cell_limit=cell_limit):
                with patch.multiple(app, MIB=1, MAX_FILE_MIB=8,
                                    MAX_BATCH_MIB=batch_bytes, MAX_BATCH_CELLS=cell_limit):
                    results, errors = app.process_batch([
                        upload("oversized.csv", b"id\n123456\n"),
                        upload("first.csv", b"id\n001\n "),
                        upload("second.csv", b"id\n002\n "),
                        upload("short.csv", b"id\n"),
                    ], trim_spaces=True, remove_duplicates=True)
                self.assertEqual([row[0] for row in results], ["first.csv", "short.csv"])
                self.assertEqual([name for name, _ in errors], ["oversized.csv", "second.csv"])
                self.assertIn("exceeds 8 MiB", errors[0][1])
                self.assertIn(message, errors[1][1])
                with ZipFile(io.BytesIO(app.make_zip(results))) as archive:
                    self.assertEqual(set(archive.namelist()), {
                        "first_cleaned.xlsx", "first_report.json",
                        "short_cleaned.xlsx", "short_report.json",
                        "first_cleaned.csv", "short_cleaned.csv",
                    })


    def test_preview_is_bounded_and_option_change_clears_results(self):
        ui = AppTest.from_file(str(ROOT / "app.py"), default_timeout=20).run()
        self.assertTrue(ui.button[0].disabled)
        data = ("id,name\n" + "".join(f"{i:04},Name {i}\n" for i in range(105))).encode()
        ui.file_uploader[0].upload("sample.csv", data, "text/csv").run()
        ui.button[0].click().run()
        self.assertFalse(ui.exception)
        self.assertIn("Processed 1 of 1 files", ui.success[0].value)
        self.assertEqual([len(frame.value) for frame in ui.dataframe], [100, 100])
        self.assertEqual(ui.metric[1].value, "105")
        ui.checkbox[0].uncheck().run()
        self.assertFalse(ui.get("download_button"))
        self.assertFalse(ui.dataframe)

    def test_failed_batch_has_no_downloads(self):
        ui = AppTest.from_file(str(ROOT / "app.py"), default_timeout=20).run()
        ui.file_uploader[0].upload("broken.xlsx", b"test").run()
        ui.button[0].click().run()
        self.assertFalse(ui.exception)
        self.assertIn("Processed 0 of 1 files", ui.error[0].value)
        self.assertIn("broken.xlsx", ui.error[1].value)
        self.assertFalse(ui.get("download_button"))
