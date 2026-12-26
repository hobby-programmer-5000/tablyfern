"""Regression tests for the six defects fixed after the 0.2.0 review, and for later ones."""

import gc
import json
import os
import subprocess
import threading
import time
import unittest
from pathlib import Path
from shutil import rmtree
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch
from xml.etree import ElementTree
from zipfile import ZipFile

from converter import (
    EDITOR_THRESHOLD,
    Cancelled,
    ConversionError,
    DiskRows,
    JsonNumber,
    cancellation,
    exceeds_editor_limit,
    parse_table,
    read_table_file,
)
from exporters import SCRATCH_LOCK, ExportPermissionError, save_table, save_workbook
from test_converter import scratch_folder

ODF = "urn:oasis:names:tc:opendocument:xmlns:"
TABLE = f"{{{ODF}table:1.0}}"


def _disk_table(rows: int = 40):
    source = "\n".join(json.dumps({"id": index, "name": f"이름{index}"}) for index in range(rows)) + "\n"
    with patch("converter.EDITOR_THRESHOLD", 0):
        table = parse_table(source, "jsonl")
    assert isinstance(table.rows, DiskRows)
    return table


class EditorThresholdTests(TestCase):
    def test_threshold_counts_utf8_bytes_not_characters(self):
        korean = "가" * (EDITOR_THRESHOLD // 3 + 1)  # ~3.5 M characters, just over 10 MiB in UTF-8
        self.assertLess(len(korean), EDITOR_THRESHOLD)
        self.assertTrue(exceeds_editor_limit(korean))
        self.assertFalse(exceeds_editor_limit("a" * EDITOR_THRESHOLD))
        self.assertTrue(exceeds_editor_limit("a" * (EDITOR_THRESHOLD + 1)))
        self.assertTrue(exceeds_editor_limit("😀" * 3, limit=11))
        self.assertFalse(exceeds_editor_limit("😀" * 3, limit=12))
        self.assertFalse(exceeds_editor_limit("\ud800", limit=3))  # lone surrogates do not raise

    def test_pasted_multibyte_text_over_limit_is_spooled_to_disk(self):
        record = '{"t":"' + "가" * 40 + '"}'
        self.assertLess(len(record), 150)
        with patch("converter.exceeds_editor_limit", lambda source: len(source.encode()) > 100):
            table = parse_table(record)
        self.assertIsInstance(table.rows, DiskRows)
        self.assertEqual(list(table.rows), [{0: "가" * 40}])
        table.close()


class DiskRowsTests(TestCase):
    def test_interleaved_and_nested_iterations_keep_their_own_position(self):
        table = _disk_table()
        rows = table.rows
        first, second = iter(rows), iter(rows)
        self.assertEqual(next(first)[0], 0.0)
        self.assertEqual(next(first)[0], 1.0)
        self.assertEqual(next(second)[0], 0.0)
        self.assertEqual(next(first)[0], 2.0)
        self.assertEqual([row[0] for row in second], [float(n) for n in range(1, 40)])
        self.assertEqual([row[0] for row in first], [float(n) for n in range(3, 40)])
        nested = [(outer[0], sum(1 for _ in rows)) for outer in rows]
        self.assertEqual(nested, [(float(n), 40) for n in range(40)])
        table.close()

    def test_parallel_threads_read_complete_rows(self):
        table = _disk_table(2000)
        results, errors = [], []

        def read():
            try:
                results.append([row[1] for row in table.rows])
            except Exception as exc:  # pragma: no cover - reported below
                errors.append(exc)

        threads = [threading.Thread(target=read) for _ in range(6)]
        with patch("converter.READ_CHUNK", 97):
            for thread in threads:
                thread.start()
            for thread in threads:
                thread.join()
        self.assertEqual(errors, [])
        expected = [f"이름{n}" for n in range(2000)]
        self.assertEqual(results, [expected] * 6)
        table.close()

    def test_explicit_close_context_manager_and_collection(self):
        table = _disk_table()
        file = table.rows.file
        with table.rows as rows:
            self.assertFalse(rows.closed)
        self.assertTrue(rows.closed and file.closed)
        table.close()  # idempotent
        with self.assertRaises(ValueError):
            next(iter(rows))
        collected = _disk_table()
        file = collected.rows.file
        del collected
        gc.collect()
        self.assertTrue(file.closed)


class NumberTests(TestCase):
    def test_equal_values_get_the_same_cell_type(self):
        for literal in ("1e16", "1E+16", "1.0e16", "10000000000000000", "10000000000000000.000"):
            with self.subTest(literal=literal):
                self.assertEqual(JsonNumber(literal).to_cell(), 1e16)
        for literal in ("123456789012345e3", "123456789012345000"):
            self.assertEqual(JsonNumber(literal).to_cell(), 1.23456789012345e17)
        self.assertEqual(JsonNumber("0.10000000000000000000").to_cell(), 0.1)
        self.assertEqual(JsonNumber("-0").to_cell(), 0.0)

    def test_values_needing_more_than_15_digits_stay_text(self):
        for literal in (
            "9007199254740993", "1234567890123456e10", "0.1234567890123456",
            "1000000000000000000000000000001",  # would round to 1e30 under Decimal.normalize()
            "1e400", "1e-400",
        ):
            with self.subTest(literal=literal):
                self.assertEqual(JsonNumber(literal).to_cell(), literal)
        self.assertEqual(
            parse_table('[{"a":1e16},{"a":10000000000000000}]').rows,
            [{0: 1e16}, {0: 1e16}],
        )


class SaveErrorTests(TestCase):
    def test_locked_destination_becomes_a_conversion_error_with_os_details(self):
        with scratch_folder() as folder:
            destination = folder / "report.xlsx"
            destination.write_bytes(b"previous version")
            locked = PermissionError(13, "Permission denied", str(destination))
            with patch("exporters.os.replace", side_effect=locked) as replace, patch("exporters.REPLACE_DELAY", 0):
                with self.assertRaises(ConversionError) as raised:
                    save_table(parse_table('{"a":1}'), destination)
            error = raised.exception
            self.assertIsInstance(error, PermissionError)
            self.assertIsInstance(error, ExportPermissionError)
            self.assertEqual((error.code, error.details), ("locked", {"name": "report.xlsx"}))
            self.assertEqual((error.errno, error.filename), (13, str(destination)))
            self.assertIs(error.__cause__, locked)
            self.assertGreater(replace.call_count, 1)
            self.assertEqual(destination.read_bytes(), b"previous version")
            self.assertEqual(list(folder.iterdir()), [destination])

    def test_transient_lock_is_retried(self):
        with scratch_folder() as folder:
            destination = folder / "report.csv"
            calls = []
            real_replace = os.replace

            def flaky(source, target):
                calls.append(source)
                if len(calls) < 3:
                    raise PermissionError(13, "Permission denied")
                real_replace(source, target)

            with patch("exporters.os.replace", flaky), patch("exporters.REPLACE_DELAY", 0):
                save_table(parse_table('{"a":1}'), destination)
            self.assertEqual(len(calls), 3)
            self.assertTrue(destination.read_bytes().startswith(b"\xef\xbb\xbf"))
            self.assertEqual(list(folder.iterdir()), [destination])

    @unittest.skipUnless(os.name == "nt", "Windows share modes")
    def test_file_open_without_sharing_like_excel(self):
        import ctypes
        from ctypes import wintypes

        create = ctypes.windll.kernel32.CreateFileW
        create.restype = wintypes.HANDLE
        close = ctypes.windll.kernel32.CloseHandle
        with scratch_folder() as folder:
            destination = folder / "open-in-excel.xlsx"
            destination.write_bytes(b"previous version")
            handle = create(str(destination), 0x80000000, 0, None, 3, 0x80, None)  # GENERIC_READ, no sharing
            self.assertNotEqual(handle, wintypes.HANDLE(-1).value)
            try:
                with patch("exporters.REPLACE_DELAY", 0), self.assertRaises(ExportPermissionError) as raised:
                    save_table(parse_table('{"a":1}'), destination)
            finally:
                close(handle)
            self.assertEqual(raised.exception.code, "locked")
            self.assertEqual(destination.read_bytes(), b"previous version")
            self.assertEqual(list(folder.iterdir()), [destination])

    def test_other_os_errors_are_reported_as_save_errors(self):
        with scratch_folder() as folder:
            destination = folder / "full.ods"
            with patch("exporters._write_ods", side_effect=OSError(28, "No space left on device")):
                with self.assertRaises(ConversionError) as raised:
                    save_table(parse_table('{"a":1}'), destination)
            self.assertEqual(raised.exception.code, "save")
            self.assertIsInstance(raised.exception, OSError)
            self.assertEqual(raised.exception.errno, 28)
            self.assertEqual(list(folder.iterdir()), [])


class CancellationTests(TestCase):
    def test_cancelled_save_keeps_destination_and_leaves_no_files(self):
        table = _disk_table(500)
        for extension in (".xlsx", ".xltm", ".ods", ".csv"):
            with self.subTest(extension=extension), scratch_folder() as folder:
                destination = folder / ("sample" + extension)
                destination.write_bytes(b"previous version")
                event = threading.Event()
                event.set()
                with cancellation(event), self.assertRaises(Cancelled):
                    save_table(table, destination)
                self.assertEqual(destination.read_bytes(), b"previous version")
                self.assertEqual(list(folder.iterdir()), [destination])
        table.close()

    def test_cancelled_large_read_stops(self):
        with scratch_folder() as folder:
            path = folder / "big.jsonl"
            path.write_text('{"a":1}\n' * 1000, encoding="utf-8")
            event = threading.Event()
            event.set()
            with cancellation(event), self.assertRaises(Cancelled):
                read_table_file(path, editor_limit=0)
            _, table = read_table_file(path, editor_limit=0)  # outside the block nothing is cancelled
            self.assertEqual(len(table.rows), 1000)
            table.close()

    def test_scratch_left_by_a_killed_export_is_removed_by_the_next_one(self):
        with scratch_folder() as folder:
            orphan = folder / ".tablyfern-dead.partial"
            orphan.mkdir()
            (orphan / SCRATCH_LOCK).write_bytes(b"")
            (orphan / "output.xlsx").write_bytes(b"x" * 100)
            (orphan / "tmpabc").write_bytes(b"xlsxwriter scratch")
            unrelated = folder / "keep.partial"
            unrelated.mkdir()
            destination = folder / "out.ods"
            if os.name != "nt":
                old = time.time() - 7 * 3600
                os.utime(orphan, (old, old))
            save_workbook({"A": parse_table('{"a":1}')}, destination)
            self.assertEqual(sorted(p.name for p in folder.iterdir()), ["keep.partial", "out.ods"])
            unrelated.rmdir()

    @unittest.skipUnless(os.name == "nt", "open files cannot be deleted on Windows")
    def test_scratch_of_a_running_export_is_not_removed(self):
        with scratch_folder() as folder:
            live = folder / ".tablyfern-live.partial"
            live.mkdir()
            with (live / SCRATCH_LOCK).open("wb"):
                save_table(parse_table('{"a":1}'), folder / "out.csv")
                self.assertTrue(live.is_dir())
            (live / SCRATCH_LOCK).unlink()
            live.rmdir()


class OdsTests(TestCase):
    def test_rows_are_padded_to_the_full_width(self):
        table = parse_table('[{"a":1,"b":2,"c":3,"d":4},{"a":1},{"b":2},{},{"d":4}]')
        with scratch_folder() as folder:
            destination = folder / "sparse.ods"
            save_table(table, destination)
            with ZipFile(destination) as archive:
                content = ElementTree.fromstring(archive.read("content.xml"))
        sheet = content.find(f".//{TABLE}table")
        columns = sheet.findall(f"{TABLE}table-column")
        self.assertEqual(sum(int(c.get(f"{TABLE}number-columns-repeated", "1")) for c in columns), 4)
        self.assertEqual(list(sheet)[0].tag, f"{TABLE}table-column")
        widths = [
            sum(int(cell.get(f"{TABLE}number-columns-repeated", "1")) for cell in row)
            for row in sheet.findall(f"{TABLE}table-row")
        ]
        self.assertEqual(widths, [4] * 6)


class ExportedTextTests(TestCase):
    def delimited(self, source, extension=".csv"):
        import csv

        with scratch_folder() as folder:
            destination = folder / ("sample" + extension)
            save_table(parse_table(source), destination)
            with destination.open(encoding="utf-8-sig", newline="") as stream:
                return list(csv.reader(stream, delimiter="," if extension == ".csv" else "\t"))

    def test_long_whole_numbers_keep_their_digits_in_delimited_text(self):
        numbers = (
            "1700000000123", "1700000000123456", "1700000000123450", "-1700000000123450",
            "123456789012345000", "1000000000000000", "340282366920938000000000000000000000000",
        )
        for extension in (".csv", ".tsv"):
            rows = self.delimited("[" + ",".join(numbers) + "]", extension)
            self.assertEqual([row[0] for row in rows[1:]], list(numbers))
        rows = self.delimited("[1.25, 0, 1e16, 1.5e300, 1e-7]")
        self.assertEqual([row[0] for row in rows[1:]], ["1.25", "0", "1" + "0" * 16, "1.5e+300", "1e-07"])

    def test_only_long_negative_numbers_are_exempt_from_formula_protection(self):
        numbers = ("-73.98765", "-73.98765432109876", "-9007199254740993", "-1234567890.12345678e-3")
        rows = self.delimited("[" + ",".join(numbers) + "]")
        self.assertEqual([row[0] for row in rows[1:]], list(numbers))
        formulas = (
            "=1+1", "+1", "-1+1", "-42", "@SUM(1)", "-A1", " -73.98765432109876", "-73.98765432109876\n",
            "-73.98765432109876+cmd|' /C calc'!A0", "-73.98765432109876-A1", "+73.98765432109876",
            "-073.98765432109876", "-٧٣.٩٨٧٦٥٤٣٢١٠٩٨٧٦", "－73.98765432109876", "\t-73.98765432109876",
        )
        rows = self.delimited(json.dumps(formulas))
        self.assertEqual([row[0] for row in rows[1:]], ["'" + formula for formula in formulas])

    def test_text_that_looks_like_rich_text_xml_is_kept(self):
        names = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        texts = ("<r>hello</r>", "<r>Tom & Jerry</r>", "<r></r>", "<r> a\n\x01 </r>", "<r>open", "<p>b</p>")
        expected = [text.replace("\x01", "_x0001_") for text in texts]
        for extension in (".xlsx", ".xlsm"):
            with self.subTest(extension=extension), scratch_folder() as folder:
                destination = folder / ("sample" + extension)
                save_table(parse_table(json.dumps([{"<r>head</r>": text, "next": "after"} for text in texts])), destination)
                with ZipFile(destination) as archive:
                    sheet = ElementTree.fromstring(archive.read("xl/worksheets/sheet1.xml"))
                cells = [
                    ["".join(part.text or "" for part in cell.iterfind(".//s:t", names)) for cell in row]
                    for row in sheet.iterfind(".//s:row", names)
                ]
                self.assertEqual(cells, [["<r>head</r>", "next"], *([text, "after"] for text in expected)])


class PackageFailureTests(TestCase):
    def test_every_format_reports_a_package_over_the_size_limit(self):
        table = parse_table(json.dumps(["a" * 30_000] * 10))
        for extension in (".xlsx", ".xltx", ".ods"):
            with self.subTest(extension=extension), scratch_folder() as folder:
                destination = folder / ("sample" + extension)
                with patch("zipfile.ZIP64_LIMIT", 1_000_000):
                    save_table(table, destination)
                size = destination.stat().st_size
                with patch("zipfile.ZIP64_LIMIT", 200_000), self.assertRaises(ConversionError) as raised:
                    save_table(table, destination)
                self.assertEqual(raised.exception.code, "workbook_size")
                self.assertEqual(destination.stat().st_size, size)
                self.assertEqual(list(folder.iterdir()), [destination])

    def test_full_disk_leaves_no_work_folder(self):
        write = ZipFile.write
        for extension in (".xlsx", ".xlsm"):
            with self.subTest(extension=extension), scratch_folder() as folder:
                parts = []

                def fail_on_third_part(archive, *args, **kwargs):
                    parts.append(args)
                    if len(parts) == 3:
                        raise OSError(28, "No space left on device")
                    return write(archive, *args, **kwargs)

                with patch.object(ZipFile, "write", fail_on_third_part), self.assertRaises(ConversionError) as raised:
                    save_table(parse_table('{"a":1}'), folder / ("sample" + extension))
                left = [path.name for path in folder.iterdir()]
                self.addCleanup(rmtree, folder, ignore_errors=True)  # scratch_folder() removes files only
                self.assertEqual((raised.exception.code, left), ("save", []))


@unittest.skipUnless(os.name == "nt", "Windows permissions")
class PermissionTests(TestCase):
    USERS, GUESTS = "*S-1-5-32-545", "*S-1-5-32-546"

    def icacls(self, *arguments):
        subprocess.run(
            ["icacls", *map(str, arguments)], check=True, capture_output=True, creationflags=subprocess.CREATE_NO_WINDOW,
        )

    def permissions(self, path):
        listing = path.with_suffix(".acl")
        self.icacls(path, "/save", listing)
        text = listing.read_text(encoding="utf-16-le")
        listing.unlink()
        return text.splitlines()[1]

    def test_new_and_replaced_files_inherit_from_the_destination_folder(self):
        with scratch_folder() as folder:
            self.icacls(folder, "/grant", self.USERS + ":(OI)(CI)RX")
            plain = folder / "plain.txt"
            plain.write_text("x")
            expected = self.permissions(plain)
            self.assertIn("(A;ID;0x1200a9;;;BU)", expected)
            for extension in (".xlsx", ".xlsm", ".ods", ".csv"):
                destination = folder / ("report" + extension)
                for state in ("new", "replaced"):
                    with self.subTest(extension=extension, state=state):
                        save_table(parse_table('{"a":1}'), destination)
                        self.assertEqual(self.permissions(destination), expected)

    def test_file_saved_by_an_earlier_version_gets_the_folder_permissions_back(self):
        with scratch_folder() as folder:
            self.icacls(folder, "/grant", self.USERS + ":(OI)(CI)RX")
            destination = folder / "weekly.xlsx"
            with TemporaryDirectory(dir=folder) as private:  # as exports were made up to 0.3.0
                (Path(private) / "output.xlsx").write_bytes(b"previous version")
                os.replace(Path(private) / "output.xlsx", destination)
            save_table(parse_table('{"a":1}'), destination)
            self.assertIn("(A;ID;0x1200a9;;;BU)", self.permissions(destination))

    def test_replaced_file_keeps_its_own_permissions(self):
        with scratch_folder() as folder:
            self.icacls(folder, "/grant", self.USERS + ":(OI)(CI)RX")
            shared, private = folder / "shared.xlsx", folder / "private.xlsx"
            for path in (shared, private):
                path.write_bytes(b"previous version")
            self.icacls(shared, "/grant", self.GUESTS + ":R")
            self.icacls(private, "/inheritance:d")
            self.icacls(private, "/remove", self.USERS)
            before = [self.permissions(path) for path in (shared, private)]
            self.assertIn(";;;BG)", before[0])
            self.assertNotIn(";;;BU)", before[1])
            for path in (shared, private):
                save_table(parse_table('{"a":1}'), path)
                self.assertNotEqual(path.read_bytes(), b"previous version")
            self.assertEqual([self.permissions(path) for path in (shared, private)], before)


class DetectionTests(TestCase):
    def error(self, source, mode="auto"):
        with self.assertRaises(ConversionError) as raised:
            parse_table(source, mode)
        return raised.exception.code, raised.exception.details

    def test_text_after_multi_line_json_is_reported_where_it_is(self):
        document = '{\n  "name": "Mina",\n  "score": 92\n}\n'
        for source in (document + "}\n", "\n" + document + "}", "[\n1\n]\n]"):
            with self.subTest(source=source):
                self.assertEqual(self.error(source), self.error(source, "json"))
        self.assertEqual(self.error(document + "}\n"), ("invalid", {"line": 5, "column": 1}))
        with patch("converter.EDITOR_THRESHOLD", 0):
            self.assertEqual(self.error(document + "}\n"), ("invalid_record", {"record": 1}))

    def test_json_lines_mistakes_keep_their_line(self):
        cases = {
            '{"a":1}\n{"a":}\n': (2, 6),
            '{"a":1}\n}\n': (2, 1),
            '{"a":1}}\n{"a":2}\n': (1, 8),
            '\n{"a":1}\n{"a":2}\n': (1, 1),
        }
        for threshold in (EDITOR_THRESHOLD, 0):
            for source, (line, column) in cases.items():
                with self.subTest(source=source, threshold=threshold), patch("converter.EDITOR_THRESHOLD", threshold):
                    self.assertEqual(self.error(source), ("invalid", {"line": line, "column": column}))


@unittest.skipIf(os.environ.get("TABLYFERN_SKIP_GUI"), "GUI tests disabled")
class WindowTests(TestCase):
    @classmethod
    def setUpClass(cls):
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtWidgets import QApplication

        cls.app = QApplication.instance() or QApplication([])

    def wait(self, condition, timeout=10.0):
        deadline = time.monotonic() + timeout
        while not condition():
            self.app.processEvents()
            if time.monotonic() > deadline:
                self.fail("timed out")
            time.sleep(0.01)
        self.app.processEvents()

    def test_large_multibyte_paste_is_parsed_off_the_gui_thread(self):
        from app import Window

        window = Window()
        text = '"' + "가" * (EDITOR_THRESHOLD // 3 + 10) + '"'
        self.assertLess(len(text), EDITOR_THRESHOLD)
        window.editor.setPlainText(text)
        with patch.object(Window, "start_job") as start_job, patch("app.parse_table") as parse:
            window.update_preview()
        start_job.assert_called_once()
        parse.assert_not_called()
        window.deleteLater()

    def test_cancel_button_stops_a_job(self):
        from app import Window

        window = Window()
        started = threading.Event()

        def action():
            from converter import checkpoint

            started.set()
            while True:
                checkpoint()
                time.sleep(0.01)

        window.start_job("loading", action, lambda _: self.fail("must not succeed"), "read")
        self.assertTrue(window.cancel_button.isVisibleTo(window))
        self.assertFalse(window.content.isEnabled())
        self.assertTrue(window.cancel_button.isEnabled())
        started.wait(5)
        window.cancel_button.click()
        self.wait(lambda: window.job is None)
        self.assertEqual(window.status_key, "cancelled")
        self.assertTrue(window.content.isEnabled())
        self.assertFalse(window.cancel_button.isVisibleTo(window))
        window.deleteLater()

    def test_close_during_job_asks_then_cancels_and_closes(self):
        from app import Window

        window = Window()
        window.show()
        table = _disk_table()
        window.show_table(table)

        def action():
            from converter import checkpoint

            while True:
                checkpoint()
                time.sleep(0.01)

        window.start_job("saving", action, lambda _: None, "save")
        with patch.object(Window, "confirm_quit", return_value=False) as asked:
            window.close()
        asked.assert_called_once()
        self.assertTrue(window.isVisible())
        self.assertIsNotNone(window.job)
        with patch.object(Window, "confirm_quit", return_value=True):
            window.close()
        self.assertTrue(window.quit_requested)
        self.assertEqual(window.status_key, "cancelling")
        self.wait(lambda: not window.isVisible())
        self.assertIsNone(window.job)
        self.assertTrue(table.rows.closed)
        window.deleteLater()

    def test_replaced_tables_release_their_files(self):
        from app import Window

        window = Window()
        first, second = _disk_table(), _disk_table()
        window.show_table(first)
        window.show_table(second)
        self.assertTrue(first.rows.closed)
        self.assertFalse(second.rows.closed)
        window.load_example()
        self.assertTrue(second.rows.closed)
        window.deleteLater()

    def paste(self, window, text):
        from PySide6.QtCore import QMimeData

        mime = QMimeData()
        mime.setText(text)
        window.editor.insertFromMimeData(mime)

    def longest_line(self, window):
        block, longest = window.editor.document().begin(), 0
        while block.isValid():
            longest = max(longest, block.length())
            block = block.next()
        return longest

    def test_editor_keeps_special_spaces_inside_strings_only(self):
        from app import Window

        window = Window()
        value = "1\u00a0234\u2028a\u2029b\ufdd0\ufdd1\ufdd2 \u202f\u3000"
        source = json.dumps({"a": value, 'q"\\': "\u00a0"}, ensure_ascii=False)
        rows = [{0: value, 1: "\u00a0"}]
        self.paste(window, source)
        window.update_preview()
        self.assertEqual((window.status_key, window.table and window.table.rows), ("summary", rows))
        window.editor.setPlainText(source)
        window.editor.insertPlainText("\n")
        window.update_preview()
        self.assertEqual((window.status_key, window.table and window.table.rows), ("summary", rows))
        # Copied from a web page, these characters are only indentation and line breaks.
        for source in (
            '{\u00a0\u00a0"a":\u00a01,\u2028\u00a0"b":\u00a0"x"\u2029}',
            '{"a":1}\u2028{"b":"x"}',
        ):
            with self.subTest(source=ascii(source)):
                window.editor.clear()
                self.paste(window, source)
                window.update_preview()
                self.assertIsNotNone(window.table, window.status.text())
                self.assertEqual(window.table.headers, ("a", "b"))
        window.deleteLater()

    def test_long_lines_are_shown_in_pieces_and_stay_the_same_source(self):
        from app import Window

        window = Window()
        records = json.dumps([{"id": number, "name": "이름\u00a0😀"} for number in range(10_000)], ensure_ascii=False)
        long_string = json.dumps({"a": "x\\\u2029" * 50_000}, ensure_ascii=False)
        lines = long_string + "\r\n" + '{"b":1}\r\n' + long_string
        for source in (records, long_string, lines, "[1,\n" + records + "\n]"):
            expected = parse_table(source, "auto")
            window.editor.clear()
            self.paste(window, source)
            for state in ("pasted", "opened"):
                with self.subTest(source=source[:20], state=state):
                    self.assertLess(self.longest_line(window), 20_000)
                    window.update_preview()
                    self.assertEqual(window.status_key, "summary")
                    self.assertEqual((window.table.headers, window.table.rows), (expected.headers, expected.rows))
                window.editor.setPlainText(source)
        window.deleteLater()

    def test_editing_and_copying_a_long_line_act_on_the_source(self):
        from PySide6.QtCore import Qt
        from PySide6.QtGui import QTextCursor
        from PySide6.QtTest import QTest
        from app import EDITOR_PIECE, Window

        window = Window()
        source = '["' + "abcdefghij" * 20_000 + '"]'
        window.editor.setPlainText(source)
        self.assertEqual(window.editor.source(), source)
        window.editor.selectAll()
        self.assertEqual(window.editor.createMimeDataFromSelection().text(), source)
        cursor = window.editor.textCursor()
        cursor.setPosition(window.editor.document().begin().next().position())
        window.editor.setTextCursor(cursor)
        QTest.keyClick(window.editor, Qt.Key.Key_X)
        self.assertEqual(window.editor.source(), source[:EDITOR_PIECE] + "x" + source[EDITOR_PIECE:])
        cursor.movePosition(QTextCursor.MoveOperation.Start)
        window.editor.setTextCursor(cursor)
        QTest.keyClick(window.editor, Qt.Key.Key_Return)
        self.assertEqual(window.editor.source(), "\n" + source[:EDITOR_PIECE] + "x" + source[EDITOR_PIECE:])
        window.deleteLater()

    def test_line_break_in_json_with_long_lines_is_still_an_error(self):
        from app import Window

        window = Window()
        self.paste(window, '["' + "a" * 200_000 + '\n"]')
        window.update_preview()
        self.assertEqual((window.status_key, window.status_values["line"]), ("invalid", 1))
        window.deleteLater()


if __name__ == "__main__":
    unittest.main()
