"""Write real spreadsheet packages or delimited text from a Tablyfern table."""

import csv
import gc
import os
import re
import time
import traceback
import zipfile
from decimal import Decimal
from pathlib import Path
from shutil import copyfileobj, rmtree
from tempfile import TemporaryFile
from uuid import uuid4
from xml.etree import ElementTree
from xml.sax.saxutils import escape, quoteattr
from zipfile import ZIP_DEFLATED, ZIP_STORED, LargeZipFile, ZipFile

from xlsxwriter import Workbook
from xlsxwriter.exceptions import FileSizeError, XlsxWriterException
from xlsxwriter.worksheet import Worksheet

from converter import Cell, ConversionError, JsonNumber, Table, checkpoint

OPEN_XML_TYPES = {
    ".xlsm": "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
    ".xltx": "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
    ".xltm": "application/vnd.ms-excel.template.macroEnabled.main+xml",
}
WORKBOOK_FORMATS = (".xlsx", *OPEN_XML_TYPES, ".ods")
FORMATS = (*WORKBOOK_FORMATS, ".csv", ".tsv")
CONTENT_TYPES = "[Content_Types].xml"
ODS_MIME = "application/vnd.oasis.opendocument.spreadsheet"
ODF_NS = "urn:oasis:names:tc:opendocument:xmlns:"
ODS_MANIFEST = f"""<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="{ODF_NS}manifest:1.0" manifest:version="1.3">
  <manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="{ODS_MIME}"/>
  <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
</manifest:manifest>"""
ODS_START = f"""<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="{ODF_NS}office:1.0"
  xmlns:table="{ODF_NS}table:1.0" xmlns:text="{ODF_NS}text:1.0" office:version="1.3">
  <office:body><office:spreadsheet>"""
ODS_END = "</office:spreadsheet></office:body></office:document-content>"
ODS_WHITESPACE = re.compile(r" +|[\t\n\r]")
NEGATIVE_NUMBER = re.compile(r"-(?:0|[1-9][0-9]*)(?:\.[0-9]+)?(?:[eE][+-]?[0-9]+)?")
# Whole numbers below this are written digit by digit in delimited text. It is
# above every 128-bit integer, so identifiers do not turn into 1.7e+15.
MAX_PLAIN_INTEGER = 1e39
INVALID_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
# Each export works in its own folder next to the destination, so the final
# os.replace() stays on one volume and everything it leaves behind after a
# crash or a killed process has a name that the next export can recognise.
SCRATCH_PREFIX = ".tablyfern-"
SCRATCH_SUFFIX = ".partial"
SCRATCH_LOCK = "in-use"
STALE_SCRATCH_SECONDS = 6 * 60 * 60
# The permissions of every file that Tablyfern 0.3.0 and earlier saved with a
# Python whose mkdtemp() makes private folders. Nobody chose them for the file.
PRIVATE_EXPORT_DACL = "D:P(A;;FA;;;SY)(A;;FA;;;BA)(A;;FA;;;OW)"
REPLACE_ATTEMPTS = 5
REPLACE_DELAY = 0.1


class ExportFileError(ConversionError, OSError):
    """An operating-system failure while saving, reported as a Tablyfern error.

    It is still an ``OSError`` carrying the original errno, winerror, strerror
    and filename, and the original exception is kept as ``__cause__``.
    """

    def __init__(self, code: str, source: OSError, destination: Path):
        ConversionError.__init__(self, code, name=destination.name)
        self.source_error = source
        self.errno = source.errno
        self.strerror = source.strerror
        self.filename = source.filename if source.filename is not None else str(destination)
        self.filename2 = source.filename2
        if hasattr(source, "winerror"):
            self.winerror = source.winerror

    def __str__(self) -> str:
        reason = self.strerror or str(self.source_error) or type(self.source_error).__name__
        return f"{self.code}: {reason} ({self.filename})"


class ExportPermissionError(ExportFileError, PermissionError):
    """The destination or its folder cannot be written, typically because Excel has it open."""


def _export_error(exc: OSError, destination: Path) -> ExportFileError:
    if isinstance(exc, PermissionError):
        return ExportPermissionError("locked", exc, destination)
    return ExportFileError("save", exc, destination)


class PlainTextWorksheet(Worksheet):
    """Write text that starts with <r> and ends with </r> like any other text.

    XlsxWriter takes it for the XML of its own rich strings, which Tablyfern
    never writes, and would copy it into the sheet without escaping it.
    """

    def _xml_rich_inline_string(self, string, attributes=()) -> None:
        self._xml_inline_string(string, True, attributes)


def _write_xlsx(tables: dict[str, Table], output, scratch: Path) -> None:
    with Workbook(output, {"constant_memory": True, "tmpdir": str(scratch)}) as workbook:
        header_style = workbook.add_format({"bold": True, "bg_color": "#DCEFE6"})
        blank = workbook.add_format()
        for name, table in tables.items():
            sheet = workbook.add_worksheet(name, PlainTextWorksheet)
            sheet.set_column(0, len(table.headers) - 1, 24)
            sheet.freeze_panes(1, 0)
            sheet.autofilter(0, 0, len(table.rows), len(table.headers) - 1)
            for column, header in enumerate(table.headers):
                sheet.write_string(0, column, header, header_style)
            for row_number, row in enumerate(table.rows, start=1):
                checkpoint()
                for column, value in row.items():
                    if isinstance(value, str):
                        sheet.write_string(row_number, column, value)
                    else:
                        sheet.write(row_number, column, value)
                if not row:
                    sheet.write_blank(row_number, 0, None, blank)


def _write_open_xml_variant(tables: dict[str, Table], output: Path, extension: str) -> None:
    with TemporaryFile(dir=output.parent) as base:
        _write_xlsx(tables, base, output.parent)
        with ZipFile(base) as original, ZipFile(output, "w", ZIP_DEFLATED) as variant:
            manifest = ElementTree.fromstring(original.read(CONTENT_TYPES))
            workbook_part = next(part for part in manifest if part.get("PartName") == "/xl/workbook.xml")
            workbook_part.set("ContentType", OPEN_XML_TYPES[extension])
            variant.writestr(CONTENT_TYPES, ElementTree.tostring(manifest, encoding="utf-8"))
            for entry in original.namelist():
                if entry != CONTENT_TYPES:
                    with original.open(entry) as source, variant.open(entry, "w") as destination:
                        copyfileobj(source, destination)


def _is_long_negative_number(text: str) -> bool:
    """A JSON number that is text only because it needs more than 15 digits."""
    return NEGATIVE_NUMBER.fullmatch(text) is not None and isinstance(JsonNumber(text).to_cell(), str)


def _delimited_cell(value: Cell) -> str:
    if isinstance(value, str):
        if _is_long_negative_number(value):
            return value
        if value.startswith(("\t", "\r", "\n")) or value.lstrip().startswith(
            ("=", "+", "-", "@", "＝", "＋", "－", "＠")
        ):
            return "'" + value
        return value
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if value is None:
        return ""
    text = format(value, ".15g")
    if "e+" in text and abs(value) < MAX_PLAIN_INTEGER:
        return format(Decimal(text), "f")
    return text


def _write_delimited(table: Table, output: Path, extension: str) -> None:
    with output.open("w", encoding="utf-8-sig", newline="") as stream:
        writer = csv.writer(stream, delimiter="," if extension == ".csv" else "\t", quoting=csv.QUOTE_ALL)
        writer.writerow(map(_delimited_cell, table.headers))
        for row in table.rows:
            checkpoint()
            writer.writerow(_delimited_cell(row.get(column)) for column in range(len(table.headers)))


def _ods_whitespace(match: re.Match) -> str:
    token = match.group()
    if token[0] == " ":
        return f'<text:s text:c="{len(token)}"/>'
    return {"\t": "<text:tab/>", "\n": "<text:line-break/>", "\r": "&#13;"}[token]


def _ods_cell(value: Cell, sheet: str, row: int, column: int) -> str:
    if isinstance(value, str):
        if INVALID_XML.search(value):
            raise ConversionError("ods_character", sheet=sheet, row=row, column=column)
        text = ODS_WHITESPACE.sub(_ods_whitespace, escape(value))
        return f'<table:table-cell office:value-type="string"><text:p>{text}</text:p></table:table-cell>'
    if isinstance(value, bool):
        return f'<table:table-cell office:value-type="boolean" office:boolean-value="{str(value).lower()}"/>'
    return f'<table:table-cell office:value-type="float" office:value="{format(value, ".15g")}"/>'


def _ods_empty(element: str, repeat: int) -> str:
    if repeat == 1:
        return f"<{element}/>"
    return f'<{element} table:number-columns-repeated="{repeat}"/>'


def _write_ods(tables: dict[str, Table], output: Path) -> None:
    with ZipFile(output, "w", ZIP_DEFLATED) as archive:
        archive.writestr("mimetype", ODS_MIME, compress_type=ZIP_STORED)
        archive.writestr("META-INF/manifest.xml", ODS_MANIFEST)
        with archive.open("content.xml", "w") as stream:
            size = 0

            def write(markup: str) -> None:
                # Past its limit zipfile fails with a plain RuntimeError, and only when the entry is closed.
                nonlocal size
                data = markup.encode()
                size += len(data)
                if size > zipfile.ZIP64_LIMIT:
                    raise LargeZipFile("content.xml would require ZIP64 extensions")
                stream.write(data)

            write(ODS_START)
            for name, table in tables.items():
                width = len(table.headers)
                write(f"<table:table table:name={quoteattr(name)}>")
                # ODF requires the column declarations before the rows.
                write(_ods_empty("table:table-column", width))
                headers = "".join(_ods_cell(header, name, 1, i) for i, header in enumerate(table.headers, start=1))
                write(f"<table:table-row>{headers}</table:table-row>")
                for number, row in enumerate(table.rows, start=2):
                    checkpoint()
                    write("<table:table-row>")
                    previous = 0
                    for column, value in sorted(row.items()):
                        if column > previous:
                            write(_ods_empty("table:table-cell", column - previous))
                        write(_ods_cell(value, name, number, column + 1))
                        previous = column + 1
                    # Pad every row to the full sheet width, empty rows included.
                    if width > previous:
                        write(_ods_empty("table:table-cell", width - previous))
                    write("</table:table-row>")
                write("</table:table>")
            write(ODS_END)


def save_table(table: Table, destination: Path) -> None:
    extension = destination.suffix.lower()
    if extension not in FORMATS:
        raise ConversionError("extension")
    _save({"Data": table}, destination, extension)


def save_workbook(tables: dict[str, Table], destination: Path) -> None:
    extension = destination.suffix.lower()
    if extension not in WORKBOOK_FORMATS:
        raise ConversionError("batch_format")
    if not tables:
        raise ConversionError("batch_empty")
    _save(tables, destination, extension)


def _remove_stale_scratch(folder: Path) -> None:
    """Delete work folders that an interrupted export left in ``folder``.

    A running export keeps its lock file open. On Windows an open file cannot
    be deleted, so a lock that can be removed belongs to a process that is gone.
    Elsewhere only folders older than STALE_SCRATCH_SECONDS are removed.
    """
    try:
        candidates = list(folder.glob(SCRATCH_PREFIX + "*" + SCRATCH_SUFFIX))
    except OSError:
        return
    now = time.time()
    for candidate in candidates:
        try:
            if not candidate.is_dir() or candidate.is_symlink():
                continue
            if os.name != "nt" and now - candidate.stat().st_mtime < STALE_SCRATCH_SECONDS:
                continue
            (candidate / SCRATCH_LOCK).unlink(missing_ok=True)
        except OSError:
            continue
        rmtree(candidate, ignore_errors=True)


def _make_scratch(folder: Path) -> Path:
    # Not tempfile.mkdtemp(): on Windows its folder is private to the user, and
    # a file moved out of it keeps those permissions instead of the ones that
    # the destination folder passes on.
    scratch = folder / f"{SCRATCH_PREFIX}{uuid4().hex}{SCRATCH_SUFFIX}"
    scratch.mkdir()
    return scratch


def _copy_permissions(source: Path, target: Path) -> None:
    """Carry the permissions set on an existing file over to its replacement.

    Windows recalculates the inherited ones from the folder, unless ``source``
    has inheritance turned off. A volume without permissions reports an error,
    which leaves ``target`` with what it inherited.
    """
    if os.name != "nt" or not source.exists():
        return
    import ctypes
    from ctypes import wintypes

    file_object, dacl_information = 1, 0x4  # SE_FILE_OBJECT, DACL_SECURITY_INFORMATION
    protected_dacl, unprotected_dacl = 0x80000000, 0x20000000
    dacl_is_protected = 0x1000  # SE_DACL_PROTECTED
    advapi32, kernel32 = ctypes.WinDLL("advapi32"), ctypes.WinDLL("kernel32")
    dacl, descriptor = ctypes.c_void_p(), ctypes.c_void_p()
    if advapi32.GetNamedSecurityInfoW(
        str(source), file_object, wintypes.DWORD(dacl_information),
        None, None, ctypes.byref(dacl), None, ctypes.byref(descriptor),
    ):
        return
    description = wintypes.LPWSTR()
    try:
        advapi32.ConvertSecurityDescriptorToStringSecurityDescriptorW(
            descriptor, 1, wintypes.DWORD(dacl_information), ctypes.byref(description), None,
        )
        if description.value == PRIVATE_EXPORT_DACL:
            return
        control, revision = wintypes.WORD(), wintypes.DWORD()
        advapi32.GetSecurityDescriptorControl(descriptor, ctypes.byref(control), ctypes.byref(revision))
        inheritance = protected_dacl if control.value & dacl_is_protected else unprotected_dacl
        advapi32.SetNamedSecurityInfoW(
            str(target), file_object, wintypes.DWORD(dacl_information | inheritance), None, None, dacl, None,
        )
    finally:
        kernel32.LocalFree(description)
        kernel32.LocalFree(descriptor)


def _release_files(error: BaseException) -> None:
    """Close the files that a failed XlsxWriter export left open.

    They live on in the frames of the traceback and in reference cycles, and
    Windows cannot delete the work folder while they are open.
    """
    while error is not None:
        traceback.clear_frames(error.__traceback__)
        error = error.__context__
    gc.collect()


def _replace(source: Path, destination: Path) -> None:
    # Virus scanners and indexers can hold a new file for a moment; Excel holds
    # an open workbook until it is closed, which the retries do not wait for.
    for attempt in range(REPLACE_ATTEMPTS):
        try:
            os.replace(source, destination)
            return
        except PermissionError:
            if attempt == REPLACE_ATTEMPTS - 1:
                raise
            time.sleep(REPLACE_DELAY)


def _save(tables: dict[str, Table], destination: Path, extension: str) -> None:
    """Replace the destination only after a complete export.

    Cancelling (see converter.cancellation) or any failure leaves the
    destination untouched and removes every temporary file of this export.
    """
    try:
        _remove_stale_scratch(destination.parent)
        scratch = _make_scratch(destination.parent)
    except OSError as exc:
        raise _export_error(exc, destination) from exc
    lock = None
    try:
        lock = (scratch / SCRATCH_LOCK).open("xb")
        temporary = scratch / ("output" + extension)
        try:
            if extension == ".xlsx":
                _write_xlsx(tables, temporary, scratch)
            elif extension in OPEN_XML_TYPES:
                _write_open_xml_variant(tables, temporary, extension)
            elif extension == ".ods":
                _write_ods(tables, temporary)
            else:
                _write_delimited(tables["Data"], temporary, extension)
        except BaseException as exc:
            _release_files(exc)
            raise
        checkpoint()
        _copy_permissions(destination, temporary)
        _replace(temporary, destination)
    except (FileSizeError, LargeZipFile) as exc:
        raise ConversionError("workbook_size") from exc
    except XlsxWriterException as exc:
        raise ConversionError("save") from exc
    except ConversionError:
        raise
    except OSError as exc:
        raise _export_error(exc, destination) from exc
    finally:
        if lock is not None:
            lock.close()
        rmtree(scratch, ignore_errors=True)
