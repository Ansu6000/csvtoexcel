"""Ultra-fast constant-memory streaming OpenXML (.xlsx) writer."""

from __future__ import annotations

import io
import os
import re
import time
import zipfile
from dataclasses import asdict, dataclass, field
from typing import Callable, Optional, Union

from .parser import iter_csv_rows

# Excel hard limits
EXCEL_MAX_ROWS_PER_SHEET = 1_048_576
EXCEL_MAX_DATA_ROWS_WITH_HEADER = EXCEL_MAX_ROWS_PER_SHEET - 1
EXCEL_MAX_COLS = 16_384
EXCEL_MAX_CELL_CHARS = 32_767

# Illegal XML 1.0 control characters (except \t=0x09, \n=0x0A, \r=0x0D)
_ILLEGAL_XML_TRANS = str.maketrans("", "", "".join(chr(c) for c in range(32) if c not in (9, 10, 13)))
_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

_SAFE_INT_RE = re.compile(r"^-?(?:0|[1-9][0-9]{0,14})$")
_SAFE_DEC_RE = re.compile(r"^-?(?:0|[1-9][0-9]*)\.[0-9]*[1-9]$")
_DATE_LIKE_RE = re.compile(r"^(?:\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}(?:[-/]\d{2,4})?)")


def _col_index_to_letter(idx: int) -> str:
    """Convert 0-based column index to Excel column name (0 -> A, 26 -> AA)."""
    letters: list[str] = []
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters.append(chr(65 + rem))
    return "".join(reversed(letters))


# Precompute first 512 column names for instant O(1) lookup in the hot loop
_COL_NAMES: tuple[str, ...] = tuple(_col_index_to_letter(i) for i in range(512))


def _get_col_letter(idx: int) -> str:
    return _COL_NAMES[idx] if idx < 512 else _col_index_to_letter(idx)


def _xml_escape(text: str) -> str:
    if "&" in text:
        text = text.replace("&", "&amp;")
    if "<" in text:
        text = text.replace("<", "&lt;")
    if ">" in text:
        text = text.replace(">", "&gt;")
    return text


def _is_safe_excel_number(val: str) -> bool:
    """Return True only when Excel numeric storage cannot alter representation or precision."""
    if not val or val != val.strip():
        return False
    if val == "-0":
        return False
    if _SAFE_INT_RE.match(val):
        return True
    if _SAFE_DEC_RE.match(val):
        digits_only = val.lstrip("-").replace(".", "")
        return len(digits_only) <= 15
    return False


@dataclass
class ConversionOptions:
    """User-configurable options controlling lossless MySQL CSV -> XLSX conversion."""

    encoding: str = "utf-8"
    delimiter: str = ","
    quotechar: str = '"'
    mysql_escapes: bool = False
    null_as_empty: bool = True
    repair_mojibake: bool = False
    has_header: bool = True
    value_mode: str = "verbatim"  # "verbatim" | "smart_numbers"
    freeze_header: bool = True
    auto_filter: bool = True
    sheet_name: str = "Data"


@dataclass
class ConversionStats:
    """Live & final integrity telemetry for a conversion job."""

    total_rows: int = 0
    data_rows: int = 0
    columns: int = 0
    cells_written: int = 0
    sheets_created: int = 1
    special_utf8_cells: int = 0
    leading_zero_guarded: int = 0
    long_number_guarded: int = 0
    date_formula_guarded: int = 0
    mysql_escapes_decoded: int = 0
    null_cells_handled: int = 0
    mojibake_repaired_cells: int = 0
    control_chars_sanitized: int = 0
    truncated_cells: int = 0
    elapsed_seconds: float = 0.0
    rows_per_second: float = 0.0
    output_size_bytes: int = 0
    preview_rows: list[list[str]] = field(default_factory=list)

    def to_dict(self) -> dict:
        return asdict(self)


def _build_content_types_xml(sheet_count: int) -> bytes:
    overrides = [
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]
    for i in range(1, sheet_count + 1):
        overrides.append(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
    xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        + "".join(overrides)
        + "</Types>"
    )
    return xml.encode("utf-8")


def _build_root_rels_xml() -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    ).encode("utf-8")


def _build_workbook_rels_xml(sheet_count: int) -> bytes:
    rels = []
    for i in range(1, sheet_count + 1):
        rels.append(
            f'<Relationship Id="rId{i}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{i}.xml"/>'
        )
    rels.append(
        f'<Relationship Id="rId{sheet_count + 1}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(rels)
        + "</Relationships>"
    ).encode("utf-8")


def _sanitize_sheet_name(name: str) -> str:
    # Excel forbids []:*?/\ and >31 chars
    cleaned = re.sub(r"[\[\]:*?/\\]", "_", name).strip() or "Data"
    return cleaned[:26]


def _build_workbook_xml(sheet_names: list[str]) -> bytes:
    sheets_xml = "".join(
        f'<sheet name="{_xml_escape(name)}" sheetId="{idx}" r:id="rId{idx}"/>'
        for idx, name in enumerate(sheet_names, start=1)
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<sheets>{sheets_xml}</sheets>"
        "</workbook>"
    ).encode("utf-8")


def _build_styles_xml() -> bytes:
    """Create clean styles: 0=General, 1=Text(@), 2=Soft-Blue Header."""
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2">'
        '<font><sz val="11"/><color rgb="FF0F172A"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><color rgb="FF1E3A8A"/><name val="Calibri"/></font>'
        "</fonts>"
        '<fills count="3">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFEFF6FF"/></patternFill></fill>'
        "</fills>"
        '<borders count="2">'
        "<border><left/><right/><top/><bottom/><diagonal/></border>"
        '<border><left/><right/><top/><bottom style="thin"><color rgb="FFBFDBFE"/></bottom><diagonal/></border>'
        "</borders>"
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="3">'
        # Style 0: General numeric
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        # Style 1: Explicit Text (@ = numFmtId 49) so Excel never reinterprets
        '<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1">'
        '<alignment vertical="center"/>'
        "</xf>"
        # Style 2: Header cell (Soft ice-blue fill, navy bold text, bottom border)
        '<xf numFmtId="49" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyNumberFormat="1">'
        '<alignment vertical="center"/>'
        "</xf>"
        "</cellXfs>"
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        "</styleSheet>"
    ).encode("utf-8")


def _build_sheet_header_xml(col_widths: list[float], freeze_header: bool) -> bytes:
    views_xml = ""
    if freeze_header:
        views_xml = (
            "<sheetViews>"
            '<sheetView tabSelected="1" workbookViewId="0">'
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
            "</sheetView>"
            "</sheetViews>"
        )
    cols_xml = ""
    if col_widths:
        col_defs = "".join(
            f'<col min="{i + 1}" max="{i + 1}" width="{w:.1f}" customWidth="1"/>'
            for i, w in enumerate(col_widths)
        )
        cols_xml = f"<cols>{col_defs}</cols>"

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f"{views_xml}{cols_xml}<sheetData>"
    ).encode("utf-8")


def _build_sheet_footer_xml(max_col: int, last_row: int, auto_filter: bool) -> bytes:
    af_xml = ""
    if auto_filter and max_col > 0 and last_row > 0:
        last_col_letter = _get_col_letter(max_col - 1)
        af_xml = f'<autoFilter ref="A1:{last_col_letter}{last_row}"/>'
    return f"</sheetData>{af_xml}</worksheet>".encode("utf-8")


def convert_csv_to_xlsx(
    csv_source: Union[str, bytes],
    xlsx_target: Union[str, io.BytesIO],
    options: ConversionOptions,
    progress_callback: Optional[Callable[[ConversionStats, float], None]] = None,
) -> ConversionStats:
    """Convert a CSV extract (file path or bytes) to a lossless .xlsx workbook (file path or BytesIO).

    Splits cleanly across multiple sheets if data exceeds 1,048,575 data rows.
    """
    t_start = time.perf_counter()
    stats = ConversionStats()
    file_size = max(
        1,
        len(csv_source) if isinstance(csv_source, (bytes, bytearray)) else os.path.getsize(csv_source),
    )

    # First quick sample pass (first 300 rows) to determine optimal column widths
    # and average serialized row byte density without delaying 1M-row streaming.
    col_widths: list[float] = []
    header_row: Optional[list[str]] = None
    sample_row_bytes_total = 0
    sample_row_count = 0
    sample_iter = iter_csv_rows(
        csv_source,
        encoding=options.encoding,
        delimiter=options.delimiter,
        quotechar=options.quotechar,
        mysql_escapes=options.mysql_escapes,
        null_as_empty=options.null_as_empty,
        repair_mojibake=options.repair_mojibake,
    )
    for idx, (row, _) in enumerate(sample_iter):
        sample_row_count += 1
        sample_row_bytes_total += sum(len(c.encode("utf-8", errors="ignore")) + 1 for c in row) + 1
        if idx == 0 and options.has_header:
            header_row = list(row)
        if len(row) > len(col_widths):
            col_widths.extend([12.0] * (len(row) - len(col_widths)))
        for c_idx, val in enumerate(row[:EXCEL_MAX_COLS]):
            # Estimate readable width capped between 11 and 52
            line_len = len(val.split("\n", 1)[0]) if val else 0
            target = min(52.0, max(11.0, line_len + 4.0))
            if target > col_widths[c_idx]:
                col_widths[c_idx] = target
        if idx >= 300:
            break

    base_sheet_name = _sanitize_sheet_name(options.sheet_name)
    sheet_names: list[str] = []
    smart_numbers = options.value_mode == "smart_numbers"
    freeze_active = options.freeze_header and options.has_header

    last_progress_time = t_start
    bytes_approx_per_row = (
        max(4.0, sample_row_bytes_total / sample_row_count) if sample_row_count > 0 else 64.0
    )

    # Stream directly into zip archive
    with zipfile.ZipFile(xlsx_target, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=1) as zf:
        zf.writestr("_rels/.rels", _build_root_rels_xml())
        zf.writestr("xl/styles.xml", _build_styles_xml())

        sheet_idx = 1
        row_in_sheet = 0
        max_col_seen = len(col_widths)
        chunk: list[str] = []

        def _open_sheet(s_idx: int):
            name = base_sheet_name if s_idx == 1 else f"{base_sheet_name}_{s_idx}"
            sheet_names.append(name)
            fh = zf.open(f"xl/worksheets/sheet{s_idx}.xml", "w", force_zip64=True)
            fh.write(_build_sheet_header_xml(col_widths, freeze_header=freeze_active))
            return fh

        def _flush_chunk(fh) -> None:
            if chunk:
                fh.write("".join(chunk).encode("utf-8"))
                chunk.clear()

        def _close_sheet(fh, last_r: int) -> None:
            _flush_chunk(fh)
            fh.write(
                _build_sheet_footer_xml(
                    max_col=max_col_seen,
                    last_row=last_r,
                    auto_filter=options.auto_filter and options.has_header,
                )
            )
            fh.close()

        def _format_row(r_num: int, row_vals: list[str], is_header: bool, capture_preview: bool = False) -> str:
            nonlocal max_col_seen
            n_cols = min(len(row_vals), EXCEL_MAX_COLS)
            if n_cols > max_col_seen:
                max_col_seen = n_cols

            parts = [f'<row r="{r_num}"' + (' ht="24" customHeight="1">' if is_header else ">")]
            style_text = ' s="2"' if is_header else ' s="1"'
            preview_row: Optional[list[str]] = [] if capture_preview else None

            for c_idx in range(n_cols):
                val = row_vals[c_idx]
                if not val:
                    if preview_row is not None and c_idx < 40:
                        preview_row.append("")
                    continue

                stats.cells_written += 1

                # Strip illegal XML 1.0 control chars in C-speed translate
                if _ILLEGAL_XML_RE.search(val):
                    val = val.translate(_ILLEGAL_XML_TRANS)
                    stats.control_chars_sanitized += 1

                if len(val) > EXCEL_MAX_CELL_CHARS:
                    val = val[:EXCEL_MAX_CELL_CHARS]
                    stats.truncated_cells += 1

                if preview_row is not None and c_idx < 40:
                    preview_row.append(val[:500] + ("…" if len(val) > 500 else ""))

                # Check non-ASCII special UTF-8 characters
                if not val.isascii():
                    stats.special_utf8_cells += 1

                col_ref = f"{_get_col_letter(c_idx)}{r_num}"

                if not is_header:
                    # Track protected data anomalies so user sees what was safeguarded
                    if len(val) > 1 and val[0] == "0" and val.isdigit():
                        stats.leading_zero_guarded += 1
                    elif len(val) >= 16 and (val.isdigit() or (val[0] == "-" and val[1:].isdigit())):
                        stats.long_number_guarded += 1
                    elif val[0] in ("=", "+", "@") or _DATE_LIKE_RE.match(val):
                        stats.date_formula_guarded += 1

                    if smart_numbers and _is_safe_excel_number(val):
                        parts.append(f'<c r="{col_ref}" t="n"><v>{val}</v></c>')
                        continue

                escaped = _xml_escape(val)
                parts.append(f'<c r="{col_ref}"{style_text} t="inlineStr"><is><t xml:space="preserve">{escaped}</t></is></c>')

            if preview_row is not None:
                stats.preview_rows.append(preview_row)
            parts.append("</row>")
            return "".join(parts)

        sheet_fh = _open_sheet(sheet_idx)
        max_rows_this_sheet = EXCEL_MAX_ROWS_PER_SHEET

        row_stream = iter_csv_rows(
            csv_source,
            encoding=options.encoding,
            delimiter=options.delimiter,
            quotechar=options.quotechar,
            mysql_escapes=options.mysql_escapes,
            null_as_empty=options.null_as_empty,
            repair_mojibake=options.repair_mojibake,
        )

        for csv_row_idx, (row, row_metrics) in enumerate(row_stream):
            stats.mysql_escapes_decoded += row_metrics["escapes"]
            stats.null_cells_handled += row_metrics["nulls"]
            stats.mojibake_repaired_cells += row_metrics["mojibake"]

            is_hdr = csv_row_idx == 0 and options.has_header
            stats.total_rows += 1
            if not is_hdr:
                stats.data_rows += 1
            if len(row) > stats.columns:
                stats.columns = len(row)

            # Split onto new worksheet if Excel's 1,048,576-row ceiling is reached
            if row_in_sheet >= max_rows_this_sheet:
                _close_sheet(sheet_fh, row_in_sheet)
                sheet_idx += 1
                stats.sheets_created = sheet_idx
                sheet_fh = _open_sheet(sheet_idx)
                row_in_sheet = 0
                if options.has_header and header_row is not None:
                    row_in_sheet += 1
                    chunk.append(_format_row(row_in_sheet, header_row, is_header=True))

            row_in_sheet += 1
            chunk.append(_format_row(row_in_sheet, row, is_header=is_hdr, capture_preview=len(stats.preview_rows) < 26))

            if len(chunk) >= 2000:
                _flush_chunk(sheet_fh)
                now = time.perf_counter()
                if progress_callback and (now - last_progress_time >= 0.12):
                    elapsed = max(0.001, now - t_start)
                    stats.elapsed_seconds = round(elapsed, 2)
                    stats.rows_per_second = round(stats.total_rows / elapsed, 1)
                    # Estimate bytes fraction safely
                    pct = min(0.98, (stats.total_rows * bytes_approx_per_row) / file_size)
                    progress_callback(stats, pct)
                    last_progress_time = now

        # Handle completely empty CSV gracefully
        if stats.total_rows == 0:
            chunk.append(_format_row(1, [""], is_header=False))
            row_in_sheet = 1

        _close_sheet(sheet_fh, row_in_sheet)

        # Write package metadata referencing exact sheet count
        zf.writestr("[Content_Types].xml", _build_content_types_xml(len(sheet_names)))
        zf.writestr("xl/_rels/workbook.xml.rels", _build_workbook_rels_xml(len(sheet_names)))
        zf.writestr("xl/workbook.xml", _build_workbook_xml(sheet_names))

    elapsed_total = max(0.001, time.perf_counter() - t_start)
    stats.elapsed_seconds = round(elapsed_total, 2)
    stats.rows_per_second = round(stats.total_rows / elapsed_total, 1)
    if isinstance(xlsx_target, io.BytesIO):
        stats.output_size_bytes = xlsx_target.getbuffer().nbytes
    else:
        stats.output_size_bytes = os.path.getsize(xlsx_target)

    if progress_callback:
        progress_callback(stats, 1.0)

    return stats
