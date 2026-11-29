"""High-throughput streaming CSV & MySQL INTO OUTFILE parser."""

from __future__ import annotations

import csv
import io
from contextlib import contextmanager
from typing import Iterator, Optional, Union

from .detector import repair_mojibake_text

_MYSQL_ESCAPE_MAP = {
    "n": "\n",
    "r": "\r",
    "t": "\t",
    "0": "\x00",
    "\\": "\\",
    '"': '"',
    "'": "'",
}


def _has_open_quote(line: str, quotechar: str, mysql_escapes: bool) -> bool:
    """Return True if quotechar parity is odd (quoted field continues on next line)."""
    if quotechar not in line:
        return False
    in_quotes = False
    i = 0
    n = len(line)
    while i < n:
        ch = line[i]
        if mysql_escapes and ch == "\\":
            i += 2
            continue
        if ch == quotechar:
            if not mysql_escapes and i + 1 < n and line[i + 1] == quotechar:
                i += 2
                continue
            in_quotes = not in_quotes
        i += 1
    return in_quotes


def _parse_mysql_record(
    record: str,
    delimiter: str,
    quotechar: str,
    null_as_empty: bool,
) -> tuple[list[Optional[str]], int, int]:
    """Parse a single logical CSV record supporting MySQL FIELDS ESCAPED BY '\\'.

    Returns (fields, escape_count, null_count).
    """
    # Strip single trailing line terminator
    if record.endswith("\r\n"):
        record = record[:-2]
    elif record.endswith("\n") or record.endswith("\r"):
        record = record[:-1]

    if not record:
        return ([""], 0, 0)

    # Ultra-fast path: no quotes and no backslashes
    if quotechar not in record and "\\" not in record:
        return (record.split(delimiter), 0, 0)

    fields: list[Optional[str]] = []
    buf: list[str] = []
    in_quotes = False
    was_quoted = False
    escape_count = 0
    null_count = 0
    i = 0
    n = len(record)

    while i < n:
        ch = record[i]

        if in_quotes:
            if ch == "\\":
                if i + 1 < n:
                    nxt = record[i + 1]
                    escape_count += 1
                    if nxt in _MYSQL_ESCAPE_MAP:
                        buf.append(_MYSQL_ESCAPE_MAP[nxt])
                    elif nxt == delimiter:
                        buf.append(delimiter)
                    else:
                        buf.append(nxt)
                    i += 2
                    continue
                buf.append("\\")
                i += 1
                continue
            if ch == quotechar:
                # Support RFC double-quote inside MySQL files too if encountered
                if i + 1 < n and record[i + 1] == quotechar:
                    buf.append(quotechar)
                    i += 2
                    continue
                in_quotes = False
                i += 1
                continue
            buf.append(ch)
            i += 1
            continue

        # Outside quotes
        if ch == delimiter:
            val = "".join(buf)
            if not was_quoted and val == "\x00NULL_TOKEN\x00":
                null_count += 1
                fields.append("" if null_as_empty else "\\N")
            else:
                fields.append(val)
            buf.clear()
            was_quoted = False
            i += 1
            continue

        if ch == quotechar and not buf:
            in_quotes = True
            was_quoted = True
            i += 1
            continue

        if ch == "\\":
            if i + 1 < n:
                nxt = record[i + 1]
                if nxt == "N" and not was_quoted and not buf:
                    # Only treat as NULL token if followed by delimiter or end of record
                    if i + 2 == n or record[i + 2] == delimiter:
                        buf.append("\x00NULL_TOKEN\x00")
                        i += 2
                        continue
                escape_count += 1
                if nxt in _MYSQL_ESCAPE_MAP:
                    buf.append(_MYSQL_ESCAPE_MAP[nxt])
                elif nxt == delimiter:
                    buf.append(delimiter)
                else:
                    buf.append(nxt)
                i += 2
                continue
            buf.append("\\")
            i += 1
            continue

        buf.append(ch)
        i += 1

    # Flush final field
    val = "".join(buf)
    if not was_quoted and val == "\x00NULL_TOKEN\x00":
        null_count += 1
        fields.append("" if null_as_empty else "\\N")
    else:
        fields.append(val)

    return (fields, escape_count, null_count)


@contextmanager
def _open_csv_text_stream(source: Union[str, bytes], encoding: str, mysql_escapes: bool):
    """Open either a filesystem CSV path or raw bytes as a streaming text reader."""
    newline_arg = "" if not mysql_escapes else None
    if isinstance(source, (bytes, bytearray)):
        raw_buf = io.BytesIO(source)
        wrapper = io.TextIOWrapper(raw_buf, encoding=encoding, errors="replace", newline=newline_arg)
        try:
            yield wrapper
        finally:
            wrapper.detach()
    else:
        with open(
            source,
            mode="r",
            encoding=encoding,
            errors="replace",
            newline=newline_arg,
            buffering=4 * 1024 * 1024,
        ) as fh:
            yield fh


def iter_csv_rows(
    source: Union[str, bytes],
    *,
    encoding: str = "utf-8",
    delimiter: str = ",",
    quotechar: str = '"',
    mysql_escapes: bool = False,
    null_as_empty: bool = True,
    repair_mojibake: bool = False,
) -> Iterator[tuple[list[str], dict[str, int]]]:
    """Stream parsed rows from a CSV path or bytes buffer with constant memory.

    Yields (row_values, row_metrics) where row_metrics tracks decoded escapes,
    NULL tokens, and mojibake repairs for live telemetry.
    """
    # Increase field size limit for huge MySQL TEXT/LONGTEXT blobs
    csv.field_size_limit(10 * 1024 * 1024)

    with _open_csv_text_stream(source, encoding=encoding, mysql_escapes=mysql_escapes) as fh:
        if not mysql_escapes:
            reader = csv.reader(fh, delimiter=delimiter, quotechar=quotechar, doublequote=True)
            for row in reader:
                nulls = 0
                repaired = 0
                if null_as_empty or repair_mojibake:
                    out_row: list[str] = []
                    for cell in row:
                        if null_as_empty and cell == "\\N":
                            nulls += 1
                            out_row.append("")
                            continue
                        if repair_mojibake and (
                            "Ã" in cell or "Â" in cell or "â" in cell or "ð" in cell or "à" in cell or "ä" in cell
                        ):
                            fixed = repair_mojibake_text(cell)
                            if fixed != cell:
                                repaired += 1
                                cell = fixed
                        out_row.append(cell)
                    row = out_row
                yield row, {"escapes": 0, "nulls": nulls, "mojibake": repaired}
            return

        # MySQL backslash-escaped streaming reader
        pending = ""
        in_quotes = False
        for line in fh:
            if pending:
                pending += line
                in_quotes = _has_open_quote(pending, quotechar, mysql_escapes=True)
                if in_quotes:
                    continue
                record = pending
                pending = ""
            else:
                if _has_open_quote(line, quotechar, mysql_escapes=True):
                    pending = line
                    in_quotes = True
                    continue
                record = line

            row, esc_cnt, null_cnt = _parse_mysql_record(
                record, delimiter=delimiter, quotechar=quotechar, null_as_empty=null_as_empty
            )
            repaired = 0
            if repair_mojibake:
                for idx, cell in enumerate(row):
                    if cell and ("Ã" in cell or "Â" in cell or "â" in cell or "ð" in cell or "à" in cell or "ä" in cell):
                        fixed = repair_mojibake_text(cell)
                        if fixed != cell:
                            row[idx] = fixed
                            repaired += 1
            yield [c if c is not None else "" for c in row], {
                "escapes": esc_cnt,
                "nulls": null_cnt,
                "mojibake": repaired,
            }

        if pending:
            row, esc_cnt, null_cnt = _parse_mysql_record(
                pending, delimiter=delimiter, quotechar=quotechar, null_as_empty=null_as_empty
            )
            yield [c if c is not None else "" for c in row], {
                "escapes": esc_cnt,
                "nulls": null_cnt,
                "mojibake": 0,
            }
