"""Encoding, mojibake, delimiter, and MySQL dialect detection for CSV extracts."""

from __future__ import annotations

import codecs
import io
import os
import re
from dataclasses import asdict, dataclass
from typing import Optional, Union

from charset_normalizer import from_bytes

SAMPLE_SIZE_BYTES = 256 * 1024

# Common double-encoded UTF-8 sequences produced when UTF-8 bytes are read as
# Latin-1 / Windows-1252 by MySQL clients and re-encoded as UTF-8.
_MOJIBAKE_PATTERN = re.compile(
    r"(?:"
    r"Ã[\x80-\xbf]"
    r"|Â[\x80-\xbf]"
    r"|â[\x80-\xbf]{1,2}"
    r"|ðŸ[\x80-\xbf]{1,2}"
    r"|à¤[\x80-\xbf]"
    r"|ä¸[\x80-\xbf]"
    r"|å[\x80-\xbf]{2}"
    r"|æ[\x80-\xbf]{2}"
    r")"
)

_MYSQL_NULL_PATTERN = re.compile(r"(?:^|[,\t;|])\\N(?:$|[,\t;|])", re.MULTILINE)
_MYSQL_ESCAPE_PATTERN = re.compile(r'\\["\\nrt0]')


@dataclass
class DetectionResult:
    """Detected encoding, dialect, and structural profile of a CSV file."""

    encoding: str
    encoding_label: str
    has_bom: bool
    mojibake_detected: bool
    delimiter: str
    delimiter_label: str
    mysql_escapes: bool
    has_null_tokens: bool
    quotechar: str
    line_ending: str
    file_size_bytes: int
    estimated_rows: int
    sample_columns: int

    def to_dict(self) -> dict:
        """Serialize detection metadata for JSON API responses."""
        return asdict(self)


def _trim_incomplete_utf8(raw: bytes) -> bytes:
    """Trim up to 3 trailing bytes if a multi-byte UTF-8 char was sliced at sample end."""
    if not raw:
        return raw
    for trim in range(0, min(4, len(raw))):
        candidate = raw if trim == 0 else raw[:-trim]
        try:
            candidate.decode("utf-8")
            return candidate
        except UnicodeDecodeError:
            continue
    return raw


def _detect_bom(raw: bytes) -> Optional[tuple[str, str]]:
    """Return (python_codec, display_label) if raw begins with a Unicode BOM."""
    if raw.startswith(codecs.BOM_UTF8):
        return ("utf-8-sig", "UTF-8 (with BOM)")
    if raw.startswith(b"\xff\xfe\x00\x00"):
        return ("utf-32-le", "UTF-32 LE")
    if raw.startswith(b"\x00\x00\xfe\xff"):
        return ("utf-32-be", "UTF-32 BE")
    if raw.startswith(codecs.BOM_UTF16_LE):
        return ("utf-16-le", "UTF-16 LE")
    if raw.startswith(codecs.BOM_UTF16_BE):
        return ("utf-16-be", "UTF-16 BE")
    return None


def repair_mojibake_text(text: str) -> str:
    """Repair double-encoded UTF-8 mojibake safely line-by-line or token-by-token.

    Only re-decodes segments where encoding back through cp1252/latin1 produces
    strictly valid UTF-8 and actually contains multi-byte characters.
    """
    if not text or not _MOJIBAKE_PATTERN.search(text):
        return text

    def _try_fix(segment: str) -> Optional[str]:
        for single_byte in ("latin1", "cp1252"):
            try:
                raw_bytes = segment.encode(single_byte)
                fixed = raw_bytes.decode("utf-8")
                if fixed != segment:
                    return fixed
            except (UnicodeEncodeError, UnicodeDecodeError):
                continue
        return None

    # Fast path: whole string cleanly repairs
    whole_fixed = _try_fix(text)
    if whole_fixed is not None:
        return whole_fixed

    # Mixed file path: repair only non-ASCII runs so clean UTF-8 elsewhere stays untouched
    out: list[str] = []
    pos = 0
    for match in re.finditer(r"[^\x00-\x7f]+", text):
        start, end = match.span()
        if start > pos:
            out.append(text[pos:start])
        token = match.group(0)
        fixed_token = _try_fix(token)
        out.append(fixed_token if fixed_token is not None else token)
        pos = end
    if pos < len(text):
        out.append(text[pos:])
    return "".join(out)


def _detect_encoding(raw: bytes) -> tuple[str, str, bool, str]:
    """Detect encoding and return (codec, label, has_bom, decoded_sample)."""
    bom = _detect_bom(raw)
    if bom:
        codec, label = bom
        # Trim up to 3 bytes if sample hit mid-char
        for trim in range(0, 4):
            chunk = raw if trim == 0 else raw[:-trim]
            try:
                return (codec, label, True, chunk.decode(codec))
            except UnicodeDecodeError:
                continue
        return (codec, label, True, raw.decode(codec, errors="replace"))

    # Check strict UTF-8
    trimmed = _trim_incomplete_utf8(raw)
    try:
        text = trimmed.decode("utf-8")
        return ("utf-8", "UTF-8", False, text)
    except UnicodeDecodeError:
        pass

    # Fallback using charset_normalizer
    best = from_bytes(raw).best()
    if best is not None:
        enc = best.encoding
        # For Western MySQL/Windows CSVs, charset_normalizer can misclassify short
        # cp1252 samples as DOS codepages (cp437/cp850) or iso8859_1/latin_1.
        has_cp1252_punct = any(b in raw for b in (0x80, 0x85, 0x91, 0x92, 0x93, 0x94, 0x96, 0x97, 0x99))
        if enc in ("ascii", "latin_1", "iso8859_1", "cp437", "cp850", "cp858") or (
            has_cp1252_punct and enc in ("mac_roman", "cp1250", "cp1254", "cp1258")
        ):
            enc = "cp1252"
        label_map = {
            "cp1252": "Windows-1252 / Latin-1",
            "utf_16": "UTF-16",
            "utf_16_le": "UTF-16 LE",
            "utf_16_be": "UTF-16 BE",
        }
        label = label_map.get(enc, enc.upper())
        try:
            text = raw.decode(enc)
            return (enc, label, False, text)
        except UnicodeDecodeError:
            pass

    return ("cp1252", "Windows-1252 (Fallback)", False, raw.decode("cp1252", errors="replace"))


def _detect_delimiter(sample_text: str) -> tuple[str, str, int]:
    """Infer the most consistent delimiter across non-empty sample lines."""
    lines = [ln for ln in sample_text.splitlines()[:40] if ln.strip()]
    if not lines:
        return (",", "Comma (,)", 1)

    candidates = [
        (",", "Comma (,)"),
        ("\t", "Tab (TSV)"),
        (";", "Semicolon (;)"),
        ("|", "Pipe (|)"),
    ]

    best_delim = ","
    best_label = "Comma (,)"
    best_score = -1.0
    best_cols = 1

    for delim, label in candidates:
        counts = []
        in_quotes = False
        for ln in lines[:25]:
            c = 1
            in_quotes = False
            i = 0
            n = len(ln)
            while i < n:
                ch = ln[i]
                if ch == "\\":
                    i += 2
                    continue
                if ch == '"':
                    in_quotes = not in_quotes
                elif ch == delim and not in_quotes:
                    c += 1
                i += 1
            counts.append(c)

        avg_cols = sum(counts) / len(counts)
        if avg_cols <= 1.0:
            continue
        # Reward consistency (low variance) and >1 column
        mode_count = max(set(counts), key=counts.count)
        consistency = counts.count(mode_count) / len(counts)
        score = consistency * 100.0 + min(avg_cols, 50.0) * 0.5
        if score > best_score:
            best_score = score
            best_delim = delim
            best_label = label
            best_cols = mode_count

    return (best_delim, best_label, best_cols)


def _detect_mojibake(sample_text: str) -> bool:
    """Return True when double-encoded UTF-8 mojibake is confidently present."""
    matches = _MOJIBAKE_PATTERN.findall(sample_text)
    if not matches:
        return False
    repaired = repair_mojibake_text(sample_text)
    if repaired == sample_text:
        return False
    # Verify mojibake count significantly drops after repair
    after_matches = _MOJIBAKE_PATTERN.findall(repaired)
    return len(after_matches) < len(matches)


def _count_exact_csv_rows(source: Union[str, bytes], quotechar: str, mysql_escapes: bool) -> int:
    """Count exact logical CSV records in a fast streaming binary pass."""
    q_byte = ord(quotechar)
    bs_byte = ord("\\")
    nl_byte = 10
    in_quotes = False
    count = 0
    last_byte = nl_byte
    any_bytes = False

    def _scan_chunk(chunk: bytes) -> None:
        nonlocal in_quotes, count, last_byte, any_bytes
        if not chunk:
            return
        any_bytes = True
        last_byte = chunk[-1]
        if q_byte not in chunk and (not mysql_escapes or bs_byte not in chunk) and not in_quotes:
            count += chunk.count(nl_byte)
            return
        i = 0
        n = len(chunk)
        while i < n:
            b = chunk[i]
            if mysql_escapes and b == bs_byte:
                i += 2
                continue
            if b == q_byte:
                in_quotes = not in_quotes
            elif b == nl_byte and not in_quotes:
                count += 1
            i += 1

    if isinstance(source, (bytes, bytearray)):
        _scan_chunk(bytes(source))
    else:
        with open(source, "rb") as f:
            while True:
                buf = f.read(4 * 1024 * 1024)
                if not buf:
                    break
                _scan_chunk(buf)

    if any_bytes and last_byte != nl_byte:
        count += 1
    return count


def detect_csv_profile(source: Union[str, bytes]) -> DetectionResult:
    """Inspect a CSV file path or raw bytes to build an exact conversion profile."""
    if isinstance(source, (bytes, bytearray)):
        file_size = len(source)
        raw = bytes(source[:SAMPLE_SIZE_BYTES])
    else:
        file_size = os.path.getsize(source)
        with open(source, "rb") as f:
            raw = f.read(SAMPLE_SIZE_BYTES)

    codec, enc_label, has_bom, sample_text = _detect_encoding(raw)
    mojibake_detected = _detect_mojibake(sample_text)
    text_for_sniff = repair_mojibake_text(sample_text) if mojibake_detected else sample_text

    delimiter, delim_label, sample_cols = _detect_delimiter(text_for_sniff)

    has_null_tokens = bool(_MYSQL_NULL_PATTERN.search(text_for_sniff))
    has_backslash_escapes = bool(_MYSQL_ESCAPE_PATTERN.search(text_for_sniff))
    has_rfc_double_quotes = '""' in text_for_sniff
    mysql_escapes = has_null_tokens or (has_backslash_escapes and not has_rfc_double_quotes)

    if "\r\n" in sample_text:
        line_ending = "CRLF (\\r\\n)"
    elif "\r" in sample_text and "\n" not in sample_text:
        line_ending = "CR (\\r)"
    else:
        line_ending = "LF (\\n)"

    # Count exact logical records cleanly in streaming pass (skip for UTF-16 byte scan, use line count)
    if "utf-16" in codec or "utf-32" in codec:
        if isinstance(source, (bytes, bytearray)):
            decoded_all = bytes(source).decode(codec, errors="replace")
            estimated_rows = len(decoded_all.splitlines())
        else:
            with open(source, "r", encoding=codec, errors="replace") as tf:
                estimated_rows = sum(1 for _ in tf)
    else:
        estimated_rows = _count_exact_csv_rows(source, '"', mysql_escapes)

    return DetectionResult(
        encoding=codec,
        encoding_label=enc_label,
        has_bom=has_bom,
        mojibake_detected=mojibake_detected,
        delimiter=delimiter,
        delimiter_label=delim_label,
        mysql_escapes=mysql_escapes,
        has_null_tokens=has_null_tokens,
        quotechar='"',
        line_ending=line_ending,
        file_size_bytes=file_size,
        estimated_rows=estimated_rows,
        sample_columns=sample_cols,
    )
