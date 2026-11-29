# PureSheet — Lossless MySQL CSV to Excel Studio

PureSheet converts MySQL CSV extracts into valid `.xlsx` Excel workbooks **without mutating a single character or value**—while streaming **700k–1M+ rows** in seconds using constant memory.

## Why Excel normally corrupts MySQL CSVs (and how PureSheet prevents it)
- **Garbled special characters (`Ã©`, `â‚¹`, `ðŸ`)**: Auto-detects UTF-8, UTF-16, Windows-1252/Latin-1, and automatically repairs double-encoded UTF-8 mojibake.
- **Leading zeros stripped (`00421` → `421`)**: Stores verbatim cells as OpenXML `inlineStr` with explicit Text (`@`) format.
- **Long IDs truncated (`123456789012345678` → `1.23E+17`)**: Preserves arbitrary-length numeric strings verbatim.
- **Dates & formulas mangled (`03-04` → `Mar-04`, `=SUM...` → `#NAME?`)**: Prevents Excel auto-casting and formula execution.
- **MySQL `INTO OUTFILE` escapes (`\N`, `\"`, `\\`, `\n`, `\t`)**: Properly decodes MySQL backslash escapes and `\N` NULL tokens.
- **700k–1M+ rows**: Constant-memory streaming ZIP64 OpenXML writer with automatic multi-sheet splitting at Excel's 1,048,576-row ceiling.

## Quick Start

```bash
./start.sh
```

Or run directly:

```bash
python3 app.py --port 8765
```

Then open `http://127.0.0.1:8765`.

## Tests

```bash
python3 -m unittest discover -s tests -v
```
