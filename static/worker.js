/* PureSheet In-Browser Streaming MySQL CSV -> Exact XLSX Web Worker */
"use strict";

const SAMPLE_BYTES = 256 * 1024;
const READ_CHUNK_BYTES = 4 * 1024 * 1024; // 4 MB slices for constant low memory
const EXCEL_MAX_ROWS_PER_SHEET = 1048576;
const EXCEL_MAX_COLS = 16384;
const EXCEL_MAX_CELL_CHARS = 32767;

const textEncoder = new TextEncoder();

// Precompute IEEE 802.3 CRC-32 lookup table
const CRC_TABLE = new Uint32Array(256);
for (let i = 0; i < 256; i++) {
  let c = i;
  for (let k = 0; k < 8; k++) {
    c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
  }
  CRC_TABLE[i] = c >>> 0;
}

function updateCrc32(crc, bytes) {
  let c = crc ^ 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

// Precompute first 512 Excel column letters (A .. SQL)
const COL_LETTERS = new Array(512);
function colIndexToLetter(idx) {
  if (idx < 512 && COL_LETTERS[idx]) return COL_LETTERS[idx];
  let n = idx + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  if (idx < 512) COL_LETTERS[idx] = out;
  return out;
}
for (let i = 0; i < 512; i++) colIndexToLetter(i);

// Reverse map for Windows-1252 0x80..0x9F codepoints (for mojibake repair)
const CP1252_REVERSE = new Map([
  [0x20ac, 0x80], [0x201a, 0x82], [0x0192, 0x83], [0x201e, 0x84],
  [0x2026, 0x85], [0x2020, 0x86], [0x2021, 0x87], [0x02c6, 0x88],
  [0x2030, 0x89], [0x0160, 0x8a], [0x2039, 0x8b], [0x0152, 0x8c],
  [0x017d, 0x8e], [0x2018, 0x91], [0x2019, 0x92], [0x201c, 0x93],
  [0x201d, 0x94], [0x2022, 0x95], [0x2013, 0x96], [0x2014, 0x97],
  [0x02dc, 0x98], [0x2122, 0x99], [0x0161, 0x9a], [0x203a, 0x9b],
  [0x0153, 0x9c], [0x017e, 0x9e], [0x0178, 0x9f],
]);

const MOJIBAKE_RE = /(?:Ã[\x80-\xbf]|Â[\x80-\xbf]|â[\x80-\xbf]{1,2}|ðŸ[\x80-\xbf]{1,2}|à¤[\x80-\xbf]|ä¸[\x80-\xbf])/;
const MOJIBAKE_RUN_RE = /[^\x00-\x7f]+/g;
const MYSQL_NULL_RE = /(?:^|[,\t;|])\\N(?:$|[,\t;|])/m;
const MYSQL_ESCAPE_RE = /\\["\\nrt0]/;
const ILLEGAL_XML_RE = /[\x00-\x08\x0b\x0c\x0e-\x1f]/g;
const utf8FatalDecoder = new TextDecoder("utf-8", { fatal: true });

function tryFixMojibakeSegment(seg) {
  const bytes = new Uint8Array(seg.length);
  for (let i = 0; i < seg.length; i++) {
    const code = seg.charCodeAt(i);
    if (code <= 0xff) {
      bytes[i] = code;
    } else if (CP1252_REVERSE.has(code)) {
      bytes[i] = CP1252_REVERSE.get(code);
    } else {
      return null;
    }
  }
  try {
    const fixed = utf8FatalDecoder.decode(bytes);
    return fixed !== seg ? fixed : null;
  } catch (_) {
    return null;
  }
}

function repairMojibakeText(text) {
  if (!text || !MOJIBAKE_RE.test(text)) return text;
  const whole = tryFixMojibakeSegment(text);
  if (whole !== null) return whole;
  return text.replace(MOJIBAKE_RUN_RE, (run) => tryFixMojibakeSegment(run) ?? run);
}

function xmlEscape(str) {
  let out = str;
  if (out.indexOf("&") !== -1) out = out.replace(/&/g, "&amp;");
  if (out.indexOf("<") !== -1) out = out.replace(/</g, "&lt;");
  if (out.indexOf(">") !== -1) out = out.replace(/>/g, "&gt;");
  return out;
}

function trimIncompleteUtf8(bytes) {
  for (let trim = 0; trim < Math.min(4, bytes.length); trim++) {
    const view = trim === 0 ? bytes : bytes.subarray(0, bytes.length - trim);
    try {
      return utf8FatalDecoder.decode(view);
    } catch (_) {
      continue;
    }
  }
  return null;
}

function detectEncoding(rawBytes) {
  if (rawBytes.length >= 3 && rawBytes[0] === 0xef && rawBytes[1] === 0xbb && rawBytes[2] === 0xbf) {
    const text = new TextDecoder("utf-8").decode(rawBytes.subarray(3));
    return { encoding: "utf-8", label: "UTF-8 (BOM)", hasBom: true, bomLen: 3, text };
  }
  if (rawBytes.length >= 2 && rawBytes[0] === 0xff && rawBytes[1] === 0xfe) {
    const text = new TextDecoder("utf-16le").decode(rawBytes.subarray(2));
    return { encoding: "utf-16le", label: "UTF-16 LE", hasBom: true, bomLen: 2, text };
  }
  if (rawBytes.length >= 2 && rawBytes[0] === 0xfe && rawBytes[1] === 0xff) {
    const text = new TextDecoder("utf-16be").decode(rawBytes.subarray(2));
    return { encoding: "utf-16be", label: "UTF-16 BE", hasBom: true, bomLen: 2, text };
  }

  const strictUtf8 = trimIncompleteUtf8(rawBytes);
  if (strictUtf8 !== null) {
    return { encoding: "utf-8", label: "UTF-8", hasBom: false, bomLen: 0, text: strictUtf8 };
  }

  const win1252 = new TextDecoder("windows-1252").decode(rawBytes);
  return { encoding: "windows-1252", label: "Windows-1252 / Latin-1", hasBom: false, bomLen: 0, text: win1252 };
}

function detectDelimiter(sampleText) {
  const lines = sampleText.split(/\r?\n/).filter((l) => l.trim().length > 0).slice(0, 25);
  if (!lines.length) return { delimiter: ",", label: "Comma (,)", cols: 1 };

  const candidates = [
    [",", "Comma (,)"],
    ["\t", "Tab (TSV)"],
    [";", "Semicolon (;)"],
    ["|", "Pipe (|)"],
  ];

  let bestDelim = ",";
  let bestLabel = "Comma (,)";
  let bestScore = -1;
  let bestCols = 1;

  for (const [delim, label] of candidates) {
    const counts = [];
    for (const ln of lines) {
      let c = 1;
      let inQuotes = false;
      for (let i = 0; i < ln.length; i++) {
        const ch = ln[i];
        if (ch === "\\") {
          i += 1;
          continue;
        }
        if (ch === '"') {
          inQuotes = !inQuotes;
        } else if (ch === delim && !inQuotes) {
          c += 1;
        }
      }
      counts.push(c);
    }

    const avg = counts.reduce((a, b) => a + b, 0) / counts.length;
    if (avg <= 1) continue;

    const freq = new Map();
    let mode = counts[0];
    let modeCount = 0;
    for (const v of counts) {
      const n = (freq.get(v) || 0) + 1;
      freq.set(v, n);
      if (n > modeCount) {
        modeCount = n;
        mode = v;
      }
    }
    const consistency = modeCount / counts.length;
    const score = consistency * 100 + Math.min(avg, 50) * 0.5;
    if (score > bestScore) {
      bestScore = score;
      bestDelim = delim;
      bestLabel = label;
      bestCols = mode;
    }
  }

  return { delimiter: bestDelim, label: bestLabel, cols: bestCols };
}

function hasOpenQuote(line, mysqlEscapes) {
  if (line.indexOf('"') === -1) return false;
  let inQuotes = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (mysqlEscapes && ch === "\\") {
      i += 1;
      continue;
    }
    if (ch === '"') {
      if (!mysqlEscapes && i + 1 < line.length && line[i + 1] === '"') {
        i += 1;
        continue;
      }
      inQuotes = !inQuotes;
    }
  }
  return inQuotes;
}

const MYSQL_ESC = { n: "\n", r: "\r", t: "\t", "0": "\x00", "\\": "\\", '"': '"', "'": "'" };

function parseCsvRecord(record, delimiter, mysqlEscapes) {
  if (record.endsWith("\r\n")) record = record.slice(0, -2);
  else if (record.endsWith("\n") || record.endsWith("\r")) record = record.slice(0, -1);

  if (!record) return [""];

  if (record.indexOf('"') === -1 && (!mysqlEscapes || record.indexOf("\\") === -1)) {
    return record.split(delimiter);
  }

  const fields = [];
  let buf = "";
  let inQuotes = false;
  let wasQuoted = false;
  let isNullToken = false;

  for (let i = 0; i < record.length; i++) {
    const ch = record[i];

    if (inQuotes) {
      if (mysqlEscapes && ch === "\\") {
        if (i + 1 < record.length) {
          const nxt = record[i + 1];
          buf += MYSQL_ESC[nxt] ?? (nxt === delimiter ? delimiter : nxt);
          i += 1;
        } else {
          buf += "\\";
        }
        continue;
      }
      if (ch === '"') {
        if (i + 1 < record.length && record[i + 1] === '"') {
          buf += '"';
          i += 1;
          continue;
        }
        inQuotes = false;
        continue;
      }
      buf += ch;
      continue;
    }

    if (ch === delimiter) {
      fields.push(isNullToken && !wasQuoted ? "" : buf);
      buf = "";
      wasQuoted = false;
      isNullToken = false;
      continue;
    }

    if (ch === '"' && buf.length === 0 && !wasQuoted) {
      inQuotes = true;
      wasQuoted = true;
      continue;
    }

    if (mysqlEscapes && ch === "\\") {
      if (i + 1 < record.length) {
        const nxt = record[i + 1];
        if (nxt === "N" && !wasQuoted && buf.length === 0 && (i + 2 === record.length || record[i + 2] === delimiter)) {
          isNullToken = true;
          i += 1;
          continue;
        }
        buf += MYSQL_ESC[nxt] ?? (nxt === delimiter ? delimiter : nxt);
        i += 1;
      } else {
        buf += "\\";
      }
      continue;
    }

    buf += ch;
  }

  fields.push(isNullToken && !wasQuoted ? "" : buf);
  return fields;
}

async function* streamCsvRows(file, profile) {
  const decoder = new TextDecoder(profile.encoding);
  let offset = profile.bomLen || 0;
  let carry = "";
  let pendingRecord = "";
  let inMultilineQuote = false;

  while (offset < file.size) {
    const slice = file.slice(offset, offset + READ_CHUNK_BYTES);
    const buf = await slice.arrayBuffer();
    offset += buf.byteLength;
    const isLastChunk = offset >= file.size;
    const textChunk = carry + decoder.decode(buf, { stream: !isLastChunk });

    let lineStart = 0;
    for (let i = 0; i < textChunk.length; i++) {
      if (textChunk.charCodeAt(i) === 10) {
        const line = textChunk.slice(lineStart, i + 1);
        lineStart = i + 1;

        if (inMultilineQuote) {
          pendingRecord += line;
          inMultilineQuote = hasOpenQuote(pendingRecord, profile.mysqlEscapes);
          if (!inMultilineQuote) {
            const row = parseCsvRecord(pendingRecord, profile.delimiter, profile.mysqlEscapes);
            pendingRecord = "";
            yield { row, bytesOffset: offset - (textChunk.length - lineStart) };
          }
        } else if (hasOpenQuote(line, profile.mysqlEscapes)) {
          pendingRecord = line;
          inMultilineQuote = true;
        } else {
          const row = parseCsvRecord(line, profile.delimiter, profile.mysqlEscapes);
          yield { row, bytesOffset: offset - (textChunk.length - lineStart) };
        }
      }
    }

    carry = textChunk.slice(lineStart);
  }

  const tail = pendingRecord + carry;
  if (tail.length > 0) {
    const row = parseCsvRecord(tail, profile.delimiter, profile.mysqlEscapes);
    yield { row, bytesOffset: file.size };
  }
}

async function countExactRecordsFast(file, encoding, mysqlEscapes) {
  if (file.size === 0) return 0;
  // For UTF-16, stream decoded lines directly
  if (encoding === "utf-16le" || encoding === "utf-16be") {
    let cnt = 0;
    const decoder = new TextDecoder(encoding);
    let offset = 2;
    let carry = "";
    let pending = "";
    let inQ = false;
    while (offset < file.size) {
      const buf = await file.slice(offset, offset + READ_CHUNK_BYTES).arrayBuffer();
      offset += buf.byteLength;
      const chunk = carry + decoder.decode(buf, { stream: offset < file.size });
      let start = 0;
      for (let i = 0; i < chunk.length; i++) {
        if (chunk.charCodeAt(i) === 10) {
          const line = chunk.slice(start, i + 1);
          start = i + 1;
          if (inQ) {
            pending += line;
            inQ = hasOpenQuote(pending, mysqlEscapes);
            if (!inQ) {
              cnt++;
              pending = "";
            }
          } else if (hasOpenQuote(line, mysqlEscapes)) {
            pending = line;
            inQ = true;
          } else {
            cnt++;
          }
        }
      }
      carry = chunk.slice(start);
    }
    if ((pending + carry).length > 0) cnt++;
    return cnt;
  }

  // Fast byte-level quote-aware newline scan for UTF-8 / Windows-1252
  let offset = 0;
  let inQuotes = false;
  let count = 0;
  let lastByte = 10;
  let escapeNext = false;

  while (offset < file.size) {
    const buf = await file.slice(offset, offset + READ_CHUNK_BYTES).arrayBuffer();
    const bytes = new Uint8Array(buf);
    offset += bytes.byteLength;
    if (bytes.length === 0) break;
    lastByte = bytes[bytes.length - 1];

    if (!inQuotes && !escapeNext && bytes.indexOf(34) === -1 && (!mysqlEscapes || bytes.indexOf(92) === -1)) {
      let idx = -1;
      while ((idx = bytes.indexOf(10, idx + 1)) !== -1) {
        count++;
      }
    } else {
      for (let i = 0; i < bytes.length; i++) {
        const b = bytes[i];
        if (escapeNext) {
          escapeNext = false;
          continue;
        }
        if (mysqlEscapes && b === 92) {
          escapeNext = true;
          continue;
        }
        if (b === 34) {
          inQuotes = !inQuotes;
        } else if (b === 10 && !inQuotes) {
          count++;
        }
      }
    }
  }
  if (lastByte !== 10) count++;
  return count;
}

async function inspectFile(file) {
  const sampleBuf = await file.slice(0, Math.min(SAMPLE_BYTES, file.size)).arrayBuffer();
  const rawBytes = new Uint8Array(sampleBuf);
  const encInfo = detectEncoding(rawBytes);

  const mojibakeDetected = MOJIBAKE_RE.test(encInfo.text) && repairMojibakeText(encInfo.text) !== encInfo.text;
  const sniffText = mojibakeDetected ? repairMojibakeText(encInfo.text) : encInfo.text;
  const delimInfo = detectDelimiter(sniffText);

  const hasNullTokens = MYSQL_NULL_RE.test(sniffText);
  const hasBackslashEscapes = MYSQL_ESCAPE_RE.test(sniffText);
  const hasRfcDoubleQuotes = sniffText.indexOf('""') !== -1;
  const mysqlEscapes = hasNullTokens || (hasBackslashEscapes && !hasRfcDoubleQuotes);

  const profile = {
    encoding: encInfo.encoding,
    encoding_label: encInfo.label,
    bomLen: encInfo.bomLen,
    mojibake_detected: mojibakeDetected,
    delimiter: delimInfo.delimiter,
    delimiter_label: delimInfo.label,
    mysqlEscapes,
    mysql_escapes: mysqlEscapes,
    file_size_bytes: file.size,
    estimated_rows: 0,
    total_rows: 0,
    data_rows: 0,
    sample_columns: delimInfo.cols,
  };

  // Collect first 26 preview rows (header + 25 data rows) & exact column count
  const previewRows = [];
  let maxCols = delimInfo.cols;
  for await (const { row } of streamCsvRows(file, profile)) {
    if (row.length > maxCols) maxCols = row.length;
    const displayRow = row.slice(0, 40).map((c) => {
      const clean = mojibakeDetected ? repairMojibakeText(c) : c;
      return clean.length > 500 ? clean.slice(0, 500) + "…" : clean;
    });
    previewRows.push(displayRow);
    if (previewRows.length >= 26) break;
  }

  const exactTotalRows = await countExactRecordsFast(file, encInfo.encoding, mysqlEscapes);
  profile.total_rows = exactTotalRows;
  profile.data_rows = Math.max(0, exactTotalRows - 1);
  profile.estimated_rows = exactTotalRows;
  profile.sample_columns = maxCols;

  return { profile, preview: { rows: previewRows } };
}

// ---------------- Streaming ZIP + OpenXML XLSX Builder ----------------

function buildStylesXml() {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="2">' +
    '<font><sz val="11"/><color rgb="FF0F172A"/><name val="Calibri"/></font>' +
    '<font><b/><sz val="11"/><color rgb="FF1E3A8A"/><name val="Calibri"/></font>' +
    "</fonts>" +
    '<fills count="3">' +
    '<fill><patternFill patternType="none"/></fill>' +
    '<fill><patternFill patternType="gray125"/></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFEFF6FF"/></patternFill></fill>' +
    "</fills>" +
    '<borders count="2">' +
    "<border><left/><right/><top/><bottom/><diagonal/></border>" +
    '<border><left/><right/><top/><bottom style="thin"><color rgb="FFBFDBFE"/></bottom><diagonal/></border>' +
    "</borders>" +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="3">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"><alignment vertical="center"/></xf>' +
    '<xf numFmtId="49" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyNumberFormat="1"><alignment vertical="center"/></xf>' +
    "</cellXfs>" +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    "</styleSheet>"
  );
}

function buildContentTypesXml(sheetCount) {
  let overrides =
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>';
  for (let i = 1; i <= sheetCount; i++) {
    overrides += `<Override PartName="/xl/worksheets/sheet${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`;
  }
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    overrides +
    "</Types>"
  );
}

function buildRootRelsXml() {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
    "</Relationships>"
  );
}

function buildWorkbookRelsXml(sheetCount) {
  let rels = "";
  for (let i = 1; i <= sheetCount; i++) {
    rels += `<Relationship Id="rId${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i}.xml"/>`;
  }
  rels += `<Relationship Id="rId${sheetCount + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`;
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    rels +
    "</Relationships>"
  );
}

function buildWorkbookXml(sheetNames) {
  const sheets = sheetNames
    .map((name, idx) => `<sheet name="${xmlEscape(name)}" sheetId="${idx + 1}" r:id="rId${idx + 1}"/>`)
    .join("");
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    `<sheets>${sheets}</sheets></workbook>`
  );
}

function buildSheetHeaderXml(colWidths) {
  const colsXml = colWidths.length
    ? "<cols>" +
      colWidths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w.toFixed(1)}" customWidth="1"/>`).join("") +
      "</cols>"
    : "";
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<sheetViews><sheetView tabSelected="1" workbookViewId="0">' +
    '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' +
    "</sheetView></sheetViews>" +
    colsXml +
    "<sheetData>"
  );
}

function buildSheetFooterXml(maxCol, lastRow) {
  const af =
    maxCol > 0 && lastRow > 0
      ? `<autoFilter ref="A1:${colIndexToLetter(maxCol - 1)}${lastRow}"/>`
      : "";
  return `</sheetData>${af}</worksheet>`;
}

class StreamingZipArchive {
  constructor() {
    this.parts = [];
    this.offset = 0;
    this.entries = [];
    this.supportsDeflate = typeof CompressionStream === "function";
  }

  _pushBytes(bytes) {
    this.parts.push(bytes);
    this.offset += bytes.byteLength;
  }

  async addSmallTextEntry(name, text) {
    const writer = this.openStreamingEntry(name);
    await writer.writeBytes(textEncoder.encode(text));
    await writer.close();
  }

  openStreamingEntry(name) {
    const nameBytes = textEncoder.encode(name);
    const localOffset = this.offset;
    const method = this.supportsDeflate ? 8 : 0;
    // Bit 3 (0x0008): Data descriptor follows compressed data; Bit 11 (0x0800): UTF-8 filename
    const flags = 0x0808;

    const lfh = new Uint8Array(30 + nameBytes.length);
    const view = new DataView(lfh.buffer);
    view.setUint32(0, 0x04034b50, true);
    view.setUint16(4, 20, true); // version needed 2.0
    view.setUint16(6, flags, true);
    view.setUint16(8, method, true);
    view.setUint16(10, 0, true);
    view.setUint16(12, 0x5421, true);
    view.setUint32(14, 0, true); // crc in descriptor
    view.setUint32(18, 0, true); // compSize in descriptor
    view.setUint32(22, 0, true); // uncompSize in descriptor
    view.setUint16(26, nameBytes.length, true);
    view.setUint16(28, 0, true);
    lfh.set(nameBytes, 30);
    this._pushBytes(lfh);

    let crc = 0;
    let uncompSize = 0;
    let compSize = 0;
    const archive = this;

    let compWriter = null;
    let readerDone = null;
    if (this.supportsDeflate) {
      const cs = new CompressionStream("deflate-raw");
      compWriter = cs.writable.getWriter();
      const reader = cs.readable.getReader();
      readerDone = (async () => {
        while (true) {
          const { value, done } = await reader.read();
          if (done) break;
          if (value && value.byteLength > 0) {
            compSize += value.byteLength;
            archive._pushBytes(value);
          }
        }
      })();
    }

    return {
      async writeBytes(bytes) {
        if (!bytes || bytes.byteLength === 0) return;
        crc = updateCrc32(crc, bytes);
        uncompSize += bytes.byteLength;
        if (compWriter) {
          await compWriter.write(bytes);
        } else {
          compSize += bytes.byteLength;
          archive._pushBytes(bytes);
        }
      },
      async close() {
        if (compWriter) {
          await compWriter.close();
          await readerDone;
        }
        // Data Descriptor (16 bytes)
        const dd = new Uint8Array(16);
        const dv = new DataView(dd.buffer);
        dv.setUint32(0, 0x08074b50, true);
        dv.setUint32(4, crc >>> 0, true);
        dv.setUint32(8, compSize >>> 0, true);
        dv.setUint32(12, uncompSize >>> 0, true);
        archive._pushBytes(dd);

        archive.entries.push({
          nameBytes,
          method,
          flags,
          crc: crc >>> 0,
          compSize,
          uncompSize,
          localOffset,
        });
      },
    };
  }

  finishBlob() {
    const cdOffset = this.offset;
    for (const e of this.entries) {
      const cd = new Uint8Array(46 + e.nameBytes.length);
      const dv = new DataView(cd.buffer);
      dv.setUint32(0, 0x02014b50, true);
      dv.setUint16(4, 20, true);
      dv.setUint16(6, 20, true);
      dv.setUint16(8, e.flags, true);
      dv.setUint16(10, e.method, true);
      dv.setUint16(12, 0, true);
      dv.setUint16(14, 0x5421, true);
      dv.setUint32(16, e.crc, true);
      dv.setUint32(20, e.compSize >>> 0, true);
      dv.setUint32(24, e.uncompSize >>> 0, true);
      dv.setUint16(28, e.nameBytes.length, true);
      dv.setUint16(30, 0, true);
      dv.setUint16(32, 0, true);
      dv.setUint16(34, 0, true);
      dv.setUint16(36, 0, true);
      dv.setUint32(38, 0, true);
      dv.setUint32(42, e.localOffset >>> 0, true);
      cd.set(e.nameBytes, 46);
      this._pushBytes(cd);
    }
    const cdSize = this.offset - cdOffset;

    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, this.entries.length, true);
    ev.setUint16(10, this.entries.length, true);
    ev.setUint32(12, cdSize >>> 0, true);
    ev.setUint32(16, cdOffset >>> 0, true);
    ev.setUint16(20, 0, true);
    this._pushBytes(eocd);

    return new Blob(this.parts, {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
  }
}

async function convertFileToXlsx(file, profile) {
  const tStart = performance.now();
  const totalBytes = Math.max(1, file.size);

  // Quick 300-row sample pass for column widths & header row
  const colWidths = [];
  let headerRow = null;
  let sampleCount = 0;
  for await (const { row } of streamCsvRows(file, profile)) {
    if (sampleCount === 0) headerRow = row.slice();
    while (colWidths.length < Math.min(row.length, EXCEL_MAX_COLS)) {
      colWidths.push(12.0);
    }
    for (let c = 0; c < Math.min(row.length, EXCEL_MAX_COLS); c++) {
      const val = profile.mojibake_detected ? repairMojibakeText(row[c]) : row[c];
      const firstLineLen = val ? val.split("\n", 1)[0].length : 0;
      const target = Math.min(52, Math.max(11, firstLineLen + 4));
      if (target > colWidths[c]) colWidths[c] = target;
    }
    sampleCount++;
    if (sampleCount >= 300) break;
  }

  const zip = new StreamingZipArchive();
  await zip.addSmallTextEntry("_rels/.rels", buildRootRelsXml());
  await zip.addSmallTextEntry("xl/styles.xml", buildStylesXml());

  const sheetNames = [];
  const outputPreviewRows = [];
  let sheetIdx = 1;
  let rowInSheet = 0;
  let totalRows = 0;
  let dataRows = 0;
  let cellsWritten = 0;
  let maxColSeen = colWidths.length;

  let sheetWriter = null;
  let batch = [];

  async function openSheet(idx) {
    const name = idx === 1 ? "Data" : `Data_${idx}`;
    sheetNames.push(name);
    sheetWriter = zip.openStreamingEntry(`xl/worksheets/sheet${idx}.xml`);
    await sheetWriter.writeBytes(textEncoder.encode(buildSheetHeaderXml(colWidths)));
  }

  async function flushBatch() {
    if (batch.length > 0) {
      await sheetWriter.writeBytes(textEncoder.encode(batch.join("")));
      batch.length = 0;
    }
  }

  async function closeSheet(lastR) {
    await flushBatch();
    await sheetWriter.writeBytes(textEncoder.encode(buildSheetFooterXml(maxColSeen, lastR)));
    await sheetWriter.close();
  }

  function formatRowXml(rNum, rowVals, isHeader, capturePreview) {
    const nCols = Math.min(rowVals.length, EXCEL_MAX_COLS);
    if (nCols > maxColSeen) maxColSeen = nCols;
    const style = isHeader ? ' s="2"' : ' s="1"';
    let xml = isHeader ? `<row r="${rNum}" ht="24" customHeight="1">` : `<row r="${rNum}">`;
    const previewRow = capturePreview ? [] : null;

    for (let c = 0; c < nCols; c++) {
      let val = rowVals[c];
      if (!val) {
        if (previewRow && c < 40) previewRow.push("");
        continue;
      }
      if (profile.mojibake_detected) val = repairMojibakeText(val);
      if (ILLEGAL_XML_RE.test(val)) val = val.replace(ILLEGAL_XML_RE, "");
      if (!val) {
        if (previewRow && c < 40) previewRow.push("");
        continue;
      }
      if (val.length > EXCEL_MAX_CELL_CHARS) val = val.slice(0, EXCEL_MAX_CELL_CHARS);

      if (previewRow && c < 40) {
        previewRow.push(val.length > 500 ? val.slice(0, 500) + "…" : val);
      }
      cellsWritten++;
      const ref = colIndexToLetter(c) + rNum;
      xml += `<c r="${ref}"${style} t="inlineStr"><is><t xml:space="preserve">${xmlEscape(val)}</t></is></c>`;
    }
    if (previewRow) outputPreviewRows.push(previewRow);
    xml += "</row>";
    return xml;
  }

  await openSheet(sheetIdx);
  let lastReport = tStart;

  for await (const { row, bytesOffset } of streamCsvRows(file, profile)) {
    const isHdr = totalRows === 0;
    totalRows++;
    if (!isHdr) dataRows++;

    if (rowInSheet >= EXCEL_MAX_ROWS_PER_SHEET) {
      await closeSheet(rowInSheet);
      sheetIdx++;
      await openSheet(sheetIdx);
      rowInSheet = 0;
      if (headerRow) {
        rowInSheet++;
        batch.push(formatRowXml(rowInSheet, headerRow, true, false));
      }
    }

    rowInSheet++;
    batch.push(formatRowXml(rowInSheet, row, isHdr, outputPreviewRows.length < 26));

    if (batch.length >= 2500) {
      await flushBatch();
      const now = performance.now();
      if (now - lastReport >= 110) {
        const elapsed = Math.max(0.001, (now - tStart) / 1000);
        self.postMessage({
          type: "progress",
          progress: Math.min(0.98, bytesOffset / totalBytes),
          stats: {
            total_rows: totalRows,
            data_rows: dataRows,
            elapsed_seconds: Number(elapsed.toFixed(2)),
            rows_per_second: Math.round(totalRows / elapsed),
          },
        });
        lastReport = now;
      }
    }
  }

  if (totalRows === 0) {
    batch.push(formatRowXml(1, [""], false, false));
    rowInSheet = 1;
  }

  await closeSheet(rowInSheet);

  await zip.addSmallTextEntry("[Content_Types].xml", buildContentTypesXml(sheetNames.length));
  await zip.addSmallTextEntry("xl/_rels/workbook.xml.rels", buildWorkbookRelsXml(sheetNames.length));
  await zip.addSmallTextEntry("xl/workbook.xml", buildWorkbookXml(sheetNames));

  const blob = zip.finishBlob();
  const elapsedTotal = Math.max(0.001, (performance.now() - tStart) / 1000);

  return {
    blob,
    previewRows: outputPreviewRows,
    stats: {
      total_rows: totalRows,
      data_rows: dataRows,
      columns: maxColSeen,
      cells_written: cellsWritten,
      sheets_created: sheetNames.length,
      elapsed_seconds: Number(elapsedTotal.toFixed(2)),
      rows_per_second: Math.round(totalRows / elapsedTotal),
      output_size_bytes: blob.size,
    },
  };
}

let activeFile = null;
let activeProfile = null;

self.onmessage = async (evt) => {
  const msg = evt.data;
  try {
    if (msg.type === "inspect") {
      activeFile = msg.file;
      const result = await inspectFile(activeFile);
      activeProfile = result.profile;
      self.postMessage({
        type: "inspected",
        filename: activeFile.name,
        profile: result.profile,
        preview: result.preview,
      });
    } else if (msg.type === "convert") {
      if (!activeFile || !activeProfile) throw new Error("No CSV file loaded.");
      const { blob, stats, previewRows } = await convertFileToXlsx(activeFile, activeProfile);
      self.postMessage({ type: "complete", blob, stats, previewRows });
    }
  } catch (err) {
    self.postMessage({ type: "error", error: err?.message || String(err) });
  }
};
