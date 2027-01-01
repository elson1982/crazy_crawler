/**
 * Zero-dependency Browser & Node Excel (.xlsx) Workbook Reader/Writer
 * - Writes real multi-sheet OOXML (.xlsx) workbooks with styled headers & column widths
 *   (opens natively in Microsoft Excel, LibreOffice Calc, Apple Numbers, Google Sheets).
 * - Reads both uncompressed (Store) and compressed (Deflate) .xlsx workbooks,
 *   including files edited and re-saved by Microsoft Excel (sharedStrings, inlineStr, numbers, booleans).
 */
(function (root) {
  "use strict";

  /* =========================
   * CRC-32 for ZIP archive
   * ========================= */
  const CRC_TABLE = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    CRC_TABLE[n] = c >>> 0;
  }

  function crc32(bytes) {
    let c = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
      c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
    }
    return (c ^ 0xffffffff) >>> 0;
  }

  const textEncoder = new TextEncoder();
  const textDecoder = new TextDecoder("utf-8");

  function xmlEscape(val) {
    return String(val ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function colIndexToLetter(idx) {
    let s = "";
    let n = idx + 1;
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function colLetterToIndex(letters) {
    let n = 0;
    for (let i = 0; i < letters.length; i++) {
      n = n * 26 + (letters.charCodeAt(i) - 64);
    }
    return n - 1;
  }

  /* =========================
   * Minimal ZIP Writer (Store)
   * ========================= */
  function createZipUint8Array(files) {
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    const now = new Date();
    const dosTime =
      ((now.getHours() & 0x1f) << 11) |
      ((now.getMinutes() & 0x3f) << 5) |
      ((now.getSeconds() >> 1) & 0x1f);
    const dosDate =
      (((Math.max(1980, now.getFullYear()) - 1980) & 0x7f) << 9) |
      (((now.getMonth() + 1) & 0x0f) << 5) |
      (now.getDate() & 0x1f);

    files.forEach(({ name, content }) => {
      const nameBytes = textEncoder.encode(name);
      const dataBytes = typeof content === "string" ? textEncoder.encode(content) : content;
      const crc = crc32(dataBytes);
      const size = dataBytes.length;

      // Local File Header (30 bytes + name)
      const localHeader = new Uint8Array(30 + nameBytes.length);
      const lv = new DataView(localHeader.buffer);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true); // version needed
      lv.setUint16(6, 0x0800, true); // UTF-8 flag
      lv.setUint16(8, 0, true); // compression: Store
      lv.setUint16(10, dosTime, true);
      lv.setUint16(12, dosDate, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, size, true);
      lv.setUint32(22, size, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      localHeader.set(nameBytes, 30);

      localParts.push(localHeader, dataBytes);

      // Central Directory Header (46 bytes + name)
      const centralHeader = new Uint8Array(46 + nameBytes.length);
      const cv = new DataView(centralHeader.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true); // version made by
      cv.setUint16(6, 20, true); // version needed
      cv.setUint16(8, 0x0800, true); // UTF-8 flag
      cv.setUint16(10, 0, true); // Store
      cv.setUint16(12, dosTime, true);
      cv.setUint16(14, dosDate, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, size, true);
      cv.setUint32(24, size, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      centralHeader.set(nameBytes, 46);

      centralParts.push(centralHeader);
      offset += localHeader.length + size;
    });

    const centralStart = offset;
    let centralSize = 0;
    centralParts.forEach((p) => (centralSize += p.length));

    // End of Central Directory (22 bytes)
    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, files.length, true);
    ev.setUint16(10, files.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, centralStart, true);
    ev.setUint16(20, 0, true);

    const totalLen = centralStart + centralSize + eocd.length;
    const out = new Uint8Array(totalLen);
    let pos = 0;
    localParts.forEach((p) => {
      out.set(p, pos);
      pos += p.length;
    });
    centralParts.forEach((p) => {
      out.set(p, pos);
      pos += p.length;
    });
    out.set(eocd, pos);
    return out;
  }

  /* =========================
   * ZIP Reader (Store + Deflate)
   * ========================= */
  async function inflateRawBytes(compressed) {
    if (typeof DecompressionStream !== "undefined") {
      const ds = new DecompressionStream("deflate-raw");
      const writer = ds.writable.getWriter();
      writer.write(compressed);
      writer.close();
      const buf = await new Response(ds.readable).arrayBuffer();
      return new Uint8Array(buf);
    }
    if (typeof require === "function") {
      const zlib = require("zlib");
      return new Uint8Array(zlib.inflateRawSync(compressed));
    }
    throw new Error("This browser does not support DecompressionStream for compressed .xlsx files.");
  }

  async function unzipEntries(arrayBuffer) {
    const bytes = new Uint8Array(arrayBuffer);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

    // Locate End of Central Directory (EOCD)
    let eocdPos = -1;
    const minSearch = Math.max(0, bytes.length - 65557);
    for (let i = bytes.length - 22; i >= minSearch; i--) {
      if (view.getUint32(i, true) === 0x06054b50) {
        eocdPos = i;
        break;
      }
    }
    if (eocdPos === -1) throw new Error("Invalid .xlsx archive (ZIP EOCD not found).");

    const cdCount = view.getUint16(eocdPos + 10, true);
    const cdOffset = view.getUint32(eocdPos + 16, true);

    const entries = {};
    let pos = cdOffset;
    for (let i = 0; i < cdCount; i++) {
      if (view.getUint32(pos, true) !== 0x02014b50) break;
      const compression = view.getUint16(pos + 10, true);
      const compSize = view.getUint32(pos + 20, true);
      const nameLen = view.getUint16(pos + 28, true);
      const extraLen = view.getUint16(pos + 30, true);
      const commentLen = view.getUint16(pos + 32, true);
      const localOffset = view.getUint32(pos + 42, true);
      const name = textDecoder.decode(bytes.subarray(pos + 46, pos + 46 + nameLen));
      pos += 46 + nameLen + extraLen + commentLen;

      if (name.endsWith("/")) continue;

      const localNameLen = view.getUint16(localOffset + 26, true);
      const localExtraLen = view.getUint16(localOffset + 28, true);
      const dataStart = localOffset + 30 + localNameLen + localExtraLen;
      const rawData = bytes.subarray(dataStart, dataStart + compSize);

      let contentBytes;
      if (compression === 0) {
        contentBytes = rawData;
      } else if (compression === 8) {
        contentBytes = await inflateRawBytes(rawData);
      } else {
        continue;
      }
      entries[name] = contentBytes;
    }
    return entries;
  }

  /* =========================
   * XLSX Builder (Multi-Sheet)
   * ========================= */
  function buildWorksheetXml(rows, { freezeTopRow = true } = {}) {
    const colWidths = [];
    rows.forEach((row) => {
      row.forEach((cell, cIdx) => {
        const len = String(cell ?? "").length;
        colWidths[cIdx] = Math.min(60, Math.max(colWidths[cIdx] || 10, len + 4));
      });
    });

    const colsXml = colWidths.length
      ? `<cols>${colWidths
          .map(
            (w, idx) =>
              `<col min="${idx + 1}" max="${idx + 1}" width="${w}" customWidth="1"/>`
          )
          .join("")}</cols>`
      : "";

    const sheetViewsXml = freezeTopRow
      ? `<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>`
      : `<sheetViews><sheetView workbookViewId="0"/></sheetViews>`;

    const rowsXml = rows
      .map((row, rIdx) => {
        const rNum = rIdx + 1;
        const isHeader = rIdx === 0;
        const styleAttr = isHeader ? ' s="1"' : "";
        const cellsXml = row
          .map((val, cIdx) => {
            const ref = `${colIndexToLetter(cIdx)}${rNum}`;
            if (val === null || val === undefined || val === "") {
              return `<c r="${ref}"${styleAttr} t="inlineStr"><is><t></t></is></c>`;
            }
            if (typeof val === "number" && Number.isFinite(val)) {
              return `<c r="${ref}"${styleAttr}><v>${val}</v></c>`;
            }
            if (typeof val === "boolean") {
              return `<c r="${ref}"${styleAttr} t="b"><v>${val ? 1 : 0}</v></c>`;
            }
            const str = String(val);
            const preserve = /^\s|\s$|\n/.test(str) ? ' xml:space="preserve"' : "";
            return `<c r="${ref}"${styleAttr} t="inlineStr"><is><t${preserve}>${xmlEscape(str)}</t></is></c>`;
          })
          .join("");
        return `<row r="${rNum}">${cellsXml}</row>`;
      })
      .join("");

    return (
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
      sheetViewsXml +
      colsXml +
      `<sheetData>${rowsXml}</sheetData>` +
      `</worksheet>`
    );
  }

  function buildStylesXml() {
    return (
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
      `<fonts count="2">` +
      `<font><sz val="11"/><name val="Calibri"/></font>` +
      `<font><b/><sz val="11"/><color rgb="FFF4F8FF"/><name val="Calibri"/></font>` +
      `</fonts>` +
      `<fills count="3">` +
      `<fill><patternFill patternType="none"/></fill>` +
      `<fill><patternFill patternType="gray125"/></fill>` +
      `<fill><patternFill patternType="solid"><fgColor rgb="FF101D2D"/><bgColor indexed="64"/></patternFill></fill>` +
      `</fills>` +
      `<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
      `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
      `<cellXfs count="2">` +
      `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>` +
      `<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>` +
      `</cellXfs>` +
      `</styleSheet>`
    );
  }

  /**
   * Build a real multi-sheet .xlsx Uint8Array.
   * @param {Array<{name: string, rows: Array<Array<any>>}>} sheets
   * @returns {Uint8Array}
   */
  function buildWorkbook(sheets) {
    const safeSheets = sheets.map((s, idx) => ({
      id: idx + 1,
      name: String(s.name || `Sheet${idx + 1}`).replace(/[\\/*?:[\]]/g, "").slice(0, 31),
      rows: s.rows || [],
    }));

    const contentTypes =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
      `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
      safeSheets
        .map(
          (s) =>
            `<Override PartName="/xl/worksheets/sheet${s.id}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
        )
        .join("") +
      `</Types>`;

    const rootRels =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
      `</Relationships>`;

    const workbookXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
      `<sheets>` +
      safeSheets
        .map(
          (s) =>
            `<sheet name="${xmlEscape(s.name)}" sheetId="${s.id}" r:id="rId${s.id}"/>`
        )
        .join("") +
      `</sheets>` +
      `</workbook>`;

    const workbookRels =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      safeSheets
        .map(
          (s) =>
            `<Relationship Id="rId${s.id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${s.id}.xml"/>`
        )
        .join("") +
      `<Relationship Id="rId${safeSheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
      `</Relationships>`;

    const files = [
      { name: "[Content_Types].xml", content: contentTypes },
      { name: "_rels/.rels", content: rootRels },
      { name: "xl/workbook.xml", content: workbookXml },
      { name: "xl/_rels/workbook.xml.rels", content: workbookRels },
      { name: "xl/styles.xml", content: buildStylesXml() },
    ];

    safeSheets.forEach((s) => {
      files.push({
        name: `xl/worksheets/sheet${s.id}.xml`,
        content: buildWorksheetXml(s.rows, { freezeTopRow: true }),
      });
    });

    return createZipUint8Array(files);
  }

  /* =========================
   * XLSX Parser (Browser DOMParser)
   * ========================= */
  function parseXml(str) {
    if (typeof DOMParser !== "undefined") {
      return new DOMParser().parseFromString(str, "application/xml");
    }
    throw new Error("DOMParser is required to parse .xlsx XML in browser.");
  }

  async function readWorkbook(arrayBuffer) {
    const entries = await unzipEntries(arrayBuffer);

    // 1. Parse sharedStrings if present
    const sharedStrings = [];
    if (entries["xl/sharedStrings.xml"]) {
      const ssDoc = parseXml(textDecoder.decode(entries["xl/sharedStrings.xml"]));
      const sis = ssDoc.getElementsByTagName("si");
      for (let i = 0; i < sis.length; i++) {
        const ts = sis[i].getElementsByTagName("t");
        let combined = "";
        for (let j = 0; j < ts.length; j++) {
          combined += ts[j].textContent || "";
        }
        sharedStrings.push(combined);
      }
    }

    // 2. Map workbook sheet names -> target paths via workbook.xml & workbook.xml.rels
    const relMap = {};
    if (entries["xl/_rels/workbook.xml.rels"]) {
      const relDoc = parseXml(textDecoder.decode(entries["xl/_rels/workbook.xml.rels"]));
      const rels = relDoc.getElementsByTagName("Relationship");
      for (let i = 0; i < rels.length; i++) {
        const id = rels[i].getAttribute("Id");
        const target = rels[i].getAttribute("Target") || "";
        relMap[id] = target.startsWith("/") ? target.slice(1) : `xl/${target.replace(/^xl\//, "")}`;
      }
    }

    const wbDoc = parseXml(textDecoder.decode(entries["xl/workbook.xml"]));
    const sheetEls = wbDoc.getElementsByTagName("sheet");
    const result = {};

    for (let i = 0; i < sheetEls.length; i++) {
      const name = sheetEls[i].getAttribute("name") || `Sheet${i + 1}`;
      const rId =
        sheetEls[i].getAttribute("r:id") ||
        sheetEls[i].getAttributeNS(
          "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
          "id"
        );
      const targetPath = relMap[rId] || `xl/worksheets/sheet${i + 1}.xml`;
      const sheetBytes = entries[targetPath];
      if (!sheetBytes) continue;

      const sheetDoc = parseXml(textDecoder.decode(sheetBytes));
      const rowEls = sheetDoc.getElementsByTagName("row");
      const rows = [];

      for (let r = 0; r < rowEls.length; r++) {
        const cellEls = rowEls[r].getElementsByTagName("c");
        const rowArr = [];
        for (let c = 0; c < cellEls.length; c++) {
          const cell = cellEls[c];
          const ref = cell.getAttribute("r") || "";
          const match = ref.match(/^([A-Z]+)/);
          const colIdx = match ? colLetterToIndex(match[1]) : rowArr.length;
          while (rowArr.length < colIdx) rowArr.push("");

          const type = cell.getAttribute("t") || "";
          let value = "";
          if (type === "s") {
            const vEl = cell.getElementsByTagName("v")[0];
            const idx = vEl ? parseInt(vEl.textContent, 10) : -1;
            value = idx >= 0 && idx < sharedStrings.length ? sharedStrings[idx] : "";
          } else if (type === "inlineStr") {
            const ts = cell.getElementsByTagName("t");
            let txt = "";
            for (let k = 0; k < ts.length; k++) txt += ts[k].textContent || "";
            value = txt;
          } else if (type === "b") {
            const vEl = cell.getElementsByTagName("v")[0];
            value = vEl && vEl.textContent === "1";
          } else {
            const vEl = cell.getElementsByTagName("v")[0];
            const raw = vEl ? vEl.textContent : "";
            if (type === "str") {
              value = raw;
            } else if (raw !== "" && !Number.isNaN(Number(raw))) {
              value = Number(raw);
            } else {
              value = raw;
            }
          }
          rowArr[colIdx] = value;
        }
        rows.push(rowArr);
      }
      result[name] = rows;
    }

    return result;
  }

  root.ExcelStore = {
    buildWorkbook,
    readWorkbook,
  };

  if (typeof module !== "undefined" && module.exports) {
    module.exports = root.ExcelStore;
  }
})(typeof window !== "undefined" ? window : globalThis);
