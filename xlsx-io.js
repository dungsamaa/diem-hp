// Bộ đọc/ghi & đối chiếu file Excel (.xlsx) không phụ thuộc thư viện ngoài (zero-dependency)
// Hoạt động đồng nhất trên trình duyệt (window.XlsxIO) và Node.js (require('./xlsx-io.js')).
(function (root, factory) {
  if (typeof module === "object" && module.exports) {
    module.exports = factory(require("./grade-core.js"));
  } else {
    root.XlsxIO = factory(root.GradeCore);
  }
})(typeof globalThis !== "undefined" ? globalThis : this, function (Core) {
  "use strict";

  const MAX_XLSX_BYTES = 15 * 1024 * 1024; // 15 MB
  const MAX_ENTRY_BYTES = 30 * 1024 * 1024; // 30 MB per decompressed XML entry

  // ==================== CRC-32 & BINARY HELPERS ====================

  const CRC32_TABLE = (function () {
    const table = new Uint32Array(256);
    for (let i = 0; i < 256; i += 1) {
      let c = i;
      for (let k = 0; k < 8; k += 1) {
        c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      }
      table[i] = c >>> 0;
    }
    return table;
  })();

  function crc32(bytes) {
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i += 1) {
      crc = CRC32_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
  }

  function readU16(bytes, offset) {
    return bytes[offset] | (bytes[offset + 1] << 8);
  }

  function readU32(bytes, offset) {
    return (
      (bytes[offset] |
        (bytes[offset + 1] << 8) |
        (bytes[offset + 2] << 16) |
        (bytes[offset + 3] << 24)) >>>
      0
    );
  }

  function writeU16(view, offset, val) {
    view[offset] = val & 0xff;
    view[offset + 1] = (val >>> 8) & 0xff;
  }

  function writeU32(view, offset, val) {
    view[offset] = val & 0xff;
    view[offset + 1] = (val >>> 8) & 0xff;
    view[offset + 2] = (val >>> 16) & 0xff;
    view[offset + 3] = (val >>> 24) & 0xff;
  }

  function utf8Encode(str) {
    if (typeof TextEncoder !== "undefined") {
      return new TextEncoder().encode(String(str));
    }
    return Uint8Array.from(Buffer.from(String(str), "utf8"));
  }

  function utf8Decode(bytes) {
    if (typeof TextDecoder !== "undefined") {
      return new TextDecoder("utf-8").decode(bytes);
    }
    return Buffer.from(bytes).toString("utf8");
  }

  async function inflateRawBytes(compressed, expectedSize) {
    if (typeof DecompressionStream === "function") {
      const ds = new DecompressionStream("deflate-raw");
      const writer = ds.writable.getWriter();
      const writePromise = writer.write(compressed).then(() => writer.close());
      writePromise.catch(() => {}); // Tránh unhandled rejection nếu reader lỗi trước
      const reader = ds.readable.getReader();
      const chunks = [];
      let total = 0;
      try {
        while (true) {
          const step = await reader.read();
          if (step.done) break;
          total += step.value.byteLength;
          if (total > MAX_ENTRY_BYTES) {
            throw new Error("Nội dung file Excel giải nén vượt quá giới hạn an toàn (30MB).");
          }
          chunks.push(step.value);
        }
        await writePromise;
      } catch (err) {
        try {
          reader.cancel();
        } catch (_) {
          // ignore
        }
        throw err;
      }
      const out = new Uint8Array(total);
      let pos = 0;
      for (const chunk of chunks) {
        out.set(chunk, pos);
        pos += chunk.byteLength;
      }
      return out;
    }

    if (typeof require === "function") {
      const zlib = require("zlib");
      const buf = zlib.inflateRawSync(Buffer.from(compressed), {
        maxOutputLength: Math.min(MAX_ENTRY_BYTES, Math.max(expectedSize || 0, 1024 * 1024)),
      });
      return new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
    }

    throw new Error("Trình duyệt không hỗ trợ giải nén file .xlsx (DecompressionStream).");
  }

  // ==================== ZIP READER & WRITER ====================

  function toUint8Array(input) {
    if (input instanceof Uint8Array) return input;
    if (input instanceof ArrayBuffer) return new Uint8Array(input);
    if (ArrayBuffer.isView(input)) {
      return new Uint8Array(input.buffer, input.byteOffset, input.byteLength);
    }
    throw new Error("Định dạng dữ liệu nhị phân không hợp lệ.");
  }

  async function readZipEntries(rawInput) {
    const bytes = toUint8Array(rawInput);
    if (bytes.byteLength === 0) {
      throw new Error("File Excel trống.");
    }
    if (bytes.byteLength > MAX_XLSX_BYTES) {
      throw new Error("File Excel vượt quá giới hạn dung lượng 15MB.");
    }
    if (bytes.byteLength < 22) {
      throw new Error("File không phải định dạng Excel (.xlsx) hợp lệ.");
    }

    // Tìm End of Central Directory (EOCD: 0x06054b50) từ cuối file ngược lại
    const minOffset = Math.max(0, bytes.byteLength - 65557);
    let eocdOffset = -1;
    for (let i = bytes.byteLength - 22; i >= minOffset; i -= 1) {
      if (
        bytes[i] === 0x50 &&
        bytes[i + 1] === 0x4b &&
        bytes[i + 2] === 0x05 &&
        bytes[i + 3] === 0x06
      ) {
        const commentLen = readU16(bytes, i + 20);
        if (i + 22 + commentLen === bytes.byteLength) {
          eocdOffset = i;
          break;
        }
      }
    }

    if (eocdOffset === -1) {
      throw new Error("File không phải định dạng .xlsx hợp lệ (không tìm thấy cấu trúc ZIP; lưu ý không hỗ trợ định dạng .xls cũ).");
    }

    const totalEntries = readU16(bytes, eocdOffset + 10);
    const cdSize = readU32(bytes, eocdOffset + 12);
    const cdOffset = readU32(bytes, eocdOffset + 16);

    if (cdOffset === 0xffffffff || cdSize === 0xffffffff || totalEntries === 0xffff) {
      throw new Error("Không hỗ trợ file ZIP64 dung lượng quá lớn.");
    }
    if (cdOffset + cdSize > bytes.byteLength) {
      throw new Error("Cấu trúc file .xlsx bị hỏng (Central Directory vượt phạm vi file).");
    }

    const entries = new Map();
    let ptr = cdOffset;

    for (let idx = 0; idx < totalEntries; idx += 1) {
      if (ptr + 46 > bytes.byteLength || readU32(bytes, ptr) !== 0x02014b50) {
        throw new Error("Cấu trúc Central Directory của file .xlsx không hợp lệ.");
      }

      const method = readU16(bytes, ptr + 10);
      const compSize = readU32(bytes, ptr + 20);
      const uncompSize = readU32(bytes, ptr + 24);
      const nameLen = readU16(bytes, ptr + 28);
      const extraLen = readU16(bytes, ptr + 30);
      const commentLen = readU16(bytes, ptr + 32);
      const localHeaderOffset = readU32(bytes, ptr + 42);

      const rawName = bytes.subarray(ptr + 46, ptr + 46 + nameLen);
      const entryName = utf8Decode(rawName).replace(/\\/g, "/").replace(/^\/+/, "");
      ptr += 46 + nameLen + extraLen + commentLen;

      if (entryName.endsWith("/")) continue;
      if (uncompSize > MAX_ENTRY_BYTES) {
        throw new Error(`Mục "${entryName}" trong file Excel quá lớn.`);
      }
      if (localHeaderOffset + 30 > bytes.byteLength || readU32(bytes, localHeaderOffset) !== 0x04034b50) {
        throw new Error(`Không thể đọc dữ liệu mục "${entryName}" trong file .xlsx.`);
      }

      const localNameLen = readU16(bytes, localHeaderOffset + 26);
      const localExtraLen = readU16(bytes, localHeaderOffset + 28);
      const dataStart = localHeaderOffset + 30 + localNameLen + localExtraLen;
      const dataEnd = dataStart + compSize;
      if (dataEnd > bytes.byteLength) {
        throw new Error(`Dữ liệu mục "${entryName}" bị cắt cụt.`);
      }

      const compressedSlice = bytes.subarray(dataStart, dataEnd);
      let fileBytes;
      if (method === 0) {
        fileBytes = compressedSlice;
      } else if (method === 8) {
        fileBytes = await inflateRawBytes(compressedSlice, uncompSize);
      } else {
        throw new Error(`Không hỗ trợ phương thức nén ZIP (${method}) trong file .xlsx.`);
      }

      entries.set(entryName.toLowerCase(), { name: entryName, bytes: fileBytes });
    }

    return entries;
  }

  function buildZipArchive(files) {
    // Lưu dạng STORE (method 0) có CRC-32 chuẩn -> tương thích 100% với Excel, LibreOffice, Google Sheets, openpyxl
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    for (const file of files) {
      const nameBytes = utf8Encode(file.path);
      const dataBytes = typeof file.content === "string" ? utf8Encode(file.content) : toUint8Array(file.content);
      const crc = crc32(dataBytes);
      const size = dataBytes.byteLength;

      const localHeader = new Uint8Array(30 + nameBytes.byteLength);
      writeU32(localHeader, 0, 0x04034b50);
      writeU16(localHeader, 4, 20); // version needed
      writeU16(localHeader, 6, 0x0800); // UTF-8 filename flag
      writeU16(localHeader, 8, 0); // STORE
      writeU16(localHeader, 10, 0);
      writeU16(localHeader, 12, 0x5421);
      writeU32(localHeader, 14, crc);
      writeU32(localHeader, 18, size);
      writeU32(localHeader, 22, size);
      writeU16(localHeader, 26, nameBytes.byteLength);
      writeU16(localHeader, 28, 0);
      localHeader.set(nameBytes, 30);

      localParts.push(localHeader, dataBytes);

      const cdHeader = new Uint8Array(46 + nameBytes.byteLength);
      writeU32(cdHeader, 0, 0x02014b50);
      writeU16(cdHeader, 4, 20);
      writeU16(cdHeader, 6, 20);
      writeU16(cdHeader, 8, 0x0800);
      writeU16(cdHeader, 10, 0);
      writeU16(cdHeader, 12, 0);
      writeU16(cdHeader, 14, 0x5421);
      writeU32(cdHeader, 16, crc);
      writeU32(cdHeader, 20, size);
      writeU32(cdHeader, 24, size);
      writeU16(cdHeader, 28, nameBytes.byteLength);
      writeU16(cdHeader, 30, 0);
      writeU16(cdHeader, 32, 0);
      writeU16(cdHeader, 34, 0);
      writeU16(cdHeader, 36, 0);
      writeU32(cdHeader, 38, 0);
      writeU32(cdHeader, 42, offset);
      cdHeader.set(nameBytes, 46);

      centralParts.push(cdHeader);
      offset += localHeader.byteLength + size;
    }

    let cdSize = 0;
    for (const part of centralParts) cdSize += part.byteLength;

    const eocd = new Uint8Array(22);
    writeU32(eocd, 0, 0x06054b50);
    writeU16(eocd, 4, 0);
    writeU16(eocd, 6, 0);
    writeU16(eocd, 8, files.length);
    writeU16(eocd, 10, files.length);
    writeU32(eocd, 12, cdSize);
    writeU32(eocd, 16, offset);
    writeU16(eocd, 20, 0);

    const totalLen = offset + cdSize + 22;
    const out = new Uint8Array(totalLen);
    let pos = 0;
    for (const p of localParts) {
      out.set(p, pos);
      pos += p.byteLength;
    }
    for (const p of centralParts) {
      out.set(p, pos);
      pos += p.byteLength;
    }
    out.set(eocd, pos);
    return out;
  }

  // ==================== LIGHTWEIGHT OOXML PARSER ====================

  function decodeXmlEntities(str) {
    if (!str) return "";
    let out = str.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|amp|lt|gt|quot|apos);/g, (_, ent) => {
      if (ent === "amp") return "&";
      if (ent === "lt") return "<";
      if (ent === "gt") return ">";
      if (ent === "quot") return '"';
      if (ent === "apos") return "'";
      if (ent.startsWith("#x") || ent.startsWith("#X")) {
        const cp = parseInt(ent.slice(2), 16);
        return Number.isFinite(cp) ? String.fromCodePoint(cp) : "";
      }
      if (ent.startsWith("#")) {
        const cp = parseInt(ent.slice(1), 10);
        return Number.isFinite(cp) ? String.fromCodePoint(cp) : "";
      }
      return "";
    });
    // Giải mã chuỗi thoát OOXML dạng _x000D_ / _x000A_
    out = out.replace(/_x([0-9A-Fa-f]{4})_/g, (_, hex) => {
      const code = parseInt(hex, 16);
      return Number.isFinite(code) ? String.fromCharCode(code) : "";
    });
    return out;
  }

  function escapeXml(str) {
    return String(str === null || str === undefined ? "" : str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function parseXmlAttributes(attrStr) {
    const attrs = {};
    if (!attrStr) return attrs;
    const re = /([A-Za-z_][\w:.-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
    let m;
    while ((m = re.exec(attrStr)) !== null) {
      const fullName = m[1];
      const val = decodeXmlEntities(m[2] !== undefined ? m[2] : m[3]);
      attrs[fullName] = val;
      const colonIdx = fullName.indexOf(":");
      if (colonIdx !== -1) {
        const local = fullName.slice(colonIdx + 1);
        if (!(local in attrs)) attrs[local] = val;
      }
    }
    return attrs;
  }

  function extractTextNodes(xmlFragment) {
    if (!xmlFragment) return "";
    // Loại bỏ thẻ ngữ âm <rPh>...</rPh> (nếu có) trước khi gom <t>
    const cleaned = xmlFragment.replace(/<(?:[\w-]+:)?rPh\b[^>]*>[\s\S]*?<\/(?:[\w-]+:)?rPh>/g, "");
    const re = /<(?:[\w-]+:)?t\b[^>]*>([\s\S]*?)<\/(?:[\w-]+:)?t>/g;
    let out = "";
    let m;
    while ((m = re.exec(cleaned)) !== null) {
      out += decodeXmlEntities(m[1]);
    }
    return out;
  }

  function colLettersToIndex(letters) {
    let idx = 0;
    const up = String(letters || "").toUpperCase();
    for (let i = 0; i < up.length; i += 1) {
      idx = idx * 26 + (up.charCodeAt(i) - 64);
    }
    return idx - 1;
  }

  function colIndexToLetters(idx) {
    let n = idx + 1;
    let out = "";
    while (n > 0) {
      const rem = (n - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  }

  function parseCellRef(ref) {
    const m = /^([A-Za-z]+)(\d+)$/.exec(String(ref || "").trim());
    if (!m) return null;
    return {
      col: colLettersToIndex(m[1]),
      row: parseInt(m[2], 10),
    };
  }

  function parseSharedStringsXml(xml) {
    const strings = [];
    if (!xml) return strings;
    const re = /<(?:[\w-]+:)?si\b[^>]*>([\s\S]*?)<\/(?:[\w-]+:)?si>/g;
    let m;
    while ((m = re.exec(xml)) !== null) {
      strings.push(extractTextNodes(m[1]));
    }
    return strings;
  }

  function parseRelationshipsXml(xml) {
    const map = new Map();
    if (!xml) return map;
    const re = /<(?:[\w-]+:)?Relationship\b([^>]*?)\/?>/g;
    let m;
    while ((m = re.exec(xml)) !== null) {
      const attrs = parseXmlAttributes(m[1]);
      if (attrs.Id && attrs.Target) {
        map.set(attrs.Id, attrs.Target);
      }
    }
    return map;
  }

  function resolveWorkbookTarget(target) {
    const clean = String(target || "").replace(/\\/g, "/").trim();
    if (!clean) return "";
    if (clean.startsWith("/")) {
      return clean.replace(/^\/+/, "");
    }
    const parts = ("xl/" + clean).split("/");
    const resolved = [];
    for (const part of parts) {
      if (!part || part === ".") continue;
      if (part === "..") {
        resolved.pop();
      } else {
        resolved.push(part);
      }
    }
    return resolved.join("/");
  }

  function parseWorkbookMetaXml(workbookXml, relsMap) {
    const sheets = [];
    const re = /<(?:[\w-]+:)?sheet\b([^>]*?)\/?>/g;
    let m;
    while ((m = re.exec(workbookXml)) !== null) {
      const attrs = parseXmlAttributes(m[1]);
      const rId = attrs["r:id"] || attrs.id;
      const target = rId ? relsMap.get(rId) : null;
      if (attrs.name && target) {
        sheets.push({
          name: attrs.name,
          state: attrs.state || "visible",
          path: resolveWorkbookTarget(target),
        });
      }
    }
    return sheets;
  }

  function parseWorksheetXml(xml, sharedStrings) {
    // Map rowNumber (1-based) -> Map colIndex (0-based) -> { value, raw, type, formula }
    const rows = new Map();
    let maxRow = 0;
    let maxCol = 0;

    const rowRe = /<(?:[\w-]+:)?row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:[\w-]+:)?row>)/g;
    const cellRe = /<(?:[\w-]+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:[\w-]+:)?c>)/g;

    let lastRowNum = 0;
    let rowMatch;
    while ((rowMatch = rowRe.exec(xml)) !== null) {
      const rowAttrs = parseXmlAttributes(rowMatch[1]);
      const rowNum = rowAttrs.r ? parseInt(rowAttrs.r, 10) : lastRowNum + 1;
      lastRowNum = rowNum;
      const rowBody = rowMatch[2];
      if (!rowBody) continue;

      let rowCells = rows.get(rowNum);
      let lastCol = -1;
      let cellMatch;
      cellRe.lastIndex = 0;

      while ((cellMatch = cellRe.exec(rowBody)) !== null) {
        const cAttrs = parseXmlAttributes(cellMatch[1]);
        const cBody = cellMatch[2] || "";
        const refInfo = cAttrs.r ? parseCellRef(cAttrs.r) : null;
        const col = refInfo ? refInfo.col : lastCol + 1;
        lastCol = col;
        const type = cAttrs.t || "n";

        const fMatch = /<(?:[\w-]+:)?f\b[^>]*>([\s\S]*?)<\/(?:[\w-]+:)?f>/.exec(cBody);
        const formula = fMatch ? decodeXmlEntities(fMatch[1]).trim() : null;

        let value = null;
        let raw = "";

        if (type === "inlineStr") {
          const isMatch = /<(?:[\w-]+:)?is\b[^>]*>([\s\S]*?)<\/(?:[\w-]+:)?is>/.exec(cBody);
          raw = extractTextNodes(isMatch ? isMatch[1] : cBody);
          value = raw;
        } else {
          const vMatch = /<(?:[\w-]+:)?v\b[^>]*>([\s\S]*?)<\/(?:[\w-]+:)?v>/.exec(cBody);
          if (vMatch) {
            raw = decodeXmlEntities(vMatch[1]);
            if (type === "s") {
              const sIdx = parseInt(raw, 10);
              value = Number.isInteger(sIdx) && sIdx >= 0 && sIdx < sharedStrings.length ? sharedStrings[sIdx] : "";
            } else if (type === "str") {
              value = raw;
            } else if (type === "b") {
              value = raw === "1" || raw.toLowerCase() === "true";
            } else if (type === "e") {
              value = raw;
            } else {
              const num = Number(raw);
              value = raw.trim() !== "" && Number.isFinite(num) ? num : raw;
            }
          }
        }

        if (value !== null && value !== "" || formula) {
          if (!rowCells) {
            rowCells = new Map();
            rows.set(rowNum, rowCells);
          }
          rowCells.set(col, { value, raw, type, formula });
          if (rowNum > maxRow) maxRow = rowNum;
          if (col > maxCol) maxCol = col;
        }
      }
    }

    return { rows, maxRow, maxCol };
  }

  async function readXlsxWorkbook(rawInput) {
    const entries = await readZipEntries(rawInput);

    const wbEntry = entries.get("xl/workbook.xml");
    const relsEntry = entries.get("xl/_rels/workbook.xml.rels");
    if (!wbEntry || !relsEntry) {
      throw new Error("File .xlsx thiếu cấu trúc workbook (xl/workbook.xml).");
    }

    const wbXml = utf8Decode(wbEntry.bytes);
    const relsXml = utf8Decode(relsEntry.bytes);
    const relsMap = parseRelationshipsXml(relsXml);
    const sheetMeta = parseWorkbookMetaXml(wbXml, relsMap);

    if (sheetMeta.length === 0) {
      throw new Error("Không tìm thấy sheet nào trong file Excel.");
    }

    const ssEntry = entries.get("xl/sharedstrings.xml");
    const sharedStrings = ssEntry ? parseSharedStringsXml(utf8Decode(ssEntry.bytes)) : [];

    const sheets = [];
    for (const meta of sheetMeta) {
      if (meta.state === "hidden" || meta.state === "veryHidden") {
        sheets.push({
          name: meta.name,
          hidden: true,
          rows: new Map(),
          maxRow: 0,
          maxCol: 0,
        });
        continue;
      }
      const wsEntry = entries.get(meta.path.toLowerCase());
      if (!wsEntry) continue;
      const wsXml = utf8Decode(wsEntry.bytes);
      const parsed = parseWorksheetXml(wsXml, sharedStrings);
      sheets.push({
        name: meta.name,
        hidden: false,
        rows: parsed.rows,
        maxRow: parsed.maxRow,
        maxCol: parsed.maxCol,
      });
    }

    return { sheets };
  }

  // ==================== GRADE WORKBOOK PARSER ====================

  const IGNORED_HEADER_KEYS = new Set([
    "mon",
    "stt",
    "tt",
    "ghi chu",
    "xep loai",
    "xep loai hoc luc",
    "don vi",
    "ma sv",
    "ma hv",
    "ma hoc vien",
    "lop",
    "ngay sinh",
    "gioi tinh",
  ]);

  const GPA_HEADER_KEYS = new Set([
    "diem tb",
    "dtb",
    "diem trung binh",
    "tbc",
    "tb",
    "gpa",
    "diem tb hien tai",
  ]);

  const CREDIT_ROW_LABELS = new Set([
    "",
    "he so",
    "hs",
    "tin chi",
    "tc",
    "so tc",
    "dvht",
    "trong so",
    "mon",
  ]);

  function cleanCellText(cell) {
    if (!cell || cell.value === null || cell.value === undefined) return "";
    return String(cell.value)
      .normalize("NFC")
      .replace(/\s+/g, " ")
      .trim();
  }

  function isNameHeader(norm) {
    return norm === "ho va ten" || norm === "ho ten" || norm === "ho ten hoc vien" || norm === "hoc vien";
  }

  function isSummaryFooterName(norm) {
    return (
      !norm ||
      norm === "tong" ||
      norm.startsWith("tong ") ||
      norm.startsWith("trung binh") ||
      norm.startsWith("diem tb") ||
      norm.startsWith("ghi chu") ||
      norm.startsWith("nguoi lap") ||
      norm.startsWith("chi huy") ||
      norm.startsWith("quy uoc")
    );
  }

  function detectFormulaPrimaryRange(sheet, gpaCol, dataStartRow) {
    if (gpaCol < 0) return null;
    for (let r = dataStartRow; r <= Math.min(sheet.maxRow, dataStartRow + 5); r += 1) {
      const row = sheet.rows.get(r);
      const cell = row && row.get(gpaCol);
      if (!cell || !cell.formula) continue;
      // VD: ROUND(SUMPRODUCT(R3:Y3,$R$2:$Y$2)/SUMIF(R3:Y3,">=0",$R$2:$Y$2),2)
      const m = /SUMPRODUCT\s*\(\s*\$?([A-Za-z]+)\$?\d+\s*:\s*\$?([A-Za-z]+)\$?\d+/i.exec(cell.formula);
      if (m) {
        const startCol = colLettersToIndex(m[1]);
        const endCol = colLettersToIndex(m[2]);
        if (startCol <= endCol) {
          return { startCol, endCol };
        }
      }
    }
    return null;
  }

  function parseSubjectHeaderCell(rawHeader) {
    const clean = String(rawHeader || "").normalize("NFC").replace(/\s+/g, " ").trim();
    // Nhận dạng định dạng xuất từ CSV của chính hệ thống: "H4 (HS 3)", "G11 (Chưa gắn HS)", "H4 (C-H)"
    const secMatch = /^(.+?)\s*\(\s*C[\-–]H\s*\)$/i.exec(clean);
    if (secMatch) {
      return { code: secMatch[1].trim(), inlineCredit: null, forcedGroup: "secondary" };
    }
    const creditMatch = /^(.+?)\s*\(\s*(?:HS|TC)\s*[:=]?\s*(\d+(?:[.,]\d+)?)\s*\)$/i.exec(clean);
    if (creditMatch) {
      const parsedCr = Core.parseCredit(creditMatch[2]);
      return {
        code: creditMatch[1].trim(),
        inlineCredit: parsedCr.ok ? parsedCr.value : null,
        forcedGroup: "primary",
      };
    }
    const noCreditMatch = /^(.+?)\s*\(\s*Chưa gắn(?:\s+HS)?\s*\)$/i.exec(clean);
    if (noCreditMatch) {
      return { code: noCreditMatch[1].trim(), inlineCredit: null, forcedGroup: "primary" };
    }
    return { code: clean, inlineCredit: null, forcedGroup: null };
  }

  function parseUnitSheet(sheet) {
    if (sheet.hidden) {
      return { kind: "skipped", sheetName: sheet.name, reason: "Sheet đang bị ẩn trong file Excel." };
    }

    // 1. Tìm dòng tiêu đề chứa "Họ và tên" trong 10 dòng đầu
    let headerRowNum = -1;
    let nameCol = -1;
    const scanLimit = Math.min(sheet.maxRow, 10);

    for (let r = 1; r <= scanLimit; r += 1) {
      const row = sheet.rows.get(r);
      if (!row) continue;
      for (const [col, cell] of row.entries()) {
        const norm = Core.normalizeText(cleanCellText(cell));
        if (isNameHeader(norm)) {
          headerRowNum = r;
          nameCol = col;
          break;
        }
      }
      if (headerRowNum !== -1) break;
    }

    if (headerRowNum === -1) {
      const firstCellText = (() => {
        const r1 = sheet.rows.get(1);
        if (!r1) return "";
        for (const [, c] of r1.entries()) {
          const t = cleanCellText(c);
          if (t) return t;
        }
        return "";
      })();
      const isSummary =
        Core.normalizeText(sheet.name).includes("tong hop") ||
        Core.normalizeText(firstCellText).includes("tong hop");
      return {
        kind: "skipped",
        sheetName: sheet.name,
        reason: isSummary
          ? "Bảng tổng hợp xếp loại (tự động bỏ qua)."
          : 'Không tìm thấy cột tiêu đề "Họ và tên".',
      };
    }

    const headerRow = sheet.rows.get(headerRowNum);
    let gpaCol = -1;
    const candidates = [];

    for (let col = nameCol + 1; col <= sheet.maxCol; col += 1) {
      const cell = headerRow.get(col);
      const rawText = cleanCellText(cell);
      if (!rawText) continue;
      const norm = Core.normalizeText(rawText);
      if (GPA_HEADER_KEYS.has(norm)) {
        gpaCol = col;
        continue;
      }
      if (IGNORED_HEADER_KEYS.has(norm)) {
        continue;
      }
      const parsedHeader = parseSubjectHeaderCell(rawText);
      if (!parsedHeader.code) continue;
      // Nếu cột nằm sau Điểm TB và KHÔNG phải cột (C-H) (như Xếp loại / Ghi chú) thì bỏ qua
      if (gpaCol !== -1 && col > gpaCol && parsedHeader.forcedGroup !== "secondary") {
        continue;
      }
      candidates.push({
        col,
        code: parsedHeader.code,
        inlineCredit: parsedHeader.inlineCredit,
        forcedGroup: parsedHeader.forcedGroup,
      });
    }

    if (candidates.length === 0) {
      return {
        kind: "skipped",
        sheetName: sheet.name,
        reason: "Không tìm thấy cột học phần nào trên dòng tiêu đề.",
      };
    }

    // 2. Xác định dòng hệ số (ngay dưới dòng tiêu đề)
    const nextRowNum = headerRowNum + 1;
    const nextRow = sheet.rows.get(nextRowNum);
    let hasCreditsRow = false;
    if (nextRow) {
      const nameCellUnder = cleanCellText(nextRow.get(nameCol));
      const nameCellNorm = Core.normalizeText(nameCellUnder);
      const isLabelOrBlank = CREDIT_ROW_LABELS.has(nameCellNorm);

      let numericCreditCount = 0;
      for (const cand of candidates) {
        const crCell = nextRow.get(cand.col);
        if (!crCell || crCell.value === null || crCell.value === "") continue;
        const parsedCr = Core.parseCredit(typeof crCell.value === "number" ? crCell.value : String(crCell.value));
        if (parsedCr.ok && parsedCr.value !== null) {
          numericCreditCount += 1;
        }
      }
      if (isLabelOrBlank && numericCreditCount > 0) {
        hasCreditsRow = true;
      }
    }

    const creditsRow = hasCreditsRow ? nextRow : null;
    const dataStartRow = hasCreditsRow ? headerRowNum + 2 : headerRowNum + 1;
    const warnings = [];
    const errors = [];

    // Đọc hệ số từng cột ứng viên
    for (const cand of candidates) {
      cand.credit = cand.inlineCredit;
      if (creditsRow) {
        const crCell = creditsRow.get(cand.col);
        if (crCell && crCell.value !== null && crCell.value !== "") {
          if (crCell.type === "e") {
            warnings.push(`Cột "${cand.code}": ô hệ số bị lỗi công thức (${crCell.value}), coi như chưa gắn hệ số.`);
            cand.credit = null;
          } else {
            const pCr = Core.parseCredit(typeof crCell.value === "number" ? crCell.value : String(crCell.value));
            if (pCr.ok) {
              cand.credit = pCr.value;
            } else {
              warnings.push(`Cột "${cand.code}": hệ số "${crCell.value}" không hợp lệ (${pCr.error}).`);
              cand.credit = null;
            }
          }
        }
      }
    }

    // 3. Phân tách nhóm Chính (R-Y) và Tham khảo (C-H)
    const formulaRange = detectFormulaPrimaryRange(sheet, gpaCol, dataStartRow);
    const primaryCols = [];
    const secondaryCols = [];

    const hasForcedGroups = candidates.some((c) => c.forcedGroup !== null);

    if (hasForcedGroups) {
      for (const c of candidates) {
        if (c.forcedGroup === "secondary") {
          secondaryCols.push(c);
        } else {
          primaryCols.push(c);
        }
      }
    } else if (formulaRange) {
      for (const c of candidates) {
        if (c.col >= formulaRange.startCol && c.col <= formulaRange.endCol) {
          primaryCols.push(c);
        } else if (c.col < formulaRange.startCol) {
          secondaryCols.push(c);
        }
      }
    } else {
      // Nhóm các cột liền nhau thành từng cụm (ngăn bởi >= 1 cột trống trên dòng tiêu đề)
      const blocks = [];
      let currentBlock = null;
      for (const c of candidates) {
        if (!currentBlock || c.col > currentBlock.endCol + 1) {
          currentBlock = { startCol: c.col, endCol: c.col, cols: [c], creditCount: c.credit !== null ? 1 : 0 };
          blocks.push(currentBlock);
        } else {
          currentBlock.endCol = c.col;
          currentBlock.cols.push(c);
          if (c.credit !== null) currentBlock.creditCount += 1;
        }
      }

      if (blocks.length === 1) {
        primaryCols.push(...blocks[0].cols);
      } else {
        // Chọn cụm chính: ưu tiên cụm có nhiều hệ số nhất (hoặc nằm sát Điểm TB / bên phải cùng)
        let primaryBlockIdx = blocks.length - 1;
        let bestScore = -1;
        blocks.forEach((b, idx) => {
          const score = b.creditCount * 100 + idx;
          if (score > bestScore) {
            bestScore = score;
            primaryBlockIdx = idx;
          }
        });
        blocks.forEach((b, idx) => {
          if (idx === primaryBlockIdx) {
            primaryCols.push(...b.cols);
          } else if (idx < primaryBlockIdx) {
            secondaryCols.push(...b.cols);
          }
        });
      }
    }

    // Kiểm tra trùng mã học phần trong cùng nhóm
    const primarySubjects = [];
    const seenPrimary = new Set();
    const validPrimaryCols = [];
    for (const c of primaryCols) {
      const k = c.code.toLowerCase();
      if (seenPrimary.has(k)) {
        warnings.push(`Trùng mã học phần chính "${c.code}" ở cột ${colIndexToLetters(c.col)} — bỏ qua cột trùng.`);
        continue;
      }
      seenPrimary.add(k);
      validPrimaryCols.push(c);
      primarySubjects.push({ code: c.code, credit: c.credit });
    }

    const secondarySubjects = [];
    const seenSecondary = new Set();
    const validSecondaryCols = [];
    for (const c of secondaryCols) {
      const k = c.code.toLowerCase();
      if (seenSecondary.has(k)) {
        warnings.push(`Trùng mã môn tham khảo "${c.code}" ở cột ${colIndexToLetters(c.col)} — bỏ qua cột trùng.`);
        continue;
      }
      seenSecondary.add(k);
      validSecondaryCols.push(c);
      secondarySubjects.push(c.code);
    }

    // 4. Đọc danh sách học viên và điểm
    const students = [];
    let gpaMismatchCount = 0;

    for (let r = dataStartRow; r <= sheet.maxRow; r += 1) {
      const row = sheet.rows.get(r);
      if (!row) continue;

      const name = cleanCellText(row.get(nameCol));
      if (!name) continue;
      const nameNorm = Core.normalizeText(name);
      if (isSummaryFooterName(nameNorm)) continue;

      const primary = validPrimaryCols.map((c) => {
        const cell = row.get(c.col);
        if (!cell || cell.value === null || cell.value === "") return null;
        if (cell.type === "e") {
          errors.push(`Dòng ${r} (${name}) — môn ${c.code}: ô bị lỗi Excel (${cell.value}).`);
          return null;
        }
        const rawInput = typeof cell.value === "number" ? cell.value : String(cell.value);
        const parsed = Core.parseScore(rawInput);
        if (!parsed.ok) {
          errors.push(`Dòng ${r} (${name}) — môn ${c.code}: ${parsed.error}`);
          return null;
        }
        return parsed.value;
      });

      const secondary = validSecondaryCols.map((c) => {
        const cell = row.get(c.col);
        if (!cell || cell.value === null || cell.value === "") return null;
        if (cell.type === "e") {
          errors.push(`Dòng ${r} (${name}) — môn C–H ${c.code}: ô bị lỗi Excel (${cell.value}).`);
          return null;
        }
        const rawInput = typeof cell.value === "number" ? cell.value : String(cell.value);
        const parsed = Core.parseScore(rawInput);
        if (!parsed.ok) {
          errors.push(`Dòng ${r} (${name}) — môn C–H ${c.code}: ${parsed.error}`);
          return null;
        }
        return parsed.value;
      });

      const gpa = Core.calculateStudentGpa(primarySubjects, primary);

      // Đối chiếu nhanh với giá trị ĐTB lưu sẵn trong file Excel (nếu có)
      if (gpaCol !== -1 && gpa !== null) {
        const gpaCell = row.get(gpaCol);
        if (gpaCell && typeof gpaCell.value === "number" && Number.isFinite(gpaCell.value)) {
          const excelGpa = Math.round(gpaCell.value * 100) / 100;
          if (Math.abs(excelGpa - gpa) > 0.009) {
            gpaMismatchCount += 1;
          }
        }
      }

      students.push({ name, primary, secondary, gpa });
    }

    if (gpaMismatchCount > 0) {
      warnings.push(
        `Có ${gpaMismatchCount} học viên có Điểm TB tính lại theo hệ số khác giá trị lưu sẵn trong Excel (hệ thống luôn dùng kết quả tính chính xác theo công thức hệ số).`
      );
    }

    const cleanSheetKey = String(sheet.name || "").trim();
    const isValidKey = Core.isValidUnitKey(cleanSheetKey);

    return {
      kind: "unit",
      sheetName: sheet.name,
      suggestedKey: isValidKey ? cleanSheetKey : "",
      isValidKey,
      hasSecondary: validSecondaryCols.length > 0,
      hasCreditsRow,
      primarySubjects,
      secondarySubjects,
      totalCredits: Core.calculateUnitTotalCredits(primarySubjects),
      students,
      warnings,
      errors,
    };
  }

  async function parseGradeXlsx(rawInput) {
    try {
      const workbook = await readXlsxWorkbook(rawInput);
      const parsedUnits = [];
      const skippedSheets = [];

      for (const sheet of workbook.sheets) {
        const result = parseUnitSheet(sheet);
        if (result.kind === "unit") {
          parsedUnits.push(result);
        } else {
          skippedSheets.push(result);
        }
      }

      if (parsedUnits.length === 0) {
        const detail =
          skippedSheets.length > 0
            ? ` (${skippedSheets.map((s) => `${s.sheetName}: ${s.reason}`).join("; ")})`
            : "";
        return {
          ok: false,
          error: `Không tìm thấy sheet bảng điểm hợp lệ nào trong file Excel${detail}.`,
          skippedSheets,
        };
      }

      return {
        ok: true,
        units: parsedUnits,
        skippedSheets,
      };
    } catch (err) {
      return {
        ok: false,
        error: err && err.message ? err.message : "Không thể đọc file Excel (.xlsx).",
      };
    }
  }

  // ==================== MERGE / PATCH / DIFF PLANNER ====================

  function suggestTargetUnitKey(sheetName, existingUnitKeys) {
    const clean = String(sheetName || "").trim();
    if (!clean) return "";
    const keys = Array.isArray(existingUnitKeys) ? existingUnitKeys : [];
    const lower = clean.toLowerCase();

    // 1. Khớp trực tiếp không phân biệt hoa/thường
    const exact = keys.find((k) => k.toLowerCase() === lower);
    if (exact) return exact;

    // 2. Khớp theo token cuối / các từ trong tên sheet (VD: "Trung đội b7" -> "b7", "Đơn vị B8" -> "b8")
    const normTokens = Core.normalizeText(clean).split(" ").filter(Boolean);
    for (let i = normTokens.length - 1; i >= 0; i -= 1) {
      const tok = normTokens[i];
      const matched = keys.find((k) => Core.normalizeText(k) === tok);
      if (matched) return matched;
    }

    // 3. Nếu bản thân tên sheet là mã đơn vị hợp lệ -> gợi ý tạo đơn vị mới theo tên sheet
    if (Core.isValidUnitKey(clean)) {
      return clean;
    }
    return "";
  }

  function findMatchingExistingStudent(existingStudents, incomingName, usedIndices) {
    const strictKey = Core.normalizeStrict(incomingName);
    const normKey = Core.normalizeText(incomingName);

    for (let i = 0; i < existingStudents.length; i += 1) {
      if (usedIndices.has(i)) continue;
      const st = existingStudents[i];
      const variants = [st.name].concat(Array.isArray(st.aliases) ? st.aliases : []);
      if (variants.some((v) => Core.normalizeStrict(v) === strictKey)) {
        return i;
      }
    }
    for (let i = 0; i < existingStudents.length; i += 1) {
      if (usedIndices.has(i)) continue;
      const st = existingStudents[i];
      const variants = [st.name].concat(Array.isArray(st.aliases) ? st.aliases : []);
      if (variants.some((v) => Core.normalizeText(v) === normKey)) {
        return i;
      }
    }
    return -1;
  }

  /**
   * Xây dựng bản dữ liệu kết quả + báo cáo chênh lệch (diff) từ kết quả đọc .xlsx.
   * options:
   * - mode:
   *     "merge" (mặc định: đồng bộ đầy đủ các đơn vị có trong file, giữ nguyên các đơn vị khác)
   *   | "patch" (chỉ cập nhật điểm/hệ số & thêm học viên/môn mới, KHÔNG xóa học viên hay học phần cũ)
   *   | "replace" (thay thế toàn bộ dữ liệu đại đội bằng file Excel)
   * - preserveSecondaryWhenMissing: boolean (mặc định true — giữ nhóm C-H cũ nếu file Excel không có C-H)
   * - keepExistingOnBlank: boolean (mặc định false — nếu true, ô trống trong Excel không xóa điểm cũ của học viên trùng tên)
   * - unitMappings: { [sheetName]: targetUnitKey | "__skip__" }
   */
  function buildXlsxUpdatePlan(currentData, parsedXlsx, options) {
    const opts = Object.assign(
      {
        mode: "merge",
        preserveSecondaryWhenMissing: true,
        keepExistingOnBlank: false,
        unitMappings: {},
      },
      options || {}
    );

    const existingUnitKeys = Object.keys(currentData.units);
    const next = Core.cloneData(currentData);
    const unitDiffs = [];
    const usedTargetKeys = new Set();
    const mappedUnits = [];

    for (const sheetUnit of parsedXlsx.units) {
      const override = opts.unitMappings && opts.unitMappings[sheetUnit.sheetName];
      if (override === "__skip__") {
        unitDiffs.push({
          sheetName: sheetUnit.sheetName,
          targetKey: null,
          action: "skip",
          studentCount: sheetUnit.students.length,
          warnings: [],
          errors: [],
        });
        continue;
      }

      const defaultKey = suggestTargetUnitKey(sheetUnit.sheetName, existingUnitKeys);
      const targetKey = String(override !== undefined && override !== "" ? override : defaultKey).trim();
      if (!targetKey || !Core.isValidUnitKey(targetKey)) {
        return {
          ok: false,
          error: `Sheet "${sheetUnit.sheetName}" chưa có mã đơn vị hợp lệ. Vui lòng chọn đơn vị đích hoặc bỏ qua sheet này.`,
        };
      }
      const lowerKey = targetKey.toLowerCase();
      if (usedTargetKeys.has(lowerKey)) {
        return {
          ok: false,
          error: `Có nhiều sheet cùng ánh xạ vào đơn vị "${targetKey}". Vui lòng chọn đơn vị đích khác nhau.`,
        };
      }
      usedTargetKeys.add(lowerKey);

      // Nếu đã tồn tại đơn vị cùng tên không phân biệt hoa/thường -> dùng đúng khóa cũ
      const existingExactKey =
        existingUnitKeys.find((k) => k.toLowerCase() === lowerKey) || targetKey;

      mappedUnits.push({ sheetUnit, targetKey: existingExactKey });
    }

    if (mappedUnits.length === 0) {
      return { ok: false, error: "Chưa có sheet nào được chọn để cập nhật." };
    }

    if (opts.mode === "replace") {
      next.units = {};
    }

    let totalChangedCells = 0;
    let totalAddedStudents = 0;
    let totalRemovedStudents = 0;
    const sampleChanges = [];

    for (const { sheetUnit, targetKey } of mappedUnits) {
      const existingUnit = Core.hasOwn(currentData.units, targetKey) ? currentData.units[targetKey] : null;
      const isPatch = opts.mode === "patch" && Boolean(existingUnit);
      const keepOldSecondary =
        Boolean(existingUnit) &&
        (isPatch ||
          (opts.preserveSecondaryWhenMissing &&
            !sheetUnit.hasSecondary &&
            existingUnit.secondarySubjects.length > 0));

      // Chuẩn bị ánh xạ cột của đơn vị cũ theo mã môn (case-insensitive)
      const oldPrimaryIndexByCode = new Map();
      const oldSecondaryIndexByCode = new Map();
      if (existingUnit) {
        existingUnit.primarySubjects.forEach((s, i) => oldPrimaryIndexByCode.set(s.code.trim().toLowerCase(), i));
        existingUnit.secondarySubjects.forEach((c, i) => oldSecondaryIndexByCode.set(c.trim().toLowerCase(), i));
      }

      // Kiểm tra nếu file không có dòng hệ số (và cũng không có hệ số inline) -> tự giữ hệ số cũ cho các môn trùng mã
      const hasAnyIncomingCredit =
        sheetUnit.hasCreditsRow || sheetUnit.primarySubjects.some((s) => s.credit !== null);
      let keptOldCredits = false;

      let finalPrimarySubjects;
      let finalSecondarySubjects;

      if (isPatch) {
        finalPrimarySubjects = existingUnit.primarySubjects.map((s) => ({
          code: s.code,
          credit: s.credit,
        }));
        for (const inSubj of sheetUnit.primarySubjects) {
          const codeKey = inSubj.code.trim().toLowerCase();
          const oldIdx = oldPrimaryIndexByCode.get(codeKey);
          if (oldIdx !== undefined) {
            if (hasAnyIncomingCredit) {
              if (inSubj.credit !== null || sheetUnit.hasCreditsRow) {
                finalPrimarySubjects[oldIdx].credit = inSubj.credit;
              }
            } else if (finalPrimarySubjects[oldIdx].credit !== null) {
              keptOldCredits = true;
            }
          } else {
            finalPrimarySubjects.push({ code: inSubj.code, credit: inSubj.credit });
          }
        }

        finalSecondarySubjects = [...existingUnit.secondarySubjects];
        for (const code of sheetUnit.secondarySubjects) {
          if (!oldSecondaryIndexByCode.has(code.trim().toLowerCase())) {
            finalSecondarySubjects.push(code);
          }
        }
      } else {
        finalPrimarySubjects = sheetUnit.primarySubjects.map((s) => {
          let credit = s.credit;
          if (!hasAnyIncomingCredit && credit === null && existingUnit) {
            const oldIdx = oldPrimaryIndexByCode.get(s.code.trim().toLowerCase());
            if (oldIdx !== undefined && existingUnit.primarySubjects[oldIdx].credit !== null) {
              credit = existingUnit.primarySubjects[oldIdx].credit;
              keptOldCredits = true;
            }
          }
          return { code: s.code, credit };
        });

        finalSecondarySubjects = keepOldSecondary
          ? [...existingUnit.secondarySubjects]
          : [...sheetUnit.secondarySubjects];
      }

      const finalPrimaryIndexByCode = new Map();
      finalPrimarySubjects.forEach((s, i) => finalPrimaryIndexByCode.set(s.code.trim().toLowerCase(), i));
      const finalSecondaryIndexByCode = new Map();
      finalSecondarySubjects.forEach((c, i) => finalSecondaryIndexByCode.set(c.trim().toLowerCase(), i));

      const usedOldIndices = new Set();
      let addedStudents = 0;
      let matchedStudents = 0;
      let changedCells = 0;
      let finalStudents;
      let removedStudents;

      if (isPatch) {
        // Bắt đầu từ bản sao toàn bộ học viên hiện có (giữ nguyên thứ tự & điểm cũ)
        finalStudents = existingUnit.students.map((oldSt) => {
          const primary = new Array(finalPrimarySubjects.length).fill(null);
          existingUnit.primarySubjects.forEach((s, i) => {
            primary[i] = oldSt.primary[i] !== undefined ? oldSt.primary[i] : null;
          });
          const secondary = new Array(finalSecondarySubjects.length).fill(null);
          existingUnit.secondarySubjects.forEach((_, i) => {
            secondary[i] = oldSt.secondary[i] !== undefined ? oldSt.secondary[i] : null;
          });
          const cloneSt = {
            name: oldSt.name,
            primary,
            secondary,
            gpa: oldSt.gpa,
          };
          if (Array.isArray(oldSt.aliases) && oldSt.aliases.length > 0) {
            cloneSt.aliases = [...oldSt.aliases];
          }
          return cloneSt;
        });

        for (const inSt of sheetUnit.students) {
          const oldIdx = findMatchingExistingStudent(existingUnit.students, inSt.name, usedOldIndices);
          if (oldIdx !== -1) {
            usedOldIndices.add(oldIdx);
            matchedStudents += 1;
            const targetSt = finalStudents[oldIdx];

            sheetUnit.primarySubjects.forEach((inSubj, inSIdx) => {
              const finalIdx = finalPrimaryIndexByCode.get(inSubj.code.trim().toLowerCase());
              if (finalIdx === undefined) return;
              const oldVal = targetSt.primary[finalIdx];
              let newVal = inSt.primary[inSIdx];
              if (newVal === null && opts.keepExistingOnBlank && oldVal !== null && oldVal !== undefined) {
                newVal = oldVal;
              }
              if (oldVal !== newVal) {
                changedCells += 1;
                if (sampleChanges.length < 12) {
                  sampleChanges.push({
                    unitKey: targetKey,
                    studentName: targetSt.name,
                    subjectCode: inSubj.code,
                    oldVal,
                    newVal,
                  });
                }
              }
              targetSt.primary[finalIdx] = newVal;
            });

            sheetUnit.secondarySubjects.forEach((code, inSIdx) => {
              const finalIdx = finalSecondaryIndexByCode.get(code.trim().toLowerCase());
              if (finalIdx === undefined) return;
              const oldVal = targetSt.secondary[finalIdx];
              let newVal = inSt.secondary[inSIdx];
              if (newVal === null && opts.keepExistingOnBlank && oldVal !== null && oldVal !== undefined) {
                newVal = oldVal;
              }
              if (oldVal !== newVal) {
                changedCells += 1;
              }
              targetSt.secondary[finalIdx] = newVal;
            });
          } else {
            addedStudents += 1;
            const primary = new Array(finalPrimarySubjects.length).fill(null);
            sheetUnit.primarySubjects.forEach((inSubj, inSIdx) => {
              const finalIdx = finalPrimaryIndexByCode.get(inSubj.code.trim().toLowerCase());
              if (finalIdx !== undefined) primary[finalIdx] = inSt.primary[inSIdx];
            });
            const secondary = new Array(finalSecondarySubjects.length).fill(null);
            sheetUnit.secondarySubjects.forEach((code, inSIdx) => {
              const finalIdx = finalSecondaryIndexByCode.get(code.trim().toLowerCase());
              if (finalIdx !== undefined) secondary[finalIdx] = inSt.secondary[inSIdx];
            });
            finalStudents.push({
              name: inSt.name,
              primary,
              secondary,
              gpa: Core.calculateStudentGpa(finalPrimarySubjects, primary),
            });
          }
        }

        // Tính lại Điểm TB cho toàn bộ học viên của đơn vị (phòng trường hợp đổi hệ số)
        finalStudents.forEach((st) => {
          st.gpa = Core.calculateStudentGpa(finalPrimarySubjects, st.primary);
        });
        removedStudents = 0;
      } else {
        finalStudents = sheetUnit.students.map((inSt) => {
          const oldIdx = existingUnit
            ? findMatchingExistingStudent(existingUnit.students, inSt.name, usedOldIndices)
            : -1;
          const oldSt = oldIdx !== -1 ? existingUnit.students[oldIdx] : null;
          if (oldIdx !== -1) {
            usedOldIndices.add(oldIdx);
            matchedStudents += 1;
          } else {
            addedStudents += 1;
          }

          const primary = finalPrimarySubjects.map((subj, sIdx) => {
            let val = inSt.primary[sIdx];
            const oldSubjIdx = oldPrimaryIndexByCode.get(subj.code.trim().toLowerCase());
            const oldVal = oldSt && oldSubjIdx !== undefined ? oldSt.primary[oldSubjIdx] : null;

            if (val === null && opts.keepExistingOnBlank && oldVal !== null && oldVal !== undefined) {
              val = oldVal;
            }

            if (oldSt && oldSubjIdx !== undefined && oldVal !== val) {
              changedCells += 1;
              if (sampleChanges.length < 12) {
                sampleChanges.push({
                  unitKey: targetKey,
                  studentName: inSt.name,
                  subjectCode: subj.code,
                  oldVal,
                  newVal: val,
                });
              }
            } else if (oldSt && oldSubjIdx === undefined && val !== null) {
              changedCells += 1;
              if (sampleChanges.length < 12) {
                sampleChanges.push({
                  unitKey: targetKey,
                  studentName: inSt.name,
                  subjectCode: subj.code,
                  oldVal: null,
                  newVal: val,
                });
              }
            }
            return val;
          });

          let secondary;
          if (keepOldSecondary) {
            secondary = oldSt
              ? [...oldSt.secondary]
              : new Array(finalSecondarySubjects.length).fill(null);
          } else {
            secondary = finalSecondarySubjects.map((code, sIdx) => {
              let val = inSt.secondary[sIdx];
              const oldSubjIdx = oldSecondaryIndexByCode.get(code.trim().toLowerCase());
              const oldVal = oldSt && oldSubjIdx !== undefined ? oldSt.secondary[oldSubjIdx] : null;
              if (val === null && opts.keepExistingOnBlank && oldVal !== null && oldVal !== undefined) {
                val = oldVal;
              }
              if (oldSt && oldSubjIdx !== undefined && oldVal !== val) {
                changedCells += 1;
              }
              return val;
            });
          }

          const stObj = {
            name: inSt.name,
            primary,
            secondary,
            gpa: Core.calculateStudentGpa(finalPrimarySubjects, primary),
          };

          // Tự giữ lại aliases (VD: Đặng Ng.Tiến Hùng -> Đặng Nguyễn Tiến Hùng)
          if (oldSt && Array.isArray(oldSt.aliases) && oldSt.aliases.length > 0) {
            stObj.aliases = [...oldSt.aliases];
          }
          return stObj;
        });

        removedStudents = existingUnit ? existingUnit.students.length - usedOldIndices.size : 0;
      }

      // Kiểm tra thay đổi học phần / hệ số so với đơn vị cũ
      const addedSubjects = [];
      const removedSubjects = [];
      const changedCredits = [];
      if (existingUnit) {
        const newPrimaryMap = new Map(finalPrimarySubjects.map((s) => [s.code.toLowerCase(), s]));
        for (const s of finalPrimarySubjects) {
          const oldIdx = oldPrimaryIndexByCode.get(s.code.toLowerCase());
          if (oldIdx === undefined) {
            addedSubjects.push(s.code);
          } else {
            const oldCr = existingUnit.primarySubjects[oldIdx].credit;
            if (oldCr !== s.credit) {
              changedCredits.push({ code: s.code, oldCredit: oldCr, newCredit: s.credit });
            }
          }
        }
        for (const oldS of existingUnit.primarySubjects) {
          if (!newPrimaryMap.has(oldS.code.toLowerCase())) {
            removedSubjects.push(oldS.code);
          }
        }
      }

      const unitWarnings = [...sheetUnit.warnings];
      if (keptOldCredits) {
        unitWarnings.push(
          "Sheet không có dòng hệ số (dòng 2), hệ thống tự giữ nguyên hệ số hiện tại của các học phần trùng mã."
        );
      }

      next.units[targetKey] = {
        label: existingUnit ? existingUnit.label : targetKey,
        title: existingUnit ? existingUnit.title : `Trung đội ${targetKey}`,
        totalCredits: Core.calculateUnitTotalCredits(finalPrimarySubjects),
        primarySubjects: finalPrimarySubjects,
        secondarySubjects: finalSecondarySubjects,
        students: finalStudents,
      };

      totalChangedCells += changedCells;
      totalAddedStudents += addedStudents;
      totalRemovedStudents += removedStudents;

      unitDiffs.push({
        sheetName: sheetUnit.sheetName,
        targetKey,
        action: existingUnit ? (isPatch ? "patch" : "update") : "create",
        oldStudentCount: existingUnit ? existingUnit.students.length : 0,
        newStudentCount: finalStudents.length,
        addedStudents,
        matchedStudents,
        removedStudents,
        oldTotalCredits: existingUnit ? existingUnit.totalCredits : 0,
        newTotalCredits: next.units[targetKey].totalCredits,
        primaryCount: finalPrimarySubjects.length,
        secondaryCount: finalSecondarySubjects.length,
        keptOldSecondary: keepOldSecondary && !sheetUnit.hasSecondary,
        keptOldCredits,
        addedSubjects,
        removedSubjects,
        changedCredits,
        changedCells,
        warnings: unitWarnings,
        errors: sheetUnit.errors,
      });
    }

    const removedUnits = [];
    if (opts.mode === "replace") {
      for (const oldKey of Object.keys(currentData.units)) {
        if (!Core.hasOwn(next.units, oldKey)) {
          removedUnits.push(oldKey);
        }
      }
    }

    const finalData = Core.recalculateData(next);
    const schemaCheck = Core.validateDataSchema(finalData);
    if (!schemaCheck.valid) {
      return {
        ok: false,
        error: schemaCheck.errors.slice(0, 6).join("\n"),
      };
    }

    return {
      ok: true,
      data: finalData,
      summary: {
        mode: opts.mode,
        unitDiffs,
        removedUnits,
        totalChangedCells,
        totalAddedStudents,
        totalRemovedStudents,
        sampleChanges,
        totalErrors: unitDiffs.reduce((acc, u) => acc + (u.errors ? u.errors.length : 0), 0),
        totalWarnings: unitDiffs.reduce((acc, u) => acc + (u.warnings ? u.warnings.length : 0), 0),
      },
    };
  }

  // ==================== MULTI-SHEET XLSX EXPORTER ====================

  function buildInlineStrCell(ref, text, styleId) {
    const sAttr = styleId !== undefined ? ` s="${styleId}"` : "";
    const preserve = /^\s|\s$/.test(text) ? ' xml:space="preserve"' : "";
    return `<c r="${ref}" t="inlineStr"${sAttr}><is><t${preserve}>${escapeXml(text)}</t></is></c>`;
  }

  function buildNumberCell(ref, num, styleId) {
    const sAttr = styleId !== undefined ? ` s="${styleId}"` : "";
    return `<c r="${ref}"${sAttr}><v>${num}</v></c>`;
  }

  function buildFormulaCell(ref, formula, cachedVal, styleId) {
    const sAttr = styleId !== undefined ? ` s="${styleId}"` : "";
    const vTag = cachedVal !== null && cachedVal !== undefined ? `<v>${cachedVal}</v>` : "";
    return `<c r="${ref}"${sAttr}><f>${escapeXml(formula)}</f>${vTag}</c>`;
  }

  function buildUnitWorksheetXml(unit) {
    const rowsXml = [];
    const hasSecondary = unit.secondarySubjects.length > 0;
    const secStartCol = 2; // C
    // Giữ bố cục tương thích 100% file gốc: nếu có C-H, đặt khoảng trống 1 cột rồi đến nhóm chính; nếu không có C-H, nhóm chính bắt đầu từ C
    const primaryStartCol = hasSecondary ? Math.max(17, secStartCol + unit.secondarySubjects.length + 1) : 2;
    const primaryEndCol = primaryStartCol + unit.primarySubjects.length - 1;
    const gpaCol = primaryStartCol + unit.primarySubjects.length;

    const pStartLetter = colIndexToLetters(primaryStartCol);
    const pEndLetter = unit.primarySubjects.length > 0 ? colIndexToLetters(primaryEndCol) : pStartLetter;
    const gpaLetter = colIndexToLetters(gpaCol);

    // Row 1: Headers
    const r1 = [
      buildInlineStrCell("A1", "Họ và tên", 1),
      buildInlineStrCell("B1", "Môn", 1),
    ];
    unit.secondarySubjects.forEach((code, idx) => {
      r1.push(buildInlineStrCell(`${colIndexToLetters(secStartCol + idx)}1`, code, 1));
    });
    unit.primarySubjects.forEach((subj, idx) => {
      r1.push(buildInlineStrCell(`${colIndexToLetters(primaryStartCol + idx)}1`, subj.code, 2));
    });
    r1.push(buildInlineStrCell(`${gpaLetter}1`, "Điểm TB", 2));
    rowsXml.push(`<row r="1">${r1.join("")}</row>`);

    // Row 2: Credits
    const r2 = [];
    unit.primarySubjects.forEach((subj, idx) => {
      if (subj.credit !== null && subj.credit !== undefined) {
        r2.push(buildNumberCell(`${colIndexToLetters(primaryStartCol + idx)}2`, subj.credit, 2));
      }
    });
    if (unit.primarySubjects.length > 0) {
      r2.push(buildFormulaCell(`${gpaLetter}2`, `SUM(${pStartLetter}2:${pEndLetter}2)`, unit.totalCredits, 2));
    } else {
      r2.push(buildNumberCell(`${gpaLetter}2`, 0, 2));
    }
    rowsXml.push(`<row r="2">${r2.join("")}</row>`);

    // Rows 3..N: Students
    unit.students.forEach((st, idx) => {
      const rNum = idx + 3;
      const cells = [buildInlineStrCell(`A${rNum}`, st.name, 0)];
      unit.secondarySubjects.forEach((_, sIdx) => {
        const sc = st.secondary[sIdx];
        if (sc !== null && sc !== undefined) {
          cells.push(buildNumberCell(`${colIndexToLetters(secStartCol + sIdx)}${rNum}`, sc, 0));
        }
      });
      unit.primarySubjects.forEach((_, sIdx) => {
        const sc = st.primary[sIdx];
        if (sc !== null && sc !== undefined) {
          cells.push(buildNumberCell(`${colIndexToLetters(primaryStartCol + sIdx)}${rNum}`, sc, 0));
        }
      });
      if (unit.primarySubjects.length > 0) {
        const formula = `IF(SUMIF(${pStartLetter}${rNum}:${pEndLetter}${rNum},">=0",$${pStartLetter}$2:$${pEndLetter}$2)=0,"",ROUND(SUMPRODUCT(${pStartLetter}${rNum}:${pEndLetter}${rNum},$${pStartLetter}$2:$${pEndLetter}$2)/SUMIF(${pStartLetter}${rNum}:${pEndLetter}${rNum},">=0",$${pStartLetter}$2:$${pEndLetter}$2),2))`;
        cells.push(buildFormulaCell(`${gpaLetter}${rNum}`, formula, st.gpa, 3));
      }
      rowsXml.push(`<row r="${rNum}">${cells.join("")}</row>`);
    });

    const colsDef = `<cols><col min="1" max="1" width="26" customWidth="1"/><col min="2" max="2" width="8" customWidth="1"/></cols>`;
    const mergeXml = `<mergeCells count="1"><mergeCell ref="A1:A2"/></mergeCells>`;

    return (
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
      colsDef +
      `<sheetData>${rowsXml.join("")}</sheetData>` +
      mergeXml +
      `</worksheet>`
    );
  }

  function buildSummaryWorksheetXml(data, unitMetaList) {
    const rowsXml = [];
    const title = `TỔNG HỢP XẾP LOẠI ĐIỂM TRUNG BÌNH ${String(data.meta.year || "").toUpperCase()} - ${data.meta.classUnit}`;
    rowsXml.push(`<row r="1">${buildInlineStrCell("A1", title, 4)}</row>`);
    rowsXml.push(
      `<row r="2">${buildInlineStrCell(
        "A2",
        "Quy ước xếp loại: Không đạt (< 5,0) | Đạt (5,0 - < 7,0) | Khá (7,0 - < 8,0) | Giỏi (>= 8,0)",
        0
      )}</row>`
    );
    rowsXml.push(
      `<row r="4">` +
        buildInlineStrCell("A4", "Đơn vị", 4) +
        buildInlineStrCell("B4", "Quân số", 4) +
        buildInlineStrCell("C4", "Không đạt (< 5,0)", 4) +
        buildInlineStrCell("E4", "Đạt (5,0 - < 7,0)", 4) +
        buildInlineStrCell("G4", "Khá (7,0 - < 8,0)", 4) +
        buildInlineStrCell("I4", "Giỏi (>= 8,0)", 4) +
        `</row>`
    );
    rowsXml.push(
      `<row r="5">` +
        buildInlineStrCell("C5", "SL", 4) +
        buildInlineStrCell("D5", "Tỷ lệ (%)", 4) +
        buildInlineStrCell("E5", "SL", 4) +
        buildInlineStrCell("F5", "Tỷ lệ (%)", 4) +
        buildInlineStrCell("G5", "SL", 4) +
        buildInlineStrCell("H5", "Tỷ lệ (%)", 4) +
        buildInlineStrCell("I5", "SL", 4) +
        buildInlineStrCell("J5", "Tỷ lệ (%)", 4) +
        `</row>`
    );

    const startRow = 6;
    let totalCount = 0;
    let totalFail = 0;
    let totalPass = 0;
    let totalGood = 0;
    let totalExc = 0;

    unitMetaList.forEach(({ unitKey, unit, gpaLetter }, idx) => {
      const r = startRow + idx;
      const stats = Core.computeUnitStats(unit);
      const lastRow = Math.max(3, unit.students.length + 2);
      const safeSheet = `'${unitKey.replace(/'/g, "''")}'`;
      const range = `${safeSheet}!${gpaLetter}3:${gpaLetter}${lastRow}`;
      const cnt = stats.tiers.fail + stats.tiers.pass + stats.tiers.good + stats.tiers.excellent;
      totalCount += cnt;
      totalFail += stats.tiers.fail;
      totalPass += stats.tiers.pass;
      totalGood += stats.tiers.good;
      totalExc += stats.tiers.excellent;

      rowsXml.push(
        `<row r="${r}">` +
          buildInlineStrCell(`A${r}`, unit.label, 0) +
          buildFormulaCell(`B${r}`, `COUNT(${range})`, cnt, 0) +
          buildFormulaCell(`C${r}`, `COUNTIF(${range},"<5")`, stats.tiers.fail, 0) +
          buildFormulaCell(`D${r}`, `IF(B${r}=0,0,C${r}/B${r})`, cnt ? stats.tiers.fail / cnt : 0, 5) +
          buildFormulaCell(`E${r}`, `COUNTIFS(${range},">=5",${range},"<7")`, stats.tiers.pass, 0) +
          buildFormulaCell(`F${r}`, `IF(B${r}=0,0,E${r}/B${r})`, cnt ? stats.tiers.pass / cnt : 0, 5) +
          buildFormulaCell(`G${r}`, `COUNTIFS(${range},">=7",${range},"<8")`, stats.tiers.good, 0) +
          buildFormulaCell(`H${r}`, `IF(B${r}=0,0,G${r}/B${r})`, cnt ? stats.tiers.good / cnt : 0, 5) +
          buildFormulaCell(`I${r}`, `COUNTIF(${range},">=8")`, stats.tiers.excellent, 0) +
          buildFormulaCell(`J${r}`, `IF(B${r}=0,0,I${r}/B${r})`, cnt ? stats.tiers.excellent / cnt : 0, 5) +
          `</row>`
      );
    });

    const endUnitRow = startRow + unitMetaList.length - 1;
    const sumRow = endUnitRow + 1;
    rowsXml.push(
      `<row r="${sumRow}">` +
        buildInlineStrCell(`A${sumRow}`, `Tổng ${data.meta.classUnit}`, 6) +
        buildFormulaCell(`B${sumRow}`, `SUM(B${startRow}:B${endUnitRow})`, totalCount, 6) +
        buildFormulaCell(`C${sumRow}`, `SUM(C${startRow}:C${endUnitRow})`, totalFail, 6) +
        buildFormulaCell(`D${sumRow}`, `IF(B${sumRow}=0,0,C${sumRow}/B${sumRow})`, totalCount ? totalFail / totalCount : 0, 7) +
        buildFormulaCell(`E${sumRow}`, `SUM(E${startRow}:E${endUnitRow})`, totalPass, 6) +
        buildFormulaCell(`F${sumRow}`, `IF(B${sumRow}=0,0,E${sumRow}/B${sumRow})`, totalCount ? totalPass / totalCount : 0, 7) +
        buildFormulaCell(`G${sumRow}`, `SUM(G${startRow}:G${endUnitRow})`, totalGood, 6) +
        buildFormulaCell(`H${sumRow}`, `IF(B${sumRow}=0,0,G${sumRow}/B${sumRow})`, totalCount ? totalGood / totalCount : 0, 7) +
        buildFormulaCell(`I${sumRow}`, `SUM(I${startRow}:I${endUnitRow})`, totalExc, 6) +
        buildFormulaCell(`J${sumRow}`, `IF(B${sumRow}=0,0,I${sumRow}/B${sumRow})`, totalCount ? totalExc / totalCount : 0, 7) +
        `</row>`
    );

    const merges = [
      "A1:J1",
      "A2:J2",
      "A4:A5",
      "B4:B5",
      "C4:D4",
      "E4:F4",
      "G4:H4",
      "I4:J4",
    ]
      .map((ref) => `<mergeCell ref="${ref}"/>`)
      .join("");

    return (
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
      `<cols><col min="1" max="1" width="16" customWidth="1"/><col min="2" max="10" width="12" customWidth="1"/></cols>` +
      `<sheetData>${rowsXml.join("")}</sheetData>` +
      `<mergeCells count="8">${merges}</mergeCells>` +
      `</worksheet>`
    );
  }

  function exportGradeWorkbookXlsx(rawData) {
    const data = Core.normalizeData(rawData);
    const unitKeys = Object.keys(data.units);

    const sheetEntries = [];
    const unitMetaList = [];

    unitKeys.forEach((unitKey, idx) => {
      const unit = data.units[unitKey];
      const hasSecondary = unit.secondarySubjects.length > 0;
      const primaryStartCol = hasSecondary ? Math.max(17, 2 + unit.secondarySubjects.length + 1) : 2;
      const gpaLetter = colIndexToLetters(primaryStartCol + unit.primarySubjects.length);

      unitMetaList.push({ unitKey, unit, gpaLetter });
      sheetEntries.push({
        name: unitKey,
        sheetId: idx + 1,
        rId: `rId${idx + 1}`,
        path: `xl/worksheets/sheet${idx + 1}.xml`,
        relTarget: `worksheets/sheet${idx + 1}.xml`,
        xml: buildUnitWorksheetXml(unit),
      });
    });

    // Thêm sheet "Tổng hợp"
    const sumIdx = unitKeys.length + 1;
    sheetEntries.push({
      name: "Tổng hợp",
      sheetId: sumIdx,
      rId: `rId${sumIdx}`,
      path: `xl/worksheets/sheet${sumIdx}.xml`,
      relTarget: `worksheets/sheet${sumIdx}.xml`,
      xml: buildSummaryWorksheetXml(data, unitMetaList),
    });

    const contentTypesXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
      `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
      sheetEntries
        .map(
          (s) =>
            `<Override PartName="/${s.path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
        )
        .join("") +
      `</Types>`;

    const rootRelsXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
      `</Relationships>`;

    const workbookXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
      `<sheets>` +
      sheetEntries
        .map((s) => `<sheet name="${escapeXml(s.name)}" sheetId="${s.sheetId}" r:id="${s.rId}"/>`)
        .join("") +
      `</sheets>` +
      `</workbook>`;

    const wbRelsXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      sheetEntries
        .map(
          (s) =>
            `<Relationship Id="${s.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="${s.relTarget}"/>`
        )
        .join("") +
      `<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
      `</Relationships>`;

    // Styles: 0=default, 1=yellow header, 2=dark gray header (white bold), 3=GPA 0.00, 4=summary header, 5=percent, 6=summary total, 7=summary total percent
    const stylesXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
      `<fonts count="3">` +
      `<font><sz val="11"/><name val="Calibri"/></font>` +
      `<font><b/><sz val="11"/><name val="Calibri"/></font>` +
      `<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>` +
      `</fonts>` +
      `<fills count="6">` +
      `<fill><patternFill patternType="none"/></fill>` +
      `<fill><patternFill patternType="gray125"/></fill>` +
      `<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill>` +
      `<fill><patternFill patternType="solid"><fgColor rgb="FF767171"/></patternFill></fill>` +
      `<fill><patternFill patternType="solid"><fgColor rgb="FFF2E1D9"/></patternFill></fill>` +
      `<fill><patternFill patternType="solid"><fgColor rgb="FFDAEFE2"/></patternFill></fill>` +
      `</fills>` +
      `<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
      `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
      `<cellXfs count="8">` +
      `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>` +
      `<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>` +
      `<xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"/>` +
      `<xf numFmtId="2" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/>` +
      `<xf numFmtId="0" fontId="1" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1"/>` +
      `<xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>` +
      `<xf numFmtId="0" fontId="1" fillId="5" borderId="0" xfId="0" applyFont="1" applyFill="1"/>` +
      `<xf numFmtId="10" fontId="1" fillId="5" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1"/>` +
      `</cellXfs>` +
      `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>` +
      `</styleSheet>`;

    const files = [
      { path: "[Content_Types].xml", content: contentTypesXml },
      { path: "_rels/.rels", content: rootRelsXml },
      { path: "xl/workbook.xml", content: workbookXml },
      { path: "xl/_rels/workbook.xml.rels", content: wbRelsXml },
      { path: "xl/styles.xml", content: stylesXml },
      ...sheetEntries.map((s) => ({ path: s.path, content: s.xml })),
    ];

    return buildZipArchive(files);
  }

  return {
    readXlsxWorkbook,
    parseGradeXlsx,
    suggestTargetUnitKey,
    buildXlsxUpdatePlan,
    exportGradeWorkbookXlsx,
    colLettersToIndex,
    colIndexToLetters,
  };
});