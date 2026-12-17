/**
 * xlsx-lite.js
 * Pure local, zero-dependency, zero-network Excel (.xlsx / .csv) reader & writer for tracking PWA.
 * Supports ECMA-376 OpenXML (.xlsx) export, template generation, and smart import recognition
 * (Microsoft Excel, Apple Numbers, WPS Office, Google Sheets, CSV/TSV).
 */
(function (global) {
  "use strict";

  /* ==================== 1. UTF-8 & XML Utilities ==================== */

  const textEncoder = new TextEncoder();
  const textDecoder = new TextDecoder("utf-8");

  function strToUtf8(str) {
    return textEncoder.encode(str);
  }

  function utf8ToStr(bytes) {
    // Strip UTF-8 BOM if present
    if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
      return textDecoder.decode(bytes.subarray(3));
    }
    return textDecoder.decode(bytes);
  }

  function escapeXml(val) {
    return String(val)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function colIndexToLetter(idx) {
    let n = idx + 1;
    let s = "";
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function cellRefToColIndex(ref) {
    if (!ref) return -1;
    const m = /^([A-Za-z]+)/.exec(ref);
    if (!m) return -1;
    const letters = m[1].toUpperCase();
    let idx = 0;
    for (let i = 0; i < letters.length; i++) {
      idx = idx * 26 + (letters.charCodeAt(i) - 64);
    }
    return idx - 1;
  }

  /* ==================== 2. CRC-32 & PKZIP Writer ==================== */

  const CRC_TABLE = (() => {
    const table = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) {
        c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      }
      table[n] = c >>> 0;
    }
    return table;
  })();

  function crc32(bytes) {
    let c = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
      c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
    }
    return (c ^ 0xffffffff) >>> 0;
  }

  function getDosDateTime() {
    const d = new Date();
    const year = Math.max(1980, d.getFullYear());
    const dosDate = ((year - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
    const dosTime = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1);
    return { dosDate, dosTime };
  }

  function buildZip(entries) {
    // entries: [{ name: string, data: Uint8Array }]
    const { dosDate, dosTime } = getDosDateTime();
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    for (const entry of entries) {
      const nameBytes = strToUtf8(entry.name);
      const dataBytes = entry.data;
      const crc = crc32(dataBytes);
      const size = dataBytes.length;

      // Local file header (30 bytes + name)
      const localHeader = new Uint8Array(30 + nameBytes.length);
      const lv = new DataView(localHeader.buffer);
      lv.setUint32(0, 0x04034b50, true); // signature
      lv.setUint16(4, 20, true);         // version needed (2.0)
      lv.setUint16(6, 0x0800, true);     // UTF-8 flag
      lv.setUint16(8, 0, true);          // method 0 = STORE
      lv.setUint16(10, dosTime, true);
      lv.setUint16(12, dosDate, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, size, true);
      lv.setUint32(22, size, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      localHeader.set(nameBytes, 30);

      // Central directory header (46 bytes + name)
      const centralHeader = new Uint8Array(46 + nameBytes.length);
      const cv = new DataView(centralHeader.buffer);
      cv.setUint32(0, 0x02014b50, true); // signature
      cv.setUint16(4, 20, true);         // version made by
      cv.setUint16(6, 20, true);         // version needed
      cv.setUint16(8, 0x0800, true);     // UTF-8 flag
      cv.setUint16(10, 0, true);         // method 0 = STORE
      cv.setUint16(12, dosTime, true);
      cv.setUint16(14, dosDate, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, size, true);
      cv.setUint32(24, size, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);         // extra len
      cv.setUint16(32, 0, true);         // comment len
      cv.setUint16(34, 0, true);         // disk start
      cv.setUint16(36, 0, true);         // internal attrs
      cv.setUint32(38, 0, true);         // external attrs
      cv.setUint32(42, offset, true);    // local header offset
      centralHeader.set(nameBytes, 46);

      localParts.push(localHeader, dataBytes);
      centralParts.push(centralHeader);
      offset += localHeader.length + dataBytes.length;
    }

    let centralSize = 0;
    for (const part of centralParts) centralSize += part.length;

    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, entries.length, true);
    ev.setUint16(10, entries.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    const out = new Uint8Array(offset + centralSize + eocd.length);
    let pos = 0;
    for (const p of localParts) {
      out.set(p, pos);
      pos += p.length;
    }
    for (const p of centralParts) {
      out.set(p, pos);
      pos += p.length;
    }
    out.set(eocd, pos);
    return out;
  }

  /* ==================== 3. Pure-JS RFC 1951 Raw Inflate & ZIP Reader ==================== */

  const FIXED_LIT_TABLE = (() => {
    const lens = new Uint8Array(288);
    for (let i = 0; i <= 143; i++) lens[i] = 8;
    for (let i = 144; i <= 255; i++) lens[i] = 9;
    for (let i = 256; i <= 279; i++) lens[i] = 7;
    for (let i = 280; i <= 287; i++) lens[i] = 8;
    return buildHuffman(lens, 288);
  })();

  const FIXED_DIST_TABLE = (() => {
    const lens = new Uint8Array(32);
    lens.fill(5);
    return buildHuffman(lens, 32);
  })();

  const LEN_BASE = [
    3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31,
    35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258
  ];
  const LEN_EXTRA = [
    0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2,
    3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0
  ];
  const DIST_BASE = [
    1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193,
    257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577
  ];
  const DIST_EXTRA = [
    0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6,
    7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13
  ];
  const CL_ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];

  function buildHuffman(lengths, numSymbols) {
    let maxBits = 0;
    const count = new Uint16Array(16);
    for (let i = 0; i < numSymbols; i++) {
      const len = lengths[i];
      if (len > 0) {
        count[len]++;
        if (len > maxBits) maxBits = len;
      }
    }
    if (maxBits === 0) return { maxBits: 1, table: new Int32Array(2) };

    const nextCode = new Uint16Array(16);
    let code = 0;
    for (let bits = 1; bits <= 15; bits++) {
      code = (code + count[bits - 1]) << 1;
      nextCode[bits] = code;
    }

    const size = 1 << maxBits;
    const table = new Int32Array(size).fill(-1);

    for (let sym = 0; sym < numSymbols; sym++) {
      const len = lengths[sym];
      if (len === 0) continue;
      const c = nextCode[len]++;
      // Reverse bit order for LSB-first DEFLATE stream lookup
      let rev = 0;
      for (let b = 0; b < len; b++) {
        rev = (rev << 1) | ((c >>> b) & 1);
      }
      const step = 1 << len;
      const packed = (sym << 5) | len;
      for (let idx = rev; idx < size; idx += step) {
        table[idx] = packed;
      }
    }
    return { maxBits, table };
  }

  function inflateRaw(src, expectedSize) {
    let out = new Uint8Array(Math.max(expectedSize || src.length * 3, 256));
    let outPos = 0;
    let bytePos = 0;
    let bitBuf = 0;
    let bitCnt = 0;

    function ensureOut(need) {
      if (outPos + need <= out.length) return;
      let nextLen = out.length * 2;
      while (nextLen < outPos + need) nextLen *= 2;
      const grown = new Uint8Array(nextLen);
      grown.set(out);
      out = grown;
    }

    function readBits(n) {
      while (bitCnt < n) {
        bitBuf |= (bytePos < src.length ? src[bytePos++] : 0) << bitCnt;
        bitCnt += 8;
      }
      const val = bitBuf & ((1 << n) - 1);
      bitBuf >>>= n;
      bitCnt -= n;
      return val;
    }

    function decodeSymbol(huff) {
      while (bitCnt < huff.maxBits) {
        bitBuf |= (bytePos < src.length ? src[bytePos++] : 0) << bitCnt;
        bitCnt += 8;
      }
      const entry = huff.table[bitBuf & ((1 << huff.maxBits) - 1)];
      if (entry < 0) throw new Error("Invalid DEFLATE Huffman code");
      const len = entry & 31;
      bitBuf >>>= len;
      bitCnt -= len;
      return entry >>> 5;
    }

    let isFinal = 0;
    while (!isFinal) {
      isFinal = readBits(1);
      const btype = readBits(2);

      if (btype === 0) {
        // Stored uncompressed block
        bitBuf = 0;
        bitCnt = 0;
        if (bytePos + 4 > src.length) throw new Error("Truncated stored block");
        const len = src[bytePos] | (src[bytePos + 1] << 8);
        bytePos += 4; // skip len + nlen
        ensureOut(len);
        out.set(src.subarray(bytePos, bytePos + len), outPos);
        bytePos += len;
        outPos += len;
      } else if (btype === 1 || btype === 2) {
        let litHuff = FIXED_LIT_TABLE;
        let distHuff = FIXED_DIST_TABLE;

        if (btype === 2) {
          const hlit = readBits(5) + 257;
          const hdist = readBits(5) + 1;
          const hclen = readBits(4) + 4;
          const clLens = new Uint8Array(19);
          for (let i = 0; i < hclen; i++) {
            clLens[CL_ORDER[i]] = readBits(3);
          }
          const clHuff = buildHuffman(clLens, 19);
          const total = hlit + hdist;
          const allLens = new Uint8Array(total);
          let idx = 0;
          while (idx < total) {
            const sym = decodeSymbol(clHuff);
            if (sym < 16) {
              allLens[idx++] = sym;
            } else if (sym === 16) {
              const prev = idx > 0 ? allLens[idx - 1] : 0;
              const rep = readBits(2) + 3;
              for (let r = 0; r < rep && idx < total; r++) allLens[idx++] = prev;
            } else if (sym === 17) {
              const rep = readBits(3) + 3;
              for (let r = 0; r < rep && idx < total; r++) allLens[idx++] = 0;
            } else {
              const rep = readBits(7) + 11;
              for (let r = 0; r < rep && idx < total; r++) allLens[idx++] = 0;
            }
          }
          litHuff = buildHuffman(allLens.subarray(0, hlit), hlit);
          distHuff = buildHuffman(allLens.subarray(hlit), hdist);
        }

        while (true) {
          const sym = decodeSymbol(litHuff);
          if (sym === 256) break;
          if (sym < 256) {
            ensureOut(1);
            out[outPos++] = sym;
          } else {
            const lenIdx = sym - 257;
            const length = LEN_BASE[lenIdx] + (LEN_EXTRA[lenIdx] ? readBits(LEN_EXTRA[lenIdx]) : 0);
            const distSym = decodeSymbol(distHuff);
            const dist = DIST_BASE[distSym] + (DIST_EXTRA[distSym] ? readBits(DIST_EXTRA[distSym]) : 0);
            ensureOut(length);
            let srcIdx = outPos - dist;
            for (let k = 0; k < length; k++) {
              out[outPos++] = out[srcIdx++];
            }
          }
        }
      } else {
        throw new Error("Invalid DEFLATE block type");
      }
    }

    return out.subarray(0, outPos);
  }

  function unzipXlsx(buffer) {
    const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
    const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

    // Find End of Central Directory (EOCD: 0x06054b50) scanning backwards
    let eocdOffset = -1;
    const minSearch = Math.max(0, bytes.length - 65558);
    for (let i = bytes.length - 22; i >= minSearch; i--) {
      if (dv.getUint32(i, true) === 0x06054b50) {
        eocdOffset = i;
        break;
      }
    }
    if (eocdOffset < 0) {
      throw new Error("不是有效的 Excel (.xlsx) 文件");
    }

    const totalEntries = dv.getUint16(eocdOffset + 10, true);
    const cdOffset = dv.getUint32(eocdOffset + 16, true);

    const files = new Map();
    let ptr = cdOffset;
    for (let i = 0; i < totalEntries; i++) {
      if (ptr + 46 > bytes.length || dv.getUint32(ptr, true) !== 0x02014b50) break;
      const method = dv.getUint16(ptr + 10, true);
      const compSize = dv.getUint32(ptr + 20, true);
      const uncompSize = dv.getUint32(ptr + 24, true);
      const nameLen = dv.getUint16(ptr + 28, true);
      const extraLen = dv.getUint16(ptr + 30, true);
      const commentLen = dv.getUint16(ptr + 32, true);
      const localOffset = dv.getUint32(ptr + 42, true);

      const rawName = utf8ToStr(bytes.subarray(ptr + 46, ptr + 46 + nameLen));
      const normName = rawName.replace(/^\/+/, "");
      ptr += 46 + nameLen + extraLen + commentLen;

      if (normName.endsWith("/")) continue;
      if (localOffset + 30 > bytes.length) continue;

      const lfNameLen = dv.getUint16(localOffset + 26, true);
      const lfExtraLen = dv.getUint16(localOffset + 28, true);
      const dataStart = localOffset + 30 + lfNameLen + lfExtraLen;
      const compSlice = bytes.subarray(dataStart, dataStart + compSize);

      if (method === 0) {
        files.set(normName, compSlice);
      } else if (method === 8) {
        files.set(normName, inflateRaw(compSlice, uncompSize));
      }
    }
    return files;
  }

  /* ==================== 4. OpenXML Workbook Builder (Export & Template) ==================== */

  function buildStylesXml() {
    // Style indices (cellXfs):
    // 0: Default
    // 1: Header cell (bold white text, dark slate background #1E293B, centered)
    // 2: Date cell (centered text)
    // 3: USD Currency cell ($#,##0.00)
    // 4: Unit NAV cell (0.00)
    // 5: Section title bold
    // 6: Note/Remark text cell (left-aligned with border)
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="2">
    <numFmt numFmtId="164" formatCode="$#,##0.00"/>
    <numFmt numFmtId="165" formatCode="0.00"/>
  </numFmts>
  <fonts count="3">
    <font><sz val="11"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1E293B"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFE2E8F0"/></left>
      <right style="thin"><color rgb="FFE2E8F0"/></right>
      <top style="thin"><color rgb="FFE2E8F0"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="7">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="center" vertical="center"/>
    </xf>
    <xf numFmtId="49" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="center" vertical="center"/>
    </xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="right" vertical="center"/>
    </xf>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="right" vertical="center"/>
    </xf>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="49" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="left" vertical="center"/>
    </xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>`;
  }

  function renderCellXml(colIdx, rowNum, cell) {
    const ref = `${colIndexToLetter(colIdx)}${rowNum}`;
    if (!cell) return "";
    const styleAttr = cell.s != null ? ` s="${cell.s}"` : "";

    if (cell.type === "formula") {
      const cached =
        cell.v != null && cell.v !== ""
          ? `<v>${escapeXml(cell.v)}</v>`
          : "";
      return `<c r="${ref}"${styleAttr}><f>${escapeXml(cell.f)}</f>${cached}</c>`;
    }
    if (cell.type === "number") {
      return `<c r="${ref}"${styleAttr}><v>${Number(cell.v)}</v></c>`;
    }
    // inlineStr
    return `<c r="${ref}" t="inlineStr"${styleAttr}><is><t>${escapeXml(cell.v)}</t></is></c>`;
  }

  function buildWorksheetXml(rows, colWidths) {
    let colsXml = "";
    if (colWidths && colWidths.length > 0) {
      const items = colWidths
        .map(
          (w, idx) =>
            `<col min="${idx + 1}" max="${idx + 1}" width="${w}" customWidth="1"/>`
        )
        .join("");
      colsXml = `<cols>${items}</cols>`;
    }

    const rowsXml = rows
      .map((rowObj) => {
        const r = rowObj.r;
        const htAttr = rowObj.ht ? ` ht="${rowObj.ht}" customHeight="1"` : "";
        const cellsXml = rowObj.cells
          .map((cell, cIdx) => renderCellXml(cIdx, r, cell))
          .join("");
        return `<row r="${r}"${htAttr}>${cellsXml}</row>`;
      })
      .join("");

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  ${colsXml}
  <sheetData>${rowsXml}</sheetData>
</worksheet>`;
  }

  function buildGuideSheetXml() {
    const rows = [
      {
        r: 1,
        ht: 26,
        cells: [{ type: "str", v: "tracking 投资净值记录 · Excel 模板填写说明", s: 5 }]
      },
      {
        r: 3,
        cells: [{ type: "str", v: "1. 请在第一个工作表「净值记录」中从第 2 行开始录入数据（第 1 行为表头，请勿删除）。" }]
      },
      {
        r: 4,
        cells: [{ type: "str", v: "2. 日期：支持 YYYY-MM-DD（如 2026-12-17）、YYYY/MM/DD 或 Excel 标准日期单元格。" }]
      },
      {
        r: 5,
        cells: [{ type: "str", v: "3. 净值(USD)：当日账户总净值（美元数字，例如 10500）。" }]
      },
      {
        r: 6,
        cells: [{ type: "str", v: "4. 本金(USD)：截至当日的累计本金（美元数字；若与上一条记录相同，也可留空自动延续前值）。" }]
      },
      {
        r: 7,
        cells: [{ type: "str", v: "5. 信用(USD)：截至当日的累计信用/融资资金（美元数字；未使用信用可填 0 或留空）。" }]
      },
      {
        r: 8,
        cells: [{ type: "str", v: "6. 单位净值：自动按 净值 / (本金 + 信用) 计算，无需手填；导入 App 后也会自动按公式校验计算。" }]
      },
      {
        r: 9,
        cells: [{ type: "str", v: "7. 备注：选填，可记录当日交易纪律复盘、止损情况或资金说明，导入 App 后同步显示并可随时编辑。" }]
      },
      {
        r: 10,
        cells: [{ type: "str", v: "8. 第二个工作表「过往案例」可用于维护历史重大亏损/复盘教训（包含「时间」与「过往案例」两列），同样支持双向导入导出。" }]
      },
      {
        r: 12,
        cells: [{ type: "str", v: "填写示例（仅供参考，本说明页不会被导入）：", s: 5 }]
      },
      {
        r: 13,
        ht: 24,
        cells: [
          { type: "str", v: "日期", s: 1 },
          { type: "str", v: "净值(USD)", s: 1 },
          { type: "str", v: "本金(USD)", s: 1 },
          { type: "str", v: "信用(USD)", s: 1 },
          { type: "str", v: "单位净值", s: 1 },
          { type: "str", v: "备注", s: 1 }
        ]
      },
      {
        r: 14,
        ht: 22,
        cells: [
          { type: "str", v: "2026-01-01", s: 2 },
          { type: "number", v: 10000, s: 3 },
          { type: "number", v: 10000, s: 3 },
          { type: "number", v: 0, s: 3 },
          { type: "formula", f: "IF((C14+D14)>0,B14/(C14+D14),\"\")", v: 1, s: 4 },
          { type: "str", v: "", s: 6 }
        ]
      },
      {
        r: 15,
        ht: 22,
        cells: [
          { type: "str", v: "2026-01-15", s: 2 },
          { type: "number", v: 10500, s: 3 },
          { type: "number", v: 10000, s: 3 },
          { type: "number", v: 0, s: 3 },
          { type: "formula", f: "IF((C15+D15)>0,B15/(C15+D15),\"\")", v: 1.05, s: 4 },
          { type: "str", v: "示例复盘备注", s: 6 }
        ]
      }
    ];
    return buildWorksheetXml(rows, [18, 16, 16, 16, 16, 36]);
  }

  function buildCasesSheetXml(cases, isTemplate = false) {
    const rows = [
      {
        r: 1,
        ht: 25,
        cells: [
          { type: "str", v: "时间", s: 1 },
          { type: "str", v: "过往案例", s: 1 }
        ]
      }
    ];

    const list = Array.isArray(cases) ? cases : [];
    list.forEach((item, idx) => {
      if (!item || (!item.period && !item.content)) return;
      const r = idx + 2;
      rows.push({
        r,
        ht: 24,
        cells: [
          { type: "str", v: String(item.period || "").trim(), s: 2 },
          { type: "str", v: String(item.content || "").trim(), s: 6 }
        ]
      });
    });

    if (isTemplate) {
      // Pre-format trailing rows with Text format (@) on column A so inputs like "26.10" stay literal text
      const startR = rows.length + 1;
      for (let r = startR; r <= 60; r++) {
        rows.push({
          r,
          ht: 22,
          cells: [
            { type: "str", v: "", s: 2 },
            { type: "str", v: "", s: 6 }
          ]
        });
      }
    }

    return buildWorksheetXml(rows, [16, 72]);
  }

  function createWorkbookBytes(records = [], cases = [], isTemplate = false) {
    const headerRow = {
      r: 1,
      ht: 25,
      cells: [
        { type: "str", v: "日期", s: 1 },
        { type: "str", v: "净值(USD)", s: 1 },
        { type: "str", v: "本金(USD)", s: 1 },
        { type: "str", v: "信用(USD)", s: 1 },
        { type: "str", v: "单位净值", s: 1 },
        { type: "str", v: "备注", s: 1 }
      ]
    };

    const sheet1Rows = [headerRow];
    const sorted = [...(records || [])].sort((a, b) => a.date.localeCompare(b.date));

    sorted.forEach((rec, idx) => {
      const r = idx + 2;
      const denom = rec.principal + rec.credit;
      const nav = denom > 0 ? Number((rec.netValue / denom).toFixed(6)) : 0;
      const noteText = rec.note ? String(rec.note).trim() : "";
      sheet1Rows.push({
        r,
        ht: 22,
        cells: [
          { type: "str", v: rec.date, s: 2 },
          { type: "number", v: rec.netValue, s: 3 },
          { type: "number", v: rec.principal, s: 3 },
          { type: "number", v: rec.credit, s: 3 },
          {
            type: "formula",
            f: `IF(AND(B${r}<>"",(C${r}+D${r})>0),B${r}/(C${r}+D${r}),"")`,
            v: nav,
            s: 4
          },
          noteText ? { type: "str", v: noteText, s: 6 } : null
        ]
      });
    });

    if (isTemplate) {
      // Pre-populate remaining rows up to 120 with live Unit NAV formula
      const nextRowStart = sorted.length + 2;
      for (let r = nextRowStart; r <= 120; r++) {
        sheet1Rows.push({
          r,
          ht: 21,
          cells: [
            null,
            null,
            null,
            null,
            {
              type: "formula",
              f: `IF(AND(B${r}<>"",(C${r}+D${r})>0),B${r}/(C${r}+D${r}),"")`,
              s: 4
            },
            null
          ]
        });
      }
    }

    const sheet1Xml = buildWorksheetXml(sheet1Rows, [16, 16, 16, 16, 16, 36]);
    const sheet2Xml = buildCasesSheetXml(cases, isTemplate);
    const sheet3Xml = buildGuideSheetXml();

    const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`;

    const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

    const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="净值记录" sheetId="1" r:id="rId1"/>
    <sheet name="过往案例" sheetId="2" r:id="rId2"/>
    <sheet name="填写说明与示例" sheetId="3" r:id="rId3"/>
  </sheets>
</workbook>`;

    const workbookRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

    return buildZip([
      { name: "[Content_Types].xml", data: strToUtf8(contentTypesXml) },
      { name: "_rels/.rels", data: strToUtf8(rootRelsXml) },
      { name: "xl/workbook.xml", data: strToUtf8(workbookXml) },
      { name: "xl/_rels/workbook.xml.rels", data: strToUtf8(workbookRelsXml) },
      { name: "xl/styles.xml", data: strToUtf8(buildStylesXml()) },
      { name: "xl/worksheets/sheet1.xml", data: strToUtf8(sheet1Xml) },
      { name: "xl/worksheets/sheet2.xml", data: strToUtf8(sheet2Xml) },
      { name: "xl/worksheets/sheet3.xml", data: strToUtf8(sheet3Xml) }
    ]);
  }

  /* ==================== 5. Smart Excel (.xlsx & .csv) Parser ==================== */

  function parseXmlDoc(xmlStr) {
    if (typeof DOMParser !== "undefined") {
      return new DOMParser().parseFromString(xmlStr, "application/xml");
    }
    throw new Error("XML parser unavailable");
  }

  function findChildrenByLocalName(parent, localName) {
    const res = [];
    if (!parent || !parent.childNodes) return res;
    for (let i = 0; i < parent.childNodes.length; i++) {
      const ch = parent.childNodes[i];
      if (ch.nodeType === 1 && (ch.localName === localName || ch.nodeName.endsWith(":" + localName) || ch.nodeName === localName)) {
        res.push(ch);
      }
    }
    return res;
  }

  function extractTextInsideSiOrIs(container) {
    // Collect <t> descendants while skipping phonetic <rPh> nodes
    const parts = [];
    function walk(node) {
      if (!node || node.nodeType !== 1) return;
      const ln = node.localName || node.nodeName.replace(/^.*:/, "");
      if (ln === "rPh") return;
      if (ln === "t") {
        parts.push(node.textContent || "");
        return;
      }
      for (let i = 0; i < node.childNodes.length; i++) {
        walk(node.childNodes[i]);
      }
    }
    walk(container);
    return parts.join("");
  }

  function parseSharedStrings(files) {
    const entry = files.get("xl/sharedStrings.xml");
    if (!entry) return [];
    const doc = parseXmlDoc(utf8ToStr(entry));
    const sst = doc.documentElement;
    const sis = findChildrenByLocalName(sst, "si");
    return sis.map((si) => extractTextInsideSiOrIs(si));
  }

  function parseWorkbookMeta(files) {
    let date1904 = false;
    const sheets = [];
    const wbBytes = files.get("xl/workbook.xml");
    const relsBytes = files.get("xl/_rels/workbook.xml.rels");

    const relMap = new Map();
    if (relsBytes) {
      const relDoc = parseXmlDoc(utf8ToStr(relsBytes));
      const rels = findChildrenByLocalName(relDoc.documentElement, "Relationship");
      for (const rel of rels) {
        const id = rel.getAttribute("Id");
        let target = rel.getAttribute("Target") || "";
        target = target.replace(/^\/+/, "");
        if (!target.startsWith("xl/")) {
          target = "xl/" + target.replace(/^\.\//, "");
        }
        if (id) relMap.set(id, target);
      }
    }

    if (wbBytes) {
      const wbDoc = parseXmlDoc(utf8ToStr(wbBytes));
      const wbPr = findChildrenByLocalName(wbDoc.documentElement, "workbookPr")[0];
      if (wbPr) {
        const d1904 = wbPr.getAttribute("date1904");
        if (d1904 === "1" || d1904 === "true") date1904 = true;
      }
      const sheetsContainer = findChildrenByLocalName(wbDoc.documentElement, "sheets")[0];
      if (sheetsContainer) {
        const sheetNodes = findChildrenByLocalName(sheetsContainer, "sheet");
        sheetNodes.forEach((sn, idx) => {
          const name = sn.getAttribute("name") || `Sheet${idx + 1}`;
          const rId =
            sn.getAttribute("r:id") ||
            sn.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") ||
            `rId${idx + 1}`;
          const path = relMap.get(rId) || `xl/worksheets/sheet${idx + 1}.xml`;
          if (files.has(path)) {
            sheets.push({ name, path });
          }
        });
      }
    }

    if (sheets.length === 0) {
      for (const key of files.keys()) {
        if (/^xl\/worksheets\/sheet\d+\.xml$/i.test(key)) {
          sheets.push({ name: key, path: key });
        }
      }
    }

    return { date1904, sheets };
  }

  function parseWorksheetGrid(xmlBytes, sharedStrings) {
    const doc = parseXmlDoc(utf8ToStr(xmlBytes));
    const sheetData = findChildrenByLocalName(doc.documentElement, "sheetData")[0];
    if (!sheetData) return [];

    const rowNodes = findChildrenByLocalName(sheetData, "row");
    const grid = [];

    for (const rowNode of rowNodes) {
      const cellNodes = findChildrenByLocalName(rowNode, "c");
      const rowArr = [];
      let prevCol = -1;

      for (const cNode of cellNodes) {
        const ref = cNode.getAttribute("r");
        const colIdx = ref ? cellRefToColIndex(ref) : prevCol + 1;
        prevCol = colIdx;
        if (colIdx < 0) continue;

        const t = cNode.getAttribute("t") || "";
        let val = "";

        if (t === "inlineStr") {
          const isNode = findChildrenByLocalName(cNode, "is")[0];
          val = isNode ? extractTextInsideSiOrIs(isNode) : "";
        } else {
          const vNode = findChildrenByLocalName(cNode, "v")[0];
          const rawV = vNode ? (vNode.textContent || "").trim() : "";
          if (t === "s") {
            const sIdx = Number(rawV);
            val = Number.isInteger(sIdx) && sharedStrings[sIdx] != null ? sharedStrings[sIdx] : "";
          } else {
            val = rawV;
          }
        }

        rowArr[colIdx] = val;
      }

      if (rowArr.some((cell) => cell !== undefined && String(cell).trim() !== "")) {
        grid.push(rowArr);
      }
    }
    return grid;
  }

  function parseCsvToGrid(text) {
    const clean = text.replace(/^\uFEFF/, "");
    const firstLine = clean.split(/\r?\n/)[0] || "";
    const delim = firstLine.includes("\t") ? "\t" : ",";
    const rows = [];
    let row = [];
    let cur = "";
    let inQuotes = false;

    for (let i = 0; i < clean.length; i++) {
      const ch = clean[i];
      if (inQuotes) {
        if (ch === '"') {
          if (clean[i + 1] === '"') {
            cur += '"';
            i++;
          } else {
            inQuotes = false;
          }
        } else {
          cur += ch;
        }
      } else if (ch === '"') {
        inQuotes = true;
      } else if (ch === delim) {
        row.push(cur.trim());
        cur = "";
      } else if (ch === "\n" || ch === "\r") {
        if (ch === "\r" && clean[i + 1] === "\n") i++;
        row.push(cur.trim());
        if (row.some((c) => c !== "")) rows.push(row);
        row = [];
        cur = "";
      } else {
        cur += ch;
      }
    }
    row.push(cur.trim());
    if (row.some((c) => c !== "")) rows.push(row);
    return rows;
  }

  /* -------------------- Date & Number Normalization -------------------- */

  function excelSerialToDateStr(serial, date1904 = false) {
    let days = Math.floor(serial);
    if (date1904) {
      days += 1462;
    }
    // Excel 1900 leap-year bug adjustment (serial 25569 = 1970-01-01)
    const utcMs = (days - 25569) * 86400 * 1000;
    const dt = new Date(utcMs);
    if (Number.isNaN(dt.getTime())) return null;
    const y = dt.getUTCFullYear();
    const m = String(dt.getUTCMonth() + 1).padStart(2, "0");
    const d = String(dt.getUTCDate()).padStart(2, "0");
    if (y < 1990 || y > 2100) return null;
    return `${y}-${m}-${d}`;
  }

  function normalizeDateCell(raw, date1904 = false) {
    if (raw == null) return null;
    const s = String(raw).trim();
    if (!s) return null;

    // 1. Numeric Excel serial date (e.g. 46373 or 46373.5)
    if (/^\d{5}(\.\d+)?$/.test(s)) {
      const num = Number(s);
      if (num >= 32874 && num <= 73415) {
        return excelSerialToDateStr(num, date1904);
      }
    }

    // 2. 8-digit compact YYYYMMDD (e.g. 20261217)
    let m = /^((?:19|20)\d{2})(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])$/.exec(s);
    if (m) return `${m[1]}-${m[2]}-${m[3]}`;

    // 3. YYYY-MM-DD / YYYY/MM/DD / YYYY.MM.DD / YYYY年MM月DD日 (with optional timestamp)
    m = /^((?:19|20)\d{2})[-/.年](\d{1,2})[-/.月](\d{1,2})(?:日|\b|T|\s)/.exec(s);
    if (m) {
      const mo = Number(m[2]);
      const da = Number(m[3]);
      if (mo >= 1 && mo <= 12 && da >= 1 && da <= 31) {
        return `${m[1]}-${String(mo).padStart(2, "0")}-${String(da).padStart(2, "0")}`;
      }
    }

    // 4. US format MM/DD/YYYY or MM-DD-YYYY
    m = /^(\d{1,2})[/-](\d{1,2})[/-]((?:19|20)\d{2})(?:\b|\s|$)/.exec(s);
    if (m) {
      const mo = Number(m[1]);
      const da = Number(m[2]);
      if (mo >= 1 && mo <= 12 && da >= 1 && da <= 31) {
        return `${m[3]}-${String(mo).padStart(2, "0")}-${String(da).padStart(2, "0")}`;
      }
    }

    return null;
  }

  function parseCurrencyNumber(raw) {
    if (raw == null) return null;
    const str = String(raw)
      .trim()
      .replace(/[\$＄,，\s]/g, "")
      .replace(/USD|usd|美元/g, "");
    if (str === "" || str === "--") return null;
    // Accounting negative parentheses e.g. (500)
    const acct = /^\(([\d.]+)\)$/.exec(str);
    const num = acct ? -Number(acct[1]) : Number(str);
    if (!Number.isFinite(num)) return null;
    return Math.round((num + Number.EPSILON) * 100) / 100;
  }

  function normalizeHeaderToken(cell) {
    return String(cell || "")
      .toLowerCase()
      .replace(/[\s()（）\[\]【】_\-:$＄/·]/g, "")
      .replace(/usd|美元/g, "");
  }

  function extractRecordsFromGrid(grid, date1904 = false) {
    if (!grid || grid.length === 0) return [];

    let headerRowIdx = -1;
    let colMap = {
      date: -1,
      net: -1,
      principal: -1,
      principalDelta: -1,
      credit: -1,
      creditDelta: -1,
      note: -1
    };

    const maxScan = Math.min(grid.length, 15);
    for (let r = 0; r < maxScan; r++) {
      const row = grid[r] || [];
      const candidate = {
        date: -1,
        net: -1,
        principal: -1,
        principalDelta: -1,
        credit: -1,
        creditDelta: -1,
        note: -1
      };

      for (let c = 0; c < row.length; c++) {
        const tok = normalizeHeaderToken(row[c]);
        if (!tok) continue;

        if (candidate.date < 0 && /^(日期|时间|交易日|记录日期|date|day)$/.test(tok)) {
          candidate.date = c;
        } else if (
          candidate.net < 0 &&
          !tok.includes("单位") &&
          !tok.includes("unit") &&
          /^(净值|当前净值|总净值|账户净值|资产净值|netvalue|net|equity|totalvalue)$/.test(tok)
        ) {
          candidate.net = c;
        } else if (
          candidate.principalDelta < 0 &&
          /^(新增本金|本金新增|本金变动|本金增减|principaldelta|addedprincipal)$/.test(tok)
        ) {
          candidate.principalDelta = c;
        } else if (
          candidate.principal < 0 &&
          /^(本金|累计本金|投入本金|初始本金|总本金|principal|capital)$/.test(tok)
        ) {
          candidate.principal = c;
        } else if (
          candidate.creditDelta < 0 &&
          /^(新增信用|信用新增|信用变动|信用增减|creditdelta|addedcredit)$/.test(tok)
        ) {
          candidate.creditDelta = c;
        } else if (
          candidate.credit < 0 &&
          /^(信用|累计信用|融资|杠杆|保证金|信用资金|credit|margin)$/.test(tok)
        ) {
          candidate.credit = c;
        } else if (
          candidate.note < 0 &&
          /^(备注|说明|笔记|复盘|日记|原因|记录|心得|note|notes|remark|remarks|memo|comment|comments)$/.test(tok)
        ) {
          candidate.note = c;
        }
      }

      if (candidate.date >= 0 && candidate.net >= 0) {
        headerRowIdx = r;
        colMap = candidate;
        break;
      }
    }

    // Fallback for headerless table: A=日期, B=净值, C=本金, D=信用, F=备注
    let startRow = headerRowIdx + 1;
    if (headerRowIdx < 0) {
      const firstDate = normalizeDateCell((grid[0] || [])[0], date1904);
      const firstNet = parseCurrencyNumber((grid[0] || [])[1]);
      if (firstDate && firstNet !== null) {
        startRow = 0;
        colMap = {
          date: 0,
          net: 1,
          principal: 2,
          principalDelta: -1,
          credit: 3,
          creditDelta: -1,
          note: 5
        };
      } else {
        return [];
      }
    }

    const rawEntries = [];
    for (let r = startRow; r < grid.length; r++) {
      const row = grid[r] || [];
      const dateStr = normalizeDateCell(row[colMap.date], date1904);
      if (!dateStr) continue;

      const netVal = parseCurrencyNumber(row[colMap.net]);
      if (netVal === null || netVal < 0) continue;

      const prinVal = colMap.principal >= 0 ? parseCurrencyNumber(row[colMap.principal]) : null;
      const prinDelta =
        colMap.principalDelta >= 0 ? parseCurrencyNumber(row[colMap.principalDelta]) : null;
      const credVal = colMap.credit >= 0 ? parseCurrencyNumber(row[colMap.credit]) : null;
      const credDelta =
        colMap.creditDelta >= 0 ? parseCurrencyNumber(row[colMap.creditDelta]) : null;
      const noteVal =
        colMap.note >= 0 && row[colMap.note] != null
          ? String(row[colMap.note]).trim()
          : "";

      rawEntries.push({
        order: r,
        date: dateStr,
        netValue: netVal,
        prinVal,
        prinDelta,
        credVal,
        credDelta,
        note: noteVal
      });
    }

    // Sort chronologically so blank cells carry forward accurately from prior dates
    rawEntries.sort((a, b) => a.date.localeCompare(b.date) || a.order - b.order);

    let runningPrin = 0;
    let runningCred = 0;
    const byDate = new Map();

    for (const item of rawEntries) {
      if (item.prinVal !== null) {
        runningPrin = item.prinVal;
      } else if (item.prinDelta !== null) {
        runningPrin = Math.round((runningPrin + item.prinDelta) * 100) / 100;
      }

      if (item.credVal !== null) {
        runningCred = item.credVal;
      } else if (item.credDelta !== null) {
        runningCred = Math.round((runningCred + item.credDelta) * 100) / 100;
      }

      if (runningPrin < 0 || runningCred < 0 || runningPrin + runningCred <= 0) {
        continue;
      }

      byDate.set(item.date, {
        date: item.date,
        netValue: item.netValue,
        principal: runningPrin,
        credit: runningCred,
        note: item.note || "",
        updatedAt: Date.now()
      });
    }

    return Array.from(byDate.values()).sort((a, b) => a.date.localeCompare(b.date));
  }

  function cleanCasePeriod(raw) {
    if (raw == null) return "";
    const s = String(raw).trim();
    if (!s) return "";
    // Clean IEEE-754 float artifact from Excel numeric cell (e.g. "24.899999999999999" -> "24.9")
    if (/^\d+\.\d{8,}$/.test(s)) {
      return String(Number(Number(s).toFixed(4)));
    }
    return s;
  }

  function extractCasesFromGrid(grid) {
    if (!grid || grid.length === 0) return { matchedHeader: false, cases: [] };

    let headerRowIdx = -1;
    let colPeriod = -1;
    let colContent = -1;
    let hasNetCol = false;

    const maxScan = Math.min(grid.length, 10);
    for (let r = 0; r < maxScan; r++) {
      const row = grid[r] || [];
      let candPeriod = -1;
      let candContent = -1;
      let rowHasNet = false;

      for (let c = 0; c < row.length; c++) {
        const tok = normalizeHeaderToken(row[c]);
        if (!tok) continue;
        if (/^(净值|当前净值|总净值|netvalue|equity)$/.test(tok)) {
          rowHasNet = true;
        }
        if (candPeriod < 0 && /^(时间|日期|阶段|年月|年份|期间|time|period|date|when)$/.test(tok)) {
          candPeriod = c;
        } else if (
          candContent < 0 &&
          /^(过往案例|案例|案例内容|复盘案例|教训|复盘|内容|事件|描述|经验|case|cases|content|lesson|lessons|summary|detail)$/.test(tok)
        ) {
          candContent = c;
        }
      }

      if (!rowHasNet && candContent >= 0) {
        headerRowIdx = r;
        colPeriod = candPeriod >= 0 ? candPeriod : candContent > 0 ? 0 : -1;
        colContent = candContent;
        hasNetCol = false;
        break;
      }
      if (rowHasNet) hasNetCol = true;
    }

    if (headerRowIdx < 0 || hasNetCol) {
      return { matchedHeader: false, cases: [] };
    }

    const cases = [];
    for (let r = headerRowIdx + 1; r < grid.length; r++) {
      const row = grid[r] || [];
      const period = colPeriod >= 0 ? cleanCasePeriod(row[colPeriod]) : "";
      const content =
        colContent >= 0 && row[colContent] != null
          ? String(row[colContent]).trim()
          : "";
      if (!period && !content) continue;
      if (!content) continue;
      cases.push({
        id: `case_${Date.now()}_${r}`,
        period: period || "历史",
        content
      });
    }

    return { matchedHeader: true, cases };
  }

  function parseWorkbookBuffer(arrayBuffer, fileName = "") {
    const bytes =
      arrayBuffer instanceof Uint8Array ? arrayBuffer : new Uint8Array(arrayBuffer);

    const isZip =
      bytes.length >= 4 &&
      bytes[0] === 0x50 &&
      bytes[1] === 0x4b &&
      bytes[2] === 0x03 &&
      bytes[3] === 0x04;

    if (!isZip) {
      const text = utf8ToStr(bytes);
      if (/\.xls$/i.test(fileName) && bytes[0] === 0xd0 && bytes[1] === 0xcf) {
        throw new Error("请将旧版 .xls 另存为 .xlsx 或 .csv 格式后再导入");
      }
      const grid = parseCsvToGrid(text);
      const caseRes = extractCasesFromGrid(grid);
      if (caseRes.matchedHeader) {
        return { records: [], cases: caseRes.cases, hasRecordsSheet: false, hasCasesSheet: true };
      }
      const recs = extractRecordsFromGrid(grid, false);
      return {
        records: recs,
        cases: [],
        hasRecordsSheet: recs.length > 0,
        hasCasesSheet: false
      };
    }

    const files = unzipXlsx(bytes);
    const sharedStrings = parseSharedStrings(files);
    const { date1904, sheets } = parseWorkbookMeta(files);

    let foundRecords = [];
    let foundCases = [];
    let hasRecordsSheet = false;
    let hasCasesSheet = false;

    for (const sh of sheets) {
      if (/说明|示例|guide|readme|help/i.test(sh.name)) continue;
      const xmlBytes = files.get(sh.path);
      if (!xmlBytes) continue;
      const grid = parseWorksheetGrid(xmlBytes, sharedStrings);

      if (/案例|教训|case/i.test(sh.name)) {
        hasCasesSheet = true;
        const caseRes = extractCasesFromGrid(grid);
        if (caseRes.cases.length > 0) {
          foundCases = caseRes.cases;
        }
        continue;
      }

      const caseRes = extractCasesFromGrid(grid);
      if (caseRes.matchedHeader) {
        hasCasesSheet = true;
        if (foundCases.length === 0 && caseRes.cases.length > 0) {
          foundCases = caseRes.cases;
        }
        continue;
      }

      const extracted = extractRecordsFromGrid(grid, date1904);
      if (/净值|记录|nav|record/i.test(sh.name) || extracted.length > 0) {
        hasRecordsSheet = true;
      }
      if (foundRecords.length === 0 && extracted.length > 0) {
        foundRecords = extracted;
      }
    }

    return {
      records: foundRecords,
      cases: foundCases,
      hasRecordsSheet,
      hasCasesSheet
    };
  }

  function parseExcelBuffer(arrayBuffer, fileName = "") {
    return parseWorkbookBuffer(arrayBuffer, fileName).records;
  }

  /* ==================== Public API ==================== */

  global.TrackingExcel = {
    createTemplateBytes: (seedRecords = [], seedCases = []) =>
      createWorkbookBytes(seedRecords, seedCases, true),
    createExportBytes: (records = [], cases = []) =>
      createWorkbookBytes(records, cases, false),
    parseWorkbookBuffer,
    parseExcelBuffer
  };
})(typeof globalThis !== "undefined" ? globalThis : window);
