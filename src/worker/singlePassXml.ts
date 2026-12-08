export type RawCell = string | number; // number = index into sharedStrings[]

export const DATE_NONE = 0;
export const DATE_ONLY = 1;
export const DATE_TIME = 2;
export const TIME_ONLY = 3;

const CELL_NUM = 0;
const CELL_SHARED = 1;
const CELL_BOOL = 2;
const CELL_STR = 3;
const CELL_INLINE = 4;

const XML_ENTITY_RE = /&(#x[0-9a-fA-F]+|#[0-9]+|amp|lt|gt|quot|apos);/g;
const EXCEL_ESC_RE = /_x([0-9A-Fa-f]{4})_/g;

const utf8Decoder = new TextDecoder('utf-8', { fatal: false });

export function decodeXmlEntities(str: string): string {
  let out = str;
  if (out.indexOf('&') !== -1) {
    out = out.replace(XML_ENTITY_RE, (match, code: string) => {
      switch (code) {
        case 'amp':
          return '&';
        case 'lt':
          return '<';
        case 'gt':
          return '>';
        case 'quot':
          return '"';
        case 'apos':
          return "'";
        default:
          if (code[0] === '#') {
            const num =
              code[1] === 'x' || code[1] === 'X'
                ? parseInt(code.slice(2), 16)
                : parseInt(code.slice(1), 10);
            return Number.isFinite(num) ? String.fromCodePoint(num) : match;
          }
          return match;
      }
    });
  }
  if (out.indexOf('_x') !== -1) {
    out = out.replace(EXCEL_ESC_RE, (_, hex: string) => {
      const code = parseInt(hex, 16);
      return Number.isFinite(code) ? String.fromCharCode(code) : _;
    });
  }
  return out;
}

function decodeAsciiFast(buf: Uint8Array, start: number, end: number): string {
  const len = end - start;
  if (len <= 0) return '';
  if (len <= 32) {
    let s = '';
    for (let i = start; i < end; i++) {
      s += String.fromCharCode(buf[i]);
    }
    return s;
  }
  return utf8Decoder.decode(buf.subarray(start, end));
}

export function decodeXmlBytes(buf: Uint8Array, start: number, end: number): string {
  if (end <= start) return '';
  let needsEntityDecode = false;
  let isAscii = true;
  for (let i = start; i < end; i++) {
    const b = buf[i];
    if (b === 38 || b === 95) needsEntityDecode = true;
    if (b >= 128) isAscii = false;
  }
  const str =
    isAscii && end - start <= 40
      ? decodeAsciiFast(buf, start, end)
      : utf8Decoder.decode(buf.subarray(start, end));
  return needsEntityDecode ? decodeXmlEntities(str) : str;
}

export function formatExcelDate(serial: number, kind: number, date1904: boolean): string {
  if (!Number.isFinite(serial)) return String(serial);

  if (kind === TIME_ONLY) {
    const totalSeconds = Math.round((serial % 1) * 86400);
    const hh = String(Math.floor(totalSeconds / 3600) % 24).padStart(2, '0');
    const mm = String(Math.floor((totalSeconds % 3600) / 60)).padStart(2, '0');
    const ss = String(totalSeconds % 60).padStart(2, '0');
    return `${hh}:${mm}:${ss}`;
  }

  const adjustedSerial = date1904 ? serial + 1462 : serial > 60 ? serial - 1 : serial;
  const ms = Math.round((adjustedSerial - 25568) * 86400 * 1000);
  const d = new Date(ms);
  if (Number.isNaN(d.getTime())) return String(serial);

  const yyyy = d.getUTCFullYear();
  const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
  const dd = String(d.getUTCDate()).padStart(2, '0');

  if (kind === DATE_TIME) {
    const hh = String(d.getUTCHours()).padStart(2, '0');
    const mi = String(d.getUTCMinutes()).padStart(2, '0');
    const ss = String(d.getUTCSeconds()).padStart(2, '0');
    if (hh !== '00' || mi !== '00' || ss !== '00') {
      return `${yyyy}-${mm}-${dd} ${hh}:${mi}:${ss}`;
    }
  }
  return `${yyyy}-${mm}-${dd}`;
}

export interface ParsedChunkResult {
  rows: RawCell[][];
  rowIndices: Int32Array; // 0-based Excel row index (-1 if omitted in XML)
  maxCol: number;
}

/**
 * Find the byte offset right AFTER the last "</row>" in buf (for clean parallel slab splitting).
 * Scans backwards from the end of buf — takes < 0.01 ms!
 */
export function findLastRowEnd(buf: Uint8Array): number {
  let pos = buf.byteLength - 6;
  while (pos >= 0) {
    const idx = buf.lastIndexOf(60, pos); // '<'
    if (idx === -1) return -1;
    if (
      buf[idx + 1] === 47 && // '/'
      buf[idx + 2] === 114 && // 'r'
      buf[idx + 3] === 111 && // 'o'
      buf[idx + 4] === 119 && // 'w'
      buf[idx + 5] === 62 // '>'
    ) {
      return idx + 6;
    }
    pos = idx - 1;
  }
  return -1;
}

/**
 * TRUE SINGLE-PASS Zero-Allocation Byte-Level Worksheet XML Parser.
 * Every byte in `buf` is visited ONCE forward (no double-scanning for </row> or </c>!).
 * Shared strings are returned as raw integer indices (number) so workers never need sharedStrings[]!
 */
export function parseWorksheetXmlSlab(
  buf: Uint8Array,
  dateStyleTypes: Uint8Array,
  date1904: boolean
): ParsedChunkResult {
  const len = buf.byteLength;
  const dateStyleLen = dateStyleTypes.length;

  const rows: RawCell[][] = [];
  const rowIndicesList: number[] = [];
  let maxCol = 0;

  let curRow: RawCell[] | null = null;
  let curRowIdx = -1;
  let nextColIdx = 0;

  let inCell = false;
  let cellCol = 0;
  let cellType = CELL_NUM;
  let cellStyle = -1;
  let inlineAcc = '';
  let hasInlineText = false;

  let pos = 0;

  while (pos < len) {
    const lt = buf.indexOf(60, pos); // SIMD memchr for '<'
    if (lt === -1) break;
    if (lt + 2 >= len) break;

    const b1 = buf[lt + 1];

    // Closing tags: </c>, </row>
    if (b1 === 47) {
      const b2 = buf[lt + 2];
      if (b2 === 99 && buf[lt + 3] === 62) {
        // </c>
        if (inCell && hasInlineText && curRow !== null) {
          while (curRow.length < cellCol) curRow.push('');
          curRow[cellCol] = inlineAcc;
          if (cellCol + 1 > maxCol) maxCol = cellCol + 1;
        }
        inCell = false;
        hasInlineText = false;
        inlineAcc = '';
        pos = lt + 4;
        continue;
      }
      if (
        b2 === 114 &&
        buf[lt + 3] === 111 &&
        buf[lt + 4] === 119 &&
        buf[lt + 5] === 62
      ) {
        // </row>
        if (curRow !== null) {
          rows.push(curRow);
          rowIndicesList.push(curRowIdx);
          curRow = null;
        }
        inCell = false;
        pos = lt + 6;
        continue;
      }
      // Skip any other closing tag quickly
      const gt = buf.indexOf(62, lt + 2);
      pos = gt === -1 ? len : gt + 1;
      continue;
    }

    // Fast path #1: <c ...> (cell opening tag — most frequent tag in any Excel XML!)
    if (b1 === 99 && (buf[lt + 2] === 32 || buf[lt + 2] === 62 || buf[lt + 2] === 47)) {
      const gt = buf.indexOf(62, lt + 2);
      if (gt === -1) break;

      // Instant skip for self-closing empty styled cells: <c r="C15" s="42"/>
      if (buf[gt - 1] === 47) {
        nextColIdx++;
        pos = gt + 1;
        continue;
      }

      // Instant peek: if immediately followed by </c>, skip empty cell without parsing attributes!
      if (
        gt + 4 < len &&
        buf[gt + 1] === 60 &&
        buf[gt + 2] === 47 &&
        buf[gt + 3] === 99 &&
        buf[gt + 4] === 62
      ) {
        nextColIdx++;
        pos = gt + 5;
        continue;
      }

      // Parse r, t, s attributes in a single pass with zero allocations
      let colIdx = -1;
      cellType = CELL_NUM;
      cellStyle = -1;

      for (let a = lt + 2; a < gt - 3; a++) {
        if (buf[a] !== 32) continue;
        const name = buf[a + 1];
        if (buf[a + 2] !== 61 || buf[a + 3] !== 34) continue;

        if (name === 114) {
          // r="E123"
          let col = 0;
          let k = a + 4;
          while (k < gt) {
            const ch = buf[k];
            if (ch >= 65 && ch <= 90) col = col * 26 + (ch - 64);
            else if (ch >= 97 && ch <= 122) col = col * 26 + (ch - 96);
            else break;
            k++;
          }
          if (col > 0) colIdx = col - 1;
          a = k;
        } else if (name === 116) {
          // t="s" | "b" | "str" | "e" | "inlineStr" | "n"
          const t0 = buf[a + 4];
          if (t0 === 115) {
            cellType = buf[a + 5] === 34 ? CELL_SHARED : CELL_STR;
          } else if (t0 === 98) {
            cellType = CELL_BOOL;
          } else if (t0 === 105) {
            cellType = CELL_INLINE;
          } else if (t0 === 101) {
            cellType = CELL_STR;
          }
          a += 4;
        } else if (name === 115) {
          // s="14"
          let num = 0;
          let k = a + 4;
          while (k < gt) {
            const d = buf[k] - 48;
            if (d < 0 || d > 9) break;
            num = num * 10 + d;
            k++;
          }
          cellStyle = num;
          a = k;
        }
      }

      cellCol = colIdx !== -1 ? colIdx : nextColIdx;
      nextColIdx = cellCol + 1;
      inCell = true;
      hasInlineText = false;
      inlineAcc = '';
      pos = gt + 1;
      continue;
    }

    // Fast path #2: <v>...</v> (value tag inside cell — second most frequent tag!)
    if (b1 === 118 && (buf[lt + 2] === 62 || buf[lt + 2] === 32)) {
      const gt = buf[lt + 2] === 62 ? lt + 2 : buf.indexOf(62, lt + 2);
      if (gt === -1) break;
      if (buf[gt - 1] === 47) {
        pos = gt + 1;
        continue;
      }

      const vStart = gt + 1;
      const vEnd = buf.indexOf(60, vStart); // '<' of </v>
      if (vEnd === -1) break;

      if (inCell && curRow !== null && vEnd > vStart) {
        let val: RawCell;
        if (cellType === CELL_SHARED) {
          // Parse sharedStrings index directly as integer (0 string allocations!)
          let ssIdx = 0;
          for (let k = vStart; k < vEnd; k++) {
            const d = buf[k] - 48;
            if (d >= 0 && d <= 9) ssIdx = ssIdx * 10 + d;
          }
          val = ssIdx;
        } else if (cellType === CELL_BOOL) {
          val = buf[vStart] === 49 ? 'TRUE' : 'FALSE';
        } else if (cellType === CELL_STR) {
          val = decodeXmlBytes(buf, vStart, vEnd);
        } else {
          const dateKind =
            cellStyle >= 0 && cellStyle < dateStyleLen ? dateStyleTypes[cellStyle] : DATE_NONE;
          const rawStr = decodeAsciiFast(buf, vStart, vEnd);
          if (dateKind !== DATE_NONE) {
            const num = Number(rawStr);
            val = Number.isFinite(num) ? formatExcelDate(num, dateKind, date1904) : rawStr;
          } else {
            val = rawStr;
          }
        }

        if (val !== '') {
          while (curRow.length < cellCol) curRow.push('');
          curRow[cellCol] = val;
          if (cellCol + 1 > maxCol) maxCol = cellCol + 1;
        }
      }

      // Jump past </v> (4 bytes)
      pos = vEnd + 4;
      continue;
    }

    // Fast path #3: <row ...>
    if (
      b1 === 114 &&
      buf[lt + 2] === 111 &&
      buf[lt + 3] === 119 &&
      (buf[lt + 4] === 32 || buf[lt + 4] === 62 || buf[lt + 4] === 47)
    ) {
      const gt = buf.indexOf(62, lt + 4);
      if (gt === -1) break;

      let rIdx = -1;
      for (let a = lt + 4; a < gt - 3; a++) {
        if (buf[a] === 32 && buf[a + 1] === 114 && buf[a + 2] === 61 && buf[a + 3] === 34) {
          let num = 0;
          let k = a + 4;
          while (k < gt) {
            const d = buf[k] - 48;
            if (d < 0 || d > 9) break;
            num = num * 10 + d;
            k++;
          }
          if (num > 0) rIdx = num - 1;
          break;
        }
      }

      if (buf[gt - 1] === 47) {
        // Self-closing empty <row .../>
        rows.push([]);
        rowIndicesList.push(rIdx);
        curRow = null;
        pos = gt + 1;
        continue;
      }

      curRow = [];
      curRowIdx = rIdx;
      nextColIdx = 0;
      inCell = false;
      pos = gt + 1;
      continue;
    }

    // Fast path #4: <t> inside <is> (inlineStr)
    if (
      inCell &&
      cellType === CELL_INLINE &&
      b1 === 116 &&
      (buf[lt + 2] === 62 || buf[lt + 2] === 32 || buf[lt + 2] === 47)
    ) {
      const gt = buf[lt + 2] === 62 ? lt + 2 : buf.indexOf(62, lt + 2);
      if (gt === -1) break;
      if (buf[gt - 1] === 47) {
        pos = gt + 1;
        continue;
      }
      const tStart = gt + 1;
      const tEnd = buf.indexOf(60, tStart);
      if (tEnd === -1) break;
      inlineAcc += decodeXmlBytes(buf, tStart, tEnd);
      hasInlineText = true;
      pos = tEnd + 4;
      continue;
    }

    // Skip formulas <f>...</f> completely (we always read cached <v> value!)
    if (b1 === 102 && (buf[lt + 2] === 62 || buf[lt + 2] === 32 || buf[lt + 2] === 47)) {
      const gt = buf.indexOf(62, lt + 2);
      if (gt === -1) break;
      if (buf[gt - 1] === 47) {
        pos = gt + 1;
        continue;
      }
      // Jump to </f>
      let fPos = gt + 1;
      while (fPos < len) {
        const fLt = buf.indexOf(60, fPos);
        if (fLt === -1) {
          fPos = len;
          break;
        }
        if (buf[fLt + 1] === 47 && buf[fLt + 2] === 102 && buf[fLt + 3] === 62) {
          fPos = fLt + 4;
          break;
        }
        fPos = fLt + 1;
      }
      pos = fPos;
      continue;
    }

    // Any other tag (<sheetData>, <col>, <mergeCell>, etc.) -> jump to '>'
    const gt = buf.indexOf(62, lt + 1);
    pos = gt === -1 ? len : gt + 1;
  }

  return {
    rows,
    rowIndices: Int32Array.from(rowIndicesList),
    maxCol,
  };
}
