import type { NormalizedRange, SelectionRange } from '../types/sheet';

/**
 * Convert 0-based column index to Excel column letter (0 -> A, 25 -> Z, 26 -> AA)
 */
export function colIndexToLetter(index: number): string {
  let result = '';
  let n = index + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

/**
 * Convert Excel column letters to 0-based column index (A -> 0, Z -> 25, AA -> 26)
 */
export function colLetterToIndex(letters: string): number {
  let index = 0;
  for (let i = 0; i < letters.length; i++) {
    const code = letters.charCodeAt(i);
    if (code >= 65 && code <= 90) {
      index = index * 26 + (code - 64);
    } else if (code >= 97 && code <= 122) {
      index = index * 26 + (code - 96);
    } else {
      break;
    }
  }
  return index - 1;
}

/**
 * Format 0-based coordinates into Excel cell reference (e.g. A1, D42)
 */
export function formatCellAddress(row: number, col: number): string {
  return `${colIndexToLetter(col)}${row + 1}`;
}

/**
 * Normalize selection range so min <= max
 */
export function normalizeRange(range: SelectionRange): NormalizedRange {
  return {
    minRow: Math.min(range.startRow, range.endRow),
    maxRow: Math.max(range.startRow, range.endRow),
    minCol: Math.min(range.startCol, range.endCol),
    maxCol: Math.max(range.startCol, range.endCol),
  };
}

/**
 * Format selection range as Excel address string (e.g. "A1" or "B2:F45")
 */
export function formatRangeAddress(range: SelectionRange): string {
  const norm = normalizeRange(range);
  if (norm.minRow === norm.maxRow && norm.minCol === norm.maxCol) {
    return formatCellAddress(norm.minRow, norm.minCol);
  }
  return `${formatCellAddress(norm.minRow, norm.minCol)}:${formatCellAddress(norm.maxRow, norm.maxCol)}`;
}

/**
 * Escape a single cell value for Excel-compatible TSV paste.
 * Excel parses tab-delimited values cleanly; cells containing tabs, newlines, or quotes
 * must be wrapped in double quotes with internal quotes doubled.
 */
export function escapeTsvCell(val: string | undefined): string {
  if (!val) return '';
  if (
    val.indexOf('\t') !== -1 ||
    val.indexOf('\n') !== -1 ||
    val.indexOf('\r') !== -1 ||
    val.indexOf('"') !== -1
  ) {
    return `"${val.replace(/"/g, '""')}"`;
  }
  return val;
}

/**
 * Escape a single cell value for CSV export.
 */
export function escapeCsvCell(val: string | undefined): string {
  if (!val) return '';
  if (
    val.indexOf(',') !== -1 ||
    val.indexOf('\n') !== -1 ||
    val.indexOf('\r') !== -1 ||
    val.indexOf('"') !== -1
  ) {
    return `"${val.replace(/"/g, '""')}"`;
  }
  return val;
}

/**
 * Format human-readable file size
 */
export function formatBytes(bytes: number): string {
  if (bytes === 0) return '0 B';
  const units = ['B', 'KB', 'MB', 'GB'];
  const i = Math.min(Math.floor(Math.log(bytes) / Math.log(1024)), units.length - 1);
  const val = bytes / Math.pow(1024, i);
  return `${val >= 100 ? val.toFixed(0) : val.toFixed(1)} ${units[i]}`;
}

/**
 * Format duration nicely (ms or seconds)
 */
export function formatDuration(ms: number): string {
  if (ms < 1000) return `${Math.round(ms)} ms`;
  return `${(ms / 1000).toFixed(2)} s`;
}

/**
 * Format number with commas for UI stats
 */
export function formatNumber(n: number): string {
  if (!Number.isFinite(n)) return '0';
  return new Intl.NumberFormat('en-US', { maximumFractionDigits: 4 }).format(n);
}
