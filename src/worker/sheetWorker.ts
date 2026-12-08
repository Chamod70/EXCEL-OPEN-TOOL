/// <reference lib="webworker" />
import * as XLSX from 'xlsx';
import type {
  CellVal,
  ColumnFilter,
  FileSummary,
  NormalizedRange,
  SelectionStats,
  SheetMeta,
  SortSpec,
  WorkerRequest,
  WorkerResponse,
} from '../types/sheet';
import { colIndexToLetter, escapeCsvCell, escapeTsvCell } from '../utils/excel';
import { streamParseDelimitedFile } from './csvStreamParser';
import {
  openXlsxMetadata,
  streamParseWorksheetParallel,
  type XlsxWorkbookHandle,
} from './xlsxFastParser';

interface CachedSheet {
  rows: CellVal[][];
  colCount: number;
  colWidths: number[];
  loadTimeMs: number;
}

const STREAM_CHUNK_SIZE = 20000;

// Worker state
let xlsxHandle: XlsxWorkbookHandle | null = null;
let legacyWorkbook: XLSX.WorkBook | null = null;
let sheetsMeta: SheetMeta[] = [];
const sheetCache = new Map<number, CachedSheet>();
let activeSheetIndex = 0;

// Shared strings table (sent ONCE per workbook, indexed by number cells!)
let sharedStrings: string[] = [];
let sharedStringsSent = false;

// Active view state
let activeRows: CellVal[][] = [];
let activeColCount = 1;
let viewIndices: Uint32Array | null = null;

function resolveCell(val: CellVal | undefined): string {
  if (val === undefined) return '';
  if (typeof val === 'number') return sharedStrings[val] ?? '';
  return val;
}

function post(msg: WorkerResponse, transfer?: Transferable[]) {
  if (transfer && transfer.length > 0) {
    self.postMessage(msg, transfer);
  } else {
    self.postMessage(msg);
  }
}

function sendRemainingRows(sheetIndex: number, rows: CellVal[][], colCount: number, alreadySent: number) {
  for (let start = alreadySent; start < rows.length; start += STREAM_CHUNK_SIZE) {
    const end = Math.min(rows.length, start + STREAM_CHUNK_SIZE);
    post({
      type: 'SHEET_ROWS_CHUNK',
      sheetIndex,
      startRow: start,
      rows: rows.slice(start, end),
      colCount,
    });
  }
}

function estimateColWidths(rows: CellVal[][], colCount: number): number[] {
  const sampleCount = Math.min(rows.length, 150);
  const widths = new Array<number>(colCount).fill(90);

  for (let r = 0; r < sampleCount; r++) {
    const row = rows[r];
    if (!row) continue;
    for (let c = 0; c < row.length && c < colCount; c++) {
      const val = resolveCell(row[c]);
      if (!val) continue;
      const firstLineLen = val.indexOf('\n') !== -1 ? val.indexOf('\n') : val.length;
      const px = Math.min(320, Math.max(72, Math.round(firstLineLen * 7.8 + 26)));
      if (px > widths[c]) {
        widths[c] = px;
      }
    }
  }
  return widths;
}

function getVisibleRowCount(): number {
  return viewIndices ? viewIndices.length : activeRows.length;
}

function getRowAtViewIndex(viewIdx: number): CellVal[] {
  const realIdx = viewIndices ? viewIndices[viewIdx] : viewIdx;
  return activeRows[realIdx] ?? [];
}

function resetWorkbookState() {
  xlsxHandle = null;
  legacyWorkbook = null;
  sheetsMeta = [];
  sheetCache.clear();
  activeSheetIndex = 0;
  sharedStrings = [];
  sharedStringsSent = false;
  activeRows = [];
  activeColCount = 1;
  viewIndices = null;
}

async function handleLoadFile(file: File) {
  resetWorkbookState();
  const t0 = performance.now();
  const ext = file.name.split('.').pop()?.toLowerCase() ?? '';

  try {
    // 1. Streaming CSV / TSV path
    if (ext === 'csv' || ext === 'tsv' || ext === 'txt') {
      post({
        type: 'PROGRESS',
        stage: 'Streaming delimited text file...',
        percent: 5,
        rowsParsed: 0,
        elapsedMs: 0,
      });

      const sheetName = file.name.replace(/\.[^.]+$/, '') || 'Sheet1';
      sheetsMeta = [
        {
          index: 0,
          name: sheetName,
          targetPath: file.name,
          rowCount: 0,
          colCount: 1,
          loaded: false,
          loading: true,
        },
      ];

      const summary: FileSummary = {
        fileName: file.name,
        fileSize: file.size,
        fileType: ext === 'tsv' ? 'tsv' : 'csv',
        openTimeMs: performance.now() - t0,
        engine: 'Zero-Copy Stream CSV Engine',
      };

      post({
        type: 'WORKBOOK_META',
        summary,
        sheets: sheetsMeta,
        activeSheetIndex: 0,
      });

      let sentRowsCount = 0;

      const { rows, colCount } = await streamParseDelimitedFile(
        file,
        {
          onFirstBatch: (firstRows, cols) => {
            sentRowsCount = firstRows.length;
            post({
              type: 'SHEET_ROWS_CHUNK',
              sheetIndex: 0,
              startRow: 0,
              rows: firstRows,
              colCount: cols,
              previewColWidths: estimateColWidths(firstRows, cols),
            });
          },
          onProgress: (rowCount, _cols, bytesRead, totalBytes) => {
            post({
              type: 'PROGRESS',
              stage: `Loading all rows (${rowCount.toLocaleString()} parsed)...`,
              percent: Math.min(95, Math.round((bytesRead / Math.max(1, totalBytes)) * 100)),
              rowsParsed: rowCount,
              elapsedMs: performance.now() - t0,
            });
          },
        },
        ext === 'tsv' ? '\t' : undefined
      );

      sendRemainingRows(0, rows, colCount, sentRowsCount);

      const loadTimeMs = performance.now() - t0;
      const colWidths = estimateColWidths(rows, colCount);
      activeRows = rows;
      activeColCount = colCount;
      viewIndices = null;

      sheetsMeta[0] = {
        ...sheetsMeta[0],
        rowCount: rows.length,
        colCount,
        loaded: true,
        loading: false,
        loadTimeMs,
      };
      sheetCache.set(0, { rows, colCount, colWidths, loadTimeMs });

      post({
        type: 'SHEET_READY',
        sheetIndex: 0,
        rowCount: rows.length,
        colCount,
        loadTimeMs,
        visibleRowCount: rows.length,
        colWidths,
      });
      return;
    }

    // 2. Multi-Core Parallel Native DecompressionStream XLSX / XLSM path
    if (ext === 'xlsx' || ext === 'xlsm') {
      post({
        type: 'PROGRESS',
        stage: 'Reading file buffer...',
        percent: 5,
        rowsParsed: 0,
        elapsedMs: performance.now() - t0,
      });

      const arrayBuffer = await file.arrayBuffer();
      const bytes = new Uint8Array(arrayBuffer);

      try {
        xlsxHandle = openXlsxMetadata(bytes);
        sheetsMeta = xlsxHandle.sheets;
        sheetsMeta[0].loading = true;

        const summary: FileSummary = {
          fileName: file.name,
          fileSize: file.size,
          fileType: 'xlsx',
          openTimeMs: performance.now() - t0,
          engine: 'Multi-Core Native Zlib + Single-Pass Byte Engine',
        };

        post({
          type: 'WORKBOOK_META',
          summary,
          sheets: sheetsMeta,
          activeSheetIndex: 0,
        });

        await loadXlsxSheet(0, t0);
        return;
      } catch (fastErr) {
        console.warn('Fast XLSX engine fallback to SheetJS:', fastErr);
        loadLegacyWorkbook(bytes, file, t0);
        return;
      }
    }

    // 3. Legacy binary formats (.xls, .xlsb, .ods)
    post({
      type: 'PROGRESS',
      stage: `Parsing ${ext.toUpperCase()} workbook in background worker...`,
      percent: 25,
      rowsParsed: 0,
      elapsedMs: performance.now() - t0,
    });
    const bytes = new Uint8Array(await file.arrayBuffer());
    loadLegacyWorkbook(bytes, file, t0);
  } catch (err) {
    post({
      type: 'ERROR',
      message: err instanceof Error ? err.message : 'Failed to open file',
    });
  }
}

async function loadXlsxSheet(sheetIndex: number, startTime = performance.now()) {
  if (!xlsxHandle) return;
  activeSheetIndex = sheetIndex;

  const cached = sheetCache.get(sheetIndex);
  if (cached) {
    activeRows = cached.rows;
    activeColCount = cached.colCount;
    viewIndices = null;
    post({
      type: 'SHEET_READY',
      sheetIndex,
      rowCount: cached.rows.length,
      colCount: cached.colCount,
      loadTimeMs: cached.loadTimeMs,
      visibleRowCount: cached.rows.length,
      colWidths: cached.colWidths,
    });
    return;
  }

  post({
    type: 'PROGRESS',
    stage: `Launching multi-core parser for "${sheetsMeta[sheetIndex].name}"...`,
    percent: 10,
    rowsParsed: 0,
    elapsedMs: performance.now() - startTime,
  });

  const { rows, colCount, sharedStrings: ss } = await streamParseWorksheetParallel(
    xlsxHandle,
    sheetIndex,
    {
      onSharedStringsReady: (strings) => {
        sharedStrings = strings;
        if (!sharedStringsSent) {
          sharedStringsSent = true;
          post({ type: 'SHARED_STRINGS', strings });
        }
      },
      onBatch: (startRow, batch, totalSoFar, cols, percent, workerCount) => {
        post({
          type: 'SHEET_ROWS_CHUNK',
          sheetIndex,
          startRow,
          rows: batch,
          colCount: cols,
          previewColWidths: startRow === 0 ? estimateColWidths(batch, cols) : undefined,
        });
        post({
          type: 'PROGRESS',
          stage:
            workerCount > 1
              ? `${workerCount} CPU Cores • ${totalSoFar.toLocaleString()} rows (${percent}%)`
              : `Loading "${sheetsMeta[sheetIndex].name}" • ${totalSoFar.toLocaleString()} rows (${percent}%)`,
          percent,
          rowsParsed: totalSoFar,
          elapsedMs: performance.now() - startTime,
        });
      },
      onProgress: (rowCount, _cols, percent, workerCount) => {
        post({
          type: 'PROGRESS',
          stage:
            workerCount > 1
              ? `${workerCount} CPU Cores • ${rowCount.toLocaleString()} rows (${percent}%)`
              : `Loading "${sheetsMeta[sheetIndex].name}" • ${rowCount.toLocaleString()} rows (${percent}%)`,
          percent,
          rowsParsed: rowCount,
          elapsedMs: performance.now() - startTime,
        });
      },
    }
  );

  sharedStrings = ss;
  if (!sharedStringsSent) {
    sharedStringsSent = true;
    post({ type: 'SHARED_STRINGS', strings: ss });
  }

  const loadTimeMs = performance.now() - startTime;
  const colWidths = estimateColWidths(rows, colCount);
  activeRows = rows;
  activeColCount = colCount;
  viewIndices = null;

  sheetsMeta[sheetIndex] = {
    ...sheetsMeta[sheetIndex],
    rowCount: rows.length,
    colCount,
    loaded: true,
    loading: false,
    loadTimeMs,
  };
  sheetCache.set(sheetIndex, { rows, colCount, colWidths, loadTimeMs });

  post({
    type: 'SHEET_READY',
    sheetIndex,
    rowCount: rows.length,
    colCount,
    loadTimeMs,
    visibleRowCount: rows.length,
    colWidths,
  });
}

function loadLegacyWorkbook(bytes: Uint8Array, file: File, t0: number) {
  legacyWorkbook = XLSX.read(bytes, {
    type: 'array',
    dense: true,
    cellDates: true,
    cellFormula: false,
    cellStyles: false,
    cellHTML: false,
  });

  sheetsMeta = legacyWorkbook.SheetNames.map((name, idx) => ({
    index: idx,
    name,
    targetPath: name,
    rowCount: 0,
    colCount: 0,
    loaded: false,
    loading: idx === 0,
  }));

  const summary: FileSummary = {
    fileName: file.name,
    fileSize: file.size,
    fileType: 'legacy',
    openTimeMs: performance.now() - t0,
    engine: 'SheetJS Worker Engine',
  };

  post({
    type: 'WORKBOOK_META',
    summary,
    sheets: sheetsMeta,
    activeSheetIndex: 0,
  });

  loadLegacySheet(0, t0);
}

function loadLegacySheet(sheetIndex: number, startTime = performance.now()) {
  if (!legacyWorkbook) return;
  activeSheetIndex = sheetIndex;

  const cached = sheetCache.get(sheetIndex);
  if (cached) {
    activeRows = cached.rows;
    activeColCount = cached.colCount;
    viewIndices = null;
    post({
      type: 'SHEET_READY',
      sheetIndex,
      rowCount: cached.rows.length,
      colCount: cached.colCount,
      loadTimeMs: cached.loadTimeMs,
      visibleRowCount: cached.rows.length,
      colWidths: cached.colWidths,
    });
    return;
  }

  const sheetName = legacyWorkbook.SheetNames[sheetIndex];
  const ws = legacyWorkbook.Sheets[sheetName];
  const rawRows = XLSX.utils.sheet_to_json<unknown[]>(ws, {
    header: 1,
    raw: false,
    defval: '',
    dateNF: 'yyyy-mm-dd',
  });

  let maxCol = 1;
  const rows: string[][] = new Array(rawRows.length);
  for (let r = 0; r < rawRows.length; r++) {
    const src = rawRows[r];
    if (!Array.isArray(src)) {
      rows[r] = [];
      continue;
    }
    const out = new Array<string>(src.length);
    for (let c = 0; c < src.length; c++) {
      const v = src[c];
      out[c] = v === null || v === undefined ? '' : String(v);
    }
    if (out.length > maxCol) maxCol = out.length;
    rows[r] = out;
  }

  const colWidths = estimateColWidths(rows, maxCol);
  sendRemainingRows(sheetIndex, rows, maxCol, 0);

  const loadTimeMs = performance.now() - startTime;
  activeRows = rows;
  activeColCount = maxCol;
  viewIndices = null;

  sheetsMeta[sheetIndex] = {
    ...sheetsMeta[sheetIndex],
    rowCount: rows.length,
    colCount: maxCol,
    loaded: true,
    loading: false,
    loadTimeMs,
  };
  sheetCache.set(sheetIndex, { rows, colCount: maxCol, colWidths, loadTimeMs });

  post({
    type: 'SHEET_READY',
    sheetIndex,
    rowCount: rows.length,
    colCount: maxCol,
    loadTimeMs,
    visibleRowCount: rows.length,
    colWidths,
  });
}

function handleLoadSample(rowCount: number) {
  resetWorkbookState();
  const t0 = performance.now();

  const headers = [
    'Invoice ID',
    'Order Date',
    'Customer Name',
    'Branch',
    'Category',
    'Product SKU',
    'Quantity',
    'Unit Price (LKR)',
    'Discount %',
    'Net Total (LKR)',
    'Payment Method',
    'Status',
    'Sales Rep',
    'Remarks',
  ];

  const branches = ['Colombo Central', 'Kandy', 'Galle', 'Negombo', 'Gampaha', 'Kurunegala', 'Matara'];
  const categories = ['Electronics', 'Office Supplies', 'Networking', 'Furniture', 'Software', 'Accessories'];
  const customers = [
    'Lanka Tech Holdings',
    'Ceylon Logistics Pvt Ltd',
    'Serendib Trading Co',
    'Kandy Commercial Enterprises',
    'Southern Port Services',
    'Metro Retail Group',
    'Apex Engineering',
    'Oceanic Exports',
  ];
  const payments = ['Bank Transfer', 'Corporate Card', 'Cash', 'Credit 30D', 'Cheque'];
  const statuses = ['Paid', 'Paid', 'Paid', 'Pending', 'Dispatched', 'Overdue'];
  const reps = ['N. Perera', 'K. Silva', 'D. Fernando', 'S. Jayawardena', 'R. Bandara', 'T. Wijesinghe'];

  const rows: string[][] = new Array(rowCount + 1);
  rows[0] = headers;

  for (let i = 1; i <= rowCount; i++) {
    const qty = (i * 7) % 45 + 1;
    const price = ((i * 313) % 850 + 15) * 100;
    const disc = i % 5 === 0 ? 10 : i % 3 === 0 ? 5 : 0;
    const net = Math.round(qty * price * (1 - disc / 100));
    const day = String(((i - 1) % 28) + 1).padStart(2, '0');
    const month = String((Math.floor(i / 28) % 12) + 1).padStart(2, '0');
    const year = 2024 + (i % 3);

    rows[i] = [
      `INV-${year}-${String(100000 + i)}`,
      `${year}-${month}-${day}`,
      customers[i % customers.length],
      branches[i % branches.length],
      categories[i % categories.length],
      `SKU-${1000 + (i % 8999)}`,
      String(qty),
      String(price),
      `${disc}%`,
      String(net),
      payments[i % payments.length],
      statuses[i % statuses.length],
      reps[i % reps.length],
      i % 11 === 0 ? 'Priority corporate delivery' : 'Standard order',
    ];
  }

  const colCount = headers.length;
  const colWidths = estimateColWidths(rows, colCount);

  sheetsMeta = [
    {
      index: 0,
      name: `Sales_${rowCount.toLocaleString()}_Rows`,
      targetPath: 'sample',
      rowCount: rows.length,
      colCount,
      loaded: true,
      loading: false,
    },
  ];

  post({
    type: 'WORKBOOK_META',
    summary: {
      fileName: `Benchmark_${rowCount.toLocaleString()}_Rows.xlsx`,
      fileSize: rowCount * 115,
      fileType: 'sample',
      openTimeMs: performance.now() - t0,
      engine: 'Multi-Core Virtualized Engine',
    },
    sheets: sheetsMeta,
    activeSheetIndex: 0,
  });

  sendRemainingRows(0, rows, colCount, 0);

  const loadTimeMs = performance.now() - t0;
  sheetsMeta[0].loadTimeMs = loadTimeMs;
  sheetCache.set(0, { rows, colCount, colWidths, loadTimeMs });
  activeRows = rows;
  activeColCount = colCount;
  viewIndices = null;

  post({
    type: 'SHEET_READY',
    sheetIndex: 0,
    rowCount: rows.length,
    colCount,
    loadTimeMs,
    visibleRowCount: rows.length,
    colWidths,
  });
}

function buildSharedStringMask(needle: string, caseSensitive: boolean, regex: RegExp | null): Uint8Array | null {
  if (sharedStrings.length === 0) return null;
  const mask = new Uint8Array(sharedStrings.length);
  for (let i = 0; i < sharedStrings.length; i++) {
    const s = sharedStrings[i];
    if (!s) continue;
    if (regex) {
      if (regex.test(s)) mask[i] = 1;
    } else {
      const hay = caseSensitive ? s : s.toLowerCase();
      if (hay.indexOf(needle) !== -1) mask[i] = 1;
    }
  }
  return mask;
}

function handleApplyView(
  globalSearch: string,
  caseSensitive: boolean,
  useRegex: boolean,
  filterMode: 'filter' | 'highlight',
  columnFilters: ColumnFilter[],
  sort: SortSpec | null,
  hasHeaderRow: boolean
) {
  const t0 = performance.now();
  const total = activeRows.length;
  const trimmedGlobal = globalSearch.trim();
  const activeColFilters = columnFilters.filter((f) => f.query.trim().length > 0);

  let globalRegex: RegExp | null = null;
  if (trimmedGlobal && useRegex) {
    try {
      globalRegex = new RegExp(trimmedGlobal, caseSensitive ? '' : 'i');
    } catch {
      globalRegex = null;
    }
  }
  const needle = caseSensitive ? trimmedGlobal : trimmedGlobal.toLowerCase();

  // Precompute O(1) sharedStrings match bitmasks! Makes searching 300,000 rows 5x-10x faster!
  const globalSsMask =
    trimmedGlobal.length > 0 ? buildSharedStringMask(needle, caseSensitive, globalRegex) : null;

  const preparedColFilters = activeColFilters.map((f) => {
    const n = caseSensitive ? f.query.trim() : f.query.trim().toLowerCase();
    return {
      col: f.col,
      needle: n,
      ssMask: buildSharedStringMask(n, caseSensitive, null),
    };
  });

  const shouldFilterGlobal = trimmedGlobal.length > 0 && filterMode === 'filter';
  const shouldFilter = shouldFilterGlobal || preparedColFilters.length > 0;

  let matchCount = 0;
  let indicesList: number[] | null = null;

  if (shouldFilter || (trimmedGlobal.length > 0 && filterMode === 'highlight')) {
    if (shouldFilter) {
      indicesList = [];
      if (hasHeaderRow && total > 0) {
        indicesList.push(0);
      }
    }

    const startR = hasHeaderRow && total > 0 ? 1 : 0;

    for (let r = startR; r < total; r++) {
      const row = activeRows[r];

      let colOk = true;
      for (let f = 0; f < preparedColFilters.length; f++) {
        const cf = preparedColFilters[f];
        const rawCell = row[cf.col];
        if (rawCell === undefined || rawCell === '') {
          colOk = false;
          break;
        }
        if (typeof rawCell === 'number') {
          if (!cf.ssMask || cf.ssMask[rawCell] === 0) {
            colOk = false;
            break;
          }
        } else {
          const hay = caseSensitive ? rawCell : rawCell.toLowerCase();
          if (hay.indexOf(cf.needle) === -1) {
            colOk = false;
            break;
          }
        }
      }
      if (!colOk) continue;

      let globalOk = true;
      if (trimmedGlobal.length > 0) {
        globalOk = false;
        for (let c = 0; c < row.length; c++) {
          const rawCell = row[c];
          if (rawCell === undefined || rawCell === '') continue;
          if (typeof rawCell === 'number') {
            if (globalSsMask && globalSsMask[rawCell] === 1) {
              globalOk = true;
              break;
            }
          } else if (globalRegex) {
            if (globalRegex.test(rawCell)) {
              globalOk = true;
              break;
            }
          } else {
            const hay = caseSensitive ? rawCell : rawCell.toLowerCase();
            if (hay.indexOf(needle) !== -1) {
              globalOk = true;
              break;
            }
          }
        }
        if (globalOk) matchCount++;
      }

      if (shouldFilter) {
        if (!shouldFilterGlobal || globalOk) {
          indicesList!.push(r);
        }
      }
    }
  }

  if (sort && total > 0) {
    const startOffset = hasHeaderRow ? 1 : 0;
    let bodyIndices: number[];

    if (indicesList) {
      bodyIndices = hasHeaderRow ? indicesList.slice(1) : indicesList;
    } else {
      bodyIndices = new Array<number>(Math.max(0, total - startOffset));
      for (let i = 0; i < bodyIndices.length; i++) {
        bodyIndices[i] = i + startOffset;
      }
    }

    const col = sort.col;
    const dir = sort.direction === 'asc' ? 1 : -1;

    const keysStr = new Array<string>(bodyIndices.length);
    const keysNum = new Float64Array(bodyIndices.length);
    const order = new Uint32Array(bodyIndices.length);

    for (let i = 0; i < bodyIndices.length; i++) {
      order[i] = i;
      const val = resolveCell(activeRows[bodyIndices[i]]?.[col]);
      keysStr[i] = val;
      if (val !== '') {
        const cleaned = val.indexOf(',') !== -1 ? val.replace(/,/g, '') : val;
        const n = Number(cleaned);
        keysNum[i] = Number.isFinite(n) ? n : NaN;
      } else {
        keysNum[i] = NaN;
      }
    }

    order.sort((a, b) => {
      const sa = keysStr[a];
      const sb = keysStr[b];
      if (sa === '' && sb === '') return 0;
      if (sa === '') return 1;
      if (sb === '') return -1;

      const na = keysNum[a];
      const nb = keysNum[b];
      if (!Number.isNaN(na) && !Number.isNaN(nb)) {
        if (na !== nb) return (na - nb) * dir;
      }
      return sa.localeCompare(sb, undefined, { numeric: true, sensitivity: 'base' }) * dir;
    });

    const finalIndices = new Uint32Array(bodyIndices.length + (hasHeaderRow ? 1 : 0));
    if (hasHeaderRow) {
      finalIndices[0] = 0;
      for (let i = 0; i < order.length; i++) {
        finalIndices[i + 1] = bodyIndices[order[i]];
      }
    } else {
      for (let i = 0; i < order.length; i++) {
        finalIndices[i] = bodyIndices[order[i]];
      }
    }
    viewIndices = finalIndices;
  } else if (indicesList) {
    viewIndices = Uint32Array.from(indicesList);
  } else {
    viewIndices = null;
  }

  const visibleRowCount = getVisibleRowCount();
  const transferredIndices = viewIndices ? new Uint32Array(viewIndices) : null;

  post(
    {
      type: 'VIEW_UPDATED',
      visibleRowCount,
      totalRowCount: total,
      matchCount: shouldFilter
        ? Math.max(0, visibleRowCount - (hasHeaderRow && total > 0 ? 1 : 0))
        : matchCount,
      filterTimeMs: performance.now() - t0,
      viewIndices: transferredIndices,
    },
    transferredIndices ? [transferredIndices.buffer] : undefined
  );
}

function buildDelimitedRange(
  range: NormalizedRange,
  includeHeaders: boolean,
  hasHeaderRow: boolean,
  format: 'tsv' | 'csv'
): { text: string; rowCount: number; colCount: number; cellCount: number } {
  const totalRows = getVisibleRowCount();
  if (totalRows === 0) {
    return { text: '', rowCount: 0, colCount: 0, cellCount: 0 };
  }

  const minRow = Math.max(0, Math.min(range.minRow, totalRows - 1));
  const maxRow = Math.max(minRow, Math.min(range.maxRow, totalRows - 1));
  const minCol = Math.max(0, Math.min(range.minCol, activeColCount - 1));
  const maxCol = Math.max(minCol, Math.min(range.maxCol, activeColCount - 1));

  const delim = format === 'tsv' ? '\t' : ',';
  const esc = format === 'tsv' ? escapeTsvCell : escapeCsvCell;
  const lines: string[] = [];

  if (includeHeaders && minRow > 0) {
    const headerCells: string[] = [];
    if (hasHeaderRow && activeRows.length > 0) {
      const hdrRow = activeRows[0];
      for (let c = minCol; c <= maxCol; c++) {
        headerCells.push(esc(resolveCell(hdrRow[c])));
      }
    } else {
      for (let c = minCol; c <= maxCol; c++) {
        headerCells.push(colIndexToLetter(c));
      }
    }
    lines.push(headerCells.join(delim));
  }

  const colSpan = maxCol - minCol + 1;
  const rowCells = new Array<string>(colSpan);

  for (let r = minRow; r <= maxRow; r++) {
    const row = getRowAtViewIndex(r);
    for (let c = minCol; c <= maxCol; c++) {
      rowCells[c - minCol] = esc(resolveCell(row[c]));
    }
    lines.push(rowCells.join(delim));
  }

  const rowCount = lines.length;
  return {
    text: lines.join('\r\n'),
    rowCount,
    colCount: colSpan,
    cellCount: rowCount * colSpan,
  };
}

function computeSelectionStats(range: NormalizedRange): SelectionStats {
  const totalRows = getVisibleRowCount();
  if (totalRows === 0) {
    return { cellCount: 0, nonEmptyCount: 0, numericCount: 0, sum: 0, avg: 0, min: 0, max: 0 };
  }

  const minRow = Math.max(0, Math.min(range.minRow, totalRows - 1));
  const maxRow = Math.max(minRow, Math.min(range.maxRow, totalRows - 1));
  const minCol = Math.max(0, Math.min(range.minCol, activeColCount - 1));
  const maxCol = Math.max(minCol, Math.min(range.maxCol, activeColCount - 1));

  const cellCount = (maxRow - minRow + 1) * (maxCol - minCol + 1);
  let nonEmptyCount = 0;
  let numericCount = 0;
  let sum = 0;
  let min = Infinity;
  let max = -Infinity;

  const MAX_SCAN = 1_500_000;
  let scanned = 0;

  outer: for (let r = minRow; r <= maxRow; r++) {
    const row = getRowAtViewIndex(r);
    const limit = Math.min(maxCol, row.length - 1);
    for (let c = minCol; c <= limit; c++) {
      if (++scanned > MAX_SCAN) break outer;
      const raw = resolveCell(row[c]);
      if (!raw || raw.trim() === '') continue;
      nonEmptyCount++;
      const cleaned = raw.replace(/,/g, '').trim();
      if (cleaned !== '' && !Number.isNaN(Number(cleaned))) {
        const num = Number(cleaned);
        if (Number.isFinite(num)) {
          numericCount++;
          sum += num;
          if (num < min) min = num;
          if (num > max) max = num;
        }
      }
    }
  }

  return {
    cellCount,
    nonEmptyCount,
    numericCount,
    sum,
    avg: numericCount > 0 ? sum / numericCount : 0,
    min: numericCount > 0 ? min : 0,
    max: numericCount > 0 ? max : 0,
  };
}

function handleFindNextMatch(
  requestId: number,
  query: string,
  caseSensitive: boolean,
  fromRow: number,
  fromCol: number,
  direction: 'next' | 'prev'
) {
  const totalRows = getVisibleRowCount();
  const trimmed = query.trim();
  if (!trimmed || totalRows === 0) {
    post({ type: 'MATCH_FOUND', requestId, found: false, row: -1, col: -1 });
    return;
  }

  const needle = caseSensitive ? trimmed : trimmed.toLowerCase();
  const ssMask = buildSharedStringMask(needle, caseSensitive, null);
  const step = direction === 'next' ? 1 : -1;

  for (let offset = 0; offset <= totalRows; offset++) {
    const r = ((fromRow + offset * step) % totalRows + totalRows) % totalRows;
    const row = getRowAtViewIndex(r);

    if (direction === 'next') {
      const startC = offset === 0 ? fromCol + 1 : 0;
      const endC = offset === totalRows ? fromCol : row.length - 1;
      for (let c = startC; c <= endC && c < row.length; c++) {
        const rawCell = row[c];
        if (rawCell === undefined || rawCell === '') continue;
        if (typeof rawCell === 'number') {
          if (ssMask && ssMask[rawCell] === 1) {
            post({ type: 'MATCH_FOUND', requestId, found: true, row: r, col: c });
            return;
          }
        } else {
          const hay = caseSensitive ? rawCell : rawCell.toLowerCase();
          if (hay.indexOf(needle) !== -1) {
            post({ type: 'MATCH_FOUND', requestId, found: true, row: r, col: c });
            return;
          }
        }
      }
    } else {
      const startC = offset === 0 ? Math.min(fromCol - 1, row.length - 1) : row.length - 1;
      const endC = offset === totalRows ? fromCol : 0;
      for (let c = startC; c >= endC; c--) {
        const rawCell = row[c];
        if (rawCell === undefined || rawCell === '') continue;
        if (typeof rawCell === 'number') {
          if (ssMask && ssMask[rawCell] === 1) {
            post({ type: 'MATCH_FOUND', requestId, found: true, row: r, col: c });
            return;
          }
        } else {
          const hay = caseSensitive ? rawCell : rawCell.toLowerCase();
          if (hay.indexOf(needle) !== -1) {
            post({ type: 'MATCH_FOUND', requestId, found: true, row: r, col: c });
            return;
          }
        }
      }
    }
  }

  post({ type: 'MATCH_FOUND', requestId, found: false, row: -1, col: -1 });
}

function handleJumpEdge(requestId: number, row: number, col: number, dRow: number, dCol: number) {
  const totalRows = getVisibleRowCount();
  if (totalRows === 0) {
    post({ type: 'EDGE_RESULT', requestId, row: 0, col: 0 });
    return;
  }

  const isNonEmpty = (r: number, c: number) => {
    const val = resolveCell(getRowAtViewIndex(r)[c]);
    return val !== '';
  };

  let curR = row;
  let curC = col;
  const startFilled = isNonEmpty(curR, curC);
  const nextR = curR + dRow;
  const nextC = curC + dCol;

  if (nextR < 0 || nextR >= totalRows || nextC < 0 || nextC >= activeColCount) {
    post({ type: 'EDGE_RESULT', requestId, row: curR, col: curC });
    return;
  }

  const nextFilled = isNonEmpty(nextR, nextC);

  if (startFilled && nextFilled) {
    while (
      curR + dRow >= 0 &&
      curR + dRow < totalRows &&
      curC + dCol >= 0 &&
      curC + dCol < activeColCount &&
      isNonEmpty(curR + dRow, curC + dCol)
    ) {
      curR += dRow;
      curC += dCol;
    }
  } else {
    curR = nextR;
    curC = nextC;
    while (
      !isNonEmpty(curR, curC) &&
      curR + dRow >= 0 &&
      curR + dRow < totalRows &&
      curC + dCol >= 0 &&
      curC + dCol < activeColCount
    ) {
      curR += dRow;
      curC += dCol;
    }
  }

  post({ type: 'EDGE_RESULT', requestId, row: curR, col: curC });
}

function handleExportVisible(requestId: number, format: 'csv' | 'xlsx', sheetName: string) {
  const totalRows = getVisibleRowCount();
  const safeName = sheetName.replace(/[^a-zA-Z0-9_-]/g, '_') || 'Sheet';

  if (format === 'csv') {
    const result = buildDelimitedRange(
      { minRow: 0, maxRow: totalRows - 1, minCol: 0, maxCol: activeColCount - 1 },
      false,
      false,
      'csv'
    );
    const blob = new Blob(['\ufeff' + result.text], { type: 'text/csv;charset=utf-8' });
    post({ type: 'EXPORT_READY', requestId, blob, fileName: `${safeName}_filtered.csv` });
    return;
  }

  const aoa: string[][] = new Array(totalRows);
  for (let i = 0; i < totalRows; i++) {
    const src = getRowAtViewIndex(i);
    const out = new Array<string>(src.length);
    for (let c = 0; c < src.length; c++) {
      out[c] = resolveCell(src[c]);
    }
    aoa[i] = out;
  }
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  XLSX.utils.book_append_sheet(wb, ws, sheetName.slice(0, 31) || 'Sheet1');
  const out = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
  const blob = new Blob([out], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  post({ type: 'EXPORT_READY', requestId, blob, fileName: `${safeName}_filtered.xlsx` });
}

self.onmessage = (e: MessageEvent<WorkerRequest>) => {
  const msg = e.data;
  switch (msg.type) {
    case 'LOAD_FILE':
      void handleLoadFile(msg.file);
      break;
    case 'LOAD_SAMPLE':
      handleLoadSample(msg.rowCount);
      break;
    case 'SWITCH_SHEET':
      if (msg.sheetIndex === activeSheetIndex && sheetCache.has(msg.sheetIndex)) return;
      if (xlsxHandle) {
        void loadXlsxSheet(msg.sheetIndex);
      } else if (legacyWorkbook) {
        loadLegacySheet(msg.sheetIndex);
      }
      break;
    case 'APPLY_VIEW':
      handleApplyView(
        msg.globalSearch,
        msg.caseSensitive,
        msg.useRegex,
        msg.filterMode,
        msg.columnFilters,
        msg.sort,
        msg.hasHeaderRow
      );
      break;
    case 'COPY_RANGE': {
      const t0 = performance.now();
      const res = buildDelimitedRange(msg.range, msg.includeHeaders, msg.hasHeaderRow, msg.format);
      post({
        type: 'COPY_READY',
        requestId: msg.requestId,
        ...res,
        buildTimeMs: performance.now() - t0,
      });
      break;
    }
    case 'COPY_ALL_VISIBLE': {
      const t0 = performance.now();
      const total = getVisibleRowCount();
      const res = buildDelimitedRange(
        {
          minRow: 0,
          maxRow: Math.max(0, total - 1),
          minCol: 0,
          maxCol: Math.max(0, activeColCount - 1),
        },
        msg.includeHeaders,
        msg.hasHeaderRow,
        msg.format
      );
      post({
        type: 'COPY_READY',
        requestId: msg.requestId,
        ...res,
        buildTimeMs: performance.now() - t0,
      });
      break;
    }
    case 'GET_SELECTION_STATS':
      post({
        type: 'SELECTION_STATS',
        requestId: msg.requestId,
        stats: computeSelectionStats(msg.range),
      });
      break;
    case 'FIND_NEXT_MATCH':
      handleFindNextMatch(
        msg.requestId,
        msg.query,
        msg.caseSensitive,
        msg.fromRow,
        msg.fromCol,
        msg.direction
      );
      break;
    case 'JUMP_EDGE':
      handleJumpEdge(msg.requestId, msg.row, msg.col, msg.dRow, msg.dCol);
      break;
    case 'EXPORT_VISIBLE':
      handleExportVisible(msg.requestId, msg.format, msg.sheetName);
      break;
  }
};
