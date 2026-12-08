import type { SheetMeta } from '../types/sheet';
import type { ChunkJobRequest, ChunkJobResponse } from './chunkParseWorker';
import {
  DATE_NONE,
  DATE_ONLY,
  DATE_TIME,
  TIME_ONLY,
  decodeXmlBytes,
  decodeXmlEntities,
  findLastRowEnd,
  parseWorksheetXmlSlab,
  type RawCell,
} from './singlePassXml';
import {
  extractEntryText,
  parseZipDirectory,
  streamEntrySlabs,
  type ZipEntry,
} from './zipReader';

export interface XlsxWorkbookHandle {
  bytes: Uint8Array;
  entries: Map<string, ZipEntry>;
  sheets: SheetMeta[];
  sharedStrings: string[] | null;
  sharedStringsPromise: Promise<string[]> | null;
  dateStyleTypes: Uint8Array;
  date1904: boolean;
}

function classifyNumFmt(fmtCode: string): number {
  const cleaned = fmtCode
    .replace(/"[^"]*"/g, '')
    .replace(/\[[^\]]*\]/g, '')
    .replace(/\\./g, '')
    .toLowerCase();

  const hasDate = /[yd]/.test(cleaned) || /m{3,}/.test(cleaned);
  const hasTime = /[hs]/.test(cleaned) || cleaned.includes('am/pm');
  if (hasDate && hasTime) return DATE_TIME;
  if (hasDate) return DATE_ONLY;
  if (hasTime) return TIME_ONLY;
  return DATE_NONE;
}

const BUILTIN_DATE_FMTS: Record<number, number> = {
  14: DATE_ONLY,
  15: DATE_ONLY,
  16: DATE_ONLY,
  17: DATE_ONLY,
  18: TIME_ONLY,
  19: TIME_ONLY,
  20: TIME_ONLY,
  21: TIME_ONLY,
  22: DATE_TIME,
  27: DATE_ONLY,
  28: DATE_ONLY,
  29: DATE_ONLY,
  30: DATE_ONLY,
  31: DATE_ONLY,
  32: TIME_ONLY,
  33: TIME_ONLY,
  34: DATE_ONLY,
  35: DATE_ONLY,
  36: DATE_ONLY,
  45: TIME_ONLY,
  46: TIME_ONLY,
  47: TIME_ONLY,
  50: DATE_ONLY,
  51: DATE_ONLY,
  52: DATE_ONLY,
  53: DATE_ONLY,
  54: DATE_ONLY,
  55: DATE_ONLY,
  56: DATE_ONLY,
  57: DATE_ONLY,
  58: DATE_ONLY,
};

function parseDateStyles(stylesXml: string): Uint8Array {
  const customFmts = new Map<number, number>();
  const numFmtRe = /<numFmt\b([^>]*)\/?>/g;
  let m: RegExpExecArray | null;
  while ((m = numFmtRe.exec(stylesXml)) !== null) {
    const attrs = m[1];
    const idMatch = /\bnumFmtId="(\d+)"/.exec(attrs);
    const codeMatch = /\bformatCode="([^"]*)"/.exec(attrs);
    if (idMatch && codeMatch) {
      const kind = classifyNumFmt(decodeXmlEntities(codeMatch[1]));
      if (kind !== DATE_NONE) {
        customFmts.set(parseInt(idMatch[1], 10), kind);
      }
    }
  }

  const cellXfsMatch = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(stylesXml);
  if (!cellXfsMatch) return new Uint8Array(0);

  const kinds: number[] = [];
  const xfRe = /<xf\b([^>]*)(?:\/>|>[\s\S]*?<\/xf>)/g;
  while ((m = xfRe.exec(cellXfsMatch[1])) !== null) {
    const idMatch = /\bnumFmtId="(\d+)"/.exec(m[1]);
    if (idMatch) {
      const fmtId = parseInt(idMatch[1], 10);
      kinds.push(customFmts.get(fmtId) ?? BUILTIN_DATE_FMTS[fmtId] ?? DATE_NONE);
    } else {
      kinds.push(DATE_NONE);
    }
  }
  return Uint8Array.from(kinds);
}

function normalizeZipPath(target: string): string {
  let clean = target.replace(/\\/g, '/').replace(/^\/+/, '');
  if (!clean.toLowerCase().startsWith('xl/')) {
    clean = `xl/${clean}`;
  }
  const parts: string[] = [];
  for (const part of clean.split('/')) {
    if (part === '..') parts.pop();
    else if (part && part !== '.') parts.push(part);
  }
  return parts.join('/').toLowerCase();
}

export function openXlsxMetadata(bytes: Uint8Array): XlsxWorkbookHandle {
  const entries = parseZipDirectory(bytes);

  const wbEntry = entries.get('xl/workbook.xml');
  const relsEntry = entries.get('xl/_rels/workbook.xml.rels');
  if (!wbEntry || !relsEntry) {
    throw new Error('Not a standard XLSX package (missing workbook.xml or rels)');
  }

  const wbXml = extractEntryText(bytes, wbEntry);
  const relsXml = extractEntryText(bytes, relsEntry);
  const date1904 = /\bdate1904="(?:1|true)"/i.test(wbXml);

  const relMap = new Map<string, string>();
  const relRe = /<Relationship\b([^>]*)\/?>/g;
  let m: RegExpExecArray | null;
  while ((m = relRe.exec(relsXml)) !== null) {
    const attrs = m[1];
    const idM = /\bId="([^"]+)"/.exec(attrs);
    const targetM = /\bTarget="([^"]+)"/.exec(attrs);
    if (idM && targetM) {
      relMap.set(idM[1], normalizeZipPath(targetM[1]));
    }
  }

  const sheets: SheetMeta[] = [];
  const sheetRe = /<sheet\b([^>]*)\/?>/g;
  let idx = 0;
  while ((m = sheetRe.exec(wbXml)) !== null) {
    const attrs = m[1];
    const nameM = /\bname="([^"]*)"/.exec(attrs);
    const ridM = /\br:id="([^"]+)"/.exec(attrs) || /\bid="([^"]+)"/.exec(attrs);
    const stateM = /\bstate="([^"]+)"/.exec(attrs);
    if (stateM && stateM[1] === 'veryHidden') continue;
    if (nameM && ridM) {
      const targetPath = relMap.get(ridM[1]);
      if (targetPath && entries.has(targetPath)) {
        sheets.push({
          index: idx++,
          name: decodeXmlEntities(nameM[1]),
          targetPath,
          rowCount: 0,
          colCount: 0,
          loaded: false,
          loading: false,
        });
      }
    }
  }

  if (sheets.length === 0) {
    throw new Error('No worksheets found in workbook');
  }

  let dateStyleTypes: Uint8Array = new Uint8Array(0);
  const stylesEntry = entries.get('xl/styles.xml');
  if (stylesEntry) {
    try {
      dateStyleTypes = parseDateStyles(extractEntryText(bytes, stylesEntry));
    } catch {
      // Non-fatal
    }
  }

  return {
    bytes,
    entries,
    sheets,
    sharedStrings: null,
    sharedStringsPromise: null,
    dateStyleTypes,
    date1904,
  };
}

function concatBytes(a: Uint8Array, b: Uint8Array): Uint8Array {
  if (a.byteLength === 0) return b;
  if (b.byteLength === 0) return a;
  const out = new Uint8Array(a.byteLength + b.byteLength);
  out.set(a, 0);
  out.set(b, a.byteLength);
  return out;
}

/**
 * Single-pass byte-level sharedStrings.xml parser over 4MB native-inflated slabs.
 * Runs CONCURRENTLY with worksheet parsing!
 */
export function ensureSharedStrings(handle: XlsxWorkbookHandle): Promise<string[]> {
  if (handle.sharedStrings !== null) {
    return Promise.resolve(handle.sharedStrings);
  }
  if (handle.sharedStringsPromise !== null) {
    return handle.sharedStringsPromise;
  }

  const ssEntry = handle.entries.get('xl/sharedstrings.xml');
  if (!ssEntry) {
    handle.sharedStrings = [];
    return Promise.resolve(handle.sharedStrings);
  }

  handle.sharedStringsPromise = (async () => {
    const strings: string[] = [];
    let carry = new Uint8Array(0);

    await streamEntrySlabs(
      handle.bytes,
      ssEntry,
      (slab, isFinal) => {
        const buf = concatBytes(carry, slab);
        const len = buf.byteLength;
        let pos = 0;

        while (pos < len) {
          const lt = buf.indexOf(60, pos); // '<'
          if (lt === -1) {
            pos = len;
            break;
          }
          if (lt + 4 >= len) {
            pos = lt;
            break;
          }
          // Match "<si>" or "<si "
          if (
            buf[lt + 1] === 115 &&
            buf[lt + 2] === 105 &&
            (buf[lt + 3] === 62 || buf[lt + 3] === 32)
          ) {
            // Scan forward inside <si> until </si>
            let scan = lt + 4;
            let combined = '';
            let tCount = 0;
            let inPhonetic = false;
            let closed = false;

            while (scan < len) {
              const iLt = buf.indexOf(60, scan);
              if (iLt === -1 || iLt + 4 >= len) {
                break;
              }
              const b1 = buf[iLt + 1];
              // </si>
              if (
                b1 === 47 &&
                buf[iLt + 2] === 115 &&
                buf[iLt + 3] === 105 &&
                buf[iLt + 4] === 62
              ) {
                strings.push(combined);
                pos = iLt + 5;
                closed = true;
                break;
              }
              // <rPh or </rPh>
              if (b1 === 114 && buf[iLt + 2] === 80 && buf[iLt + 3] === 104) {
                inPhonetic = true;
                scan = iLt + 4;
                continue;
              }
              if (
                b1 === 47 &&
                buf[iLt + 2] === 114 &&
                buf[iLt + 3] === 80 &&
                buf[iLt + 4] === 104
              ) {
                inPhonetic = false;
                scan = iLt + 6;
                continue;
              }
              // <t> or <t xml:space="preserve">
              if (
                !inPhonetic &&
                b1 === 116 &&
                (buf[iLt + 2] === 62 || buf[iLt + 2] === 32 || buf[iLt + 2] === 47)
              ) {
                const tGt = buf[iLt + 2] === 62 ? iLt + 2 : buf.indexOf(62, iLt + 2);
                if (tGt === -1) break;
                if (buf[tGt - 1] === 47) {
                  scan = tGt + 1;
                  continue;
                }
                const tEnd = buf.indexOf(60, tGt + 1);
                if (tEnd === -1) break;
                const piece = decodeXmlBytes(buf, tGt + 1, tEnd);
                combined = tCount === 0 ? piece : combined + piece;
                tCount++;
                scan = tEnd + 4;
                continue;
              }

              const gt = buf.indexOf(62, iLt + 1);
              if (gt === -1) break;
              scan = gt + 1;
            }

            if (!closed) {
              pos = lt;
              break;
            }
          } else {
            pos = lt + 1;
          }
        }

        carry = isFinal ? new Uint8Array(0) : buf.slice(pos);
      },
      2 * 1024 * 1024,
      4 * 1024 * 1024
    );

    handle.sharedStrings = strings;
    return strings;
  })();

  return handle.sharedStringsPromise;
}

/**
 * Create a pool of parallel parse workers (uses up to 8 CPU cores simultaneously!).
 * Falls back cleanly to single-thread mode if nested Workers are unsupported.
 */
function createParseWorkerPool(poolSize: number): Worker[] {
  if (typeof Worker === 'undefined') return [];
  const workers: Worker[] = [];
  try {
    for (let i = 0; i < poolSize; i++) {
      workers.push(
        new Worker(new URL('./chunkParseWorker.ts', import.meta.url), {
          type: 'module',
        })
      );
    }
    return workers;
  } catch {
    for (const w of workers) w.terminate();
    return [];
  }
}

/**
 * MULTI-CORE PARALLEL STREAMING WORKSHEET PARSER!
 * 1. Runs sharedStrings.xml parsing CONCURRENTLY with sheetN.xml decompression & parsing.
 * 2. Native C++ DecompressionStream('deflate-raw') inflates 4MB slabs concurrently.
 * 3. Splits each slab cleanly at </row> boundaries and dispatches zero-copy to N parallel CPU workers!
 * 4. Reassembles ordered slabs and streams rows LIVE to the UI as each slab completes!
 */
export async function streamParseWorksheetParallel(
  handle: XlsxWorkbookHandle,
  sheetIndex: number,
  callbacks: {
    onSharedStringsReady?: (sharedStrings: string[]) => void;
    onBatch?: (
      startRow: number,
      batch: RawCell[][],
      totalRowsSoFar: number,
      colCount: number,
      percent: number,
      workerCount: number
    ) => void;
    onProgress?: (rowCount: number, colCount: number, percent: number, workerCount: number) => void;
  }
): Promise<{ rows: RawCell[][]; colCount: number; sharedStrings: string[]; workerCount: number }> {
  const sheet = handle.sheets[sheetIndex];
  const entry = handle.entries.get(sheet.targetPath);
  if (!entry) {
    throw new Error(`Worksheet entry not found: ${sheet.targetPath}`);
  }

  // Start sharedStrings.xml parsing IMMEDIATELY in parallel!
  let sharedStringsReady = handle.sharedStrings !== null;
  const ssPromise = ensureSharedStrings(handle).then((ss) => {
    sharedStringsReady = true;
    callbacks.onSharedStringsReady?.(ss);
    return ss;
  });
  if (sharedStringsReady && handle.sharedStrings) {
    callbacks.onSharedStringsReady?.(handle.sharedStrings);
  }

  const expectedBytes =
    entry.uncompressedSize > 0 ? entry.uncompressedSize : entry.compressedSize * 10;

  // Use parallel worker pool for medium/large worksheets (> 2MB uncompressed)
  const hwCores = typeof navigator !== 'undefined' ? navigator.hardwareConcurrency || 4 : 4;
  const desiredWorkers = expectedBytes > 2 * 1024 * 1024 ? Math.min(Math.max(2, hwCores - 1), 8) : 0;
  const workers = desiredWorkers > 0 ? createParseWorkerPool(desiredWorkers) : [];
  const workerCount = workers.length || 1;

  const allRows: RawCell[][] = [];
  let maxCol = 1;
  let nextRowNum = 0;

  // Ordered slab reassembly queue
  const completedJobs = new Map<number, ChunkJobResponse>();
  let nextEmitJobId = 0;
  let nextJobId = 0;
  let pendingInFlight = 0;
  let latestPercent = 10;

  // Buffer early batches until sharedStrings is ready so cells display real text immediately
  const pendingBatchesForUi: { startRow: number; batch: RawCell[][]; total: number; cols: number; pct: number }[] = [];

  const flushUiBatches = () => {
    if (!sharedStringsReady) return;
    while (pendingBatchesForUi.length > 0) {
      const b = pendingBatchesForUi.shift()!;
      callbacks.onBatch?.(b.startRow, b.batch, b.total, b.cols, b.pct, workerCount);
    }
  };

  void ssPromise.then(() => {
    flushUiBatches();
  });

  const emitCompletedInOrder = () => {
    while (completedJobs.has(nextEmitJobId)) {
      const job = completedJobs.get(nextEmitJobId)!;
      completedJobs.delete(nextEmitJobId);
      nextEmitJobId++;

      const batchStart = allRows.length;
      const chunkRows = job.rows;
      const chunkIndices = job.rowIndices;
      if (job.maxCol > maxCol) maxCol = job.maxCol;

      for (let i = 0; i < chunkRows.length; i++) {
        const explicitIdx = chunkIndices[i];
        const targetIdx = explicitIdx >= 0 ? explicitIdx : nextRowNum;
        while (allRows.length < targetIdx) {
          allRows.push([]);
        }
        allRows.push(chunkRows[i]);
        nextRowNum = allRows.length;
      }

      const addedBatch = allRows.slice(batchStart);
      if (addedBatch.length > 0) {
        if (sharedStringsReady) {
          flushUiBatches();
          callbacks.onBatch?.(batchStart, addedBatch, allRows.length, maxCol, latestPercent, workerCount);
        } else {
          pendingBatchesForUi.push({
            startRow: batchStart,
            batch: addedBatch,
            total: allRows.length,
            cols: maxCol,
            pct: latestPercent,
          });
          callbacks.onProgress?.(allRows.length, maxCol, latestPercent, workerCount);
        }
      }
    }
  };

  let allJobsDoneResolve: (() => void) | null = null;
  let streamFinished = false;

  const checkAllDone = () => {
    if (streamFinished && pendingInFlight === 0 && allJobsDoneResolve) {
      allJobsDoneResolve();
    }
  };

  // Backpressure queue so we don't overwhelm RAM if DecompressionStream outpaces parse workers
  const MAX_IN_FLIGHT = Math.max(4, workers.length * 2);
  let waitSlotResolve: (() => void) | null = null;

  for (let i = 0; i < workers.length; i++) {
    workers[i].onmessage = (e: MessageEvent<ChunkJobResponse>) => {
      const resp = e.data;
      completedJobs.set(resp.jobId, resp);
      pendingInFlight--;
      emitCompletedInOrder();
      if (waitSlotResolve && pendingInFlight < MAX_IN_FLIGHT) {
        const r = waitSlotResolve;
        waitSlotResolve = null;
        r();
      }
      checkAllDone();
    };
  }

  let carry: Uint8Array = new Uint8Array(0);
  let rrWorker = 0;

  try {
    // Stream 512KB first slab (instant paint!), then 4MB slabs for parallel parsing
    await streamEntrySlabs(
      handle.bytes,
      entry,
      async (slab, isFinal, rawBytesSoFar) => {
        latestPercent = Math.min(98, Math.max(12, Math.round((rawBytesSoFar / Math.max(1, expectedBytes)) * 100)));
        const merged = concatBytes(carry, slab);

        let toParse: Uint8Array;
        if (isFinal) {
          toParse = merged;
          carry = new Uint8Array(0);
        } else {
          const splitAt = findLastRowEnd(merged);
          if (splitAt <= 0) {
            carry = merged;
            return;
          }
          // Copy exact slice so its ArrayBuffer is cleanly transferable zero-copy
          toParse = merged.slice(0, splitAt);
          carry = merged.slice(splitAt);
        }

        if (toParse.byteLength === 0) return;

        const jobId = nextJobId++;

        if (workers.length > 0) {
          // Wait if worker queue is full (backpressure)
          if (pendingInFlight >= MAX_IN_FLIGHT) {
            await new Promise<void>((resolve) => {
              waitSlotResolve = resolve;
            });
          }

          pendingInFlight++;
          const w = workers[rrWorker++ % workers.length];
          const req: ChunkJobRequest = {
            jobId,
            buffer: toParse.buffer as ArrayBuffer,
            dateStyleTypes: handle.dateStyleTypes,
            date1904: handle.date1904,
          };
          w.postMessage(req, [toParse.buffer]);
        } else {
          // Single-thread fast path (small sheets or Node benchmark)
          const res = parseWorksheetXmlSlab(toParse, handle.dateStyleTypes, handle.date1904);
          completedJobs.set(jobId, {
            jobId,
            rows: res.rows,
            rowIndices: res.rowIndices,
            maxCol: res.maxCol,
          });
          emitCompletedInOrder();
        }
      },
      512 * 1024,
      4 * 1024 * 1024
    );

    streamFinished = true;
    if (pendingInFlight > 0) {
      await new Promise<void>((resolve) => {
        allJobsDoneResolve = resolve;
        checkAllDone();
      });
    }
  } finally {
    for (const w of workers) w.terminate();
  }

  const sharedStrings = await ssPromise;
  flushUiBatches();

  // Trim trailing completely empty formatting rows
  while (allRows.length > 0 && allRows[allRows.length - 1].length === 0) {
    allRows.pop();
  }

  return { rows: allRows, colCount: maxCol, sharedStrings, workerCount };
}
