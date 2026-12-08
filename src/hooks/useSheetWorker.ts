import { useCallback, useEffect, useRef, useState } from 'react';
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

export interface ProgressState {
  active: boolean;
  stage: string;
  percent: number;
  rowsParsed: number;
  elapsedMs: number;
}

export interface CopyResult {
  text: string;
  rowCount: number;
  colCount: number;
  cellCount: number;
  buildTimeMs: number;
}

export function useSheetWorker() {
  const workerRef = useRef<Worker | null>(null);
  const reqIdRef = useRef(1);

  // Full rows (compact CellVal: number for sharedString index, string otherwise) stored per sheet!
  const sharedStringsRef = useRef<string[]>([]);
  const sheetRowsMapRef = useRef<Map<number, CellVal[][]>>(new Map());
  const activeSheetIdxRef = useRef(0);
  const viewIndicesRef = useRef<Uint32Array | null>(null);
  const pendingResolversRef = useRef<Map<number, (msg: WorkerResponse) => void>>(new Map());

  const [cacheTick, setCacheTick] = useState(0);
  const [summary, setSummary] = useState<FileSummary | null>(null);
  const [sheets, setSheets] = useState<SheetMeta[]>([]);
  const [activeSheetIndex, setActiveSheetIndex] = useState(0);
  const [totalRowCount, setTotalRowCount] = useState(0);
  const [visibleRowCount, setVisibleRowCount] = useState(0);
  const [colCount, setColCount] = useState(0);
  const [colWidths, setColWidths] = useState<number[]>([]);
  const [matchCount, setMatchCount] = useState(0);
  const [filterTimeMs, setFilterTimeMs] = useState<number | null>(null);
  const [sheetLoadTimeMs, setSheetLoadTimeMs] = useState<number | null>(null);
  const [isStreamingSheet, setIsStreamingSheet] = useState(false);
  const [progress, setProgress] = useState<ProgressState>({
    active: false,
    stage: '',
    percent: 0,
    rowsParsed: 0,
    elapsedMs: 0,
  });
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    const worker = new Worker(new URL('../worker/sheetWorker.ts', import.meta.url), {
      type: 'module',
    });
    workerRef.current = worker;

    worker.onmessage = (e: MessageEvent<WorkerResponse>) => {
      const msg = e.data;

      switch (msg.type) {
        case 'PROGRESS':
          setProgress({
            active: true,
            stage: msg.stage,
            percent: msg.percent,
            rowsParsed: msg.rowsParsed,
            elapsedMs: msg.elapsedMs,
          });
          break;

        case 'WORKBOOK_META':
          sharedStringsRef.current = [];
          sheetRowsMapRef.current.clear();
          activeSheetIdxRef.current = msg.activeSheetIndex;
          viewIndicesRef.current = null;
          setError(null);
          setSummary(msg.summary);
          setSheets(msg.sheets);
          setActiveSheetIndex(msg.activeSheetIndex);
          setTotalRowCount(0);
          setVisibleRowCount(0);
          setIsStreamingSheet(true);
          setFilterTimeMs(null);
          setMatchCount(0);
          setCacheTick((t) => t + 1);
          break;

        case 'SHARED_STRINGS':
          sharedStringsRef.current = msg.strings;
          setCacheTick((t) => t + 1);
          break;

        case 'SHEET_ROWS_CHUNK': {
          let sheetRows = sheetRowsMapRef.current.get(msg.sheetIndex);
          if (!sheetRows || msg.startRow === 0) {
            sheetRows = [];
            sheetRowsMapRef.current.set(msg.sheetIndex, sheetRows);
          }

          for (let i = 0; i < msg.rows.length; i++) {
            sheetRows[msg.startRow + i] = msg.rows[i];
          }

          if (msg.sheetIndex === activeSheetIdxRef.current) {
            const loadedSoFar = sheetRows.length;
            setTotalRowCount(loadedSoFar);
            setVisibleRowCount(loadedSoFar);
            setColCount(msg.colCount);
            if (msg.previewColWidths) {
              setColWidths(msg.previewColWidths);
            }
            setCacheTick((t) => t + 1);
          }
          break;
        }

        case 'SHEET_READY': {
          activeSheetIdxRef.current = msg.sheetIndex;
          viewIndicesRef.current = null;
          const existingRows = sheetRowsMapRef.current.get(msg.sheetIndex);
          if (existingRows && existingRows.length > msg.rowCount) {
            existingRows.length = msg.rowCount;
          }
          setTotalRowCount(msg.rowCount);
          setVisibleRowCount(msg.visibleRowCount);
          setColCount(msg.colCount);
          setColWidths(msg.colWidths);
          setSheetLoadTimeMs(msg.loadTimeMs);
          setIsStreamingSheet(false);
          setProgress((p) => ({ ...p, active: false, percent: 100 }));
          setSheets((prev) =>
            prev.map((s) =>
              s.index === msg.sheetIndex
                ? {
                    ...s,
                    rowCount: msg.rowCount,
                    colCount: msg.colCount,
                    loaded: true,
                    loading: false,
                    loadTimeMs: msg.loadTimeMs,
                  }
                : s
            )
          );
          setCacheTick((t) => t + 1);
          break;
        }

        case 'VIEW_UPDATED':
          viewIndicesRef.current = msg.viewIndices;
          setVisibleRowCount(msg.visibleRowCount);
          setTotalRowCount(msg.totalRowCount);
          setMatchCount(msg.matchCount);
          setFilterTimeMs(msg.filterTimeMs);
          setCacheTick((t) => t + 1);
          break;

        case 'COPY_READY':
        case 'SELECTION_STATS':
        case 'MATCH_FOUND':
        case 'EDGE_RESULT':
        case 'EXPORT_READY': {
          const resolve = pendingResolversRef.current.get(msg.requestId);
          if (resolve) {
            pendingResolversRef.current.delete(msg.requestId);
            resolve(msg);
          }
          break;
        }

        case 'ERROR':
          setError(msg.message);
          setIsStreamingSheet(false);
          setProgress((p) => ({ ...p, active: false }));
          break;
      }
    };

    return () => {
      worker.terminate();
      workerRef.current = null;
    };
  }, []);

  const post = useCallback((req: WorkerRequest) => {
    workerRef.current?.postMessage(req);
  }, []);

  const sendRequest = useCallback(
    <T extends WorkerResponse>(buildReq: (requestId: number) => WorkerRequest): Promise<T> => {
      return new Promise((resolve) => {
        const id = reqIdRef.current++;
        pendingResolversRef.current.set(id, (msg) => resolve(msg as T));
        workerRef.current?.postMessage(buildReq(id));
      });
    },
    []
  );

  const loadFile = useCallback(
    (file: File) => {
      setError(null);
      setIsStreamingSheet(true);
      setProgress({
        active: true,
        stage: `Opening ${file.name}...`,
        percent: 5,
        rowsParsed: 0,
        elapsedMs: 0,
      });
      post({ type: 'LOAD_FILE', file });
    },
    [post]
  );

  const loadSample = useCallback(
    (rowCount = 100000) => {
      setError(null);
      setIsStreamingSheet(true);
      setProgress({
        active: true,
        stage: `Generating ${rowCount.toLocaleString()}-row benchmark dataset...`,
        percent: 25,
        rowsParsed: 0,
        elapsedMs: 0,
      });
      post({ type: 'LOAD_SAMPLE', rowCount, colCount: 14 });
    },
    [post]
  );

  const switchSheet = useCallback(
    (sheetIndex: number) => {
      activeSheetIdxRef.current = sheetIndex;
      viewIndicesRef.current = null;
      setActiveSheetIndex(sheetIndex);
      setFilterTimeMs(null);
      setMatchCount(0);

      const alreadyLoaded = sheetRowsMapRef.current.has(sheetIndex);
      setIsStreamingSheet(!alreadyLoaded);
      if (!alreadyLoaded) {
        setSheets((prev) =>
          prev.map((s) => (s.index === sheetIndex && !s.loaded ? { ...s, loading: true } : s))
        );
      }
      post({ type: 'SWITCH_SHEET', sheetIndex });
    },
    [post]
  );

  const applyView = useCallback(
    (params: {
      globalSearch: string;
      caseSensitive: boolean;
      useRegex: boolean;
      filterMode: 'filter' | 'highlight';
      columnFilters: ColumnFilter[];
      sort: SortSpec | null;
      hasHeaderRow: boolean;
    }) => {
      post({ type: 'APPLY_VIEW', ...params });
    },
    [post]
  );

  const ensureRangeLoaded = useCallback((_startRow: number, _endRow: number) => {}, []);

  // Resolve CellVal -> string lazily ONLY for the ~30 visible rows on screen!
  const getRow = useCallback((viewRowIndex: number): { cells: string[] | null; originalRowNum: number } => {
    const sheetRows = sheetRowsMapRef.current.get(activeSheetIdxRef.current);
    if (!sheetRows) {
      return { cells: [], originalRowNum: viewRowIndex + 1 };
    }
    const indices = viewIndicesRef.current;
    const realIdx = indices ? indices[viewRowIndex] : viewRowIndex;
    const rawRow = sheetRows[realIdx];
    if (!rawRow || rawRow.length === 0) {
      return { cells: [], originalRowNum: realIdx + 1 };
    }
    const ss = sharedStringsRef.current;
    const resolved = new Array<string>(rawRow.length);
    for (let c = 0; c < rawRow.length; c++) {
      const v = rawRow[c];
      resolved[c] = v === undefined ? '' : typeof v === 'number' ? (ss[v] ?? '') : v;
    }
    return {
      cells: resolved,
      originalRowNum: realIdx + 1,
    };
  }, []);

  const getCellValue = useCallback((viewRowIndex: number, colIndex: number): string => {
    const sheetRows = sheetRowsMapRef.current.get(activeSheetIdxRef.current);
    if (!sheetRows) return '';
    const indices = viewIndicesRef.current;
    const realIdx = indices ? indices[viewRowIndex] : viewRowIndex;
    const raw = sheetRows[realIdx]?.[colIndex];
    if (raw === undefined) return '';
    return typeof raw === 'number' ? (sharedStringsRef.current[raw] ?? '') : raw;
  }, []);

  const copyRange = useCallback(
    async (
      range: NormalizedRange,
      includeHeaders: boolean,
      hasHeaderRow: boolean,
      format: 'tsv' | 'csv' = 'tsv'
    ): Promise<CopyResult> => {
      const res = await sendRequest<Extract<WorkerResponse, { type: 'COPY_READY' }>>((requestId) => ({
        type: 'COPY_RANGE',
        requestId,
        range,
        includeHeaders,
        hasHeaderRow,
        format,
      }));
      return {
        text: res.text,
        rowCount: res.rowCount,
        colCount: res.colCount,
        cellCount: res.cellCount,
        buildTimeMs: res.buildTimeMs,
      };
    },
    [sendRequest]
  );

  const copyAllVisible = useCallback(
    async (
      includeHeaders: boolean,
      hasHeaderRow: boolean,
      format: 'tsv' | 'csv' = 'tsv'
    ): Promise<CopyResult> => {
      const res = await sendRequest<Extract<WorkerResponse, { type: 'COPY_READY' }>>((requestId) => ({
        type: 'COPY_ALL_VISIBLE',
        requestId,
        includeHeaders,
        hasHeaderRow,
        format,
      }));
      return {
        text: res.text,
        rowCount: res.rowCount,
        colCount: res.colCount,
        cellCount: res.cellCount,
        buildTimeMs: res.buildTimeMs,
      };
    },
    [sendRequest]
  );

  const getSelectionStats = useCallback(
    async (range: NormalizedRange): Promise<SelectionStats> => {
      const res = await sendRequest<Extract<WorkerResponse, { type: 'SELECTION_STATS' }>>(
        (requestId) => ({
          type: 'GET_SELECTION_STATS',
          requestId,
          range,
        })
      );
      return res.stats;
    },
    [sendRequest]
  );

  const findNextMatch = useCallback(
    async (
      query: string,
      caseSensitive: boolean,
      fromRow: number,
      fromCol: number,
      direction: 'next' | 'prev'
    ) => {
      return sendRequest<Extract<WorkerResponse, { type: 'MATCH_FOUND' }>>((requestId) => ({
        type: 'FIND_NEXT_MATCH',
        requestId,
        query,
        caseSensitive,
        fromRow,
        fromCol,
        direction,
      }));
    },
    [sendRequest]
  );

  const jumpEdge = useCallback(
    async (row: number, col: number, dRow: number, dCol: number) => {
      return sendRequest<Extract<WorkerResponse, { type: 'EDGE_RESULT' }>>((requestId) => ({
        type: 'JUMP_EDGE',
        requestId,
        row,
        col,
        dRow,
        dCol,
      }));
    },
    [sendRequest]
  );

  const exportVisible = useCallback(
    async (format: 'csv' | 'xlsx', sheetName: string) => {
      return sendRequest<Extract<WorkerResponse, { type: 'EXPORT_READY' }>>((requestId) => ({
        type: 'EXPORT_VISIBLE',
        requestId,
        format,
        sheetName,
      }));
    },
    [sendRequest]
  );

  const closeFile = useCallback(() => {
    sharedStringsRef.current = [];
    sheetRowsMapRef.current.clear();
    viewIndicesRef.current = null;
    setSummary(null);
    setSheets([]);
    setTotalRowCount(0);
    setVisibleRowCount(0);
    setColCount(0);
    setColWidths([]);
    setMatchCount(0);
    setFilterTimeMs(null);
    setSheetLoadTimeMs(null);
    setError(null);
  }, []);

  return {
    cacheTick,
    summary,
    sheets,
    activeSheetIndex,
    totalRowCount,
    visibleRowCount,
    colCount,
    colWidths,
    setColWidths,
    matchCount,
    filterTimeMs,
    sheetLoadTimeMs,
    isStreamingSheet,
    progress,
    error,
    loadFile,
    loadSample,
    switchSheet,
    applyView,
    ensureRangeLoaded,
    getRow,
    getCellValue,
    copyRange,
    copyAllVisible,
    getSelectionStats,
    findNextMatch,
    jumpEdge,
    exportVisible,
    closeFile,
  };
}
