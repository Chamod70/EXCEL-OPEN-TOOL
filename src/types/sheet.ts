export type CellVal = string | number; // number = index into workbook sharedStrings[]

export interface SheetMeta {
  index: number;
  name: string;
  targetPath: string;
  rowCount: number;
  colCount: number;
  loaded: boolean;
  loading: boolean;
  loadTimeMs?: number;
}

export interface CellCoords {
  row: number; // 0-based visual row index (after filter/sort)
  col: number; // 0-based col index
}

export interface SelectionRange {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export interface NormalizedRange {
  minRow: number;
  maxRow: number;
  minCol: number;
  maxCol: number;
}

export interface SelectionStats {
  cellCount: number;
  nonEmptyCount: number;
  numericCount: number;
  sum: number;
  avg: number;
  min: number;
  max: number;
}

export interface SortSpec {
  col: number;
  direction: 'asc' | 'desc';
}

export interface ColumnFilter {
  col: number;
  query: string;
}

export interface FileSummary {
  fileName: string;
  fileSize: number;
  fileType: 'xlsx' | 'csv' | 'tsv' | 'legacy' | 'sample';
  openTimeMs: number;
  engine: string;
}

// Messages from Main Thread -> Web Worker
export type WorkerRequest =
  | { type: 'LOAD_FILE'; file: File }
  | { type: 'LOAD_SAMPLE'; rowCount: number; colCount: number }
  | { type: 'SWITCH_SHEET'; sheetIndex: number }
  | {
      type: 'APPLY_VIEW';
      globalSearch: string;
      caseSensitive: boolean;
      useRegex: boolean;
      filterMode: 'filter' | 'highlight';
      columnFilters: ColumnFilter[];
      sort: SortSpec | null;
      hasHeaderRow: boolean;
    }
  | {
      type: 'COPY_RANGE';
      requestId: number;
      range: NormalizedRange;
      includeHeaders: boolean;
      hasHeaderRow: boolean;
      format: 'tsv' | 'csv';
    }
  | {
      type: 'COPY_ALL_VISIBLE';
      requestId: number;
      includeHeaders: boolean;
      hasHeaderRow: boolean;
      format: 'tsv' | 'csv';
    }
  | {
      type: 'GET_SELECTION_STATS';
      requestId: number;
      range: NormalizedRange;
    }
  | {
      type: 'FIND_NEXT_MATCH';
      requestId: number;
      query: string;
      caseSensitive: boolean;
      fromRow: number;
      fromCol: number;
      direction: 'next' | 'prev';
    }
  | {
      type: 'JUMP_EDGE';
      requestId: number;
      row: number;
      col: number;
      dRow: number;
      dCol: number;
    }
  | {
      type: 'EXPORT_VISIBLE';
      requestId: number;
      format: 'csv' | 'xlsx';
      sheetName: string;
    };

// Messages from Web Worker -> Main Thread
export type WorkerResponse =
  | {
      type: 'PROGRESS';
      stage: string;
      percent: number;
      rowsParsed: number;
      elapsedMs: number;
    }
  | {
      type: 'WORKBOOK_META';
      summary: FileSummary;
      sheets: SheetMeta[];
      activeSheetIndex: number;
    }
  | {
      type: 'SHARED_STRINGS';
      strings: string[];
    }
  | {
      type: 'SHEET_ROWS_CHUNK';
      sheetIndex: number;
      startRow: number;
      rows: CellVal[][];
      colCount: number;
      previewColWidths?: number[];
    }
  | {
      type: 'SHEET_READY';
      sheetIndex: number;
      rowCount: number;
      colCount: number;
      loadTimeMs: number;
      visibleRowCount: number;
      colWidths: number[];
    }
  | {
      type: 'VIEW_UPDATED';
      visibleRowCount: number;
      totalRowCount: number;
      matchCount: number;
      filterTimeMs: number;
      viewIndices: Uint32Array | null;
    }
  | {
      type: 'COPY_READY';
      requestId: number;
      text: string;
      rowCount: number;
      colCount: number;
      cellCount: number;
      buildTimeMs: number;
    }
  | {
      type: 'SELECTION_STATS';
      requestId: number;
      stats: SelectionStats;
    }
  | {
      type: 'MATCH_FOUND';
      requestId: number;
      found: boolean;
      row: number;
      col: number;
      totalMatches?: number;
    }
  | {
      type: 'EDGE_RESULT';
      requestId: number;
      row: number;
      col: number;
    }
  | {
      type: 'EXPORT_READY';
      requestId: number;
      blob: Blob;
      fileName: string;
    }
  | {
      type: 'ERROR';
      message: string;
    };
