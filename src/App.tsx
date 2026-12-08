import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  Check,
  ChevronDown,
  ChevronUp,
  ClipboardCopy,
  Copy,
  Download,
  FileSpreadsheet,
  Filter,
  FolderOpen,
  Hash,
  Loader2,
  Moon,
  Pin,
  Search,
  Sun,
  Table2,
  X,
  Zap,
} from 'lucide-react';
import { DropZoneLanding } from './components/DropZoneLanding';
import { VirtualGrid, type VirtualGridHandle } from './components/VirtualGrid';
import { useSheetWorker } from './hooks/useSheetWorker';
import type {
  CellCoords,
  ColumnFilter,
  NormalizedRange,
  SelectionRange,
  SelectionStats,
  SortSpec,
} from './types/sheet';
import { writeTextToClipboard } from './utils/clipboard';
import {
  colIndexToLetter,
  formatBytes,
  formatCellAddress,
  formatDuration,
  formatNumber,
  formatRangeAddress,
  normalizeRange,
} from './utils/excel';

interface ToastState {
  id: number;
  message: string;
  detail?: string;
  kind: 'success' | 'info' | 'error';
  pendingCopyText?: string;
}

export function App() {
  const {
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
  } = useSheetWorker();

  const gridRef = useRef<VirtualGridHandle>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const searchInputRef = useRef<HTMLInputElement>(null);

  const [darkMode, setDarkMode] = useState(false);
  const [isDraggingOverlay, setIsDraggingOverlay] = useState(false);

  // Selection state
  const [selection, setSelection] = useState<SelectionRange>({
    startRow: 0,
    startCol: 0,
    endRow: 0,
    endCol: 0,
  });
  const [activeCell, setActiveCell] = useState<CellCoords>({ row: 0, col: 0 });
  const [copiedRange, setCopiedRange] = useState<NormalizedRange | null>(null);
  const [stats, setStats] = useState<SelectionStats | null>(null);

  // View / Search / Filter state
  const [searchQuery, setSearchQuery] = useState('');
  const [caseSensitive, setCaseSensitive] = useState(false);
  const [filterMode, setFilterMode] = useState<'filter' | 'highlight'>('filter');
  const [columnFilters, setColumnFilters] = useState<ColumnFilter[]>([]);
  const [sort, setSort] = useState<SortSpec | null>(null);
  const [freezeHeaderRow, setFreezeHeaderRow] = useState(true);
  const [jumpRowInput, setJumpRowInput] = useState('');
  const [isCopying, setIsCopying] = useState(false);
  const [toast, setToast] = useState<ToastState | null>(null);

  // Sync theme attribute on document
  useEffect(() => {
    document.documentElement.setAttribute('data-theme', darkMode ? 'dark' : 'light');
  }, [darkMode]);

  const showToast = useCallback(
    (message: string, detail?: string, kind: ToastState['kind'] = 'success', pendingCopyText?: string) => {
      const id = Date.now();
      setToast({ id, message, detail, kind, pendingCopyText });
      if (!pendingCopyText) {
        window.setTimeout(() => {
          setToast((cur) => (cur?.id === id ? null : cur));
        }, 3800);
      }
    },
    []
  );

  // Reset filters & selection when switching files or sheets
  const resetViewControls = useCallback(() => {
    setSearchQuery('');
    setColumnFilters([]);
    setSort(null);
    setSelection({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
    setActiveCell({ row: 0, col: 0 });
    setCopiedRange(null);
    setStats(null);
  }, []);

  const handleOpenFile = useCallback(
    (file: File) => {
      resetViewControls();
      loadFile(file);
    },
    [loadFile, resetViewControls]
  );

  const handleOpenSample = useCallback(
    (rowCount: number) => {
      resetViewControls();
      loadSample(rowCount);
    },
    [loadSample, resetViewControls]
  );

  const handleSwitchSheet = useCallback(
    (sheetIdx: number) => {
      if (sheetIdx === activeSheetIndex) return;
      resetViewControls();
      switchSheet(sheetIdx);
    },
    [activeSheetIndex, resetViewControls, switchSheet]
  );

  // Debounced view update (search, column filters, sort)
  useEffect(() => {
    if (!summary || isStreamingSheet) return;
    const timer = window.setTimeout(() => {
      applyView({
        globalSearch: searchQuery,
        caseSensitive,
        useRegex: false,
        filterMode,
        columnFilters,
        sort,
        hasHeaderRow: freezeHeaderRow,
      });
      setSelection({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
      setActiveCell({ row: 0, col: 0 });
    }, 120);
    return () => window.clearTimeout(timer);
  }, [
    summary,
    isStreamingSheet,
    searchQuery,
    caseSensitive,
    filterMode,
    columnFilters,
    sort,
    freezeHeaderRow,
    applyView,
  ]);

  // Compute live selection statistics in Web Worker (debounced slightly during drag)
  const normSelection = useMemo(() => normalizeRange(selection), [selection]);

  useEffect(() => {
    if (!summary || visibleRowCount === 0) {
      setStats(null);
      return;
    }
    let cancelled = false;
    const timer = window.setTimeout(async () => {
      const res = await getSelectionStats(normSelection);
      if (!cancelled) setStats(res);
    }, 45);
    return () => {
      cancelled = true;
      window.clearTimeout(timer);
    };
  }, [summary, visibleRowCount, normSelection, getSelectionStats]);

  // Global keyboard shortcuts (Ctrl+F to search, Escape to clear copied outline)
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && (e.key === 'f' || e.key === 'F')) {
        if (summary) {
          e.preventDefault();
          searchInputRef.current?.focus();
          searchInputRef.current?.select();
        }
      } else if (e.key === 'Escape') {
        setCopiedRange(null);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [summary]);

  // Copy selected range to Excel-ready TSV clipboard
  const handleCopySelection = useCallback(
    async (includeHeaders = false) => {
      if (!summary || visibleRowCount === 0) return;
      setIsCopying(true);
      try {
        const res = await copyRange(normSelection, includeHeaders, freezeHeaderRow, 'tsv');
        const clip = await writeTextToClipboard(res.text);
        setCopiedRange(normSelection);
        window.setTimeout(() => setCopiedRange(null), 1600);

        if (clip.ok) {
          showToast(
            `Copied ${res.rowCount.toLocaleString()} row${res.rowCount === 1 ? '' : 's'} × ${
              res.colCount
            } col${res.colCount === 1 ? '' : 's'} (${res.cellCount.toLocaleString()} cells)`,
            `Built in ${formatDuration(res.buildTimeMs)} — Ready to paste (Ctrl+V) in Excel`,
            'success'
          );
        } else {
          showToast(
            `Prepared ${res.rowCount.toLocaleString()} rows for Excel`,
            'Click below to complete clipboard copy',
            'info',
            res.text
          );
        }
      } finally {
        setIsCopying(false);
      }
    },
    [summary, visibleRowCount, copyRange, normSelection, freezeHeaderRow, showToast]
  );

  // Copy all visible / filtered rows in 1 click
  const handleCopyAllVisible = useCallback(async () => {
    if (!summary || visibleRowCount === 0) return;
    setIsCopying(true);
    try {
      const res = await copyAllVisible(false, freezeHeaderRow, 'tsv');
      const clip = await writeTextToClipboard(res.text);
      if (clip.ok) {
        showToast(
          `Copied all ${res.rowCount.toLocaleString()} visible rows (${res.cellCount.toLocaleString()} cells)`,
          `Built in ${formatDuration(res.buildTimeMs)} — Press Ctrl+V inside Excel`,
          'success'
        );
      } else {
        showToast(
          `Prepared ${res.rowCount.toLocaleString()} rows for Excel`,
          'Click below to write to clipboard',
          'info',
          res.text
        );
      }
    } finally {
      setIsCopying(false);
    }
  }, [summary, visibleRowCount, copyAllVisible, freezeHeaderRow, showToast]);

  const handleCopySingleCell = useCallback(
    async (value: string) => {
      const clip = await writeTextToClipboard(value);
      if (clip.ok) {
        showToast('Copied cell value to clipboard', value.slice(0, 60) || '(empty cell)', 'success');
      }
    },
    [showToast]
  );

  const handleFindMatch = useCallback(
    async (direction: 'next' | 'prev') => {
      if (!searchQuery.trim()) return;
      const res = await findNextMatch(
        searchQuery,
        caseSensitive,
        activeCell.row,
        activeCell.col,
        direction
      );
      if (res.found) {
        setSelection({
          startRow: res.row,
          startCol: res.col,
          endRow: res.row,
          endCol: res.col,
        });
        setActiveCell({ row: res.row, col: res.col });
        gridRef.current?.scrollToCell(res.row, res.col);
      } else {
        showToast('No match found', `No cells contain "${searchQuery}"`, 'info');
      }
    },
    [searchQuery, caseSensitive, activeCell, findNextMatch, showToast]
  );

  const handleToggleSort = useCallback((col: number, forcedDir?: 'asc' | 'desc') => {
    setSort((prev) => {
      if (forcedDir) return { col, direction: forcedDir };
      if (!prev || prev.col !== col) return { col, direction: 'asc' };
      if (prev.direction === 'asc') return { col, direction: 'desc' };
      return null;
    });
  }, []);

  const handleSetColumnFilter = useCallback((col: number, query: string) => {
    setColumnFilters((prev) => {
      const next = prev.filter((f) => f.col !== col);
      if (query.trim()) {
        next.push({ col, query: query.trim() });
      }
      return next;
    });
  }, []);

  const handleJumpRowSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const num = parseInt(jumpRowInput, 10);
    if (!Number.isFinite(num) || visibleRowCount === 0) return;
    const targetRow = Math.max(0, Math.min(visibleRowCount - 1, num - 1));
    setSelection({
      startRow: targetRow,
      startCol: activeCell.col,
      endRow: targetRow,
      endCol: activeCell.col,
    });
    setActiveCell({ row: targetRow, col: activeCell.col });
    gridRef.current?.scrollToCell(targetRow, activeCell.col);
    gridRef.current?.focusGrid();
    setJumpRowInput('');
  };

  const handleExport = async (format: 'csv' | 'xlsx') => {
    const activeSheetName = sheets[activeSheetIndex]?.name ?? 'Sheet1';
    showToast(`Exporting ${visibleRowCount.toLocaleString()} rows as .${format}...`, undefined, 'info');
    const res = await exportVisible(format, activeSheetName);
    const url = URL.createObjectURL(res.blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = res.fileName;
    a.click();
    URL.revokeObjectURL(url);
    showToast(`Exported ${res.fileName}`, `${visibleRowCount.toLocaleString()} rows saved`, 'success');
  };

  const activeCellValue = useMemo(() => {
    void cacheTick;
    return getCellValue(activeCell.row, activeCell.col);
  }, [cacheTick, getCellValue, activeCell.row, activeCell.col]);

  const isFiltered =
    (searchQuery.trim().length > 0 && filterMode === 'filter') || columnFilters.length > 0;

  const selectedRowsCount = normSelection.maxRow - normSelection.minRow + 1;
  const selectedColsCount = normSelection.maxCol - normSelection.minCol + 1;

  // Global window drag-drop so users can drop a new Excel file anytime
  const handleGlobalDragOver = (e: React.DragEvent) => {
    if (!summary) return;
    e.preventDefault();
    setIsDraggingOverlay(true);
  };

  const handleGlobalDrop = (e: React.DragEvent) => {
    if (!summary) return;
    e.preventDefault();
    setIsDraggingOverlay(false);
    const file = e.dataTransfer.files?.[0];
    if (file) handleOpenFile(file);
  };

  return (
    <div
      className="app-shell"
      onDragOver={handleGlobalDragOver}
      onDragLeave={(e) => {
        if (e.currentTarget === e.target) setIsDraggingOverlay(false);
      }}
      onDrop={handleGlobalDrop}
    >
      {/* Hidden File Picker for Quick Re-Open */}
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xlsm,.xls,.xlsb,.csv,.tsv,.ods,.txt"
        hidden
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) handleOpenFile(f);
          e.target.value = '';
        }}
      />

      {/* Top Application Header */}
      <header className="top-header">
        <div className="header-left">
          <button
            type="button"
            className="brand-logo"
            onClick={summary ? closeFile : undefined}
            title={summary ? 'Back to home' : 'SheetFlash'}
          >
            <div className="brand-icon">
              <FileSpreadsheet size={18} />
            </div>
            <span className="brand-name">SheetFlash</span>
          </button>

          {summary && (
            <>
              <span className="header-divider" />
              <div className="file-badge">
                <span className="file-name" title={summary.fileName}>
                  {summary.fileName}
                </span>
                <span className="file-meta-pill">{formatBytes(summary.fileSize)}</span>
                {sheetLoadTimeMs !== null && !isStreamingSheet && (
                  <span className="speed-pill" title={summary.engine}>
                    <Zap size={12} />
                    Opened in {formatDuration(sheetLoadTimeMs)}
                  </span>
                )}
                {isStreamingSheet && (
                  <span className="streaming-pill">
                    <Loader2 size={12} className="spin" />
                    {progress.stage || 'Streaming...'}
                  </span>
                )}
              </div>
            </>
          )}
        </div>

        <div className="header-right">
          {summary && (
            <button
              type="button"
              className="btn-header"
              onClick={() => fileInputRef.current?.click()}
            >
              <FolderOpen size={15} />
              <span>Open Another File</span>
            </button>
          )}
          <button
            type="button"
            className="btn-icon"
            onClick={() => setDarkMode((d) => !d)}
            title={darkMode ? 'Switch to light theme' : 'Switch to dark theme'}
            aria-label="Toggle theme"
          >
            {darkMode ? <Sun size={16} /> : <Moon size={16} />}
          </button>
        </div>
      </header>

      {/* Main Workspace */}
      {!summary ? (
        <DropZoneLanding
          onFileSelect={handleOpenFile}
          onLoadSample={handleOpenSample}
          error={error}
        />
      ) : (
        <main className="workbench">
          {/* Primary Toolbar: Search, Filter, Jump, Copy-to-Excel */}
          <div className="toolbar">
            <div className="toolbar-group search-group">
              <div className="search-input-wrap">
                <Search size={15} className="search-icon" />
                <input
                  ref={searchInputRef}
                  type="text"
                  placeholder="Search across all cells (Ctrl+F)..."
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      e.preventDefault();
                      void handleFindMatch(e.shiftKey ? 'prev' : 'next');
                    }
                  }}
                />
                {searchQuery && (
                  <button
                    type="button"
                    className="search-clear"
                    onClick={() => setSearchQuery('')}
                    title="Clear search"
                  >
                    <X size={13} />
                  </button>
                )}
              </div>

              <div className="segmented-control" title="Choose whether search hides non-matching rows or highlights matches">
                <button
                  type="button"
                  className={filterMode === 'filter' ? 'active' : ''}
                  onClick={() => setFilterMode('filter')}
                >
                  Filter
                </button>
                <button
                  type="button"
                  className={filterMode === 'highlight' ? 'active' : ''}
                  onClick={() => setFilterMode('highlight')}
                >
                  Find
                </button>
              </div>

              <button
                type="button"
                className={`btn-toggle ${caseSensitive ? 'active' : ''}`}
                onClick={() => setCaseSensitive((c) => !c)}
                title="Match Case"
              >
                Aa
              </button>

              {searchQuery.trim() && (
                <div className="match-nav">
                  <span className="match-count">
                    {matchCount.toLocaleString()} {filterMode === 'filter' ? 'rows' : 'matches'}
                    {filterTimeMs !== null ? ` (${Math.round(filterTimeMs)}ms)` : ''}
                  </span>
                  <button
                    type="button"
                    className="btn-icon-sm"
                    onClick={() => void handleFindMatch('prev')}
                    title="Previous match (Shift+Enter)"
                  >
                    <ChevronUp size={15} />
                  </button>
                  <button
                    type="button"
                    className="btn-icon-sm"
                    onClick={() => void handleFindMatch('next')}
                    title="Next match (Enter)"
                  >
                    <ChevronDown size={15} />
                  </button>
                </div>
              )}
            </div>

            <div className="toolbar-group utilities-group">
              <form className="jump-row-form" onSubmit={handleJumpRowSubmit}>
                <Hash size={13} />
                <input
                  type="number"
                  min={1}
                  max={Math.max(1, visibleRowCount)}
                  placeholder="Go to row..."
                  value={jumpRowInput}
                  onChange={(e) => setJumpRowInput(e.target.value)}
                />
              </form>

              <button
                type="button"
                className={`btn-toggle ${freezeHeaderRow ? 'active' : ''}`}
                onClick={() => setFreezeHeaderRow((f) => !f)}
                title="Pin Row 1 as sticky header while scrolling"
              >
                <Pin size={13} />
                <span>Freeze Row 1</span>
              </button>
            </div>

            <div className="toolbar-group copy-group">
              <button
                type="button"
                className="btn-copy-primary"
                disabled={isCopying || visibleRowCount === 0}
                onClick={() => void handleCopySelection(false)}
                title="Copy selected cells in Excel TSV format (Ctrl+C)"
              >
                {isCopying ? <Loader2 size={15} className="spin" /> : <Copy size={15} />}
                <span>
                  Copy Selection
                  {selectedRowsCount * selectedColsCount > 1
                    ? ` (${selectedRowsCount.toLocaleString()}×${selectedColsCount})`
                    : ''}
                </span>
              </button>

              <button
                type="button"
                className="btn-copy-secondary"
                disabled={isCopying || visibleRowCount === 0}
                onClick={() => void handleCopySelection(true)}
                title="Copy selected cells with column header row included"
              >
                <Table2 size={14} />
                <span>+ Headers</span>
              </button>

              <button
                type="button"
                className="btn-copy-secondary"
                disabled={isCopying || visibleRowCount === 0}
                onClick={() => void handleCopyAllVisible()}
                title={
                  isFiltered
                    ? 'Copy all filtered rows for instant Excel paste'
                    : 'Copy entire sheet for instant Excel paste'
                }
              >
                <ClipboardCopy size={14} />
                <span>{isFiltered ? 'Copy Filtered' : 'Copy All'}</span>
              </button>

              <button
                type="button"
                className="btn-toolbar-ghost"
                disabled={visibleRowCount === 0}
                onClick={() => void handleExport('xlsx')}
                title="Download current view as a clean .xlsx file"
              >
                <Download size={14} />
                <span>.XLSX</span>
              </button>
            </div>
          </div>

          {/* Active Column Filters / Sort Strip */}
          {(columnFilters.length > 0 || sort !== null) && (
            <div className="active-filters-bar">
              <span className="filters-label">
                <Filter size={13} /> Active view:
              </span>
              {columnFilters.map((f) => (
                <span key={f.col} className="filter-chip">
                  Col {colIndexToLetter(f.col)} contains &ldquo;{f.query}&rdquo;
                  <button type="button" onClick={() => handleSetColumnFilter(f.col, '')}>
                    <X size={12} />
                  </button>
                </span>
              ))}
              {sort && (
                <span className="filter-chip sort-chip">
                  Sorted by {colIndexToLetter(sort.col)} (
                  {sort.direction === 'asc' ? 'A → Z' : 'Z → A'})
                  <button type="button" onClick={() => setSort(null)}>
                    <X size={12} />
                  </button>
                </span>
              )}
              <button
                type="button"
                className="clear-filters-btn"
                onClick={() => {
                  setColumnFilters([]);
                  setSort(null);
                  setSearchQuery('');
                }}
              >
                Reset All
              </button>
            </div>
          )}

          {/* Excel-Style Formula / Cell Inspector Bar */}
          <div className="formula-bar">
            <div className="name-box" title="Selected range">
              {formatRangeAddress(selection)}
            </div>
            <div className="fx-badge">fx</div>
            <div className="formula-value" title={activeCellValue}>
              {activeCellValue || <span className="formula-placeholder">(empty cell)</span>}
            </div>
            {activeCellValue && (
              <button
                type="button"
                className="btn-copy-cell-inline"
                onClick={() => void handleCopySingleCell(activeCellValue)}
                title={`Copy ${formatCellAddress(activeCell.row, activeCell.col)}`}
              >
                <Copy size={13} />
                <span>Copy Cell</span>
              </button>
            )}
          </div>

          {/* Streaming Progress Bar */}
          {isStreamingSheet && (
            <div className="stream-progress-track">
              <div
                className="stream-progress-fill"
                style={{ width: `${Math.max(12, progress.percent)}%` }}
              />
            </div>
          )}

          {/* Error Banner */}
          {error && (
            <div className="inline-error">
              <span>{error}</span>
            </div>
          )}

          {/* 2D Virtualized Spreadsheet Grid */}
          <VirtualGrid
            ref={gridRef}
            visibleRowCount={visibleRowCount}
            colCount={colCount}
            colWidths={colWidths}
            onColWidthsChange={setColWidths}
            cacheTick={cacheTick}
            getRow={getRow}
            ensureRangeLoaded={ensureRangeLoaded}
            selection={selection}
            activeCell={activeCell}
            onSelectionChange={(range, active) => {
              setSelection(range);
              setActiveCell(active);
            }}
            copiedRange={copiedRange}
            freezeHeaderRow={freezeHeaderRow}
            searchQuery={searchQuery}
            caseSensitive={caseSensitive}
            sort={sort}
            onToggleSort={handleToggleSort}
            columnFilters={columnFilters}
            onSetColumnFilter={handleSetColumnFilter}
            onCopySelection={(incHdr) => void handleCopySelection(incHdr)}
            onCopySingleCell={(val) => void handleCopySingleCell(val)}
            onJumpEdge={jumpEdge}
          />

          {/* Bottom Sheet Tabs & Live Excel Telemetry Status Bar */}
          <footer className="bottom-bar">
            <div className="sheet-tabs" role="tablist" aria-label="Workbook sheets">
              {sheets.map((sheet) => {
                const isActive = sheet.index === activeSheetIndex;
                return (
                  <button
                    key={sheet.index}
                    type="button"
                    role="tab"
                    aria-selected={isActive}
                    className={`sheet-tab ${isActive ? 'active' : ''}`}
                    onClick={() => handleSwitchSheet(sheet.index)}
                  >
                    {sheet.loading && <Loader2 size={12} className="spin" />}
                    <span>{sheet.name}</span>
                    {sheet.loaded && (
                      <span className="sheet-tab-count">
                        {sheet.rowCount.toLocaleString()}
                      </span>
                    )}
                  </button>
                );
              })}
            </div>

            <div className="status-telemetry">
              {stats && stats.cellCount > 1 && (
                <div className="status-stats">
                  <span>
                    Cells: <strong>{stats.cellCount.toLocaleString()}</strong>
                  </span>
                  <span>
                    Count: <strong>{stats.nonEmptyCount.toLocaleString()}</strong>
                  </span>
                  {stats.numericCount > 0 && (
                    <>
                      <span>
                        Sum: <strong>{formatNumber(stats.sum)}</strong>
                      </span>
                      <span>
                        Avg: <strong>{formatNumber(stats.avg)}</strong>
                      </span>
                      <span>
                        Min/Max:{' '}
                        <strong>
                          {formatNumber(stats.min)} / {formatNumber(stats.max)}
                        </strong>
                      </span>
                    </>
                  )}
                </div>
              )}

              <div className="status-rows-count">
                {visibleRowCount !== totalRowCount ? (
                  <>
                    Showing <strong>{visibleRowCount.toLocaleString()}</strong> of{' '}
                    <strong>{totalRowCount.toLocaleString()}</strong> rows
                  </>
                ) : (
                  <>
                    <strong>{totalRowCount.toLocaleString()}</strong> rows ×{' '}
                    <strong>{colCount}</strong> cols
                  </>
                )}
              </div>
            </div>
          </footer>
        </main>
      )}

      {/* Drag-Drop Replacement Overlay */}
      {isDraggingOverlay && summary && (
        <div
          className="drop-overlay"
          onDragLeave={() => setIsDraggingOverlay(false)}
          onDrop={handleGlobalDrop}
        >
          <div className="drop-overlay-card">
            <FileSpreadsheet size={44} />
            <h2>Drop Excel or CSV file to open instantly</h2>
            <p>Current workbook will be replaced with the new file</p>
          </div>
        </div>
      )}

      {/* Copy / Export Confirmation Toast */}
      {toast && (
        <div className={`toast toast-${toast.kind}`} role="status">
          <div className="toast-icon">
            {toast.kind === 'success' ? <Check size={16} /> : <ClipboardCopy size={16} />}
          </div>
          <div className="toast-body">
            <div className="toast-title">{toast.message}</div>
            {toast.detail && <div className="toast-detail">{toast.detail}</div>}
            {toast.pendingCopyText && (
              <button
                type="button"
                className="toast-action-btn"
                onClick={async () => {
                  const ok = await writeTextToClipboard(toast.pendingCopyText!);
                  if (ok.ok) {
                    showToast('Copied to clipboard!', 'Now press Ctrl+V inside Excel', 'success');
                  }
                }}
              >
                Click Here to Complete Copy
              </button>
            )}
          </div>
          <button
            type="button"
            className="toast-close"
            onClick={() => setToast(null)}
            aria-label="Dismiss"
          >
            <X size={14} />
          </button>
        </div>
      )}
    </div>
  );
}

export default App;
