import React, {
  forwardRef,
  useCallback,
  useEffect,
  useImperativeHandle,
  useMemo,
  useRef,
  useState,
} from 'react';
import {
  ArrowDown,
  ArrowUp,
  ArrowUpDown,
  Copy,
  Filter,
  Table2,
  X,
} from 'lucide-react';
import type {
  CellCoords,
  ColumnFilter,
  NormalizedRange,
  SelectionRange,
  SortSpec,
} from '../types/sheet';
import { colIndexToLetter, normalizeRange } from '../utils/excel';

const ROW_HEIGHT = 28;
const COL_HEADER_HEIGHT = 28;
const ROW_NUM_WIDTH = 64;
const OVERSCAN_ROWS = 10;
const OVERSCAN_COLS = 3;
// Browser CSS height limit safeguard (~10M px)
const MAX_SCROLL_HEIGHT = 10_000_000;

export interface VirtualGridHandle {
  scrollToCell: (row: number, col: number) => void;
  focusGrid: () => void;
}

interface VirtualGridProps {
  visibleRowCount: number;
  colCount: number;
  colWidths: number[];
  onColWidthsChange: (widths: number[]) => void;
  cacheTick: number;
  getRow: (viewRow: number) => { cells: string[] | null; originalRowNum: number };
  ensureRangeLoaded: (startRow: number, endRow: number) => void;
  selection: SelectionRange;
  activeCell: CellCoords;
  onSelectionChange: (range: SelectionRange, active: CellCoords) => void;
  copiedRange: NormalizedRange | null;
  freezeHeaderRow: boolean;
  searchQuery: string;
  caseSensitive: boolean;
  sort: SortSpec | null;
  onToggleSort: (col: number, forcedDir?: 'asc' | 'desc') => void;
  columnFilters: ColumnFilter[];
  onSetColumnFilter: (col: number, query: string) => void;
  onCopySelection: (includeHeaders?: boolean) => void;
  onCopySingleCell: (value: string) => void;
  onJumpEdge: (row: number, col: number, dRow: number, dCol: number) => Promise<{ row: number; col: number }>;
  wrapText?: boolean;
}

interface ContextMenuState {
  x: number;
  y: number;
  row: number;
  col: number;
  value: string;
}

function findStartCol(offsets: number[], scrollLeft: number): number {
  let lo = 0;
  let hi = offsets.length - 1;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (offsets[mid + 1] <= scrollLeft) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

export const VirtualGrid = forwardRef<VirtualGridHandle, VirtualGridProps>(function VirtualGrid(
  {
    visibleRowCount,
    colCount,
    colWidths,
    onColWidthsChange,
    cacheTick,
    getRow,
    ensureRangeLoaded,
    selection,
    activeCell,
    onSelectionChange,
    copiedRange,
    freezeHeaderRow,
    searchQuery,
    caseSensitive,
    sort,
    onToggleSort,
    columnFilters,
    onSetColumnFilter,
    onCopySelection,
    onCopySingleCell,
    onJumpEdge,
  },
  ref
) {
  const containerRef = useRef<HTMLDivElement>(null);
  const [viewport, setViewport] = useState({ width: 1000, height: 600 });
  const [scrollTop, setScrollTop] = useState(0);
  const [scrollLeft, setScrollLeft] = useState(0);

  // Drag selection state
  const dragModeRef = useRef<'none' | 'cell' | 'col' | 'row'>('none');
  const dragAnchorRef = useRef<CellCoords>({ row: 0, col: 0 });

  // Column resize state
  const resizeStateRef = useRef<{ col: number; startX: number; startWidth: number } | null>(null);

  // Filter popover state
  const [filterPopover, setFilterPopover] = useState<{ col: number; x: number; y: number } | null>(
    null
  );
  const [filterDraft, setFilterDraft] = useState('');

  // Context menu state
  const [contextMenu, setContextMenu] = useState<ContextMenuState | null>(null);

  // Compute cumulative column offsets
  const { colOffsets, totalWidth } = useMemo(() => {
    const offsets = new Array<number>(colCount + 1);
    offsets[0] = 0;
    for (let c = 0; c < colCount; c++) {
      offsets[c + 1] = offsets[c] + (colWidths[c] ?? 110);
    }
    return { colOffsets: offsets, totalWidth: offsets[colCount] ?? 0 };
  }, [colCount, colWidths]);

  // Frozen header logic: if enabled and rows exist, row 0 is pinned above scrollable body
  const hasFrozenRow = freezeHeaderRow && visibleRowCount > 0;
  const bodyStartRow = hasFrozenRow ? 1 : 0;
  const bodyRowCount = Math.max(0, visibleRowCount - bodyStartRow);
  const stickyTopHeight = COL_HEADER_HEIGHT + (hasFrozenRow ? ROW_HEIGHT : 0);

  // Virtual height scaling for >350,000 rows (supports 1,048,576+ rows cleanly!)
  const realBodyHeight = bodyRowCount * ROW_HEIGHT;
  const scrollBodyHeight = Math.min(realBodyHeight, MAX_SCROLL_HEIGHT);
  const bodyViewportHeight = Math.max(1, viewport.height - stickyTopHeight);
  const maxScrollTop = Math.max(0, scrollBodyHeight - bodyViewportHeight);
  const maxRealScrollTop = Math.max(0, realBodyHeight - bodyViewportHeight);

  const realScrollTop =
    maxScrollTop > 0 && realBodyHeight > MAX_SCROLL_HEIGHT
      ? (scrollTop / maxScrollTop) * maxRealScrollTop
      : scrollTop;

  const firstBodyIdx = Math.max(0, Math.floor(realScrollTop / ROW_HEIGHT) - OVERSCAN_ROWS);
  const visibleBodyRows = Math.ceil(bodyViewportHeight / ROW_HEIGHT) + OVERSCAN_ROWS * 2;
  const lastBodyIdx = Math.min(Math.max(0, bodyRowCount - 1), firstBodyIdx + visibleBodyRows);

  const firstViewRow = bodyStartRow + firstBodyIdx;
  const lastViewRow = bodyStartRow + lastBodyIdx;

  // Horizontal visible column range
  const bodyViewportWidth = Math.max(1, viewport.width - ROW_NUM_WIDTH);
  const startCol = Math.max(0, findStartCol(colOffsets, scrollLeft) - OVERSCAN_COLS);
  let endCol = startCol;
  while (endCol < colCount - 1 && colOffsets[endCol] < scrollLeft + bodyViewportWidth) {
    endCol++;
  }
  endCol = Math.min(Math.max(0, colCount - 1), endCol + OVERSCAN_COLS);

  // Observe container resize
  useEffect(() => {
    const el = containerRef.current;
    if (!el) return;
    const updateSize = () => {
      setViewport({ width: el.clientWidth, height: el.clientHeight });
    };
    updateSize();
    const ro = new ResizeObserver(updateSize);
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  // Trigger Worker page loads whenever visible row range shifts
  useEffect(() => {
    if (visibleRowCount === 0) return;
    if (hasFrozenRow) {
      ensureRangeLoaded(0, 0);
    }
    if (bodyRowCount > 0) {
      ensureRangeLoaded(firstViewRow, lastViewRow);
    }
  }, [firstViewRow, lastViewRow, visibleRowCount, bodyRowCount, hasFrozenRow, ensureRangeLoaded]);

  const scrollToCell = useCallback(
    (targetRow: number, targetCol: number) => {
      const el = containerRef.current;
      if (!el) return;

      // Vertical scroll
      if (!(hasFrozenRow && targetRow === 0)) {
        const bodyIdx = Math.max(0, targetRow - bodyStartRow);
        const cellTop = bodyIdx * ROW_HEIGHT;
        const cellBottom = cellTop + ROW_HEIGHT;

        let newRealTop = realScrollTop;
        if (cellTop < realScrollTop) {
          newRealTop = cellTop;
        } else if (cellBottom > realScrollTop + bodyViewportHeight) {
          newRealTop = cellBottom - bodyViewportHeight;
        }

        if (newRealTop !== realScrollTop) {
          const targetScrollTop =
            maxRealScrollTop > 0 && realBodyHeight > MAX_SCROLL_HEIGHT
              ? (newRealTop / maxRealScrollTop) * maxScrollTop
              : newRealTop;
          el.scrollTop = Math.max(0, targetScrollTop);
        }
      }

      // Horizontal scroll
      const colLeft = colOffsets[targetCol] ?? 0;
      const colRight = colOffsets[targetCol + 1] ?? colLeft + 100;
      if (colLeft < el.scrollLeft) {
        el.scrollLeft = colLeft;
      } else if (colRight > el.scrollLeft + bodyViewportWidth) {
        el.scrollLeft = Math.max(0, colRight - bodyViewportWidth);
      }
    },
    [
      hasFrozenRow,
      bodyStartRow,
      realScrollTop,
      bodyViewportHeight,
      maxRealScrollTop,
      realBodyHeight,
      maxScrollTop,
      colOffsets,
      bodyViewportWidth,
    ]
  );

  useImperativeHandle(
    ref,
    () => ({
      scrollToCell,
      focusGrid: () => containerRef.current?.focus(),
    }),
    [scrollToCell]
  );

  // Close menus on outside click
  useEffect(() => {
    const close = () => {
      setContextMenu(null);
    };
    window.addEventListener('click', close);
    return () => window.removeEventListener('click', close);
  }, []);

  // Global mouseup ends drag selection or column resize
  useEffect(() => {
    const handleMouseUp = () => {
      dragModeRef.current = 'none';
      resizeStateRef.current = null;
      document.body.style.cursor = '';
    };

    const handleMouseMove = (e: MouseEvent) => {
      if (resizeStateRef.current) {
        const { col, startX, startWidth } = resizeStateRef.current;
        const nextW = Math.max(54, Math.min(600, startWidth + (e.clientX - startX)));
        const next = [...colWidths];
        next[col] = nextW;
        onColWidthsChange(next);
      }
    };

    window.addEventListener('mouseup', handleMouseUp);
    window.addEventListener('mousemove', handleMouseMove);
    return () => {
      window.removeEventListener('mouseup', handleMouseUp);
      window.removeEventListener('mousemove', handleMouseMove);
    };
  }, [colWidths, onColWidthsChange]);

  const handleScroll = useCallback((e: React.UIEvent<HTMLDivElement>) => {
    const el = e.currentTarget;
    setScrollTop(el.scrollTop);
    setScrollLeft(el.scrollLeft);
    setContextMenu(null);
  }, []);

  const normSelection = useMemo(() => normalizeRange(selection), [selection]);
  const filterMap = useMemo(() => {
    const m = new Map<number, string>();
    for (const f of columnFilters) {
      if (f.query.trim()) m.set(f.col, f.query);
    }
    return m;
  }, [columnFilters]);

  // Cell pointer handlers
  const handleCellMouseDown = (row: number, col: number, e: React.MouseEvent) => {
    if (e.button === 2) {
      // Right-click: if outside selection, move selection to clicked cell
      if (
        row < normSelection.minRow ||
        row > normSelection.maxRow ||
        col < normSelection.minCol ||
        col > normSelection.maxCol
      ) {
        onSelectionChange({ startRow: row, startCol: col, endRow: row, endCol: col }, { row, col });
      }
      return;
    }
    if (e.button !== 0) return;

    setContextMenu(null);
    setFilterPopover(null);
    containerRef.current?.focus({ preventScroll: true });

    if (e.shiftKey) {
      onSelectionChange(
        {
          startRow: activeCell.row,
          startCol: activeCell.col,
          endRow: row,
          endCol: col,
        },
        activeCell
      );
    } else {
      dragModeRef.current = 'cell';
      dragAnchorRef.current = { row, col };
      onSelectionChange({ startRow: row, startCol: col, endRow: row, endCol: col }, { row, col });
    }
  };

  const handleCellMouseEnter = (row: number, col: number) => {
    if (dragModeRef.current === 'cell') {
      const anchor = dragAnchorRef.current;
      onSelectionChange(
        { startRow: anchor.row, startCol: anchor.col, endRow: row, endCol: col },
        anchor
      );
    }
  };

  const handleColHeaderMouseDown = (col: number, e: React.MouseEvent) => {
    if (e.button !== 0 || visibleRowCount === 0) return;
    setContextMenu(null);
    containerRef.current?.focus({ preventScroll: true });
    const lastR = visibleRowCount - 1;
    if (e.shiftKey) {
      onSelectionChange(
        { startRow: 0, startCol: activeCell.col, endRow: lastR, endCol: col },
        { row: 0, col: activeCell.col }
      );
    } else {
      dragModeRef.current = 'col';
      dragAnchorRef.current = { row: 0, col };
      onSelectionChange(
        { startRow: 0, startCol: col, endRow: lastR, endCol: col },
        { row: 0, col }
      );
    }
  };

  const handleColHeaderMouseEnter = (col: number) => {
    if (dragModeRef.current === 'col' && visibleRowCount > 0) {
      const anchor = dragAnchorRef.current;
      onSelectionChange(
        { startRow: 0, startCol: anchor.col, endRow: visibleRowCount - 1, endCol: col },
        anchor
      );
    }
  };

  const handleRowHeaderMouseDown = (row: number, e: React.MouseEvent) => {
    if (e.button !== 0 || colCount === 0) return;
    setContextMenu(null);
    containerRef.current?.focus({ preventScroll: true });
    const lastC = colCount - 1;
    if (e.shiftKey) {
      onSelectionChange(
        { startRow: activeCell.row, startCol: 0, endRow: row, endCol: lastC },
        { row: activeCell.row, col: 0 }
      );
    } else {
      dragModeRef.current = 'row';
      dragAnchorRef.current = { row, col: 0 };
      onSelectionChange(
        { startRow: row, startCol: 0, endRow: row, endCol: lastC },
        { row, col: 0 }
      );
    }
  };

  const handleRowHeaderMouseEnter = (row: number) => {
    if (dragModeRef.current === 'row' && colCount > 0) {
      const anchor = dragAnchorRef.current;
      onSelectionChange(
        { startRow: anchor.row, startCol: 0, endRow: row, endCol: colCount - 1 },
        anchor
      );
    }
  };

  const handleSelectAll = () => {
    if (visibleRowCount === 0 || colCount === 0) return;
    containerRef.current?.focus({ preventScroll: true });
    onSelectionChange(
      { startRow: 0, startCol: 0, endRow: visibleRowCount - 1, endCol: colCount - 1 },
      { row: 0, col: 0 }
    );
  };

  // Excel keyboard navigation & shortcuts
  const handleKeyDown = async (e: React.KeyboardEvent<HTMLDivElement>) => {
    if (visibleRowCount === 0 || colCount === 0) return;

    const isMod = e.ctrlKey || e.metaKey;

    if (isMod && (e.key === 'c' || e.key === 'C')) {
      e.preventDefault();
      onCopySelection(false);
      return;
    }

    if (isMod && (e.key === 'a' || e.key === 'A')) {
      e.preventDefault();
      handleSelectAll();
      return;
    }

    const arrows: Record<string, [number, number]> = {
      ArrowUp: [-1, 0],
      ArrowDown: [1, 0],
      ArrowLeft: [0, -1],
      ArrowRight: [0, 1],
    };

    if (e.key in arrows) {
      e.preventDefault();
      const [dr, dc] = arrows[e.key];
      const baseRow = e.shiftKey ? selection.endRow : activeCell.row;
      const baseCol = e.shiftKey ? selection.endCol : activeCell.col;

      let nextRow = baseRow + dr;
      let nextCol = baseCol + dc;

      if (isMod) {
        const edge = await onJumpEdge(baseRow, baseCol, dr, dc);
        nextRow = edge.row;
        nextCol = edge.col;
      }

      nextRow = Math.max(0, Math.min(visibleRowCount - 1, nextRow));
      nextCol = Math.max(0, Math.min(colCount - 1, nextCol));

      if (e.shiftKey) {
        onSelectionChange(
          {
            startRow: selection.startRow,
            startCol: selection.startCol,
            endRow: nextRow,
            endCol: nextCol,
          },
          activeCell
        );
      } else {
        onSelectionChange(
          { startRow: nextRow, startCol: nextCol, endRow: nextRow, endCol: nextCol },
          { row: nextRow, col: nextCol }
        );
      }
      scrollToCell(nextRow, nextCol);
      return;
    }

    if (e.key === 'PageDown' || e.key === 'PageUp') {
      e.preventDefault();
      const pageRows = Math.max(1, Math.floor(bodyViewportHeight / ROW_HEIGHT) - 1);
      const delta = e.key === 'PageDown' ? pageRows : -pageRows;
      const nextRow = Math.max(0, Math.min(visibleRowCount - 1, activeCell.row + delta));
      onSelectionChange(
        { startRow: nextRow, startCol: activeCell.col, endRow: nextRow, endCol: activeCell.col },
        { row: nextRow, col: activeCell.col }
      );
      scrollToCell(nextRow, activeCell.col);
      return;
    }

    if (e.key === 'Home') {
      e.preventDefault();
      const nextRow = isMod ? 0 : activeCell.row;
      onSelectionChange(
        { startRow: nextRow, startCol: 0, endRow: nextRow, endCol: 0 },
        { row: nextRow, col: 0 }
      );
      scrollToCell(nextRow, 0);
      return;
    }

    if (e.key === 'End' && isMod) {
      e.preventDefault();
      const lastR = visibleRowCount - 1;
      const lastC = colCount - 1;
      onSelectionChange(
        { startRow: lastR, startCol: lastC, endRow: lastR, endCol: lastC },
        { row: lastR, col: lastC }
      );
      scrollToCell(lastR, lastC);
    }
  };

  // Highlight search match inside cell text cleanly
  const trimmedSearch = searchQuery.trim();
  const searchLower = caseSensitive ? trimmedSearch : trimmedSearch.toLowerCase();

  const renderCellContent = (val: string) => {
    if (!val) return null;
    if (!trimmedSearch) return val;

    const hay = caseSensitive ? val : val.toLowerCase();
    const idx = hay.indexOf(searchLower);
    if (idx === -1) return val;

    return (
      <>
        {val.slice(0, idx)}
        <mark className="search-mark">{val.slice(idx, idx + trimmedSearch.length)}</mark>
        {val.slice(idx + trimmedSearch.length)}
      </>
    );
  };

  // Check if a numeric-looking string should be right-aligned (Excel convention)
  const isNumericString = (val: string): boolean => {
    if (!val || val.length > 24) return false;
    const c0 = val.charCodeAt(0);
    if (!((c0 >= 48 && c0 <= 57) || c0 === 45 || c0 === 43 || c0 === 46)) return false;
    // Don't right-align ISO dates like 2025-01-15
    if (val.includes('-') && val.indexOf('-', 1) !== -1) return false;
    const cleaned = val.replace(/[,%]/g, '');
    return cleaned !== '' && !Number.isNaN(Number(cleaned));
  };

  const openContextMenu = (e: React.MouseEvent, row: number, col: number, value: string) => {
    e.preventDefault();
    setContextMenu({
      x: Math.min(e.clientX, window.innerWidth - 230),
      y: Math.min(e.clientY, window.innerHeight - 220),
      row,
      col,
      value,
    });
  };

  // Render visible columns slice
  const visibleCols: number[] = [];
  for (let c = startCol; c <= endCol; c++) {
    visibleCols.push(c);
  }

  // Render visible body rows
  const renderedRows: React.ReactNode[] = [];
  // Depend on cacheTick so newly fetched pages re-render immediately
  void cacheTick;

  if (bodyRowCount > 0) {
    // Visual offset shift when scroll scaling is active
    const virtualShift = scrollTop - realScrollTop;

    for (let bodyIdx = firstBodyIdx; bodyIdx <= lastBodyIdx; bodyIdx++) {
      const viewRow = bodyStartRow + bodyIdx;
      const { cells, originalRowNum } = getRow(viewRow);
      const top = bodyIdx * ROW_HEIGHT + virtualShift;
      const isRowInSel = viewRow >= normSelection.minRow && viewRow <= normSelection.maxRow;

      renderedRows.push(
        <div
          key={viewRow}
          className={`grid-row ${bodyIdx % 2 === 1 ? 'grid-row-alt' : ''}`}
          style={{
            transform: `translate3d(0, ${top}px, 0)`,
            height: ROW_HEIGHT,
            width: ROW_NUM_WIDTH + totalWidth,
          }}
        >
          {/* Sticky Row Number */}
          <div
            className={`row-num-cell ${isRowInSel ? 'header-selected' : ''}`}
            style={{ width: ROW_NUM_WIDTH, height: ROW_HEIGHT }}
            onMouseDown={(e) => handleRowHeaderMouseDown(viewRow, e)}
            onMouseEnter={() => handleRowHeaderMouseEnter(viewRow)}
            title={`Excel Row ${originalRowNum}`}
          >
            {originalRowNum}
          </div>

          {/* Virtualized Cells */}
          {visibleCols.map((col) => {
            const val = cells ? cells[col] ?? '' : '';
            const isSelected =
              isRowInSel && col >= normSelection.minCol && col <= normSelection.maxCol;
            const isActive = viewRow === activeCell.row && col === activeCell.col;
            const isCopied =
              copiedRange !== null &&
              viewRow >= copiedRange.minRow &&
              viewRow <= copiedRange.maxRow &&
              col >= copiedRange.minCol &&
              col <= copiedRange.maxCol;
            const isNum = !trimmedSearch && isNumericString(val);

            return (
              <div
                key={col}
                className={`grid-cell ${isSelected ? 'cell-selected' : ''} ${
                  isActive ? 'cell-active' : ''
                } ${isCopied ? 'cell-copied' : ''} ${isNum ? 'cell-num' : ''} ${
                  cells === null ? 'cell-loading' : ''
                }`}
                style={{
                  left: ROW_NUM_WIDTH + colOffsets[col],
                  width: colWidths[col] ?? 110,
                  height: ROW_HEIGHT,
                }}
                onMouseDown={(e) => handleCellMouseDown(viewRow, col, e)}
                onMouseEnter={() => handleCellMouseEnter(viewRow, col)}
                onContextMenu={(e) => openContextMenu(e, viewRow, col, val)}
              >
                {cells === null ? (
                  <span className="cell-skeleton" />
                ) : (
                  renderCellContent(val)
                )}
              </div>
            );
          })}
        </div>
      );
    }
  }

  // Frozen header row (Row 0)
  const frozenRowData = hasFrozenRow ? getRow(0) : null;

  return (
    <div className="grid-wrapper">
      <div
        ref={containerRef}
        className="grid-scroll-container"
        tabIndex={0}
        onScroll={handleScroll}
        onKeyDown={handleKeyDown}
        role="grid"
        aria-rowcount={visibleRowCount}
        aria-colcount={colCount}
      >
        {/* Sticky Top Header Container (Column Letters + Optional Frozen Row 1) */}
        <div
          className="grid-sticky-top"
          style={{
            width: ROW_NUM_WIDTH + totalWidth,
            height: stickyTopHeight,
          }}
        >
          {/* Column Letters Row */}
          <div className="col-header-row" style={{ height: COL_HEADER_HEIGHT }}>
            {/* Top-left Select All Corner */}
            <button
              type="button"
              className="corner-select-all"
              style={{ width: ROW_NUM_WIDTH, height: COL_HEADER_HEIGHT }}
              onClick={handleSelectAll}
              title="Select All (Ctrl+A)"
            >
              <span className="corner-triangle" />
            </button>

            {visibleCols.map((col) => {
              const isColInSel = col >= normSelection.minCol && col <= normSelection.maxCol;
              const isSorted = sort?.col === col;
              const activeFilter = filterMap.get(col);
              const w = colWidths[col] ?? 110;

              return (
                <div
                  key={col}
                  className={`col-header-cell ${isColInSel ? 'header-selected' : ''}`}
                  style={{
                    left: ROW_NUM_WIDTH + colOffsets[col],
                    width: w,
                    height: COL_HEADER_HEIGHT,
                  }}
                  onMouseDown={(e) => handleColHeaderMouseDown(col, e)}
                  onMouseEnter={() => handleColHeaderMouseEnter(col)}
                >
                  <span className="col-letter">{colIndexToLetter(col)}</span>

                  <div className="col-header-actions" onMouseDown={(e) => e.stopPropagation()}>
                    <button
                      type="button"
                      className={`col-action-btn ${isSorted ? 'active' : ''}`}
                      title={`Sort column ${colIndexToLetter(col)}`}
                      onClick={() => onToggleSort(col)}
                    >
                      {isSorted ? (
                        sort.direction === 'asc' ? (
                          <ArrowUp size={12} />
                        ) : (
                          <ArrowDown size={12} />
                        )
                      ) : (
                        <ArrowUpDown size={11} />
                      )}
                    </button>
                    <button
                      type="button"
                      className={`col-action-btn ${activeFilter ? 'filter-active' : ''}`}
                      title={
                        activeFilter
                          ? `Filtered: "${activeFilter}"`
                          : `Filter column ${colIndexToLetter(col)}`
                      }
                      onClick={(e) => {
                        const rect = e.currentTarget.getBoundingClientRect();
                        setFilterDraft(activeFilter ?? '');
                        setFilterPopover({
                          col,
                          x: Math.min(rect.left, window.innerWidth - 260),
                          y: rect.bottom + 4,
                        });
                      }}
                    >
                      <Filter size={11} />
                    </button>
                  </div>

                  {/* Resize handle */}
                  <div
                    className="col-resize-handle"
                    onMouseDown={(e) => {
                      e.stopPropagation();
                      resizeStateRef.current = { col, startX: e.clientX, startWidth: w };
                      document.body.style.cursor = 'col-resize';
                    }}
                  />
                </div>
              );
            })}
          </div>

          {/* Optional Frozen Row 1 */}
          {hasFrozenRow && frozenRowData && (
            <div className="frozen-header-row" style={{ height: ROW_HEIGHT }}>
              <div
                className={`row-num-cell frozen-row-num ${
                  0 >= normSelection.minRow && 0 <= normSelection.maxRow ? 'header-selected' : ''
                }`}
                style={{ width: ROW_NUM_WIDTH, height: ROW_HEIGHT }}
                onMouseDown={(e) => handleRowHeaderMouseDown(0, e)}
              >
                {frozenRowData.originalRowNum}
              </div>

              {visibleCols.map((col) => {
                const val = frozenRowData.cells ? frozenRowData.cells[col] ?? '' : '';
                const isSelected =
                  0 >= normSelection.minRow &&
                  0 <= normSelection.maxRow &&
                  col >= normSelection.minCol &&
                  col <= normSelection.maxCol;
                const isActive = activeCell.row === 0 && activeCell.col === col;

                return (
                  <div
                    key={col}
                    className={`grid-cell frozen-cell ${isSelected ? 'cell-selected' : ''} ${
                      isActive ? 'cell-active' : ''
                    }`}
                    style={{
                      left: ROW_NUM_WIDTH + colOffsets[col],
                      width: colWidths[col] ?? 110,
                      height: ROW_HEIGHT,
                    }}
                    onMouseDown={(e) => handleCellMouseDown(0, col, e)}
                    onMouseEnter={() => handleCellMouseEnter(0, col)}
                    onContextMenu={(e) => openContextMenu(e, 0, col, val)}
                    title={val}
                  >
                    {renderCellContent(val)}
                  </div>
                );
              })}
            </div>
          )}
        </div>

        {/* Virtual Scroll Canvas */}
        <div
          className="grid-body-spacer"
          style={{
            height: scrollBodyHeight,
            width: ROW_NUM_WIDTH + totalWidth,
          }}
        >
          {renderedRows}
        </div>

        {/* Empty filter state */}
        {visibleRowCount === 0 && (
          <div className="grid-empty-state">
            <Table2 size={32} strokeWidth={1.5} />
            <p>No matching rows found for the current search or filter.</p>
          </div>
        )}
      </div>

      {/* Column Filter Popover */}
      {filterPopover && (
        <div
          className="filter-popover"
          style={{ left: filterPopover.x, top: filterPopover.y }}
          onClick={(e) => e.stopPropagation()}
        >
          <div className="filter-popover-header">
            <span>Filter Column {colIndexToLetter(filterPopover.col)}</span>
            <button type="button" onClick={() => setFilterPopover(null)}>
              <X size={14} />
            </button>
          </div>
          <form
            onSubmit={(e) => {
              e.preventDefault();
              onSetColumnFilter(filterPopover.col, filterDraft);
              setFilterPopover(null);
            }}
          >
            <input
              type="text"
              autoFocus
              placeholder="Contains text..."
              value={filterDraft}
              onChange={(e) => setFilterDraft(e.target.value)}
            />
            <div className="filter-popover-actions">
              <button
                type="button"
                className="btn-ghost-sm"
                onClick={() => {
                  onSetColumnFilter(filterPopover.col, '');
                  setFilterPopover(null);
                }}
              >
                Clear
              </button>
              <button type="submit" className="btn-primary-sm">
                Apply
              </button>
            </div>
          </form>
        </div>
      )}

      {/* Right-Click Context Menu */}
      {contextMenu && (
        <div
          className="context-menu"
          style={{ left: contextMenu.x, top: contextMenu.y }}
          onClick={(e) => e.stopPropagation()}
        >
          <button
            type="button"
            onClick={() => {
              onCopySelection(false);
              setContextMenu(null);
            }}
          >
            <Copy size={14} />
            <span>Copy Selection for Excel</span>
            <kbd>Ctrl+C</kbd>
          </button>
          <button
            type="button"
            onClick={() => {
              onCopySelection(true);
              setContextMenu(null);
            }}
          >
            <Table2 size={14} />
            <span>Copy Selection + Headers</span>
          </button>
          <button
            type="button"
            onClick={() => {
              onCopySingleCell(contextMenu.value);
              setContextMenu(null);
            }}
          >
            <Copy size={14} />
            <span>Copy Cell Value Only</span>
          </button>
          <div className="context-divider" />
          {contextMenu.value && (
            <button
              type="button"
              onClick={() => {
                onSetColumnFilter(contextMenu.col, contextMenu.value);
                setContextMenu(null);
              }}
            >
              <Filter size={14} />
              <span>
                Filter {colIndexToLetter(contextMenu.col)} = &ldquo;
                {contextMenu.value.length > 18
                  ? `${contextMenu.value.slice(0, 18)}…`
                  : contextMenu.value}
                &rdquo;
              </span>
            </button>
          )}
          <button
            type="button"
            onClick={() => {
              onToggleSort(contextMenu.col, 'asc');
              setContextMenu(null);
            }}
          >
            <ArrowUp size={14} />
            <span>Sort Column {colIndexToLetter(contextMenu.col)} (A → Z)</span>
          </button>
          <button
            type="button"
            onClick={() => {
              onToggleSort(contextMenu.col, 'desc');
              setContextMenu(null);
            }}
          >
            <ArrowDown size={14} />
            <span>Sort Column {colIndexToLetter(contextMenu.col)} (Z → A)</span>
          </button>
        </div>
      )}
    </div>
  );
});
