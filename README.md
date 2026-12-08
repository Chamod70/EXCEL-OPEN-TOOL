# SheetFlash — Instant Large Excel Viewer & Fast Copier

A high-performance, 100% client-side web application built to open massive Excel (`.xlsx`, `.xlsm`, `.xls`, `.xlsb`, `.ods`) and delimited (`.csv`, `.tsv`) files in seconds, search & filter effortlessly, and copy clean tab-separated ranges straight into Microsoft Excel (`Ctrl+C` → `Ctrl+V`).

## Key Performance Techniques

- **100% Local Web Worker Engine** — Files never leave your browser; zero upload wait time and complete data privacy.
- **Native Hardware-Accelerated Decompression** — Uses browser-native C++ `DecompressionStream('deflate-raw')` (with `fflate` fallback) to stream 4 MB XML slabs without bloating RAM.
- **Multi-Core Parallel Worker Pool** — Splits large worksheet XML cleanly on `</row>` boundaries and parses across up to 8 CPU cores simultaneously.
- **True Single-Pass Byte-Level XML Scanner** — Scans raw `Uint8Array` bytes via SIMD `indexOf`, skips empty styled cells in nanoseconds, and parses `sharedStrings.xml` concurrently with the active sheet.
- **2D Virtualized 60 FPS Grid** — Renders only visible rows and columns (supports 1,000,000+ rows smoothly), with frozen Row 1 header, resizable columns, keyboard navigation, and live selection stats (`Cells`, `Count`, `Sum`, `Avg`, `Min/Max`).
- **Excel-Native Copy & Export** — Drag-select ranges, rows, columns, or filtered results and paste cleanly into Excel with accurate columns, dates, Unicode (including Sinhala), and quote escaping.

## Local Development

```bash
npm install
npm run dev
```

Build and preview production bundle locally:

```bash
npm run build
npm run preview
```

## Deploy to Vercel

This project includes a pre-configured `vercel.json` for zero-config deployment on Vercel:

1. Import **`Chamod70/EXCEL-OPEN-TOOL`** in the [Vercel Dashboard](https://vercel.com/new).
2. Vercel auto-detects **Vite** (`npm run build` → `dist`).
3. Click **Deploy** — live over HTTPS with full native Clipboard API support.
