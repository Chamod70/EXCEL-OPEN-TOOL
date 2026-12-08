/**
 * Ultra-fast streaming RFC-4180 CSV / TSV parser using File.slice().
 * Emits first 500 rows immediately without waiting for the full file to finish reading.
 */
export async function streamParseDelimitedFile(
  file: File,
  callbacks: {
    onFirstBatch?: (rows: string[][], colCount: number) => void;
    onProgress?: (rowCount: number, colCount: number, bytesRead: number, totalBytes: number) => void;
  },
  forcedDelimiter?: string
): Promise<{ rows: string[][]; colCount: number; delimiter: string }> {
  const CHUNK_SIZE = 2 * 1024 * 1024; // 2MB chunks
  const totalBytes = file.size;
  const decoder = new TextDecoder('utf-8', { fatal: false });

  // Peek first 8KB to detect delimiter if not forced
  const sampleBuf = await file.slice(0, Math.min(8192, totalBytes)).arrayBuffer();
  let sampleText = new TextDecoder('utf-8').decode(sampleBuf);
  if (sampleText.charCodeAt(0) === 0xfeff) {
    sampleText = sampleText.slice(1);
  }
  const delimiter = forcedDelimiter ?? detectDelimiter(sampleText);
  const delimCode = delimiter.charCodeAt(0);

  const rows: string[][] = [];
  let currentRow: string[] = [];
  let field = '';
  let inQuotes = false;
  let pendingQuote = false;
  let maxCol = 1;
  let emittedFirstBatch = false;
  let lastProgressRow = 0;
  let isFirstChunk = true;

  for (let offset = 0; offset < totalBytes; offset += CHUNK_SIZE) {
    const end = Math.min(offset + CHUNK_SIZE, totalBytes);
    const isFinal = end >= totalBytes;
    const buf = await file.slice(offset, end).arrayBuffer();
    let text = decoder.decode(buf, { stream: !isFinal });

    if (isFirstChunk) {
      isFirstChunk = false;
      if (text.charCodeAt(0) === 0xfeff) {
        text = text.slice(1);
      }
    }

    const len = text.length;
    let sliceStart = 0;

    for (let i = 0; i < len; i++) {
      const ch = text.charCodeAt(i);

      if (pendingQuote) {
        pendingQuote = false;
        if (ch === 34) {
          // Escaped quote ""
          field += '"';
          sliceStart = i + 1;
          continue;
        } else {
          // Quote ended
          inQuotes = false;
          // Fall through to handle current char normally
        }
      }

      if (inQuotes) {
        if (ch === 34) {
          field += text.slice(sliceStart, i);
          pendingQuote = true;
          sliceStart = i + 1;
        }
      } else {
        if (ch === 34 && field.length === 0 && i === sliceStart) {
          inQuotes = true;
          sliceStart = i + 1;
        } else if (ch === delimCode) {
          field += text.slice(sliceStart, i);
          currentRow.push(field);
          field = '';
          sliceStart = i + 1;
        } else if (ch === 10 || ch === 13) {
          field += text.slice(sliceStart, i);
          currentRow.push(field);
          field = '';

          // Skip \n in \r\n
          if (ch === 13 && i + 1 < len && text.charCodeAt(i + 1) === 10) {
            i++;
          }
          sliceStart = i + 1;

          // Avoid pushing a spurious trailing empty line
          if (!(currentRow.length === 1 && currentRow[0] === '' && isFinal && i >= len - 1)) {
            if (currentRow.length > maxCol) maxCol = currentRow.length;
            rows.push(currentRow);
          }
          currentRow = [];

          if (!emittedFirstBatch && rows.length >= 500) {
            emittedFirstBatch = true;
            callbacks.onFirstBatch?.(rows.slice(0, 500), maxCol);
          } else if (rows.length - lastProgressRow >= 20000) {
            lastProgressRow = rows.length;
            callbacks.onProgress?.(rows.length, maxCol, end, totalBytes);
          }
        }
      }
    }

    if (sliceStart < len) {
      field += text.slice(sliceStart);
    }

    if (isFinal) {
      if (field.length > 0 || currentRow.length > 0) {
        currentRow.push(field);
        if (currentRow.length > maxCol) maxCol = currentRow.length;
        rows.push(currentRow);
      }
    }
  }

  return { rows, colCount: maxCol, delimiter };
}

function detectDelimiter(sample: string): string {
  const candidates = [',', '\t', ';', '|'];
  const lines = sample.split(/\r?\n/).filter((l) => l.trim().length > 0).slice(0, 10);
  if (lines.length === 0) return ',';

  let bestDelim = ',';
  let bestScore = -1;

  for (const d of candidates) {
    const counts = lines.map((line) => {
      let count = 0;
      let inQ = false;
      for (let i = 0; i < line.length; i++) {
        const c = line[i];
        if (c === '"') inQ = !inQ;
        else if (!inQ && c === d) count++;
      }
      return count;
    });
    const first = counts[0];
    if (first === 0) continue;
    const consistent = counts.every((c) => c === first) ? 2 : 1;
    const score = first * consistent;
    if (score > bestScore) {
      bestScore = score;
      bestDelim = d;
    }
  }
  return bestDelim;
}
