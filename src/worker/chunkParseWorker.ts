/// <reference lib="webworker" />
import { parseWorksheetXmlSlab, type RawCell } from './singlePassXml';

export interface ChunkJobRequest {
  jobId: number;
  buffer: ArrayBuffer;
  dateStyleTypes: Uint8Array;
  date1904: boolean;
}

export interface ChunkJobResponse {
  jobId: number;
  rows: RawCell[][];
  rowIndices: Int32Array;
  maxCol: number;
}

self.onmessage = (e: MessageEvent<ChunkJobRequest>) => {
  const { jobId, buffer, dateStyleTypes, date1904 } = e.data;
  const result = parseWorksheetXmlSlab(new Uint8Array(buffer), dateStyleTypes, date1904);
  const resp: ChunkJobResponse = {
    jobId,
    rows: result.rows,
    rowIndices: result.rowIndices,
    maxCol: result.maxCol,
  };
  self.postMessage(resp, [result.rowIndices.buffer]);
};
