import { parseWorkbookBuffer } from '../engine/workbookReader';
import type { ParsedWorkbook } from '../engine/workbookTypes';

export interface WorkerParseRequest {
  type: 'PARSE_WORKBOOK';
  buffer: ArrayBuffer;
  fileName: string;
  fileSize: number;
}

export type WorkerResponse =
  | { type: 'PROGRESS'; progress: number; message: string }
  | { type: 'SUCCESS'; workbook: ParsedWorkbook }
  | { type: 'ERROR'; error: string };

self.onmessage = async (event: MessageEvent<WorkerParseRequest>) => {
  const { type, buffer, fileName, fileSize } = event.data;
  if (type !== 'PARSE_WORKBOOK') return;

  try {
    const workbook = await parseWorkbookBuffer(buffer, fileName, fileSize, (progress, message) => {
      const msg: WorkerResponse = { type: 'PROGRESS', progress, message };
      self.postMessage(msg);
    });
    const successMsg: WorkerResponse = { type: 'SUCCESS', workbook };
    self.postMessage(successMsg);
  } catch (err) {
    const errorMsg: WorkerResponse = {
      type: 'ERROR',
      error: err instanceof Error ? err.message : 'An unknown error occurred while parsing the workbook.',
    };
    self.postMessage(errorMsg);
  }
};
