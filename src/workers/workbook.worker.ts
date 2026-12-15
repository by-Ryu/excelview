import ExcelJS from 'exceljs';
import { loadWorkbookBuffer } from '../engine/workbookReader';
import type { ParsedWorkbook } from '../engine/workbookTypes';

export type WorkerRequest =
  | {
      type: 'PARSE_WORKBOOK';
      buffer: ArrayBuffer;
      fileName: string;
      fileSize: number;
    }
  | {
      type: 'SET_CELL_VALUE';
      sheetIndex: number;
      row: number;
      col: number;
      value: ExcelJS.CellValue;
    }
  | { type: 'SET_COLUMN_WIDTH'; sheetIndex: number; col: number; width: number }
  | { type: 'SET_ROW_HEIGHT'; sheetIndex: number; row: number; height: number }
  | {
      type: 'SET_FROZEN_PANES';
      sheetIndex: number;
      rows: number;
      cols: number;
    }
  | { type: 'DELETE_COLUMN'; sheetIndex: number; col: number }
  | { type: 'CLEAR_COLUMN'; sheetIndex: number; col: number }
  | { type: 'SAVE_XLSX'; requestId: number };

export type WorkerResponse =
  | { type: 'PROGRESS'; progress: number; message: string }
  | { type: 'SUCCESS'; workbook: ParsedWorkbook }
  | { type: 'SAVED_XLSX'; requestId: number; buffer: ArrayBuffer }
  | { type: 'ERROR'; error: string; requestId?: number }
  | { type: 'COMMAND_ERROR'; error: string };

let excelWorkbook: ExcelJS.Workbook | null = null;
let requestQueue = Promise.resolve();

self.onmessage = (event: MessageEvent<WorkerRequest>) => {
  requestQueue = requestQueue.then(() => processRequest(event.data));
};

async function processRequest(request: WorkerRequest): Promise<void> {
  try {
    if (request.type === 'PARSE_WORKBOOK') {
      const loaded = await loadWorkbookBuffer(
        request.buffer,
        request.fileName,
        request.fileSize,
        (progress, message) => {
          self.postMessage({ type: 'PROGRESS', progress, message } satisfies WorkerResponse);
        },
      );
      excelWorkbook = loaded.excelWorkbook;
      self.postMessage({ type: 'SUCCESS', workbook: loaded.parsedWorkbook } satisfies WorkerResponse);
      return;
    }

    if (!excelWorkbook) throw new Error('No workbook is loaded.');
    if (request.type === 'SAVE_XLSX') {
      const output = await excelWorkbook.xlsx.writeBuffer();
      const buffer = new Uint8Array(output).slice().buffer;
      const message: WorkerResponse = {
        type: 'SAVED_XLSX',
        requestId: request.requestId,
        buffer,
      };
      self.postMessage(message, { transfer: [buffer] });
      return;
    }

    const worksheet = excelWorkbook.worksheets[request.sheetIndex];
    if (!worksheet) throw new Error(`Worksheet ${request.sheetIndex + 1} does not exist.`);

    switch (request.type) {
      case 'SET_CELL_VALUE':
        worksheet.getCell(request.row + 1, request.col + 1).value = request.value;
        break;
      case 'SET_COLUMN_WIDTH':
        worksheet.getColumn(request.col + 1).width = Math.max(0, (request.width - 5) / 7);
        break;
      case 'SET_ROW_HEIGHT':
        worksheet.getRow(request.row + 1).height = Math.max(0.75, request.height * 0.75);
        break;
      case 'SET_FROZEN_PANES':
        worksheet.views = [
          {
            state: request.rows > 0 || request.cols > 0 ? 'frozen' : 'normal',
            xSplit: request.cols,
            ySplit: request.rows,
            showGridLines: worksheet.views[0]?.showGridLines,
          },
        ];
        break;
      case 'DELETE_COLUMN':
        worksheet.spliceColumns(request.col + 1, 1);
        break;
      case 'CLEAR_COLUMN':
        for (let row = 1; row <= worksheet.rowCount; row++) {
          worksheet.getCell(row, request.col + 1).value = null;
        }
        break;
    }
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    if (request.type === 'SAVE_XLSX') {
      self.postMessage({
        type: 'ERROR',
        requestId: request.requestId,
        error: message,
      } satisfies WorkerResponse);
    } else if (request.type === 'PARSE_WORKBOOK') {
      self.postMessage({ type: 'ERROR', error: message } satisfies WorkerResponse);
    } else {
      self.postMessage({ type: 'COMMAND_ERROR', error: message } satisfies WorkerResponse);
    }
  }
}
