import type { IWorkbookData } from '@univerjs/core';
import { analyzeWorkbook, type AnalysisRequest, type AnalysisResult } from './analysis';

export type WorkerRequest = { workbook: IWorkbookData; request: AnalysisRequest; runtime?: ArrayBuffer };
export type WorkerResponse = { ok: true; result: AnalysisResult } | { ok: false; error: string };

self.addEventListener('message', async (event: MessageEvent<WorkerRequest>) => {
  let response: WorkerResponse;
  try {
    response = { ok: true, result: await analyzeWorkbook(event.data.workbook, event.data.request, event.data.runtime) };
  } catch (reason) {
    response = { ok: false, error: reason instanceof Error ? reason.message : String(reason) };
  }
  self.postMessage(response);
}, { once: true });
