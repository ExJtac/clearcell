import type { IWorkbookData } from '@univerjs/core';
import type { AnalysisRequest, AnalysisResult } from './analysis';
import type { WorkerRequest, WorkerResponse } from './worker';

export async function runAnalysis(workbook: IWorkbookData, request: AnalysisRequest, signal: AbortSignal): Promise<AnalysisResult> {
  const { default: AnalysisWorker } = await import('./worker?worker&inline');
  const runtime = request.kind === 'solver' && request.setup.method === 'linear' ? await solverRuntime(signal) : undefined;
  signal.throwIfAborted();
  return new Promise((resolve, reject) => {
    const worker = new AnalysisWorker();
    const duration = request.kind === 'solver' ? request.setup.seconds + 20 : 60;
    const timeout = setTimeout(() => complete(() => reject(new Error(`The workbook calculation exceeded ${duration} seconds.`))), duration * 1000);
    function complete(handler: () => void) {
      clearTimeout(timeout);
      signal.removeEventListener('abort', abort);
      worker.terminate();
      handler();
    }
    function abort() { complete(() => reject(signal.reason)); }

    signal.addEventListener('abort', abort, { once: true });
    worker.onmessage = (event: MessageEvent<WorkerResponse>) => complete(() => {
      const response = event.data;
      if (response.ok) resolve(response.result);
      else reject(new Error(response.error));
    });
    worker.onerror = event => complete(() => reject(new Error(event.message || 'The calculation worker failed to start.')));
    worker.onmessageerror = () => complete(() => reject(new Error('The workbook calculation returned invalid data.')));
    const message: WorkerRequest = { workbook, request, runtime };
    try { worker.postMessage(message, runtime ? [runtime] : []); }
    catch (reason) { complete(() => reject(reason)); }
  });
}

async function solverRuntime(signal: AbortSignal) {
  const { default: address } = await import('highs/runtime?url&inline');
  const response = await fetch(address, { signal });
  if (!response.ok) throw new Error('The linear Solver runtime could not be loaded.');
  return response.arrayBuffer();
}
