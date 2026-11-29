import { computeExcelPasswordHash, type ExcelHashInput } from './protection-hash';

self.addEventListener('message', ({ data }: MessageEvent<ExcelHashInput>) => {
  try {
    self.postMessage({ digest: computeExcelPasswordHash(data) });
  } catch (error) {
    self.postMessage({ error: error instanceof Error ? error.message : String(error) });
  }
}, { once: true });
