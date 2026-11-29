import type { EncryptionRequest, EncryptionResponse } from './excel-encryption.worker';

export async function runExcelEncryption(request: EncryptionRequest, signal: AbortSignal): Promise<ArrayBuffer> {
  signal.throwIfAborted();
  return new Promise((resolve, reject) => {
    const worker = new Worker(new URL('./excel-encryption.worker.ts', import.meta.url), { type: 'module' });
    const finish = () => {
      worker.terminate();
      signal.removeEventListener('abort', cancel);
    };
    const cancel = () => { finish(); reject(signal.reason); };
    worker.onmessage = (event: MessageEvent<EncryptionResponse>) => {
      finish();
      if (event.data.ok) resolve(event.data.bytes);
      else reject(new Error(event.data.message));
    };
    worker.onerror = () => { finish(); reject(new Error('The Excel encryption worker failed to start.')); };
    worker.onmessageerror = () => { finish(); reject(new Error('The Excel encryption worker returned invalid data.')); };
    signal.addEventListener('abort', cancel, { once: true });
    try { worker.postMessage(request, request.kind === 'encrypt' ? [request.bytes] : []); }
    catch (reason) { finish(); reject(reason); }
  });
}
