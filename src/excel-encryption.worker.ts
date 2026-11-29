import { decryptExcelPackage, encryptExcelPackage, readEncryptedOfficePackage } from './excel-encryption';

export type EncryptionRequest = { kind: 'decrypt'; file: File; password: string }
  | { kind: 'encrypt'; bytes: ArrayBuffer; password: string };
export type EncryptionResponse = { ok: true; bytes: ArrayBuffer } | { ok: false; message: string };

const scope = self as unknown as { postMessage(value: EncryptionResponse, transfer?: Transferable[]): void };
self.addEventListener('message', async (event: MessageEvent<EncryptionRequest>) => {
  try {
    const request = event.data;
    let bytes: ArrayBuffer;
    if (request.kind === 'decrypt') {
      const source = readEncryptedOfficePackage(new Uint8Array(await request.file.arrayBuffer()));
      if (!source) throw new Error('This file does not contain a password-encrypted Excel workbook.');
      bytes = decryptExcelPackage(source, request.password);
    } else {
      bytes = encryptExcelPackage(request.bytes, request.password);
    }
    scope.postMessage({ ok: true, bytes }, [bytes]);
  } catch (reason) {
    scope.postMessage({ ok: false, message: reason instanceof Error ? reason.message : 'The Excel file could not be processed.' });
  }
});
