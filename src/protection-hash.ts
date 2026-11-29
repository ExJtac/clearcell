import { excelHashes, saltedPasswordHash, type ExcelHashAlgorithm } from './excel-hash';

export type { ExcelHashAlgorithm } from './excel-hash';
export type ExcelHashInput = { password: string; algorithm: ExcelHashAlgorithm; salt: string; iterations: number };

export function computeExcelPasswordHash({ password, algorithm, salt, iterations }: ExcelHashInput) {
  const hash = excelHashes[algorithm];
  const saltBytes = Uint8Array.from(atob(salt), char => char.charCodeAt(0));
  let digest = saltedPasswordHash(algorithm, saltBytes, password);
  const block = new Uint8Array(digest.length + 4);
  const counter = new DataView(block.buffer, digest.length);
  for (let index = 0; index < iterations; index++) {
    block.set(digest);
    counter.setUint32(0, index, true);
    digest = hash(block);
  }
  return btoa(String.fromCharCode(...digest));
}
