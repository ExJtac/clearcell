import { spinExcelPasswordHash, type ExcelHashAlgorithm } from './excel-hash';

export type { ExcelHashAlgorithm } from './excel-hash';
export type ExcelHashInput = { password: string; algorithm: ExcelHashAlgorithm; salt: string; iterations: number };

export function computeExcelPasswordHash({ password, algorithm, salt, iterations }: ExcelHashInput) {
  const saltBytes = Uint8Array.from(atob(salt), char => char.charCodeAt(0));
  const digest = spinExcelPasswordHash(algorithm, saltBytes, password, iterations, 'suffix');
  return btoa(String.fromCharCode(...digest));
}
