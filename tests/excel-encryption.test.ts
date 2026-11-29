import { expect, it } from 'vitest';
import { isCompoundFile } from '../src/compound-file';
import { decryptExcelPackage, encryptExcelPackage, readEncryptedOfficePackage } from '../src/excel-encryption';
import { exportXlsx, importXlsx } from '../src/exchange';
import { blankWorkbook } from '../src/model';

it('encrypts each OOXML package segment and verifies the password and full stream before import', async () => {
  const workbook = blankWorkbook('Agile encryption test');
  const sheet = workbook.sheets[workbook.sheetOrder[0]];
  sheet.cellData = { 0: { 0: { v: 41 }, 1: { v: 42, f: '=A1+1' } } };
  const plaintext = await exportXlsx(workbook);
  expect(plaintext).toBeInstanceOf(ArrayBuffer);
  expect(plaintext.byteLength).toBeGreaterThan(4096);
  expect(readEncryptedOfficePackage(new Uint8Array(plaintext))).toBeUndefined();
  const secret = 'Mørning 雪 🐿️';
  const encrypted = encryptExcelPackage(plaintext, secret);
  expect(isCompoundFile(new Uint8Array(encrypted))).toBe(true);
  const lock = readEncryptedOfficePackage(new Uint8Array(encrypted));
  expect(lock?.length).toBe(plaintext.byteLength);
  expect(() => decryptExcelPackage(lock!, 'Wrong password')).toThrow(/password is incorrect/);
  const unlocked = decryptExcelPackage(lock!, secret);
  expect(new Uint8Array(unlocked)).toEqual(new Uint8Array(plaintext));
  const result = await importXlsx(unlocked, 'unlocked.xlsx');
  if (!result.ok) throw new Error(result.error);
  const output = result.value.workbook.sheets[result.value.workbook.sheetOrder[0]];
  expect(output.cellData?.[0]?.[1]).toMatchObject({ v: 42, f: '=A1+1' });
  lock!.stream[lock!.stream.length - 1] ^= 1;
  expect(() => decryptExcelPackage(lock!, secret)).toThrow(/integrity check/);
});
