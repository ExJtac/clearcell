import { expect, it } from 'vitest';
import { isCompoundFile } from '../src/compound-file';
import { writeEncryptedOfficeContainer } from '../src/excel-encryption-container';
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
}, 30_000);

it('verifies and opens a Standard Encryption package using an independently generated AES-ECB vector', () => {
  const descriptor = Buffer.from(
    'AwACACQAAACMAAAAJAAAAAAAAAAOZgAABIAAAIAAAAAYAAAAAAAAAAAAAABNAGkAYwByAG8AcwBvAGYAdAAgAEUAbgBoAGEAbgBjAGUAZAAgAFIAUwBBACAAYQBuAGQAIABBAEUAUwAgAEMAcgB5AHAAdABvAGcAcgBhAHAAaABpAGMAIABQAHIAbwB2AGkAZABlAHIAAAAQAAAA6IJmSQxb0e69K0OU4/gw71Fvcy6Wb6wXscXX2Mw2ySgUAAAAK2Fo2r4pEa0r03wXRnRcFNPPG7FApI9Obz0jiAhysWo=',
    'base64',
  );
  const stream = Buffer.from('IAAAAAAAAAAO3ZlVSoPpVUSv7d4jaEEMYAguUEZOoX4+1qwsX6F93w==', 'base64');
  const source = readEncryptedOfficePackage(new Uint8Array(writeEncryptedOfficeContainer(descriptor, stream)))!;
  expect(source.descriptor.kind).toBe('standard');
  expect(() => decryptExcelPackage(source, 'Incorrect test password')).toThrow(/password is incorrect/);
  expect(new TextDecoder().decode(decryptExcelPackage(source, 'Password1234_'))).toBe('Office Standard payload fixture.');
});
