import type { ICellData, IWorkbookData, IWorksheetData } from '@univerjs/core';
import JSZip from 'jszip';
import type { ExcelHashAlgorithm, ExcelHashInput } from './protection-hash';
import { addRootChildren, isPartTag, readPart, scanXml, workbookPart, worksheetParts, xmlText } from './xlsx-package';

export const structureProtectionKey = 'clearcellWorkbookProtection';
export const sheetProtectionKey = 'clearcellWorksheetProtection';
export const cellProtectionKey = 'clearcellCellProtection';

type Attributes = Record<string, string>;
export type CellProtection = { locked: boolean; hidden: boolean };
const workbookFlags = ['lockStructure', 'lockWindows', 'lockRevision'];
const workbookVerifier = ['workbookPassword', 'workbookAlgorithmName', 'workbookHashValue', 'workbookSaltValue', 'workbookSpinCount'];
const revisionVerifier = ['revisionsPassword', 'revisionsAlgorithmName', 'revisionsHashValue', 'revisionsSaltValue', 'revisionsSpinCount'];
const sheetFlags = ['sheet', 'objects', 'scenarios', 'selectLockedCells', 'selectUnlockedCells', 'formatCells', 'formatColumns', 'formatRows',
  'insertColumns', 'insertRows', 'insertHyperlinks', 'deleteColumns', 'deleteRows', 'sort', 'autoFilter', 'pivotTables'];
const sheetVerifier = ['password', 'algorithmName', 'hashValue', 'saltValue', 'spinCount'];
const flag = (value?: string) => value === '1' || value === 'true';

function attributes(value: unknown, allowed: string[]): Attributes {
  if (!value || typeof value !== 'object') return {};
  const record = value as Record<string, unknown>;
  return Object.fromEntries(allowed.flatMap(name => typeof record[name] === 'string' ? [[name, record[name]]] : []));
}

export function workbookProtection(book: Pick<IWorkbookData, 'custom'>) {
  return attributes(book.custom?.[structureProtectionKey], [...workbookFlags, ...workbookVerifier, ...revisionVerifier]);
}

export function worksheetProtection(sheet: Pick<Partial<IWorksheetData>, 'custom'>) {
  return attributes(sheet.custom?.[sheetProtectionKey], [...sheetFlags, ...sheetVerifier]);
}

export function cellProtection(cell?: Pick<ICellData, 'custom'> | null) {
  const value = cell?.custom?.[cellProtectionKey] as Partial<CellProtection> | undefined;
  if (value && typeof value === 'object') return { locked: value.locked !== false, hidden: value.hidden === true };
  return undefined;
}

export const structureLocked = (book: Pick<IWorkbookData, 'custom'>) => flag(workbookProtection(book).lockStructure);
export const sheetProtected = (sheet: Pick<Partial<IWorksheetData>, 'custom'>) => flag(worksheetProtection(sheet).sheet);
export const sheetOptionLocked = (protection: Attributes, option: string, defaultLocked = true) =>
  protection[option] === undefined ? defaultLocked : flag(protection[option]);

function readProtection(xml: string, element: string, names: string[]) {
  let data: Attributes = {};
  scanXml(xml, entry => {
    if (entry.depth === 1 && isPartTag(entry) && entry.tag.local === element) {
      data = attributes(Object.fromEntries(Object.values(entry.tag.attributes).filter(item => !item.uri).map(item => [item.local, item.value])), names);
    }
  });
  return data;
}

export async function loadExcelProtection(zip: JSZip, book: IWorkbookData) {
  const workbook = readProtection(await readPart(zip, workbookPart), 'workbookProtection', [...workbookFlags, ...workbookVerifier, ...revisionVerifier]);
  if (Object.keys(workbook).length) (book.custom ??= {})[structureProtectionKey] = workbook;
  const sheets = new Map(book.sheetOrder.map(id => [book.sheets[id].name, book.sheets[id]]));
  for (const { name, path } of await worksheetParts(zip)) {
    const sheet = sheets.get(name);
    if (!sheet) continue;
    const settings = readProtection(await readPart(zip, path), 'sheetProtection', [...sheetFlags, ...sheetVerifier]);
    if (Object.keys(settings).length) (sheet.custom ??= {})[sheetProtectionKey] = settings;
  }
}

function writeProtection(xml: string, root: string, element: string, values: Attributes, previous: Set<string>) {
  let following: number | undefined;
  scanXml(xml, entry => {
    if (entry.depth === 1 && isPartTag(entry) && !previous.has(entry.tag.local)) following ??= entry.start;
  });
  const markup = `<${element}${Object.entries(values).map(([name, value]) => ` ${name}="${xmlText(value)}"`).join('')}/>`;
  return following === undefined ? addRootChildren(xml, root, markup) : xml.slice(0, following) + markup + xml.slice(following);
}

export async function writeExcelProtection(bytes: ArrayBuffer, book: IWorkbookData) {
  const workbook = workbookProtection(book);
  const sheets = new Map(book.sheetOrder.flatMap(id => {
    const sheet = book.sheets[id];
    const protection = worksheetProtection(sheet);
    return Object.keys(protection).length ? [[sheet.name ?? 'Sheet', protection] as const] : [];
  }));
  if (!Object.keys(workbook).length && !sheets.size) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  if (Object.keys(workbook).length) {
    const dataBeforeProtection = new Set(['fileVersion', 'fileSharing', 'workbookPr']);
    zip.file(workbookPart, writeProtection(await readPart(zip, workbookPart), 'workbook', 'workbookProtection', workbook, dataBeforeProtection));
  }
  const dataBeforeProtection = new Set(['sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr']);
  if (sheets.size) for (const { name, path } of await worksheetParts(zip)) {
    const protection = sheets.get(name);
    if (protection) zip.file(path, writeProtection(await readPart(zip, path), 'worksheet', 'sheetProtection', protection, dataBeforeProtection));
  }
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}

export function protectionHasPassword(source: Attributes, workbook: boolean) {
  const legacy = workbook ? 'workbookPassword' : 'password';
  const hash = workbook ? 'workbookHashValue' : 'hashValue';
  return Object.hasOwn(source, legacy) || Object.hasOwn(source, hash);
}

function legacyHash(password: string) {
  let hash = 0;
  for (let index = password.length - 1; index >= 0; index--) {
    hash = ((hash << 1) & 0x7fff) ^ (hash >> 14) ^ password.charCodeAt(index);
  }
  return (((hash << 1) & 0x7fff) ^ (hash >> 14) ^ password.length ^ 0xce4b).toString(16).toUpperCase().padStart(4, '0');
}

const algorithms = new Map<string, ExcelHashAlgorithm>([['SHA1','SHA-1'], ['SHA256','SHA-256'], ['SHA384','SHA-384'], ['SHA512','SHA-512']]);
const toBase64 = (values: Uint8Array) => btoa(String.fromCharCode(...values));

async function saltedHash(password: string, algorithm: ExcelHashAlgorithm, salt: string, iterations: number) {
  const input: ExcelHashInput = { password, algorithm, salt, iterations };
  if (typeof Worker !== 'function') return (await import('./protection-hash')).computeExcelPasswordHash(input);
  const worker = new Worker(new URL('./protection-hash.worker.ts', import.meta.url), { type: 'module' });
  try {
    return await new Promise<string>((resolve, reject) => {
      worker.addEventListener('message', ({ data }: MessageEvent<{ digest?: string; error?: string }>) => {
        if (typeof data.digest === 'string') resolve(data.digest);
        else reject(new Error(data.error || 'Could not calculate the Excel password verifier.'));
      }, { once: true });
      worker.addEventListener('error', event => reject(new Error(event.message || 'Could not start the Excel password verifier.')), { once: true });
      worker.postMessage(input);
    });
  } finally {
    worker.terminate();
  }
}

export async function verifyProtectionPassword(source: Attributes, workbook: boolean, password: string) {
  const key = (name: string) => !workbook ? name : 'workbook' + name[0].toUpperCase() + name.slice(1);
  const expected = source[key('hashValue')];
  if (expected !== undefined) {
    const algorithm = algorithms.get(source[key('algorithmName')]?.replace(/-/g, '').toUpperCase());
    const salt = source[key('saltValue')];
    const iterations = Number(source[key('spinCount')]);
    if (!algorithm || !salt || !Number.isInteger(iterations) || iterations < 0 || iterations > 10_000_000) {
      throw new Error('This Excel protection uses an unsupported password verifier.');
    }
    return await saltedHash(password, algorithm, salt, iterations) === expected;
  }
  const legacy = source[key('password')];
  return legacy === undefined || legacyHash(password) === legacy.toUpperCase().padStart(4, '0');
}

export async function newProtectionPassword(password: string, workbook: boolean): Promise<Attributes> {
  if (!password) return {};
  const salt = toBase64(crypto.getRandomValues(new Uint8Array(16)));
  const algorithm = 'SHA-512';
  const spinCount = 100_000;
  const hash = await saltedHash(password, algorithm, salt, spinCount);
  return workbook
    ? { workbookAlgorithmName: algorithm, workbookHashValue: hash, workbookSaltValue: salt, workbookSpinCount: String(spinCount) }
    : { algorithmName: algorithm, hashValue: hash, saltValue: salt, spinCount: String(spinCount) };
}
