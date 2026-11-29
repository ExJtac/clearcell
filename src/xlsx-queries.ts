import type { IWorkbookData } from '@univerjs/core';
import JSZip from 'jszip';
import type { PowerQuery } from './analytics';
import { scanXml } from './xlsx-package';

export const mashupNamespace = 'http://schemas.microsoft.com/DataMashup';

function decodeText(bytes: Uint8Array) {
  const first = bytes[0];
  const second = bytes[1];
  const encoding = (first === 0xff && second === 0xfe) || (first === 0x3c && second === 0)
    ? 'utf-16le' : (first === 0xfe && second === 0xff) || (first === 0 && second === 0x3c)
      ? 'utf-16be' : 'utf-8';
  return new TextDecoder(encoding).decode(bytes);
}

async function extractSection(xml: string) {
  let mashup = false;
  let encoded = '';
  scanXml(xml, ({ tag, depth }) => {
    if (depth === 0) mashup = tag.local === 'DataMashup' && tag.uri === mashupNamespace;
  }, undefined, ({ depth }, text) => {
    if (depth === 0 && mashup) encoded += text;
  });
  if (!mashup) return undefined;
  const bytes = Uint8Array.from(atob(encoded.replace(/\s+/g, '')), char => char.charCodeAt(0));
  if (bytes.length < 20) throw new Error('The Power Query stream is incomplete.');
  const data = new DataView(bytes.buffer);
  const length = data.getUint32(4, true);
  if (data.getUint32(0, true) !== 0 || length < 22 || length > bytes.length - 20) throw new Error('The Power Query package is invalid.');
  const archive = await JSZip.loadAsync(bytes.subarray(8, 8 + length));
  const part = archive.file('Formulas/Section1.m');
  if (!part) throw new Error('The Power Query package has no Section1.m.');
  return decodeText(await part.async('uint8array'));
}

export async function readExcelQueries(zip: JSZip, book: IWorkbookData) {
  const sheetId = book.sheetOrder[0];
  const queries: PowerQuery[] = [];
  let omitted = 0;
  let hasUnsupportedMashup = false;
  if (!sheetId) return { queries, omitted, hasUnsupportedMashup };
  const paths = Object.keys(zip.files).filter(path => /^customXml\/[^/]+\.xml$/i.test(path));
  for (const path of paths) {
    const part = zip.file(path);
    if (!part) continue;
    const xml = decodeText(await part.async('uint8array'));
    if (!xml.includes(mashupNamespace)) continue;
    try {
      const section = await extractSection(xml);
      if (section === undefined) continue;
      const { readPowerQuerySection } = await import('./power-query');
      const members = await readPowerQuerySection(section);
      const group = crypto.randomUUID();
      const usedNames = new Set<string>();
      for (const member of members) {
        if (!member.name || !member.source || usedNames.has(member.name)) { omitted++; continue; }
        usedNames.add(member.name);
        queries.push({
          id: crypto.randomUUID(), title: member.name, sheetId, language: 'm', hasHeader: false, source: member.source,
          range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
          excelMember: { group, name: member.name, shared: member.shared },
        });
      }
    } catch {
      hasUnsupportedMashup = true;
    }
  }
  return { queries, omitted, hasUnsupportedMashup };
}
