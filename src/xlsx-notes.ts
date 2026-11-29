import type { ICellData, IWorkbookData } from '@univerjs/core';
import JSZip from 'jszip';
import { children, elements, sub } from './xlsx-elements';
import { cellReference, decodeXstring, isPartTag, parseRange, patchTag, readPart, relationshipPart, relationships, relationType, scanXml, target, worksheetParts, xstring } from './xlsx-package';

export const noteKey = 'clearcellCellNote';
export type CellNote = { text: string; author?: string };

export function cellNote(cell?: ICellData | null | void): CellNote | undefined {
  const note = cell?.custom?.[noteKey] as Partial<CellNote> | undefined;
  return note && typeof note.text === 'string' ? { text: note.text, author: typeof note.author === 'string' ? note.author : undefined } : undefined;
}

type SheetNote = CellNote & { row: number; column: number };

export async function extractExcelNotes(zip: JSZip) {
  const notes = new Map<string, SheetNote[]>();
  for (const { name, path } of await worksheetParts(zip)) {
    const relations = (await relationships(zip, path)).filter(relation => relationType(relation, 'comments') && relation.mode !== 'External');
    if (!relations.length) continue;
    const entries: SheetNote[] = [];
    for (const relation of relations) {
      const root = elements(await readPart(zip, target(path, relation)));
      const authors = sub(root, 'authors');
      const names = authors ? children(authors, 'author').map(author => decodeXstring(author.text)) : [];
      const list = sub(root, 'commentList');
      if (!list) continue;
      for (const comment of children(list, 'comment')) {
        const range = parseRange(comment.attributes.ref);
        const body = sub(comment, 'text');
        if (!range || !body) continue;
        const text = body.children.flatMap(item => {
          if (item.namespace !== body.namespace) return [];
          if (item.name === 't') return [item.text];
          const run = item.name === 'r' && sub(item, 't');
          return run ? [run.text] : [];
        }).map(decodeXstring).join('');
        entries.push({ row: range.startRow, column: range.startColumn, text, author: names[Number(comment.attributes.authorId)] });
      }
    }
    notes.set(name, entries);
    // ExcelJS assumes a fixed comment part location. Read comments through their package relationships.
    const rels = relationshipPart(path);
    const xml = await readPart(zip, rels);
    const ids = new Set(relations.map(relation => relation.id));
    const ranges: { start: number; end: number }[] = [];
    scanXml(xml, () => {}, (entry, end) => {
      if (entry.depth === 1 && entry.tag.local === 'Relationship' && ids.has(entry.tag.attributes.Id?.value)) {
        ranges.push({ start: entry.start, end });
      }
    });
    let readable = xml;
    for (const { start, end } of ranges.reverse()) readable = readable.slice(0, start) + readable.slice(end);
    zip.file(rels, readable);
  }
  return notes;
}

export function loadExcelNotes(book: IWorkbookData, notes: Map<string, SheetNote[]>) {
  for (const id of book.sheetOrder) {
    const sheet = book.sheets[id];
    for (const { row, column, text, author } of notes.get(sheet.name ?? '') ?? []) {
      const rows = (sheet.cellData ??= {});
      const cells = (rows[row] ??= {});
      const cell = (cells[column] ??= {});
      (cell.custom ??= {})[noteKey] = { text, author };
      sheet.rowCount = Math.max(sheet.rowCount ?? 0, row + 1);
      sheet.columnCount = Math.max(sheet.columnCount ?? 0, column + 1);
    }
  }
}

export async function writeExcelNoteAuthors(bytes: ArrayBuffer, book: IWorkbookData) {
  const sheetNotes = new Map<string, Map<string, string>>();
  for (const id of book.sheetOrder) {
    const sheet = book.sheets[id];
    const notes = new Map<string, string>();
    for (const [row, data] of Object.entries(sheet.cellData ?? {})) for (const [column, cell] of Object.entries(data as Record<number, ICellData | null>)) {
      const note = cellNote(cell);
      if (note) notes.set(cellReference(Number(row), Number(column)), note.author || 'Clearcell');
    }
    if (notes.size) sheetNotes.set(sheet.name ?? 'Sheet', notes);
  }
  if (!sheetNotes.size) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  for (const { name, path } of await worksheetParts(zip)) {
    const notes = sheetNotes.get(name);
    if (!notes) continue;
    const relation = (await relationships(zip, path)).find(item => relationType(item, 'comments'));
    if (!relation) continue;
    const notePath = target(path, relation);
    const xml = await readPart(zip, notePath);
    const authors = [...new Set(notes.values())];
    const revisions: { start: number; end: number; text: string }[] = [];
    scanXml(xml, entry => {
      if (entry.depth !== 2 || entry.tag.local !== 'comment' || !isPartTag(entry)) return;
      const author = notes.get(entry.tag.attributes.ref?.value ?? '');
      if (!author) return;
      revisions.push({ start: entry.start, end: entry.end,
        text: patchTag(xml.slice(entry.start, entry.end), { ...entry, start: 0, end: entry.end - entry.start }, 'authorId', String(authors.indexOf(author))) });
    }, (entry, end) => {
      if (entry.depth === 1 && entry.tag.local === 'authors' && isPartTag(entry)) {
        revisions.push({ start: entry.start, end, text: '<authors>' + authors.map(author => `<author>${xstring(author)}</author>`).join('') + '</authors>' });
      }
    });
    let updated = xml;
    for (const item of revisions.sort((a, b) => b.start - a.start)) {
      updated = updated.slice(0, item.start) + item.text + updated.slice(item.end);
    }
    zip.file(notePath, updated);
  }
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
