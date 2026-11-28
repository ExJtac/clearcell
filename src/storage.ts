import { openDB } from 'idb';
import type { Document } from './model';

const db = () => openDB('clearcell', 1, { upgrade(database) {
  database.createObjectStore('workbooks', { keyPath: 'workbook.id' });
  database.createObjectStore('settings');
  database.createObjectStore('sources');
} });
export async function saveDocument(document: Document): Promise<void> {
  const database = await db();
  const tx = database.transaction(['workbooks', 'settings'], 'readwrite');
  await tx.objectStore('workbooks').put(document);
  await tx.objectStore('settings').put(document.workbook.id, 'last');
  await tx.done;
  database.close();
}
export async function loadLast(): Promise<Document | undefined> {
  const database = await db();
  const id = await database.get('settings', 'last');
  const result = id ? await database.get('workbooks', id) : undefined;
  database.close(); return result;
}
export async function listDocuments(): Promise<Document[]> {
  const database = await db(); const result = await database.getAll('workbooks'); database.close();
  return result.sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
}
export async function saveSource(id: string, file: File): Promise<void> {
  const database = await db(); await database.put('sources', file, id); database.close();
}
export async function getSource(id: string): Promise<File | undefined> {
  const database = await db(); const result = await database.get('sources', id); database.close(); return result;
}
