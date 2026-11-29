import type JSZip from 'jszip';
import { addRootChildren, isPartTag, officeRelationshipNamespace, readPart, relationshipId, relationships, relationType, scanXml, target } from './xlsx-package';

export const drawingNamespace = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
export const artNamespace = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const drawingNamespaces = new Set([drawingNamespace, 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing']);
export const artNamespaces = new Set([artNamespace, 'http://purl.oclc.org/ooxml/drawingml/main']);

export async function drawingParts(zip: JSZip, sheetPath: string) {
  const relations = (await relationships(zip, sheetPath)).filter(relation => relationType(relation, 'drawing') && relation.mode !== 'External');
  if (!relations.length) return [];
  const attached = new Set<string>();
  scanXml(await readPart(zip, sheetPath), entry => {
    if (entry.depth !== 1 || entry.tag.local !== 'drawing' || !isPartTag(entry)) return;
    const id = relationshipId(entry);
    if (id) attached.add(id);
  });
  return relations.filter(relation => attached.has(relation.id)).map(relation => target(sheetPath, relation));
}

const afterDrawing = new Set(['legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst']);

export function insertDrawing(xml: string, id: string) {
  let at: number | undefined;
  scanXml(xml, entry => {
    if (entry.depth === 1 && isPartTag(entry) && afterDrawing.has(entry.tag.local)) at ??= entry.start;
  });
  const element = `<drawing xmlns:r="${officeRelationshipNamespace}" r:id="${id}"/>`;
  return at === undefined ? addRootChildren(xml, 'worksheet', element) : xml.slice(0, at) + element + xml.slice(at);
}
