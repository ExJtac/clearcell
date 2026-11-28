import JSZip from 'jszip';
import type { IWorkbookData } from '@univerjs/core';
import {
  addRootChildren, contentTypeNamespace, contentTypesPart, officeRelationshipNamespace, patchTag,
  readPart, readRelationships, relationshipNamespace, relationshipPart, resolvePart, scanXml,
  spreadsheetNamespaces, strictOfficeRelationshipNamespace, workbookPart, xmlText, type Relationship, type XmlTag,
} from './xlsx-package';

const vbaRelationship = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
const macroWorkbookType = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';
const projectType = 'application/vnd.ms-office.vbaProject';
export const compoundHeader = '\u00d0\u00cf\u0011\u00e0\u00a1\u00b1\u001a\u00e1';
const signatureTypes: ReadonlyMap<string, string> = new Map([
  [vbaRelationship + 'Signature', 'vbaProjectSignature'],
  [vbaRelationship + 'SignatureAgile', 'vbaProjectSignatureAgile'],
  ['http://schemas.microsoft.com/office/2014/relationships/vbaProjectSignatureAgile', 'vbaProjectSignatureAgile'],
  ['http://schemas.microsoft.com/office/2020/07/relationships/vbaProjectSignatureV3', 'vbaProjectSignatureV3'],
]);

export type VbaProject = {
  project: string;
  workbookCodeName: string;
  sheetCodeNames: Record<string, string>;
  signatures: { type: string; data: string }[];
};

const record = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value);
const isBase64 = (value: unknown): value is string =>
  typeof value === 'string' && value.length > 0 && value.length % 4 === 0 && /^[a-z\d+/]+={0,2}$/i.test(value);
const isCodeName = (value: unknown): value is string =>
  typeof value === 'string' && value.trim() === value && value.length > 0 && !/[\x00-\x1f\ufffe\uffff]/.test(value);

export function isVbaProject(value: unknown): value is VbaProject {
  if (!record(value) || !isBase64(value.project) || !atob(value.project.slice(0, 12)).startsWith(compoundHeader)
    || !isCodeName(value.workbookCodeName) || !record(value.sheetCodeNames) || !Array.isArray(value.signatures)) return false;
  const codes = Object.values(value.sheetCodeNames);
  if (!codes.every(isCodeName)) return false;
  const all = [value.workbookCodeName, ...codes].map(name => name.toUpperCase());
  if (new Set(all).size !== all.length) return false;
  const profiles = new Set<string>();
  return value.signatures.every(signature => {
    if (!record(signature) || typeof signature.type !== 'string' || !isBase64(signature.data)) return false;
    const profile = signatureTypes.get(signature.type);
    if (!profile || profiles.has(profile)) return false;
    profiles.add(profile);
    return true;
  });
}

async function relationshipList(zip: JSZip, from: string): Promise<Relationship[]> {
  const rels = zip.file(relationshipPart(from));
  return rels ? readRelationships(await rels.async('string')) : [];
}

function targetPart(from: string, relationship: Relationship): string {
  if (relationship.mode && relationship.mode !== 'Internal') {
    throw new Error('An Excel VBA part has an external relationship.');
  }
  return resolvePart(from, relationship.target);
}

async function binary(zip: JSZip, path: string): Promise<string> {
  const part = zip.file(path);
  if (!part) throw new Error(`The macro-enabled workbook is missing ${path}.`);
  return part.async('base64');
}

type WorkbookParts = {
  workbookPr?: XmlTag;
  root?: XmlTag;
  firstChild?: XmlTag;
  sheets: { name: string; id: string }[];
};

function workbookParts(xml: string): WorkbookParts {
  const result: WorkbookParts = { sheets: [] };
  scanXml(xml, entry => {
    const { tag, depth } = entry;
    if (!spreadsheetNamespaces.has(tag.uri)) return;
    if (depth === 0 && tag.local === 'workbook') result.root = entry;
    if (depth === 1) {
      if (tag.local === 'workbookPr') result.workbookPr = entry;
      if (tag.local !== 'fileVersion') result.firstChild ??= entry;
    }
    if (depth === 2 && tag.local === 'sheet') {
      const id = Object.values(tag.attributes).find(attribute => attribute.local === 'id'
        && [officeRelationshipNamespace, strictOfficeRelationshipNamespace].includes(attribute.uri));
      const name = tag.attributes.name?.value;
      if (!id?.value || name === undefined) throw new Error('An Excel worksheet relationship is invalid.');
      result.sheets.push({ name, id: id.value });
    }
  });
  if (!result.root) throw new Error('The Excel workbook part has an invalid root.');
  return result;
}

function sheetProperties(xml: string) {
  let root: XmlTag | undefined;
  let properties: XmlTag | undefined;
  scanXml(xml, entry => {
    if (!spreadsheetNamespaces.has(entry.tag.uri)) return;
    if (entry.depth === 0 && entry.tag.local === 'worksheet') root = entry;
    if (entry.depth === 1 && entry.tag.local === 'sheetPr') properties = entry;
  });
  if (!root) throw new Error('A VBA sheet is not a worksheet.');
  return { root, properties };
}

function sheetPath(rels: Relationship[], id: string): string {
  const match = rels.find(rel => rel.id === id);
  if (!match || ![officeRelationshipNamespace, strictOfficeRelationshipNamespace].some(ns => match.type === ns + '/worksheet')) {
    throw new Error('A VBA sheet has a missing or unsupported worksheet part.');
  }
  return targetPart(workbookPart, match);
}

export async function readVbaProject(zip: JSZip, workbook: IWorkbookData): Promise<VbaProject | undefined> {
  const rels = await relationshipList(zip, workbookPart);
  const projects = rels.filter(relationship => relationship.type === vbaRelationship);
  if (!projects.length) return undefined;
  if (projects.length !== 1) throw new Error('The workbook declares multiple VBA projects.');
  const path = targetPart(workbookPart, projects[0]);
  const project = await binary(zip, path);
  const parts = workbookParts(await readPart(zip, workbookPart));
  const sheetIds = new Map(workbook.sheetOrder.map(id => [workbook.sheets[id].name, id]));
  if (sheetIds.size !== parts.sheets.length) throw new Error('Not all VBA worksheets could be imported.');

  const sheetCodeNames: Record<string, string> = {};
  for (const [index, sheet] of parts.sheets.entries()) {
    const id = sheetIds.get(sheet.name);
    if (!id) throw new Error(`VBA sheet "${sheet.name}" was not imported.`);
    const { properties } = sheetProperties(await readPart(zip, sheetPath(rels, sheet.id)));
    sheetCodeNames[id] = properties?.tag.attributes.codeName?.value ?? `Sheet${index + 1}`;
  }

  const signatures = [];
  for (const rel of await relationshipList(zip, path)) {
    if (!signatureTypes.has(rel.type)) throw new Error('The VBA project has an unsupported related part.');
    signatures.push({ type: rel.type, data: await binary(zip, targetPart(path, rel)) });
  }
  const result: VbaProject = {
    project,
    workbookCodeName: parts.workbookPr?.tag.attributes.codeName?.value ?? 'ThisWorkbook',
    sheetCodeNames,
    signatures,
  };
  if (!isVbaProject(result)) throw new Error('The VBA project or its sheet codenames are invalid.');
  return result;
}

function withCodeName(xml: string, root: XmlTag, entry: XmlTag | undefined, offset: number, name: string, element: string) {
  if (entry) return patchTag(xml, entry, 'codeName', name);
  const prefix = root.tag.prefix ? root.tag.prefix + ':' : '';
  return xml.slice(0, offset) + `<${prefix}${element} codeName="${xmlText(name)}"/>` + xml.slice(offset);
}

function appendRelationship(xml: string, type: string, target: string, id: string): string {
  return addRootChildren(xml, 'Relationships', `<Relationship Id="${xmlText(id)}" Type="${xmlText(type)}" Target="${xmlText(target)}"/>`);
}

export async function writeVbaProject(bytes: ArrayBuffer, workbook: IWorkbookData, vba: VbaProject): Promise<ArrayBuffer> {
  if (!isVbaProject(vba)) throw new Error('The VBA project could not be exported.');
  const currentIds = new Set(workbook.sheetOrder);
  if (Object.keys(vba.sheetCodeNames).some(id => !currentIds.has(id))) {
    throw new Error('A worksheet associated with VBA was removed. Restore the worksheet or download a macro-free XLSX.');
  }

  const zip = await JSZip.loadAsync(bytes);
  const partPath = 'xl/vbaProject.bin';
  zip.file(partPath, vba.project, { base64: true });
  const relPath = relationshipPart(workbookPart);
  const relXml = await readPart(zip, relPath);
  const rels = readRelationships(relXml);
  let relNumber = 1;
  while (rels.some(rel => rel.id === `rId${relNumber}`)) relNumber++;
  zip.file(relPath, appendRelationship(relXml, vbaRelationship, 'vbaProject.bin', `rId${relNumber}`));

  let typesXml = await readPart(zip, contentTypesPart);
  let workbookType: XmlTag | undefined;
  scanXml(typesXml, entry => {
    if (entry.tag.uri === contentTypeNamespace && entry.tag.local === 'Override'
      && entry.tag.attributes.PartName?.value === '/' + workbookPart) workbookType = entry;
  });
  if (!workbookType) throw new Error('The Excel package is missing its workbook content type.');
  typesXml = patchTag(typesXml, workbookType, 'ContentType', macroWorkbookType);
  const overrides = [{ path: partPath, type: projectType }];
  if (vba.signatures.length) {
    let signatureRelationships = `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${relationshipNamespace}"/>`;
    for (const [index, signature] of vba.signatures.entries()) {
      const profile = signatureTypes.get(signature.type)!;
      const target = `${profile}.bin`;
      zip.file(`xl/${target}`, signature.data, { base64: true });
      overrides.push({ path: `xl/${target}`, type: `application/vnd.ms-office.${profile}` });
      signatureRelationships = appendRelationship(signatureRelationships, signature.type, target, `rId${index + 1}`);
    }
    zip.file(relationshipPart(partPath), signatureRelationships);
  }
  zip.file(contentTypesPart, addRootChildren(typesXml, 'Types', overrides
    .map(override => `<Override PartName="/${override.path}" ContentType="${override.type}"/>`).join('')));

  const xml = await readPart(zip, workbookPart);
  const parts = workbookParts(xml);
  if (parts.sheets.length !== workbook.sheetOrder.length) throw new Error('Not all worksheets are available for the VBA export.');
  const root = parts.root!;
  zip.file(workbookPart, withCodeName(xml, root, parts.workbookPr, parts.firstChild?.start ?? root.end, vba.workbookCodeName, 'workbookPr'));
  const used = new Set([vba.workbookCodeName, ...Object.values(vba.sheetCodeNames)].map(code => code.toUpperCase()));
  let next = 1;
  for (const [index, part] of parts.sheets.entries()) {
    const id = workbook.sheetOrder[index];
    const path = sheetPath(rels, part.id);
    let code = vba.sheetCodeNames[id];
    if (!code) {
      while (used.has(`SHEET${next}`)) next++;
      code = `Sheet${next++}`;
      used.add(code.toUpperCase());
    }
    const xml = await readPart(zip, path);
    const { root, properties } = sheetProperties(xml);
    zip.file(path, withCodeName(xml, root, properties, root.end, code, 'sheetPr'));
  }
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
