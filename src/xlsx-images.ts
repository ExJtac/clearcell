import { DrawingTypeEnum, ImageSourceType, type IWorkbookData, type IWorksheetData } from '@univerjs/core';
import type { ICellOverGridPosition } from '@univerjs/sheets';
import { SHEET_DRAWING_PLUGIN, SheetDrawingAnchorType, type ISheetDrawing, type ISheetImage } from '@univerjs/sheets-drawing';
import JSZip from 'jszip';
import { artNamespace, artNamespaces, drawingNamespace, drawingNamespaces, drawingParts, insertDrawing } from './xlsx-drawing';
import { elements, sub, type XmlElement } from './xlsx-elements';
import { addRelationship, addRootChildren, contentTypesPart, decodeXstring, maxColumns, maxRows,
  officeRelationshipNamespace, readPart, relationships, relationType, scanXml, target, worksheetParts, xmlDeclaration, xstring } from './xlsx-package';

type ImageMap = Record<string, { data: Record<string, ISheetDrawing>; order: string[] }>;
type Marker = ICellOverGridPosition;
const pixels = (value: number) => value / 9525;
const emus = (value: number) => Math.round(value * 9525);
const mimeTypes = { png: 'image/png', jpeg: 'image/jpeg', gif: 'image/gif' } as const;
type Format = keyof typeof mimeTypes;
const cropKeys = { left: 'l', right: 'r', top: 't', bottom: 'b' } as const;

function art(node: XmlElement | undefined, name: string) {
  return node?.children.find(child => child.name === name && artNamespaces.has(child.namespace));
}

function marker(node: XmlElement | undefined): Marker | undefined {
  if (!node) return undefined;
  const get = (key: string) => Number(sub(node, key)?.text);
  const result = { column: get('col'), row: get('row'), columnOffset: pixels(get('colOff')), rowOffset: pixels(get('rowOff')) };
  return Number.isSafeInteger(result.column) && Number.isSafeInteger(result.row) && result.column >= 0
    && result.row >= 0 && result.row < maxRows && result.column < maxColumns
    && Number.isFinite(result.columnOffset) && Number.isFinite(result.rowOffset) ? result : undefined;
}

function axis(defaultSize: number, limit: number, values: [number, number][]) {
  const offset = (index: number) => values.reduce((sum, [at, adjusted]) => at < index ? sum + adjusted : sum, index * defaultSize);
  const locate = (position: number) => {
    let start = 0;
    let end = limit;
    while (end - start > 1) {
      const middle = Math.floor((start + end) / 2);
      if (offset(middle) <= position) start = middle;
      else end = middle;
    }
    return [start, position - offset(start)] as const;
  };
  return { offset, locate };
}

function geometry(sheet: Partial<IWorksheetData>) {
  const width = sheet.defaultColumnWidth ?? 110;
  const height = sheet.defaultRowHeight ?? 25;
  const horizontal = axis(width, maxColumns, Object.entries(sheet.columnData ?? {}).map(([index, value]) =>
    [Number(index), (value.hd ? 0 : value.w ?? width) - width]));
  const vertical = axis(height, maxRows, Object.entries(sheet.rowData ?? {}).map(([index, value]) =>
    [Number(index), (value.hd ? 0 : value.h ?? height) - height]));
  return {
    point: (entry: Marker) => ({ x: horizontal.offset(entry.column) + entry.columnOffset, y: vertical.offset(entry.row) + entry.rowOffset }),
    position(x: number, y: number): Marker {
      const [column, columnOffset] = horizontal.locate(x);
      const [row, rowOffset] = vertical.locate(y);
      return { row, column, rowOffset, columnOffset };
    },
  };
}

function imageFormat(bytes: Uint8Array): Format | undefined {
  if (bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) return 'png';
  if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) return 'jpeg';
  if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x38) return 'gif';
  return undefined;
}

function readImage(anchor: XmlElement, picture: XmlElement, grid: ReturnType<typeof geometry>, source: string, bookId: string, sheetId: string): ISheetImage | undefined {
  const position = sub(anchor, 'pos');
  const ext = sub(anchor, 'ext');
  const absolute = anchor.name === 'absoluteAnchor' || anchor.attributes.editAs === 'absolute';
  const moves = anchor.name === 'oneCellAnchor' || anchor.attributes.editAs === 'oneCell';
  const from = marker(sub(anchor, 'from'));
  const to = marker(sub(anchor, 'to'));
  const origin = from ? grid.point(from) : { x: pixels(Number(position?.attributes.x)), y: pixels(Number(position?.attributes.y)) };
  const end = to ? grid.point(to) : undefined;
  const shape = art(sub(picture, 'spPr'), 'xfrm');
  const shapeExt = art(shape, 'ext');
  const shapeOrigin = art(shape, 'off');
  const x = Number(shapeOrigin?.attributes.x);
  const y = Number(shapeOrigin?.attributes.y);
  const shapeWidth = pixels(Number(shapeExt?.attributes.cx));
  const shapeHeight = pixels(Number(shapeExt?.attributes.cy));
  const width = ext ? pixels(Number(ext.attributes.cx)) : shapeWidth > 0 ? shapeWidth : (end?.x ?? NaN) - origin.x;
  const height = ext ? pixels(Number(ext.attributes.cy)) : shapeHeight > 0 ? shapeHeight : (end?.y ?? NaN) - origin.y;
  if (![origin.x, origin.y, width, height].every(Number.isFinite) || width <= 0 || height <= 0) return undefined;
  const direction = shape?.attributes ?? {};
  const angle = Number(direction.rot ?? 0) / 60_000;
  const meta = sub(sub(picture, 'nvPicPr'), 'cNvPr')?.attributes;
  const percent = art(sub(picture, 'blipFill'), 'srcRect')?.attributes;
  const fractions = Object.fromEntries(Object.entries(cropKeys).map(([key, tag]) => [key, Number(percent?.[tag] ?? 0) / 100_000]));
  const remainingWidth = 1 - fractions.left - fractions.right;
  const remainingHeight = 1 - fractions.top - fractions.bottom;
  const srcRect = percent && remainingWidth > 0 && remainingHeight > 0 && Object.values(fractions).every(value => Number.isFinite(value) && value >= 0)
    ? { left: fractions.left * width / remainingWidth, right: fractions.right * width / remainingWidth,
      top: fractions.top * height / remainingHeight, bottom: fractions.bottom * height / remainingHeight } : undefined;
  return {
    drawingId: crypto.randomUUID(), unitId: bookId, subUnitId: sheetId, drawingType: DrawingTypeEnum.DRAWING_IMAGE,
    imageSourceType: ImageSourceType.BASE64, source,
    axisAlignSheetTransform: { from: from ?? grid.position(origin.x, origin.y), to: to ?? grid.position(origin.x + width, origin.y + height) },
    transform: { left: absolute && Number.isFinite(x) ? pixels(x) : origin.x, top: absolute && Number.isFinite(y) ? pixels(y) : origin.y, width, height, angle: Number.isFinite(angle) ? angle : 0,
      flipX: direction.flipH === '1' || direction.flipH === 'true', flipY: direction.flipV === '1' || direction.flipV === 'true' },
    anchorType: absolute ? SheetDrawingAnchorType.None : moves ? SheetDrawingAnchorType.Position : SheetDrawingAnchorType.Both,
    name: meta?.name ? decodeXstring(meta.name) : undefined,
    description: meta?.descr ? decodeXstring(meta.descr) : undefined,
    hidden: meta?.hidden === '1' || meta?.hidden === 'true',
    srcRect,
  };
}

export async function loadExcelImages(zip: JSZip, book: IWorkbookData) {
  const idsByName = new Map(book.sheetOrder.map(id => [book.sheets[id].name, id]));
  const images: ImageMap = {};
  const media = new Map<string, string>();
  let omitted = 0;
  for (const { name, path } of await worksheetParts(zip)) {
    const sheetId = idsByName.get(name);
    if (!sheetId) continue;
    const sheet = book.sheets[sheetId];
    const grid = geometry(sheet);
    for (const drawing of await drawingParts(zip, path)) {
      const root = elements(await readPart(zip, drawing));
      if (!root || root.name !== 'wsDr' || !drawingNamespaces.has(root.namespace)) continue;
      const relations = new Map((await relationships(zip, drawing)).filter(relation => relationType(relation, 'image') && relation.mode !== 'External')
        .map(relation => [relation.id, relation]));
      for (const anchor of root.children) {
        const picture = sub(anchor, 'pic');
        if (!picture || !['oneCellAnchor', 'twoCellAnchor', 'absoluteAnchor'].includes(anchor.name)) continue;
        const id = art(sub(picture, 'blipFill'), 'blip')?.embeddedRelationship;
        const relation = id && relations.get(id);
        if (!relation) { omitted++; continue; }
        const mediaPath = target(drawing, relation);
        let source = media.get(mediaPath);
        if (!source) {
          const part = zip.file(mediaPath);
          const bytes = await part?.async('uint8array');
          const format = bytes && imageFormat(bytes);
          if (!part || !format) { omitted++; continue; }
          source = `data:${mimeTypes[format]};base64,${await part.async('base64')}`;
          media.set(mediaPath, source);
        }
        const image = readImage(anchor, picture, grid, source, book.id, sheetId);
        if (!image) { omitted++; continue; }
        const items = images[sheetId] ??= { order: [], data: {} };
        items.order.push(image.drawingId);
        items.data[image.drawingId] = image;
        sheet.rowCount = Math.min(maxRows, Math.max(sheet.rowCount ?? 0, image.axisAlignSheetTransform.to.row + 1));
        sheet.columnCount = Math.min(maxColumns, Math.max(sheet.columnCount ?? 0, image.axisAlignSheetTransform.to.column + 1));
      }
    }
  }
  if (Object.keys(images).length) (book.resources ??= []).push({ name: SHEET_DRAWING_PLUGIN, data: JSON.stringify(images) });
  return omitted;
}

export function workbookImages(book: IWorkbookData) {
  const snapshot = book.resources?.find(item => item.name === SHEET_DRAWING_PLUGIN);
  const values = snapshot?.data ? JSON.parse(snapshot.data) as ImageMap : {};
  const output = new Map<string, ISheetImage[]>();
  for (const id of book.sheetOrder) {
    const group = values[id];
    if (!group?.data) continue;
    const order = new Set([...(group.order ?? []), ...Object.keys(group.data)]);
    const images = [...order].flatMap(key => {
      const item = group.data[key];
      return item?.drawingType === DrawingTypeEnum.DRAWING_IMAGE ? [item as ISheetImage] : [];
    });
    if (images.length) output.set(id, images);
  }
  return output;
}

function markerXml(name: string, value: Marker) {
  return `<xdr:${name}><xdr:col>${value.column}</xdr:col><xdr:colOff>${emus(value.columnOffset)}</xdr:colOff>
    <xdr:row>${value.row}</xdr:row><xdr:rowOff>${emus(value.rowOffset)}</xdr:rowOff></xdr:${name}>`;
}

function imageXml(image: ISheetImage, id: number, relationship: string) {
  const { width = 0, height = 0, left = 0, top = 0, angle = 0, flipX, flipY } = image.transform ?? {};
  const { from, to } = image.axisAlignSheetTransform ?? image.sheetTransform ?? {};
  if (![width, height, left, top, angle].every(Number.isFinite) || width <= 0 || height <= 0) return '';
  const an = image.anchorType ?? SheetDrawingAnchorType.Position;
  const anchor = an === SheetDrawingAnchorType.None ? 'absoluteAnchor' : an === SheetDrawingAnchorType.Both ? 'twoCellAnchor' : 'oneCellAnchor';
  if (anchor !== 'absoluteAnchor' && !from || anchor === 'twoCellAnchor' && !to) return '';
  const { srcRect: crop } = image;
  const cropAttributes = crop ? Object.entries(cropKeys).map(([key, attr]) => {
    const horizontal = key === 'left' || key === 'right';
    const native = horizontal ? width + (crop.left ?? 0) + (crop.right ?? 0) : height + (crop.top ?? 0) + (crop.bottom ?? 0);
    return ` ${attr}="${Math.round((crop[key as keyof typeof crop] ?? 0) / native * 100_000)}"`;
  }).join('') : '';
  const extent = `<xdr:ext cx="${emus(width)}" cy="${emus(height)}"/>`;
  const placement = anchor === 'absoluteAnchor' ? `<xdr:pos x="${emus(left)}" y="${emus(top)}"/>${extent}`
    : markerXml('from', from!) + (anchor === 'twoCellAnchor' ? markerXml('to', to!) : extent);
  return `<xdr:${anchor}>${placement}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="${xstring(image.name || `Picture ${id}`)}"
    ${image.description ? `descr="${xstring(image.description)}"` : ''}${image.hidden ? ' hidden="1"' : ''}/><xdr:cNvPicPr/></xdr:nvPicPr>
    <xdr:blipFill><a:blip xmlns:r="${officeRelationshipNamespace}" r:embed="${relationship}"/>${cropAttributes ? `<a:srcRect${cropAttributes}/>` : ''}
    <a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>
    <a:xfrm rot="${Math.round(((angle % 360 + 360) % 360) * 60000)}"${flipX ? ' flipH="1"' : ''}${flipY ? ' flipV="1"' : ''}>
    <a:off x="${emus(left)}" y="${emus(top)}"/><a:ext cx="${emus(width)}" cy="${emus(height)}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:${anchor}>`;
}

export async function writeExcelImages(bytes: ArrayBuffer, book: IWorkbookData) {
  const ids = new Map(book.sheetOrder.map(id => [book.sheets[id].name ?? 'Sheet', id]));
  const images = workbookImages(book);
  if (!images.size) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const media = new Map<string, string>();
  const formats = new Set<Format>();
  let drawingNumber = 0;
  let imageNumber = 0;
  const overrides: string[] = [];
  for (const { name, path } of await worksheetParts(zip)) {
    const sheetImages = images.get(ids.get(name) ?? '');
    if (!sheetImages) continue;
    let [drawing] = await drawingParts(zip, path);
    const newPart = !drawing;
    if (!drawing) {
      while (zip.file(`xl/drawings/drawing${++drawingNumber}.xml`)) { /* Find an unused part name. */ }
      drawing = `xl/drawings/drawing${drawingNumber}.xml`;
    }
    const base = newPart ? xmlDeclaration + `<xdr:wsDr xmlns:xdr="${drawingNamespace}" xmlns:a="${artNamespace}"/>` : await readPart(zip, drawing);
    let nextId = 0;
    if (!newPart) scanXml(base, entry => {
      if (entry.tag.local === 'cNvPr' && drawingNamespaces.has(entry.tag.uri)) nextId = Math.max(nextId, Number(entry.tag.attributes.id?.value) || 0);
    });
    const anchors: string[] = [];
    for (const image of sheetImages) {
      const base64 = image.imageSourceType === ImageSourceType.BASE64 && /^data:image\/(png|jpeg|jpg|gif);base64,([\dA-Za-z+/]+=*)$/i.exec(image.source);
      if (!base64 || image.groupId) continue;
      const format = (base64[1].toLowerCase() === 'jpg' ? 'jpeg' : base64[1].toLowerCase()) as Format;
      let filename = media.get(image.source);
      if (!filename) {
        do { filename = `clearcell-image${++imageNumber}.${format}`; } while (zip.file(`xl/media/${filename}`));
        zip.file(`xl/media/${filename}`, base64[2], { base64: true });
        media.set(image.source, filename);
        formats.add(format);
      }
      const related = await addRelationship(zip, drawing, 'image', `../media/${filename}`);
      const anchor = imageXml(image, ++nextId, related);
      if (!anchor) throw new Error('An image cannot be exported because its worksheet position is invalid.');
      anchors.push(anchor);
    }
    if (!anchors.length) continue;
    zip.file(drawing, addRootChildren(base, 'wsDr', anchors.join('')));
    if (newPart) {
      const link = await addRelationship(zip, path, 'drawing', `../drawings/${drawing.split('/').at(-1)}`);
      zip.file(path, insertDrawing(await readPart(zip, path), link));
      overrides.push(`<Override PartName="/${drawing}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`);
    }
  }
  const types = await readPart(zip, contentTypesPart);
  scanXml(types, ({ tag, depth }) => {
    if (depth === 1 && tag.local === 'Default') formats.delete(tag.attributes.Extension?.value.toLowerCase() as Format);
  });
  const imageTypes = [...formats].map(format => `<Default Extension="${format}" ContentType="${mimeTypes[format]}"/>`);
  if (imageTypes.length || overrides.length) zip.file(contentTypesPart, addRootChildren(types, 'Types', [...imageTypes, ...overrides].join('')));
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
