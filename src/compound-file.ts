// Read-only Compound File Binary streams (MS-CFB sections 2.2–2.7).
export const compoundHeader = '\u00d0\u00cf\u0011\u00e0\u00a1\u00b1\u001a\u00e1';
export const isCompoundFile = (bytes: Uint8Array) => String.fromCharCode(...bytes.subarray(0, 8)) === compoundHeader;

const noStream = 0xffffffff;
const endOfChain = 0xfffffffe;
const fatSector = 0xfffffffd;
const difatSector = 0xfffffffc;
const miniSectorSize = 64;
const miniStreamCutoff = 4096;
const directoryEntrySize = 128;
const unicode = new TextDecoder('utf-16le', { fatal: true, ignoreBOM: true });

const view = (bytes: Uint8Array) => new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
const invalid = (): never => { throw new Error('The compound file has an invalid sector or directory structure.'); };

function chain(first: number, next: (id: number) => number, limit: number, expected?: number) {
  const sectors: number[] = [];
  const seen = new Set<number>();
  for (let id = first; id !== endOfChain; id = next(id)) {
    if (id >= limit || seen.has(id) || sectors.length === expected) invalid();
    seen.add(id);
    sectors.push(id);
  }
  if (expected !== undefined && sectors.length !== expected) invalid();
  return sectors;
}

function collect(sectors: number[], read: (id: number, length: number) => Uint8Array, sectorSize: number, size = sectors.length * sectorSize) {
  const bytes = new Uint8Array(size);
  sectors.forEach((id, index) => {
    const offset = index * sectorSize;
    const length = Math.min(sectorSize, size - offset);
    bytes.set(read(id, length).subarray(0, length), offset);
  });
  return bytes;
}

type Entry = { name: string; type: number; left: number; right: number; child: number; sector: number; size: number };

export function openCompoundFile(bytes: Uint8Array) {
  if (bytes.length < 512 || !isCompoundFile(bytes)) invalid();
  const h = view(bytes);
  const major = h.getUint16(26, true);
  const sectorShift = h.getUint16(30, true);
  if (!((major === 3 && sectorShift === 9) || (major === 4 && sectorShift === 12))
    || h.getUint16(28, true) !== 0xfffe || h.getUint16(32, true) !== 6
    || h.getUint32(56, true) !== miniStreamCutoff) invalid();

  const sectorSize = 2 ** sectorShift;
  const sectorCount = bytes.length / sectorSize - 1;
  if (!Number.isInteger(sectorCount) || sectorCount < 2) invalid();
  const sectorsPerFat = sectorSize / 4;
  const fatCount = h.getUint32(44, true);
  const difatCount = h.getUint32(72, true);
  if (!fatCount || fatCount + difatCount > sectorCount) invalid();
  const sector = (id: number) => {
    if (id >= sectorCount) invalid();
    const offset = (id + 1) * sectorSize;
    return bytes.subarray(offset, offset + sectorSize);
  };

  const fatIds: number[] = [];
  const addFatIds = (entries: DataView, start: number, count: number) => {
    for (let i = 0; i < count; i++) {
      const id = entries.getUint32(start + i * 4, true);
      if (id === noStream) continue;
      if (id >= sectorCount || fatIds.length === fatCount) invalid();
      fatIds.push(id);
    }
  };
  addFatIds(h, 76, 109);
  const difatIds = chain(h.getUint32(68, true), id => {
    const entries = view(sector(id));
    addFatIds(entries, 0, sectorsPerFat - 1);
    return entries.getUint32(sectorSize - 4, true);
  }, sectorCount, difatCount);
  if (fatIds.length !== fatCount || new Set(fatIds).size !== fatCount || fatCount * sectorsPerFat < sectorCount) invalid();

  const fat = fatIds.map(id => view(sector(id)));
  const next = (id: number) => fat[Math.floor(id / sectorsPerFat)].getUint32((id % sectorsPerFat) * 4, true);
  if (!fatIds.every(id => next(id) === fatSector) || !difatIds.every(id => next(id) === difatSector)) invalid();
  const mainChain = (start: number, count?: number) => chain(start, next, sectorCount, count);
  const dirSectors = mainChain(h.getUint32(48, true), major === 4 ? h.getUint32(40, true) : undefined);
  if (!dirSectors.length) invalid();
  const entriesPerSector = sectorSize / directoryEntrySize;
  const entry = (id: number): Entry => {
    if (id >= dirSectors.length * entriesPerSector) invalid();
    const at = (id % entriesPerSector) * directoryEntrySize;
    const data = sector(dirSectors[Math.floor(id / entriesPerSector)]).subarray(at, at + directoryEntrySize);
    const d = view(data);
    const type = d.getUint8(66);
    const nameLength = d.getUint16(64, true);
    if (![1, 2, 5].includes(type) || nameLength < 4 || nameLength > 64 || nameLength % 2 || d.getUint16(nameLength - 2, true)) invalid();
    const name = unicode.decode(data.subarray(0, nameLength - 2));
    if (/[\u0000/\\:!]/.test(name)) invalid();
    const size = d.getUint32(120, true) + (major === 4 ? d.getUint32(124, true) * 2 ** 32 : 0);
    return {
      name, type, size, left: d.getUint32(68, true), right: d.getUint32(72, true),
      child: d.getUint32(76, true), sector: d.getUint32(116, true),
    };
  };

  const children = (parent: Entry) => {
    const items = new Map<string, Entry>();
    const seen = new Set<number>();
    const pending = [parent.child];
    while (pending.length) {
      const id = pending.pop()!;
      if (id === noStream) continue;
      if (seen.has(id)) invalid();
      seen.add(id);
      const child = entry(id);
      const key = child.name.toUpperCase();
      if (id === 0 || child.type === 5 || items.has(key)) invalid();
      items.set(key, child);
      pending.push(child.left, child.right);
    }
    return items;
  };

  const root = entry(0);
  if (root.type !== 5 || root.size > bytes.length) invalid();
  const storages = children(root);
  let miniStream: Uint8Array | undefined;
  let miniFat: DataView | undefined;

  const read = (streams: Map<string, Entry>, name: string) => {
    const stream = streams.get(name.toUpperCase());
    if (!stream || stream.type !== 2) throw new Error(`Compound file stream "${name}" was not found.`);
    if (stream.size > bytes.length) invalid();
    if (!stream.size) return new Uint8Array();
    if (stream.size >= miniStreamCutoff) {
      return collect(mainChain(stream.sector, Math.ceil(stream.size / sectorSize)), sector, sectorSize, stream.size);
    }
    miniStream ??= collect(mainChain(root.sector, Math.ceil(root.size / sectorSize)), sector, sectorSize, root.size);
    miniFat ??= view(collect(mainChain(h.getUint32(60, true), h.getUint32(64, true)), sector, sectorSize));
    const limit = Math.min(miniFat.byteLength / 4, Math.ceil(miniStream.length / miniSectorSize));
    const miniIds = chain(stream.sector, id => miniFat!.getUint32(id * 4, true), limit, Math.ceil(stream.size / miniSectorSize));
    return collect(miniIds, (id, length) => {
      const offset = id * miniSectorSize;
      if (offset + length > miniStream!.length) invalid();
      return miniStream!.subarray(offset, offset + length);
    }, miniSectorSize, stream.size);
  };

  return {
    hasStream: (name: string) => storages.get(name.toUpperCase())?.type === 2,
    stream: (name: string) => read(storages, name),
    storage(name: string) {
      const store = storages.get(name.toUpperCase());
      if (!store || store.type !== 1) throw new Error(`Compound file storage "${name}" was not found.`);
      const streams = children(store);
      return (streamName: string) => read(streams, streamName);
    },
  };
}
