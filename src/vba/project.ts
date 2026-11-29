import type { VbaProject } from '../xlsx-vba';
import { openCompoundFile } from '../compound-file';

const chunkSize = 4096;
const maxProjectBytes = 32 * 1024 * 1024;
const maxDecodedStreamBytes = 4 * 1024 * 1024;
const unicode = new TextDecoder('utf-16le', { fatal: true, ignoreBOM: true });
const invalid = (): never => { throw new Error('The embedded VBA project contains invalid source records.'); };

// MS-OVBA section 2.4.1. Copy tokens can reference bytes produced by the same token.
function decompress(bytes: Uint8Array) {
  if (bytes[0] !== 1) invalid();
  const chunks: Uint8Array[] = [];
  let total = 0;
  let cursor = 1;
  while (cursor < bytes.length) {
    if (cursor + 2 > bytes.length) invalid();
    const header = bytes[cursor] | (bytes[cursor + 1] << 8);
    const end = cursor + (header & 0x0fff) + 3;
    cursor += 2;
    if ((header & 0x7000) !== 0x3000 || end > bytes.length) invalid();
    let chunk: Uint8Array;
    if (!(header & 0x8000)) {
      if (end - cursor !== chunkSize) invalid();
      chunk = bytes.subarray(cursor, end);
      cursor = end;
    } else {
      const output = new Uint8Array(chunkSize);
      let used = 0;
      while (cursor < end) {
        const flags = bytes[cursor++];
        // Some Excel streams end a complete token group with an empty zero flag.
        if (cursor === end && (!used || flags !== 0)) invalid();
        for (let bit = 0; bit < 8 && cursor < end; bit++) {
          if (!(flags & (1 << bit))) {
            if (used === chunkSize) invalid();
            output[used++] = bytes[cursor++];
            continue;
          }
          if (cursor + 2 > end || !used) invalid();
          const token = bytes[cursor] | (bytes[cursor + 1] << 8);
          cursor += 2;
          const lengthBits = 16 - Math.max(4, Math.ceil(Math.log2(used)));
          const distance = (token >>> lengthBits) + 1;
          const length = (token & ((1 << lengthBits) - 1)) + 3;
          if (distance > used || used + length > chunkSize) invalid();
          const stop = used + length;
          while (used < stop) {
            output[used] = output[used - distance];
            used++;
          }
        }
      }
      if (end < bytes.length && used !== chunkSize) invalid();
      chunk = output.subarray(0, used);
    }
    total += chunk.length;
    if (total > maxDecodedStreamBytes) throw new Error('A VBA source stream exceeds the 4 MiB reading limit.');
    chunks.push(chunk);
  }
  const output = new Uint8Array(total);
  let offset = 0;
  for (const chunk of chunks) {
    output.set(chunk, offset);
    offset += chunk.length;
  }
  return output;
}

class Records {
  private cursor = 0;
  private readonly view: DataView;

  constructor(private readonly bytes: Uint8Array) {
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  }

  peek() {
    if (this.cursor + 2 > this.bytes.length) invalid();
    return this.view.getUint16(this.cursor, true);
  }

  id(expected: number) {
    if (this.peek() !== expected) invalid();
    this.cursor += 2;
  }

  take(length: number) {
    if (this.cursor + length > this.bytes.length) invalid();
    const start = this.cursor;
    this.cursor += length;
    return this.bytes.subarray(start, this.cursor);
  }

  sized() {
    const length = uint(this.take(4));
    return this.take(length);
  }

  record(id: number, size?: number) {
    this.id(id);
    const data = this.sized();
    if (size !== undefined && data.length !== size) invalid();
    return data;
  }

  finish() {
    if (this.bytes.subarray(this.cursor).some(byte => byte !== 0)) invalid();
  }
}

function uint(bytes: Uint8Array) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  return bytes.length === 2 ? view.getUint16(0, true) : view.getUint32(0, true);
}

const encodings: Readonly<Record<number, string>> = {
  866: 'ibm866', 874: 'windows-874', 932: 'shift_jis', 936: 'gbk', 949: 'euc-kr', 950: 'big5',
  10000: 'macintosh', 10007: 'x-mac-cyrillic', 20866: 'koi8-r', 21866: 'koi8-u',
  28591: 'iso-8859-1', 28592: 'iso-8859-2', 54936: 'gb18030', 65001: 'utf-8',
};

function decoder(codePage: number) {
  const label = codePage >= 1250 && codePage <= 1258 ? `windows-${codePage}` : encodings[codePage];
  if (!label) throw new Error(`VBA code page ${codePage} is unsupported.`);
  return new TextDecoder(label, { fatal: true, ignoreBOM: true });
}

function referenceName(records: Records) {
  records.record(0x0016);
  // Some Mac-written references omit the Unicode name tail.
  if (records.peek() === 0x003e) records.record(0x003e);
}

function skipReferences(records: Records) {
  while (records.peek() !== 0x000f) {
    if (records.peek() === 0x0016) referenceName(records);
    const type = records.peek();
    if (type === 0x0033) records.record(type);
    else if (type === 0x000d || type === 0x000e) {
      records.id(type);
      records.take(4); // Record size is reserved on read.
      records.sized();
      if (type === 0x000e) records.sized();
      records.take(6);
    } else if (type === 0x002f) {
      records.id(type);
      records.take(4);
      records.sized();
      records.take(6);
      if (records.peek() === 0x0016) referenceName(records);
      records.id(0x0030);
      records.take(4);
      records.sized();
      records.take(26);
    } else {
      invalid();
    }
  }
}

export type EmbeddedModule = {
  name: string;
  kind: 'standard' | 'object';
  readSource: () => string;
};

// MS-OVBA section 2.3.4. Ignore the project performance caches and resolve source using dir offsets.
export function readEmbeddedModules(project: VbaProject): EmbeddedModule[] {
  if (project.project.length > Math.ceil(maxProjectBytes / 3) * 4) {
    throw new Error('This embedded VBA project exceeds the 32 MiB reading limit.');
  }
  const binary = atob(project.project);
  if (binary.length > maxProjectBytes) throw new Error('This embedded VBA project exceeds the 32 MiB reading limit.');
  const bytes = new Uint8Array(binary.length);
  for (let index = 0; index < bytes.length; index++) bytes[index] = binary.charCodeAt(index);
  const readStream = openCompoundFile(bytes).storage('VBA');
  const records = new Records(decompress(readStream('dir')));
  records.record(0x0001, 4); // PROJECTSYSKIND
  if (records.peek() === 0x004a) records.record(0x004a, 4);
  records.record(0x0002, 4);
  records.record(0x0014, 4);
  const encoding = decoder(uint(records.record(0x0003, 2)));
  records.record(0x0004);
  records.record(0x0005);
  records.record(0x0040);
  records.record(0x0006);
  records.record(0x003d);
  records.record(0x0007, 4);
  records.record(0x0008, 4);
  records.id(0x0009);
  records.take(10); // PROJECTVERSION's reserved field is not its payload length.
  if (records.peek() === 0x000c) {
    records.record(0x000c);
    records.record(0x003c);
  }
  skipReferences(records);

  const count = uint(records.record(0x000f, 2));
  records.record(0x0013, 2);
  const modules: EmbeddedModule[] = [];
  const streams = new Set<string>();
  for (let index = 0; index < count; index++) {
    const ansiName = records.record(0x0019);
    const unicodeName = records.peek() === 0x0047 ? records.record(0x0047) : undefined;
    const ansiStreamName = records.record(0x001a);
    const unicodeStreamName = records.record(0x0032);
    const name = unicodeName?.length ? unicode.decode(unicodeName) : encoding.decode(ansiName);
    const stream = unicodeStreamName.length ? unicode.decode(unicodeStreamName) : encoding.decode(ansiStreamName);
    const key = stream.toUpperCase();
    if (!name || !stream || streams.has(key)) invalid();
    streams.add(key);
    records.record(0x001c);
    records.record(0x0048);
    const offset = uint(records.record(0x0031, 4));
    records.record(0x001e, 4);
    records.record(0x002c, 2);
    const kind = records.peek() === 0x0021 ? 'standard' : 'object';
    records.record(kind === 'standard' ? 0x0021 : 0x0022, 0);
    if (records.peek() === 0x0025) records.record(0x0025, 0);
    if (records.peek() === 0x0028) records.record(0x0028, 0);
    records.record(0x002b, 0);

    modules.push({ name, kind, readSource: () => {
      const streamBytes = readStream(stream);
      if (offset >= streamBytes.length) invalid();
      return encoding.decode(decompress(streamBytes.subarray(offset))).replace(/\u0000+$/, '');
    } });
  }
  records.record(0x0010, 0);
  records.finish();
  return modules;
}
