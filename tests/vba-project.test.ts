import { expect, it } from 'vitest';
import { readEmbeddedModules } from '../src/vba/project';
import { runVba } from '../src/vba/runtime';
import type { VbaProject } from '../src/xlsx-vba';

const encoded = (text: string) => [...Buffer.from(text, 'latin1')];
const unicode = (text: string) => [...Buffer.from(text, 'utf16le')];
const word = (n: number) => [n & 255, (n >>> 8) & 255];
const long = (n: number) => [...word(n), ...word(n >>> 16)];
const record = (id: number, payload: number[] = []) => [...word(id), ...long(payload.length), ...payload];

function compressed(data: number[]) {
  const tokens = [];
  for (let at = 0; at < data.length; at += 8) tokens.push(0, ...data.slice(at, at + 8));
  if (data.length % 8 === 0) tokens.push(0); // Excel also emits a final empty flag group.
  return [1, ...word(0xb000 | (tokens.length - 1)), ...tokens];
}

const moduleName = 'Sales';
const source = 'Attribute VB_Name = "Sales"\r\nSub Update()\r\nCall Rates.Fill()\r\nRange("B2").Value = Range("B2").Value & "é"\r\nEnd Sub\r\n';
const objectSource = 'Attribute VB_Name = "Feuille"\r\n';
const helperSource = 'Attribute VB_Name = "Rates"\r\nOption Private Module\r\nPublic Sub Fill()\r\nRange("B2").Value = "Caf"\r\nEnd Sub\r\n';

function moduleRecord(name: string, stream: string, offset: number, type: number) {
  return [
    ...record(0x0019, encoded(name)),
    ...record(0x0047, unicode(name)),
    ...record(0x001a, encoded(stream)),
    ...record(0x0032, unicode(stream)),
    ...record(0x001c), ...record(0x0048),
    ...record(0x0031, long(offset)), ...record(0x001e, long(0)), ...record(0x002c, word(0)),
    ...record(type), ...record(0x002b),
  ];
}

function fixture(sourceOffset = 3) {
  const dir = compressed([
    ...record(0x0001, long(1)), ...record(0x0002, long(1033)), ...record(0x0014, long(1033)),
    ...record(0x0003, word(1252)), ...record(0x0004, encoded('VBAProject')),
    ...record(0x0005), ...record(0x0040), ...record(0x0006), ...record(0x003d),
    ...record(0x0007, long(0)), ...record(0x0008, long(0)), ...record(0x0009, long(1)), ...word(0),
    ...record(0x000f, word(3)), ...record(0x0013, word(0)),
    ...moduleRecord(moduleName, 'Ventes', sourceOffset, 0x0021),
    ...moduleRecord('Feuille', 'Feuille', 0, 0x0022),
    ...moduleRecord('Rates', 'Rates', 0, 0x0021),
    ...record(0x0010),
  ]);
  const moduleBytes = [0x41, 0x01, 0xb0, ...compressed(encoded(source))];
  const objectBytes = compressed(encoded(objectSource));
  const bytes = Buffer.alloc(7 * 512);
  const sector = (id: number) => bytes.subarray((id + 1) * 512, (id + 2) * 512);
  const header = bytes.subarray(0, 512);
  Buffer.from('d0cf11e0a1b11ae1', 'hex').copy(header);
  header.writeUInt16LE(0x003e, 24);
  header.writeUInt16LE(3, 26);
  header.writeUInt16LE(0xfffe, 28);
  header.writeUInt16LE(9, 30);
  header.writeUInt16LE(6, 32);
  header.writeUInt32LE(1, 44); // FAT sector count
  header.writeUInt32LE(1, 48); // directory first sector
  header.writeUInt32LE(4096, 56);
  header.writeUInt32LE(3, 60); // mini FAT first sector
  header.writeUInt32LE(1, 64); // mini FAT sector count
  header.writeUInt32LE(0xfffffffe, 68); // no DIFAT chain
  header.fill(0xff, 76);
  header.writeUInt32LE(0, 76); // FAT sector index in the DIFAT header

  const fat = sector(0).fill(0xff);
  [0xfffffffd, 2, 0xfffffffe, 0xfffffffe, 5, 0xfffffffe].forEach((id, index) => fat.writeUInt32LE(id, index * 4));

  function entry(id: number, name: string, type: number, options: { child?: number; right?: number; start?: number; size?: number }) {
    const dir = sector(id < 4 ? 1 : 2).subarray(id % 4 * 128, (id % 4 + 1) * 128);
    const encodedName = Buffer.from(name + '\0', 'utf16le');
    encodedName.copy(dir);
    dir.writeUInt16LE(encodedName.length, 64);
    dir[66] = type;
    dir[67] = 1;
    dir.writeUInt32LE(0xffffffff, 68);
    dir.writeUInt32LE(options.right ?? 0xffffffff, 72);
    dir.writeUInt32LE(options.child ?? 0xffffffff, 76);
    dir.writeUInt32LE(options.start ?? 0, 116);
    dir.writeUInt32LE(options.size ?? 0, 120);
  }

  const miniFat = sector(3).fill(0xff);
  const miniStream = bytes.subarray(5 * 512, 7 * 512);
  let nextMiniId = 0;
  function miniStreamEntry(id: number, name: string, data: number[], right?: number) {
    const first = nextMiniId;
    miniStream.set(data, first * 64);
    nextMiniId += Math.ceil(data.length / 64);
    for (let i = first; i < nextMiniId; i++) miniFat.writeUInt32LE(i + 1 === nextMiniId ? 0xfffffffe : i + 1, i * 4);
    entry(id, name, 2, { start: first, size: data.length, right });
  }

  entry(0, 'Root Entry', 5, { child: 1, start: 4, size: 1024 });
  entry(1, 'VBA', 1, { child: 2 });
  miniStreamEntry(2, 'dir', dir, 3);
  miniStreamEntry(3, 'Ventes', moduleBytes, 4);
  miniStreamEntry(4, 'Feuille', objectBytes, 5);
  miniStreamEntry(5, 'Rates', compressed(encoded(helperSource)));
  return bytes;
}

function project(bytes: Buffer): VbaProject {
  return { project: bytes.toString('base64'), signatures: [], workbookCodeName: 'ThisWorkbook', sheetCodeNames: {} };
}

it('reads embedded modules and executes a qualified call using the project’s declared code page', () => {
  const modules = readEmbeddedModules(project(fixture()));
  expect(modules.map(({ name, kind }) => ({ name, kind }))).toEqual([
    { name: moduleName, kind: 'standard' }, { name: 'Feuille', kind: 'object' }, { name: 'Rates', kind: 'standard' },
  ]);
  expect(modules[1].readSource()).toBe(objectSource);
  expect(modules[0].readSource()).toBe(source);
  const { writes } = runVba({ entry: moduleName, modules: modules.filter(module => module.kind === 'standard') },
    'Update', { rows: 10, columns: 10, read: () => ({ value: null }) });
  expect(writes).toEqual([{ row: 1, column: 1, kind: 'value', value: 'Café' }]);
});

it('leaves valid modules accessible when a separate source offset is invalid', () => {
  const [broken, valid] = readEmbeddedModules(project(fixture(65_536)));
  expect(() => broken.readSource()).toThrow('invalid source records');
  expect(valid.readSource()).toBe(objectSource);
});

it('rejects a truncated compound file without altering the workbook payload', () => {
  const bytes = fixture().subarray(0, -1);
  expect(() => readEmbeddedModules(project(bytes))).toThrow('invalid sector or directory structure');
});
