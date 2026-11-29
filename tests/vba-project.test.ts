import { expect, it } from 'vitest';
import { readEmbeddedModules } from '../src/vba/project';
import { runVba } from '../src/vba/runtime';
import type { VbaProject } from '../src/xlsx-vba';

import { moduleName, objectSource, source, vbaFixture } from './fixtures/vba-project';

function project(bytes: Buffer): VbaProject {
  return { project: bytes.toString('base64'), signatures: [], workbookCodeName: 'ThisWorkbook', sheetCodeNames: {} };
}

it('reads embedded modules and executes a qualified call using the project’s declared code page', () => {
  const modules = readEmbeddedModules(project(vbaFixture()));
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
  const [broken, valid] = readEmbeddedModules(project(vbaFixture(65_536)));
  expect(() => broken.readSource()).toThrow('invalid source records');
  expect(valid.readSource()).toBe(objectSource);
});

it('rejects a truncated compound file without altering the workbook payload', () => {
  const bytes = vbaFixture().subarray(0, -1);
  expect(() => readEmbeddedModules(project(bytes))).toThrow('invalid sector or directory structure');
});
