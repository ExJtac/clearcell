import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import path from 'node:path';
import { setTimeout as pause } from 'node:timers/promises';
import ExcelJS from 'exceljs';
import { chromium } from 'playwright';

const release = process.env.CLEARCELL_RELEASE_DIR;
const arch = process.argv[2] ?? process.arch;
const suffix = arch === 'x64' ? '' : `-${arch}`;
const executables = {
  darwin: `mac${suffix}/Clearcell.app/Contents/MacOS/Clearcell`,
  linux: `linux${suffix}-unpacked/clearcell`,
  win32: `win${suffix}-unpacked/Clearcell.exe`,
};
const executable = process.env.CLEARCELL_PACKAGED_EXECUTABLE ?? path.join(release, executables[process.platform]);
const profile = await mkdtemp(path.join(path.dirname(release), 'packaged-test-'));
const application = spawn(executable, [`--user-data-dir=${profile}`, '--remote-debugging-port=0'], { stdio: 'inherit' });
let startupError;
const exited = new Promise(resolve => {
  application.once('error', error => { startupError = error; resolve(); });
  application.once('exit', (code, signal) => {
    startupError = new Error(`Clearcell exited with ${signal ?? code}.`);
    resolve();
  });
});

async function readPort() {
  const deadline = Date.now() + 30_000;
  while (Date.now() < deadline) {
    if (startupError) throw startupError;
    try {
      const content = await readFile(path.join(profile, 'DevToolsActivePort'), 'utf8');
      const [port] = content.split('\n');
      if (/^\d+$/.test(port)) return port;
    } catch (error) {
      if (error.code !== 'ENOENT') throw error;
    }
    await pause(100);
  }
  throw new Error('The packaged app did not start its test connection.');
}

async function waitForSavedCell(page, row, column, value, name, sheetName) {
  await page.waitForFunction(async ({ name, sheetName, row, column, value }) => {
    const database = await new Promise((resolve, reject) => {
      const request = indexedDB.open('clearcell');
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
    try {
      const documents = await new Promise((resolve, reject) => {
        const query = database.transaction('workbooks').objectStore('workbooks').getAll();
        query.onsuccess = () => resolve(query.result);
        query.onerror = () => reject(query.error);
      });
      return documents.some(({ workbook }) => {
        const sheet = workbook.sheets[workbook.sheetOrder[0]];
        return (!name || workbook.name === name) && (!sheetName || sheet?.name === sheetName)
          && sheet?.cellData?.[row]?.[column]?.v === value;
      });
    } finally {
      database.close();
    }
  }, { name, sheetName, row, column, value }, { timeout: 20_000 });
}

async function downloadWorkbook(page, expectedName, password) {
  await page.locator('#download').click();
  if (password) {
    await page.locator('#encrypt-download').check();
    await page.locator('#export-password').fill(password);
    await page.locator('#export-password-confirm').fill(password);
  }
  const [download] = await Promise.all([
    page.waitForEvent('download'),
    page.locator('#save-xlsx').click(),
  ]);
  assert.equal(download.suggestedFilename(), expectedName, 'The download should use the active workbook name.');
  const parts = [];
  for await (const chunk of await download.createReadStream()) parts.push(chunk);
  return Buffer.concat(parts);
}

async function testWorkbookExchange(page) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Stock');
  sheet.getCell('A1').value = 'Units';
  sheet.getCell('A2').value = 19;
  sheet.getCell('B2').value = { formula: 'SUM(A2,10)', result: 0 };
  const trimFormula = 'ROWS(_xlfn.TRIMRANGE(A2:A10))';
  const lambdaFormula = '_xlfn.LAMBDA(_xlpm.x,_xlpm.y,IF(_xlfn.ISOMITTED(_xlpm.y),"missing",_xlpm.x+_xlpm.y))(1,)';
  sheet.getCell('C2').value = { formula: trimFormula, result: 0 };
  sheet.getCell('D2').value = { formula: lambdaFormula, result: 'stale cache' };
  sheet.getCell('F2').value = 'East';
  sheet.getCell('G2').value = 'Q1';
  sheet.getCell('H2').value = 4;
  sheet.getCell('F3').value = 'West';
  sheet.getCell('G3').value = 'Q2';
  sheet.getCell('H3').value = 7;
  const pivotFormula = '_xlfn.PIVOTBY(F2:F3,G2:G3,H2:H3,_xleta.SUM)';
  sheet.getCell('J2').value = { formula: pivotFormula, result: 'stale cache' };
  sheet.getCell('O2').value = { formula: 'INDEX(_xlfn.ANCHORARRAY(J2),4,4)', result: 0 };
  sheet.getCell('P2').value = { formula: 'DBCS("ﾊﾟﾝ")', result: 'stale cache' };
  const attach = (name, bytes) => page.locator('#file').setInputFiles({
    name, mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: Buffer.from(bytes),
  });
  await attach('Packaged inventory.xlsx', await workbook.xlsx.writeBuffer());
  await page.getByText('Opened Packaged inventory.xlsx with compatibility limits.', { exact: true }).waitFor();
  await waitForSavedCell(page, 1, 1, 29, 'Packaged inventory', 'Stock');
  await waitForSavedCell(page, 1, 2, 1, 'Packaged inventory', 'Stock');
  await waitForSavedCell(page, 1, 3, 'missing', 'Packaged inventory', 'Stock');
  await waitForSavedCell(page, 1, 14, 11, 'Packaged inventory', 'Stock');
  await waitForSavedCell(page, 1, 15, 'パン', 'Packaged inventory', 'Stock');

  const exported = new ExcelJS.Workbook();
  await exported.xlsx.load(await downloadWorkbook(page, 'Packaged inventory.xlsx'));
  assert.deepEqual(exported.worksheets.map(sheet => sheet.name), ['Stock']);
  const exportedSheet = exported.getWorksheet('Stock');
  assert.deepEqual(exportedSheet.getCell('B2').value, { formula: 'SUM(A2,10)', result: 29 });
  assert.deepEqual(exportedSheet.getCell('C2').value, { formula: trimFormula, result: 1 });
  assert.deepEqual(exportedSheet.getCell('D2').value, { formula: lambdaFormula, result: 'missing' });
  assert.equal(exportedSheet.getCell('J2').formula, pivotFormula);
  assert.equal(exportedSheet.getCell('J2').value.ref, 'J2:M5');
  assert.equal(exportedSheet.getCell('M5').value, 11);
  assert.deepEqual(exportedSheet.getCell('P2').value, { formula: 'DBCS("ﾊﾟﾝ")', result: 'パン' });

  const password = 'Synthetic packaged workbook test';
  const encrypted = await downloadWorkbook(page, 'Packaged inventory.xlsx', password);
  assert.equal(encrypted.subarray(0, 8).toString('hex'), 'd0cf11e0a1b11ae1');
  await attach('Packaged encrypted.xlsx', encrypted);
  const unlock = page.locator('#unlock-workbook');
  await unlock.locator('input').fill(password);
  await unlock.getByRole('button', { name: 'Unlock workbook' }).click();
  await page.locator('#save-state').getByText('Encrypted workbook · Session only', { exact: true }).waitFor();
  assert.equal(await page.locator('#document-name').inputValue(), 'Packaged encrypted');
  await page.getByText('Stock', { exact: true }).waitFor();
}

let browser;
try {
  const port = await readPort();
  browser = await chromium.connectOverCDP(`http://127.0.0.1:${port}`, { timeout: 15_000 });
  const [context] = browser.contexts();
  const page = context.pages()[0] ?? await context.waitForEvent('page', { timeout: 15_000 });
  page.setDefaultTimeout(20_000);
  await page.locator('#editor canvas').first().waitFor({ timeout: 20_000 });
  await page.getByText('Saved on this device', { exact: true }).waitFor({ timeout: 20_000 });
  await waitForSavedCell(page, 7, 4, 144300);
  await testWorkbookExchange(page);
  console.log(`Packaged Clearcell started, calculated and saved formulas, and round-tripped plain and encrypted XLSX on ${process.platform} ${process.arch}.`);
} finally {
  try {
    await browser?.close();
  } finally {
    if (!startupError) {
      application.kill();
      const stopped = await Promise.race([exited.then(() => true), pause(3_000, false, { ref: false })]);
      if (!stopped) {
        application.kill('SIGKILL');
        await exited;
      }
    }
    await rm(profile, { recursive: true, force: true, maxRetries: 4, retryDelay: 200 });
  }
}
