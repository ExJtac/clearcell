import { spawn } from 'node:child_process';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import path from 'node:path';
import { setTimeout as pause } from 'node:timers/promises';
import { chromium } from 'playwright';

const release = process.env.CLEARCELL_RELEASE_DIR;
const arch = process.argv[2] ?? process.arch;
const suffix = arch === 'x64' ? '' : `-${arch}`;
const executables = {
  darwin: `mac${suffix}/Clearcell.app/Contents/MacOS/Clearcell`,
  linux: `linux${suffix}-unpacked/clearcell`,
  win32: `win${suffix}-unpacked/Clearcell.exe`,
};
const executable = path.join(release, executables[process.platform]);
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

let browser;
try {
  const port = await readPort();
  browser = await chromium.connectOverCDP(`http://127.0.0.1:${port}`, { timeout: 15_000 });
  const [context] = browser.contexts();
  const page = context.pages()[0] ?? await context.waitForEvent('page', { timeout: 15_000 });
  await page.locator('#editor canvas').first().waitFor({ timeout: 20_000 });
  await page.getByText('Saved on this device', { exact: true }).waitFor({ timeout: 20_000 });
  await page.waitForFunction(async () => {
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
      return documents.some(({ workbook }) => workbook.sheets[workbook.sheetOrder[0]].cellData?.[7]?.[4]?.v === 144300);
    } finally {
      database.close();
    }
  }, undefined, { timeout: 20_000 });
  console.log(`Packaged Clearcell started, rendered the editor, calculated a formula and saved on ${process.platform} ${process.arch}.`);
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
