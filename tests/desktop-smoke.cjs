const { app } = require('electron');
const { mkdtempSync } = require('node:fs');
const { tmpdir } = require('node:os');
const path = require('node:path');

const profile = mkdtempSync(path.join(tmpdir(), 'clearcell-desktop-'));
app.setPath('userData', profile);
const timeout = setTimeout(() => {
  console.error('The desktop renderer did not complete startup.');
  app.exit(1);
}, 45_000);

app.once('browser-window-created', (_event, window) => {
  window.webContents.once('did-finish-load', async () => {
    try {
      const result = await window.webContents.executeJavaScript(`(async () => {
        const pause = () => new Promise(resolve => setTimeout(resolve, 50));
        for (let attempt = 0; attempt < 200; attempt++) {
          if (document.querySelector('#save-state')?.textContent === 'Saved on this device') break;
          await pause();
        }
        const database = await new Promise((resolve, reject) => {
          const request = indexedDB.open('clearcell');
          request.onsuccess = () => resolve(request.result);
          request.onerror = () => reject(request.error);
        });
        try {
          for (let attempt = 0; attempt < 100; attempt++) {
            const documents = await new Promise((resolve, reject) => {
              const request = database.transaction('workbooks').objectStore('workbooks').getAll();
              request.onsuccess = () => resolve(request.result);
              request.onerror = () => reject(request.error);
            });
            const workbook = documents[0]?.workbook;
            const total = workbook?.sheets[workbook.sheetOrder[0]].cellData[7][4];
            if (total?.v === 144300) {
              return { title: document.title, canvas: Boolean(document.querySelector('#editor canvas')), total };
            }
            await pause();
          }
          throw new Error('The sample workbook did not save its calculated quarter total.');
        } finally {
          database.close();
        }
      })()`, true);
      if (!result.title.includes('Clearcell') || !result.canvas || result.total.f !== '=SUM(B8:D8)') {
        throw new Error(`Unexpected renderer state: ${JSON.stringify(result)}`);
      }
      const goal = await window.webContents.executeJavaScript(`(async () => {
        const waitFor = async (find, failure) => {
          for (let attempt = 0; attempt < 200; attempt++) {
            const value = find();
            if (value) return value;
            await new Promise(resolve => setTimeout(resolve, 50));
          }
          throw new Error(failure());
        };
        document.querySelector('#what-if').click();
        const seek = await waitFor(() => document.querySelector('#what-if-seek'), () => 'What-if panel did not open.');
        seek.click();
        const formulaField = await waitFor(() => document.querySelector('#seek-formula'), () => 'Goal Seek dialog did not open.');
        formulaField.value = 'E8';
        document.querySelector('#seek-target').value = '144800';
        document.querySelector('#seek-input').value = 'B5';
        document.querySelector('#what-if-calculate').click();
        const apply = await waitFor(
          () => {
            const button = document.querySelector('#what-if-apply');
            return button && !button.hidden ? button : null;
          },
          () => document.querySelector('#what-if-status')?.textContent || 'Goal Seek did not produce a trial result.',
        );
        const preview = document.querySelector('#what-if-status').textContent;
        apply.click();
        await waitFor(() => document.querySelector('#toast')?.textContent === 'Goal Seek result applied.',
          () => document.querySelector('#what-if-status')?.textContent || 'The Goal Seek result was not applied.');
        return preview;
      })()`, true);
      if (goal !== 'Input 29000 gives 144800.') throw new Error(`Unexpected Goal Seek result: ${goal}`);
      const live = await window.webContents.executeJavaScript(`(async () => {
        const database = await new Promise((resolve, reject) => {
          const request = indexedDB.open('clearcell');
          request.onsuccess = () => resolve(request.result);
          request.onerror = () => reject(request.error);
        });
        const read = () => new Promise((resolve, reject) => {
          const request = database.transaction('workbooks').objectStore('workbooks').getAll();
          request.onsuccess = () => resolve(request.result);
          request.onerror = () => reject(request.error);
        });
        try {
          const [fixture] = await read();
          const sheetId = fixture.workbook.sheetOrder[0];
          const input = { sheetId, row: 0, column: 0 };
          const request = {
            kind: 'data-table', sheetId, columnInput: input,
            range: { startRow: 1, endRow: 2, startColumn: 0, endColumn: 1 },
          };
          fixture.workbook.name = 'Desktop live table check';
          fixture.workbook.sheets[sheetId].cellData = {
            0: {
              0: { v: 3, t: 2, custom: { clearcellDataTableInputs: { example: input } } },
              1: { v: 6, t: 2 },
              2: { f: '=B3+1' },
            },
            1: { 1: { f: '=A1*B1' } },
            2: {
              0: { v: 10, t: 2 },
              1: { v: 50, t: 2, custom: { clearcellDataTable: { id: 'example', row: 2, column: 1, request } } },
            },
          };
          const transfer = new DataTransfer();
          transfer.items.add(new File([JSON.stringify(fixture)], 'live-smoke.clearcell'));
          const fileInput = document.querySelector('#file');
          fileInput.files = transfer.files;
          fileInput.dispatchEvent(new Event('change'));
          for (let attempt = 0; attempt < 200; attempt++) {
            const workbooks = await read();
            const snapshot = workbooks.find(item => item.workbook.name === fixture.workbook.name)?.workbook;
            const values = snapshot?.sheets[sheetId]?.cellData;
            if (values?.[2][1]?.v === 60 && values?.[0][2]?.v === 61 && values?.[0][0]?.v === 3) return true;
            await new Promise(resolve => setTimeout(resolve, 50));
          }
          throw new Error(document.querySelector('#toast')?.textContent || 'The persisted data table did not refresh.');
        } finally {
          database.close();
        }
      })()`, true);
      if (!live) throw new Error('The data table did not refresh.');
      console.log(`Desktop startup, IndexedDB, calculations, Goal Seek, and live data tables passed on ${process.platform}.`);
      clearTimeout(timeout);
      app.exit(0);
    } catch (error) {
      console.error(error);
      clearTimeout(timeout);
      app.exit(1);
    }
  });
});

require('../desktop/main.cjs');
