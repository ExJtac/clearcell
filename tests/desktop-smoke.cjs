const { app } = require('electron');
const { mkdtempSync } = require('node:fs');
const { tmpdir } = require('node:os');
const path = require('node:path');

const profile = mkdtempSync(path.join(tmpdir(), 'clearcell-desktop-'));
app.setPath('userData', profile);
const timeout = setTimeout(() => {
  console.error('The desktop renderer did not complete startup.');
  app.exit(1);
}, 60_000);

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
      const scenario = await window.webContents.executeJavaScript(`(async () => {
        const wait = async (find, failure) => {
          for (let attempt = 0; attempt < 200; attempt++) {
            const value = find();
            if (value) return value;
            await new Promise(resolve => setTimeout(resolve, 50));
          }
          throw new Error(failure());
        };
        const whatIf = document.querySelector('#what-if');
        whatIf.click();
        const manager = await wait(() => document.querySelector('#what-if-scenarios'), () => 'What-if panel did not open.');
        manager.click();
        const add = await wait(() => document.querySelector('#scenario-add'), () => 'Scenario Manager did not open.');
        add.click();
        await wait(() => document.querySelector('#scenario-addresses'), () => 'Scenario editor did not open.');
        document.querySelector('#scenario-name').value = 'Higher margin';
        document.querySelector('#scenario-addresses').value = 'B1';
        document.querySelector('#scenario-load-cells').click();
        const field = await wait(() => document.querySelector('input[aria-label="Value for B1"]'), () => document.querySelector('#scenario-edit-error')?.textContent || 'Changing cell did not load.');
        field.value = '8';
        document.querySelector('#scenario-save').click();
        const summary = await wait(() => {
          const button = document.querySelector('#scenario-summary');
          return button && !button.disabled ? button : null;
        }, () => document.querySelector('#scenario-edit-error')?.textContent || 'Scenario did not save.');
        summary.click();
        const resultField = await wait(() => document.querySelector('#scenario-results'), () => 'Scenario summary did not open.');
        resultField.value = 'C1';
        document.querySelector('#scenario-calculate').click();
        const table = await wait(() => document.querySelector('[aria-label="Scenario summary preview"]'), () => document.querySelector('#scenario-summary-status')?.textContent || 'Scenario summary did not calculate.');
        return [...table.rows].at(-1).cells ? Array.from([...table.rows].at(-1).cells, cell => cell.textContent).join(',') : '';
      })()`, true);
      if (scenario !== 'C1,61,81') throw new Error(`Unexpected Scenario Manager results: ${scenario}`);
      const solver = await window.webContents.executeJavaScript(`(async () => {
        document.querySelector('dialog').close();
        const wait = async (find, failure) => {
          for (let attempt = 0; attempt < 300; attempt++) {
            const value = find();
            if (value) return value;
            await new Promise(resolve => setTimeout(resolve, 50));
          }
          throw new Error(failure());
        };
        document.querySelector('#what-if').click();
        const button = await wait(() => document.querySelector('#what-if-solver'), () => 'What-if did not open.');
        button.click();
        await wait(() => document.querySelector('#solver-objective'), () => 'Solver did not open.');
        document.querySelector('#solver-objective').value = 'B2';
        document.querySelector('#solver-variables').value = 'B1';
        document.querySelector('#solver-add-row').click();
        await wait(() => document.querySelector('.solver-left'), () => 'The constraint editor did not open.');
        document.querySelector('.solver-left').value = 'B1';
        document.querySelector('.solver-right').value = '8';
        document.querySelector('#solver-calculate').click();
        await wait(() => document.querySelector('#solver-apply'), () => document.querySelector('#solver-status')?.textContent || 'Solver did not calculate.');
        const report = document.querySelector('#solver-status').textContent;
        document.querySelector('#solver-apply').click();
        await wait(() => document.querySelector('#toast')?.textContent.includes('Solver solution applied'), () => 'Solver did not apply.');
        return report;
      })()`, true);
      if (solver !== 'Optimal solution · Objective 24') throw new Error(`Unexpected Solver result: ${solver}`);
      console.log(`Desktop startup, IndexedDB, Goal Seek, live data tables, scenario summaries, and Solver passed on ${process.platform}.`);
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
