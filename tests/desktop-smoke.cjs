const { app } = require('electron');
const { mkdtempSync } = require('node:fs');
const { tmpdir } = require('node:os');
const path = require('node:path');

const profile = mkdtempSync(path.join(tmpdir(), 'clearcell-desktop-'));
app.setPath('userData', profile);
const timeout = setTimeout(() => {
  console.error('The desktop renderer did not complete startup.');
  app.exit(1);
}, 30_000);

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
      console.log(`Desktop startup, canvas, IndexedDB, recalculation, and Goal Seek worker passed on ${process.platform}.`);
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
