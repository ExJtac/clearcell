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
      console.log(`Desktop startup, canvas, IndexedDB, and recalculation passed on ${process.platform}.`);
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
