const { app, BrowserWindow } = require('electron');
const { mkdtempSync, readFileSync } = require('node:fs');
const { createServer } = require('node:http');
const { tmpdir } = require('node:os');
const path = require('node:path');

const profile = process.env.CLEARCELL_SMOKE_PROFILE ?? mkdtempSync(path.join(tmpdir(), 'clearcell-desktop-'));
app.setPath('userData', profile);
let stage = 'startup and autosave';
const timeout = setTimeout(() => {
  console.error(`The desktop smoke test timed out during ${stage}.`);
  app.exit(1);
}, 120_000);

app.once('browser-window-created', (_event, window) => {
  // Keep workstation input out of the renderer while the test sends keyboard events through CDP.
  window.hide();
  window.webContents.backgroundThrottling = false;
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
      stage = 'Goal Seek';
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
      stage = 'live data table recalculation';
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
      stage = 'Scenario Manager';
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
      stage = 'Solver';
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
        await wait(() => document.querySelector('#solver-status').textContent === 'Solving…', () => 'Solver did not start.');
        // The shared dialog may still receive the previous view's queued close event.
        document.querySelector('#dialog').dispatchEvent(new Event('close'));
        await wait(() => document.querySelector('#solver-apply'), () => document.querySelector('#solver-status')?.textContent || 'Solver did not calculate.');
        const report = document.querySelector('#solver-status').textContent;
        document.querySelector('#solver-apply').click();
        await wait(() => document.querySelector('#toast')?.textContent.includes('Solver solution applied'), () => 'Solver did not apply.');
        return report;
      })()`, true);
      if (solver !== 'Optimal solution · Objective 24') throw new Error(`Unexpected Solver result: ${solver}`);
      stage = 'validation, formatting, charts, and tables';
      await testValidation(window);
      stage = 'worksheet print preview and PDF rendering';
      await testPrint(window);
      stage = 'workbook protection';
      await testProtection(window);
      stage = 'legacy Excel import';
      await testBinaryExcel(window);
      stage = 'cell notes';
      await testNote(window);
      stage = 'Power Query';
      await testPowerQuery(window);
      await testWebQuery(window);
      stage = 'nested PivotTable rows, columns, measures, and filters';
      await testPivotAxes(window);
      stage = 'encrypted Excel import, export, and session storage';
      await testEncryptedWorkbook(window);
      console.log(`Desktop startup, IndexedDB, Goal Seek, live data tables, scenario summaries, Solver, validation, charts, embedded images, conditional formatting, structured tables, worksheet PDF rendering, workbook protection, legacy Excel import, cell notes, Power Query, PivotTable hierarchies, measures, label, date, and value filters, and encrypted Excel workbooks passed on ${process.platform}.`);
      clearTimeout(timeout);
      app.exit(0);
    } catch (error) {
      console.error(`The desktop smoke test failed during ${stage}.`, error);
      clearTimeout(timeout);
      app.exit(1);
    }
  });
});

async function focusRendererForInput(view) {
  view.debugger.attach('1.3');
  await view.debugger.sendCommand('Emulation.setFocusEmulationEnabled', { enabled: true });
  view.focus();
}

async function testValidation(window) {
  const view = window.webContents;
  const evaluate = source => view.executeJavaScript(source, true);
  const wait = (condition, message) => evaluate(`(async () => {
    for (let attempt = 0; attempt < 160; attempt++) {
      const value = (${condition})();
      if (value) return value;
      await new Promise(resolve => setTimeout(resolve, 50));
    }
    throw new Error(${JSON.stringify(message)});
  })()`);
  const cell = column => [{ startRow: 1, endRow: 1, startColumn: column, endColumn: column }];
  const rules = [
    { uid: 'quantity', type: 'whole', operator: 'greaterThanOrEqual', formula1: '10', ranges: cell(0), errorStyle: 1, errorTitle: 'Quantity too small',
      error: 'Enter at least 10.', showErrorMessage: true, showInputMessage: true, promptTitle: 'Quantity', prompt: 'Minimum 10 units.' },
    { uid: 'time', type: 'time', operator: 'greaterThanOrEqual', formula1: '=TIME(12,0,0)', ranges: cell(1), errorStyle: 2,
      errorTitle: 'Outside hours', error: 'Enter an afternoon time.', showErrorMessage: true },
    { uid: 'plan', type: 'list', formula1: "='Options'!$A$1:$A$2", ranges: cell(2), renderMode: 1,
      errorStyle: 1, errorTitle: 'Unknown plan', showErrorMessage: true },
  ];
  const data = {
    format: 'clearcell', version: 1, updatedAt: new Date().toISOString(), warnings: [],
    charts: [{
      id: 'chart', title: 'Time log', sheetId: 'orders', type: 'horizontalBar',
      series: [{ title: 'Entry time', values: { sheetId: 'orders', range: cell(1)[0] }, categories: { points: ['Current order'] } }],
    }],
    workbook: {
      id: 'validation-smoke', name: 'Validation smoke', appVersion: '1.6.2', locale: 'enUS', styles: {}, sheetOrder: ['orders', 'options'],
      sheets: {
        orders: { id: 'orders', name: 'Orders', rowCount: 1000, columnCount: 52, cellData: { 0: { 0: { v: 'Quantity' }, 1: { v: 'Time' }, 2: { v: 'Plan' }, 3: { v: 'Score' } } } },
        options: { id: 'options', name: 'Options', rowCount: 1000, columnCount: 52, cellData: { 0: { 0: { v: 'Basic' } }, 1: { 0: { v: 'Premium' } } } },
      },
      resources: [
        { name: 'SHEET_DRAWING_PLUGIN', data: JSON.stringify({ orders: {
          order: ['logo'], data: { logo: {
            name: 'Report logo', unitId: 'validation-smoke', subUnitId: 'orders', drawingId: 'logo', drawingType: 0, anchorType: '2',
            imageSourceType: 'BASE64', source: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAwAAAAMCAIAAADZF8uwAAAAE0lEQVR4nGN4aOhGEDGMKhqMigAvxMGBco46UwAAAABJRU5ErkJggg==',
            transform: { left: 220, top: 110, width: 60, height: 40 },
            axisAlignSheetTransform: { from: { column: 2, row: 4, columnOffset: 0, rowOffset: 10 }, to: { column: 2, row: 6, columnOffset: 60, rowOffset: 0 } },
          } },
        } }) },
        { name: 'SHEET_DATA_VALIDATION_PLUGIN', data: JSON.stringify({ orders: rules }) },
        { name: 'SHEET_CONDITIONAL_FORMATTING_PLUGIN', data: JSON.stringify({ orders: [{
          cfId: 'score-highlight', ranges: cell(3), stopIfTrue: false,
          rule: { type: 'highlightCell', subType: 'number', operator: 'greaterThan', value: 12, style: { bg: { rgb: '#EF00FF' } } },
        }] }) },
      ],
    },
  };
  await evaluate(`(() => {
    const file = document.querySelector('#file');
    const transfer = new DataTransfer();
    transfer.items.add(new File([${JSON.stringify(JSON.stringify(data))}], 'validation-smoke.clearcell'));
    file.files = transfer.files;
    file.dispatchEvent(new Event('change', { bubbles: true }));
  })()`);
  await wait("() => document.querySelector('#toast')?.textContent === 'Opened validation-smoke.clearcell.'", 'The validation workbook did not open.');

  await focusRendererForInput(view);
  const key = async (key, windowsVirtualKeyCode) => {
    await view.debugger.sendCommand('Input.dispatchKeyEvent', { type: 'rawKeyDown', key, code: key, windowsVirtualKeyCode });
    await view.debugger.sendCommand('Input.dispatchKeyEvent', { type: 'keyUp', key, code: key, windowsVirtualKeyCode });
  };
  const select = async address => {
    await evaluate(`(async () => {
      const field = document.querySelector('[data-u-comp=defined-name] input');
      field.focus();
      const value = ${JSON.stringify(address)};
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(field, value);
      field.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: value }));
      await new Promise(resolve => requestAnimationFrame(resolve));
      field.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, cancelable: true, key: 'Enter', code: 'Enter' }));
    })()`);
    await wait(`() => {
      const field = document.querySelector('[data-u-comp=defined-name] input');
      return field?.value === '${address}' && document.activeElement !== field;
    }`, `Could not select ${address}.`);
  };
  const enter = async text => {
    await key('F2', 113);
    await wait(`() => {
      const editor = document.querySelector('#editor [data-u-comp=editor]');
      return editor && getComputedStyle(editor).opacity !== '0';
    }`, 'The worksheet cell editor did not open.');
    await view.debugger.sendCommand('Input.insertText', { text });
    await key('Enter', 13);
  };
  const hasAlert = heading => `() => document.querySelector('.validation-alert[open] h2')?.textContent === ${JSON.stringify(heading)}`;
  await select('A2');
  await wait("() => { const prompt = document.querySelector('#validation-prompt'); return !prompt.hidden && prompt.textContent.includes('Minimum 10 units.'); }", 'The Excel validation input prompt did not display.');
  await enter('7');
  await wait(hasAlert('Quantity too small'), 'Strict whole-number validation did not reject 7.');
  await evaluate("document.querySelector('.validation-alert button[value=reject]').click()");
  await wait("() => !document.querySelector('.validation-alert')", 'The Stop alert did not close.');

  await select('B2');
  await enter('09:30');
  await wait(hasAlert('Outside hours'), 'The formula-based time rule did not warn for a morning entry.');
  await evaluate("document.querySelector('.validation-alert button[value=accept]').click()");
  await wait("() => !document.querySelector('.validation-alert')", 'The Warning alert did not close.');
  const readValidationValues = (includePlan) => evaluate(`(async () => {
    const database = await new Promise((resolve, reject) => {
      const open = indexedDB.open('clearcell');
      open.onsuccess = () => resolve(open.result);
      open.onerror = () => reject(open.error);
    });
    try {
      let savedCells;
      for (let attempt = 0; attempt < 160; attempt++) {
        const documents = await new Promise((resolve, reject) => {
          const request = database.transaction('workbooks').objectStore('workbooks').getAll();
          request.onsuccess = () => resolve(request.result);
          request.onerror = () => reject(request.error);
        });
        savedCells = documents.find(item => item.workbook.name === 'Validation smoke')?.workbook.sheets.orders.cellData;
        const cells = savedCells?.[1];
        if (typeof cells?.[1]?.v === 'number' && (!${includePlan} || cells?.[2]?.v === 'Premium')) {
          return { quantity: cells[0]?.v ?? null, time: cells[1].v, plan: cells[2]?.v };
        }
        await new Promise(resolve => setTimeout(resolve, 50));
      }
      const state = {
        cells: [savedCells?.[1], savedCells?.[2]],
        selected: document.querySelector('[data-u-comp=defined-name] input')?.value,
        status: document.querySelector('#save-state')?.textContent,
      };
      throw new Error(${JSON.stringify(includePlan ? 'The value picked from the cross-sheet list did not save.' : 'The accepted time did not save.')} + ' ' + JSON.stringify(state));
    } finally { database.close(); }
  })()`);
  await readValidationValues(false);
  await select('C2');
  await key('F2', 113);
  const premium = `() => [...document.querySelectorAll('div')].find(element => !element.children.length
    && element.textContent === 'Premium' && element.getBoundingClientRect().width > 0)`;
  await wait(`() => Boolean((${premium})())`, 'The cross-sheet dropdown did not show Premium.');
  await evaluate(`(${premium})().click()`);
  const values = await readValidationValues(true);
  if (values.quantity !== null || Math.abs(values.time - 9.5 / 24) > 1e-10 || values.plan !== 'Premium') {
    throw new Error(`Unexpected validated cells: ${JSON.stringify(values)}`);
  }
  await wait(`() => [...document.querySelectorAll('#editor canvas')].some(canvas => {
    if (canvas.width < 450 || canvas.height < 180) return false;
    const data = canvas.getContext('2d').getImageData(0, 0, Math.min(canvas.width, 650), Math.min(canvas.height, 500)).data;
    for (let i = 0; i < data.length; i += 4) {
      if (data[i] === 225 && data[i + 1] === 49 && data[i + 2] === 70 && data[i + 3] === 255) return true;
    }
    return false;
  })`, 'The embedded worksheet image did not render.');
  await select('D2');
  await enter('16');
  await wait(`() => [...document.querySelectorAll('#editor canvas')].some(canvas => {
    if (canvas.width < 300 || canvas.height < 180) return false;
    const ctx = canvas.getContext('2d');
    if (!ctx) return false;
    const data = ctx.getImageData(0, 0, Math.min(canvas.width, 650), Math.min(canvas.height, 500)).data;
    for (let i = 0; i < data.length; i += 4) {
      if (data[i] === 239 && data[i + 1] === 0 && data[i + 2] === 255 && data[i + 3] === 255) return true;
    }
    return false;
  })`, 'The conditional formatting fill did not follow the edited score.');
  await evaluate("document.querySelector('#chart').click()");
  await wait(`() => {
    const canvas = document.querySelector('canvas[aria-label="Time log"]');
    if (!canvas?.width || !canvas.height) return false;
    const data = canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height).data;
    return data.some((value, index) => index % 4 === 3 && value > 0);
  }`, 'The linked chart did not render in the desktop editor.');
  await select('A1:D2');
  await evaluate("document.querySelector('#tables').click()");
  await wait("() => Boolean(document.querySelector('#table-new'))", 'The worksheet table panel did not open.');
  await evaluate("document.querySelector('#table-new').click()");
  await wait("() => document.querySelector('[data-table] strong')?.textContent === 'Table1'", 'The selected cells did not become a table.');
  await select('F2');
  await enter('=SUM(Table1[Score])');
  await evaluate(`(async () => {
    const database = await new Promise((resolve, reject) => {
      const open = indexedDB.open('clearcell');
      open.onsuccess = () => resolve(open.result);
      open.onerror = () => reject(open.error);
    });
    try {
      for (let attempt = 0; attempt < 160; attempt++) {
        const documents = await new Promise((resolve, reject) => {
          const request = database.transaction('workbooks').objectStore('workbooks').getAll();
          request.onsuccess = () => resolve(request.result);
          request.onerror = () => reject(request.error);
        });
        const result = documents.find(item => item.workbook.name === 'Validation smoke')?.workbook.sheets.orders.cellData[1]?.[5];
        if (result?.v === 16 && result.f === '=SUM(Table1[Score])') return;
        await new Promise(resolve => setTimeout(resolve, 50));
      }
      throw new Error('The desktop formula did not evaluate its structured table reference.');
    } finally { database.close(); }
  })()`);
  view.debugger.detach();
}

require('../desktop/main.cjs');

async function testPrint(window) {
  const html = await window.webContents.executeJavaScript(`(async () => {
    document.querySelector('#print').click();
    let form;
    for (let attempt = 0; attempt < 100; attempt++) {
      form = document.querySelector('#print-settings');
      if (form) break;
      await new Promise(resolve => setTimeout(resolve, 50));
    }
    if (!form) throw new Error(document.querySelector('#toast')?.textContent || 'The worksheet print dialog did not open.');
    const frame = document.querySelector('#print-preview');
    form.elements.orientation.value = 'landscape';
    form.elements.areas.value = 'A1:F2';
    form.elements.footer.value = '&RPage &P of &N';
    form.querySelector('#print-save').click();
    for (let attempt = 0; attempt < 100; attempt++) {
      const table = frame.contentDocument?.querySelector('.page table');
      const footer = frame.contentDocument?.querySelector('.page footer')?.textContent;
      const status = document.querySelector('#print-pages').textContent;
      if (table?.rows[1]?.cells[5]?.textContent.trim() === '16' && table.rows.length === 2
        && footer?.includes('Page 1 of 1') && status.includes('Setup saved')) return frame.srcdoc;
      await new Promise(resolve => setTimeout(resolve, 50));
    }
    throw new Error(document.querySelector('#print-error').textContent || 'Print preview did not contain the current worksheet.');
  })()`, true);
  const output = new BrowserWindow({ show: false, webPreferences: { sandbox: true } });
  try {
    await output.loadURL(`data:text/html;base64,${Buffer.from(html).toString('base64')}`);
    const pdf = await output.webContents.printToPDF({ preferCSSPageSize: true, printBackground: true });
    if (pdf.subarray(0, 5).toString() !== '%PDF-' || pdf.length < 1000) {
      throw new Error('Electron did not render the worksheet to PDF.');
    }
  } finally {
    output.destroy();
  }
}

async function testProtection(window) {
  const view = window.webContents;
  const proof = await view.executeJavaScript(`(async () => {
    const wait = async (test) => {
      for (let attempt = 0; attempt < 120; attempt++) {
        const value = test();
        if (value) return value;
        await new Promise(resolve => setTimeout(resolve, 50));
      }
      throw new Error(document.querySelector('#protection-error')?.textContent || 'The workbook protection action did not finish.');
    };
    document.querySelector('dialog[open] .dialog-close')?.click();
    const button = document.querySelector('#protection');
    button.click();
    const protect = await wait(() => {
      const submit = document.querySelector('#structure-protection button');
      return submit?.textContent === 'Protect workbook' && submit;
    });
    protect.click();
    await wait(() => !document.querySelector('dialog[open]'));
    const tabs = document.querySelectorAll('[aria-label="Sheet tabs"] [role="tab"]').length;
    const add = document.querySelector('[data-u-comp="sheet-bar-append-button"]');
    if (!add) throw new Error('The add worksheet button did not render.');
    add.click();
    await wait(() => document.querySelector('#toast')?.textContent === 'The workbook structure is protected.');
    const stableTabs = tabs > 0 && tabs === document.querySelectorAll('[aria-label="Sheet tabs"] [role="tab"]').length;
    button.click();
    const unprotect = await wait(() => {
      const submit = document.querySelector('#structure-protection button');
      return submit?.textContent === 'Unprotect workbook' && submit;
    });
    unprotect.click();
    await wait(() => !document.querySelector('dialog[open]'));
    return stableTabs;
  })()`, true);
  if (!proof) throw new Error('Sheet structure changed while the workbook was protected.');
}

async function testBinaryExcel(window) {
  const imported = await window.webContents.executeJavaScript(`(async () => {
    // BIFF2 workbook containing a number record with the value 42 at A1.
    const bytes = new Uint8Array([9,0,4,0,2,0,16,0,30,0,8,0,7,71,101,110,101,114,97,108,67,0,4,0,0,0,0,0,2,0,9,0,0,0,0,0,0,0,0,42,0,10,0,0,0]);
    const input = document.querySelector('#file');
    const transfer = new DataTransfer();
    transfer.items.add(new File([bytes], 'legacy-smoke.xls'));
    input.files = transfer.files;
    input.dispatchEvent(new Event('change'));
    const database = await new Promise((resolve, reject) => {
      const request = indexedDB.open('clearcell');
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
    try {
      for (let attempt = 0; attempt < 160; attempt++) {
        const books = await new Promise((resolve, reject) => {
          const request = database.transaction('workbooks').objectStore('workbooks').getAll();
          request.onsuccess = () => resolve(request.result);
          request.onerror = () => reject(request.error);
        });
        const book = books.find(entry => entry.workbook.name === 'legacy-smoke')?.workbook;
        if (book?.sheets[book.sheetOrder[0]].cellData?.[0]?.[0]?.v === 42) return true;
        await new Promise(resolve => setTimeout(resolve, 50));
      }
      throw new Error(document.querySelector('#toast').textContent || 'The binary workbook did not open.');
    } finally {
      database.close();
    }
  })()`, true);
  if (!imported) throw new Error('The legacy workbook did not retain the number in A1.');
}

async function testNote(window) {
  const result = await window.webContents.executeJavaScript(`(async () => {
    const wait = async test => {
      for (let attempt = 0; attempt < 100; attempt++) {
        const value = test();
        if (value) return value;
        await new Promise(resolve => setTimeout(resolve, 50));
      }
      throw new Error(document.querySelector('#toast')?.textContent || 'The cell note did not save.');
    };
    const button = document.querySelector('#cell-note');
    button.click();
    const text = await wait(() => document.querySelector('#note-text'));
    text.value = 'A note from the desktop smoke test';
    document.querySelector('#note-author').value = 'Reviewer';
    document.querySelector('#note-save').click();
    await wait(() => !document.querySelector('#dialog[open]'));
    button.click();
    const reopened = await wait(() => document.querySelector('#note-text'));
    return { text: reopened.value, author: document.querySelector('#note-author').value };
  })()`, true);
  if (result.text !== 'A note from the desktop smoke test' || result.author !== 'Reviewer') {
    throw new Error('The worksheet note or its author did not persist.');
  }
}

async function testPowerQuery(window) {
  const view = window.webContents;
  const result = await view.executeJavaScript(`(async () => {
    const wait = async test => {
      for (let attempt = 0; attempt < 160; attempt++) {
        const value = await test();
        if (value) return value;
        await new Promise(resolve => setTimeout(resolve, 50));
      }
      throw new Error(document.querySelector('#toast').textContent || 'The worksheet query did not run.');
    };
    document.querySelector('dialog[open] .dialog-close')?.click();
    document.querySelector('#transform').click();
    const create = await wait(() => document.querySelector('#m-query-new'));
    create.click();
    const source = await wait(() => document.querySelector('#m-query-source'));
    source.value = 'Table.Group(#table({"Item","Amount"},{{"Pear",10},{"Pear",35}}), "Item", {"Total", each List.Sum([Amount])})';
    document.querySelector('#query-save').click();
    const run = await wait(() => document.querySelector('#query-run'));
    run.click();
    await wait(() => document.querySelector('#toast').textContent === 'Query results copied to a new worksheet.');
    await wait(() => [...document.querySelectorAll('[aria-label="Sheet tabs"] [role="tab"]')]
      .some(tab => tab.getAttribute('aria-selected') === 'true' && tab.textContent.startsWith('Query')));
    document.querySelector('#query-load').click();
    await wait(() => document.querySelector('#toast').textContent === 'Query output loaded to a worksheet.');
    document.querySelector('#query-edit').click();
    const updatedSource = await wait(() => {
      const field = document.querySelector('#m-query-source');
      return field !== source && field;
    });
    updatedSource.value = updatedSource.value.replace('35', '60');
    const oldRefresh = document.querySelector('#query-load');
    document.querySelector('#query-save').click();
    const refresh = await wait(() => {
      const button = document.querySelector('#query-load');
      return button !== oldRefresh && button?.textContent === 'Refresh output worksheet' && button;
    });
    refresh.click();
    await wait(() => document.querySelector('#toast').textContent === 'Query output refreshed.');
    await wait(() => document.querySelector('#save-state').textContent === 'Saved on this device');
    const database = await new Promise((resolve, reject) => {
      const request = indexedDB.open('clearcell');
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
    try {
      const documents = await new Promise((resolve, reject) => {
        const request = database.transaction('workbooks').objectStore('workbooks').getAll();
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
      });
      const document = documents.find(book => book.queries?.some(query => query.load));
      const query = document?.queries.find(query => query.load);
      return document?.workbook.sheets[query.load.sheetId].cellData[1]?.[1]?.v === 70;
    } finally {
      database.close();
    }
  })()`, true);
  if (!result) throw new Error('Power Query did not save the updated value on the linked worksheet.');

  const exportPath = path.join(profile, 'query-smoke.xlsx');
  await Promise.all([waitForWorkbookDownload(view, exportPath), view.executeJavaScript(`(async () => {
    document.querySelector('#download').click();
    for (let attempt = 0; attempt < 120; attempt++) {
      const include = document.querySelector('#save-m-queries');
      if (include?.checked) {
        document.querySelector('#save-xlsx').click();
        return;
      }
      await new Promise(resolve => setTimeout(resolve, 50));
    }
    throw new Error('The Power Query export option was unavailable.');
  })()`, true)]);
  const file = readFileSync(exportPath).toString('base64');
  await view.executeJavaScript(`(async () => {
    const wait = async (predicate, failure) => {
      for (let attempt = 0; attempt < 160; attempt++) {
        const value = predicate();
        if (value) return value;
        await new Promise(resolve => setTimeout(resolve, 50));
      }
      throw new Error(failure);
    };
    const input = document.querySelector('#file');
    const raw = Uint8Array.from(atob(${JSON.stringify(file)}), value => value.charCodeAt(0));
    const transfer = new DataTransfer();
    transfer.items.add(new File([raw], 'query-smoke.xlsx'));
    input.files = transfer.files;
    input.dispatchEvent(new Event('change'));
    await wait(() => document.querySelector('#toast').textContent.startsWith('Opened query-smoke.xlsx'), 'The Power Query export did not reopen.');
    document.querySelector('#transform').click();
    const run = await wait(() => document.querySelector('#query-run'), 'The reopened query was missing.');
    run.click();
    await wait(() => document.querySelector('#toast').textContent === 'Query results copied to a new worksheet.', 'The exported Power Query did not run.');
    const previousSource = document.querySelector('#m-query-source');
    document.querySelector('#query-edit').click();
    const source = await wait(() => {
      const field = document.querySelector('#m-query-source');
      return field !== previousSource && field;
    }, 'The reopened M editor did not open.');
    source.value = 'Table.TransformColumnTypes(Table.PromoteHeaders(Csv.Document(File.Contents("exports/sales.csv"))),{{"Total",Int64.Type}})';
    const previousLoad = document.querySelector('#query-load');
    document.querySelector('#query-save').click();
    const refresh = await wait(() => {
      const button = document.querySelector('#query-load');
      return button !== previousLoad && button?.textContent === 'Refresh output worksheet' && button;
    }, 'The Excel worksheet linkage did not reopen.');
    const csv = ['Item,Total', 'Pear,70', 'Plum,80', ''].join(String.fromCharCode(10));
    const attach = async (path, file) => {
      document.querySelector('#query-local-files').click();
      const form = await wait(() => document.querySelector('dialog[open] #query-local-file-form'), 'The query file picker did not open.');
      form.elements.source.value = path;
      const upload = new DataTransfer();
      upload.items.add(file);
      form.elements.file.files = upload.files;
      form.requestSubmit();
      await wait(() => [...document.querySelectorAll('#query-local-file-list code')].some(code => code.textContent === path),
        'The query file was not attached.');
      document.querySelector('dialog[open] .dialog-close').click();
    };
    await attach('exports/sales.csv', new File([csv], 'sales.csv', { type: 'text/csv' }));
    refresh.click();
    await wait(() => document.querySelector('#toast').textContent === 'Query output refreshed.', 'The reopened worksheet query did not refresh.');
    await wait(() => document.querySelector('#save-state').textContent === 'Saved on this device', 'The refreshed Excel query was not saved.');
    const database = await new Promise((resolve, reject) => {
      const request = indexedDB.open('clearcell');
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
    try {
      const read = () => new Promise((resolve, reject) => {
        const request = database.transaction('workbooks').objectStore('workbooks').getAll();
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
      });
      const workbooks = await read();
      const reopened = workbooks.find(book => book.workbook.name === 'query-smoke');
      const load = reopened?.queries?.[0]?.load;
      const tableJson = reopened?.workbook.resources?.find(resource => resource.name === 'SHEET_CLEARCELL_TABLES_PLUGIN')?.data;
      const table = tableJson && JSON.parse(tableJson).find(item => item.id === load?.tableId);
      const destination = load && reopened.workbook.sheets[load.sheetId];
      if (table?.range.endRow !== 2 || destination?.cellData[2]?.[1]?.v !== 80) {
        throw new Error('Refreshing an Excel query from an attached file did not resize the linked table and save the new row.');
      }
      document.querySelector('#query-edit').click();
      const workbookSource = await wait(() => document.querySelector('dialog[open] #m-query-source'), 'The workbook query editor did not reopen.');
      workbookSource.value = 'Excel.Workbook(File.Contents("exports/source.xlsx"), true){[Item='
        + JSON.stringify(destination.name) + ',Kind="Sheet"]}[Data]';
      document.querySelector('#query-save').click();
      await wait(() => document.querySelector('#query-load') !== refresh && document.querySelector('#query-load'), 'The edited workbook query was unavailable.');
      await attach('exports/source.xlsx', new File([raw], 'source.xlsx'));
      document.querySelector('#query-load').click();
      for (let attempt = 0; attempt < 160; attempt++) {
        const latest = (await read()).find(book => book.workbook.name === 'query-smoke');
        const cells = latest?.workbook.sheets[load.sheetId].cellData;
        if (cells?.[1]?.[1]?.v === 70 && cells?.[2]?.[1]?.v == null) return;
        await new Promise(resolve => setTimeout(resolve, 50));
      }
      throw new Error('The attached Excel workbook did not refresh the previously linked result.');
    } finally {
      database.close();
    }
  })()`, true);
}

async function testWebQuery(window) {
  const server = createServer((request, response) => {
    const url = new URL(request.url, 'http://127.0.0.1');
    response.setHeader('Access-Control-Allow-Origin', '*');
    if (request.method !== 'GET' || url.pathname !== '/stock' || url.searchParams.get('category') !== 'Fruit & Nuts') {
      response.writeHead(404).end();
      return;
    }
    response.writeHead(200, { 'Content-Type': 'application/json' });
    response.end(JSON.stringify([{ Product: 'Apricots', Units: 43, Received: '2024-02-29' }]));
  });
  try {
    await new Promise((resolve, reject) => {
      server.once('error', reject);
      server.listen(0, '127.0.0.1', resolve);
    });
    const script = `Table.TransformColumnTypes(Table.FromRecords(Json.Document(Web.Contents("http://127.0.0.1:${server.address().port}", [RelativePath="stock", Query=[category="Fruit & Nuts"]]))), {{"Received",type date}})`;
    await window.webContents.executeJavaScript(`(async () => {
      const wait = async (find, failure) => {
        for (let attempt = 0; attempt < 160; attempt++) {
          const value = await find();
          if (value) return value;
          await new Promise(resolve => setTimeout(resolve, 50));
        }
        throw new Error(failure + ' ' + document.querySelector('#toast').textContent);
      };
      if (!document.querySelector('#m-query-new')) document.querySelector('#transform').click();
      (await wait(() => document.querySelector('#m-query-new'), 'The Queries panel did not open.')).click();
      (await wait(() => document.querySelector('dialog[open] #m-query-source'), 'The web query editor did not open.')).value = ${JSON.stringify(script)};
      document.querySelector('#query-save').click();
      const load = await wait(() => {
        const button = document.querySelector('#query-load');
        return button?.textContent === 'Load to worksheet' && !document.querySelector('dialog[open]') && button;
      }, 'The web query was not saved.');
      load.click();
      const database = await new Promise((resolve, reject) => {
        const request = indexedDB.open('clearcell');
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
      });
      try {
        await wait(async () => {
          const documents = await new Promise((resolve, reject) => {
            const request = database.transaction('workbooks').objectStore('workbooks').getAll();
            request.onsuccess = () => resolve(request.result);
            request.onerror = () => reject(request.error);
          });
          return documents.some(({ workbook }) => Object.values(workbook.sheets).some(({ cellData }) => {
            const date = cellData?.[1]?.[2];
            const style = typeof date?.s === 'string' ? workbook.styles[date.s] : date?.s;
            return cellData?.[1]?.[0]?.v === 'Apricots' && cellData?.[1]?.[1]?.v === 43
              && date?.v === 45351 && style?.n?.pattern === 'yyyy-mm-dd';
          }));
        }, 'The desktop did not save the web query result.');
      } finally {
        database.close();
      }
    })()`, true);
  } finally {
    server.closeAllConnections();
    if (server.listening) await new Promise(resolve => server.close(resolve));
  }
}

async function testPivotAxes(window) {
  const view = window.webContents;
  const rows = [
    ['Region', 'City', 'Department', 'Quarter', 'Amount', 'Ordered'],
    ['East', 'Metro', 'Retail', 'Q1', 10, 45351.75], ['East', 'River', 'Retail', 'Q2', 12, 45352], ['West', 'Coast', 'Trade', 'Q1', 14, 45351],
  ];
  const cellData = Object.fromEntries(rows.map((row, r) => [r, Object.fromEntries(row.map((v, c) => [c, {
    v, t: typeof v === 'number' ? 2 : 1, ...(r && c === 5 ? { s: 'orderedDate' } : {}),
  }]))]));
  const fixture = {
    format: 'clearcell', version: 1, updatedAt: new Date().toISOString(), warnings: [], charts: [],
    workbook: {
      id: 'pivot-smoke', name: 'Pivot smoke', appVersion: '1.6.2', locale: 'enUS', sheetOrder: ['source'],
      styles: { orderedDate: { n: { pattern: 'yyyy-mm-dd hh:mm:ss' } } },
      sheets: { source: { id: 'source', name: 'Source', rowCount: 1000, columnCount: 52, cellData } },
    },
  };
  await view.executeJavaScript(`(async () => {
    const input = document.querySelector('#file');
    const transfer = new DataTransfer();
    transfer.items.add(new File([${JSON.stringify(JSON.stringify(fixture))}], 'pivot-smoke.clearcell'));
    input.files = transfer.files;
    input.dispatchEvent(new Event('change'));
    for (let attempt = 0; attempt < 120; attempt++) {
      if (document.querySelector('#toast')?.textContent === 'Opened pivot-smoke.clearcell.') return;
      await new Promise(resolve => setTimeout(resolve, 50));
    }
    throw new Error(document.querySelector('#toast')?.textContent || 'The pivot source did not open.');
  })()`, true);
  await focusRendererForInput(view);
  try {
    await view.executeJavaScript(`(() => {
      const field = document.querySelector('[data-u-comp=defined-name] input');
      field.focus();
      field.select();
    })()`, true);
    await view.debugger.sendCommand('Input.insertText', { text: 'A1:F4' });
    await view.debugger.sendCommand('Input.dispatchKeyEvent', { type: 'rawKeyDown', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 });
    await view.debugger.sendCommand('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 });
  } finally {
    view.debugger.detach();
  }
  const values = await view.executeJavaScript(`(async () => {
    const wait = async select => {
      for (let attempt = 0; attempt < 140; attempt++) {
        const value = select();
        if (value) return value;
        await new Promise(resolve => setTimeout(resolve, 50));
      }
      throw new Error(document.querySelector('#pivot-form-error')?.textContent || 'The PivotTable preview did not open.');
    };
    document.querySelector('#pivot').click();
    (await wait(() => document.querySelector('#pivot-new'))).click();
    (await wait(() => document.querySelector('#pivot-add-row'))).click();
    const field = await wait(() => document.querySelector('[data-pivot-row="0"]'));
    field.value = '1';
    field.dispatchEvent(new Event('change'));
    const columns = document.querySelector('#pivot-columns');
    columns.value = '2';
    columns.dispatchEvent(new Event('change'));
    document.querySelector('#pivot-add-column').click();
    const additional = await wait(() => document.querySelector('[data-pivot-column="0"]'));
    additional.value = '3';
    additional.dispatchEvent(new Event('change'));
    document.querySelector('#pivot-values').value = '4';
    document.querySelector('#pivot-aggregate').value = 'count';
    document.querySelector('#pivot-add-value').click();
    const label = await wait(() => document.querySelector('#pivot-extra-values input'));
    label.value = 'Total amount';
    label.dispatchEvent(new Event('input'));
    document.querySelector('#pivot-save').click();
    const table = await wait(() => document.querySelector('#pivot-preview table'));
    const text = row => [...row.cells].map(cell => cell.textContent).join(',');
    const header = text(table.rows[0]);
    const last = text(table.rows[table.rows.length - 1]);
    const editFields = async selector => {
      const previous = document.querySelector(selector);
      document.querySelector('#pivot-edit').click();
      return wait(() => {
        const next = document.querySelector(selector);
        return next !== previous && next;
      });
    };
    const position = await editFields('#pivot-value-position');
    position.value = '1';
    position.dispatchEvent(new Event('change'));
    document.querySelector('#pivot-save').click();
    const vertical = await wait(() => {
      const next = document.querySelector('#pivot-preview table');
      return next !== table && next;
    });
    const rowSubtotal = await editFields('#pivot-row-subtotals select');
    rowSubtotal.value = 'before';
    rowSubtotal.dispatchEvent(new Event('change'));
    const columnSubtotal = document.querySelector('#pivot-column-subtotals select');
    columnSubtotal.value = 'after';
    columnSubtotal.dispatchEvent(new Event('change'));
    document.querySelector('#pivot-save').click();
    const subtotals = await wait(() => {
      const next = document.querySelector('#pivot-preview table');
      return next !== vertical && next;
    });
    const rule = await editFields('[data-label-field="0"] select');
    document.querySelector('#pivot-label-filters summary').click();
    rule.value = 'captionContains';
    rule.dispatchEvent(new Event('change'));
    const search = document.querySelector('[data-label-field="0"] input');
    search.value = 'EAS';
    search.dispatchEvent(new Event('input'));
    document.querySelector('#pivot-save').click();
    const filtered = await wait(() => {
      const next = document.querySelector('#pivot-preview table');
      return next !== subtotals && next;
    });
    const saved = await editFields('[data-label-field="0"] input');
    const filterByValue = document.querySelector('[data-value-filter-field="1"]');
    document.querySelector('#pivot-value-filters summary').click();
    const condition = filterByValue.querySelector('[data-condition]');
    condition.value = 'count';
    condition.dispatchEvent(new Event('change'));
    const measure = filterByValue.querySelector('[data-measure]');
    measure.value = '1';
    measure.dispatchEvent(new Event('change'));
    const count = filterByValue.querySelector('[data-amount]');
    count.value = '1';
    count.dispatchEvent(new Event('input'));
    document.querySelector('#pivot-save').click();
    const ranked = await wait(() => {
      const next = document.querySelector('#pivot-preview table');
      return next !== filtered && next;
    });
    (await editFields('#pivot-add-row')).click();
    const dateAxis = await wait(() => document.querySelector('[data-pivot-row="1"]'));
    dateAxis.value = '5';
    dateAxis.dispatchEvent(new Event('change'));
    document.querySelector('#pivot-date-filters summary').click();
    const dateRule = document.querySelector('[data-date-field="5"] select');
    dateRule.value = 'dateEqual';
    dateRule.dispatchEvent(new Event('change'));
    const date = document.querySelector('[data-date-field="5"] [data-start]');
    date.value = '2024-02-29';
    date.dispatchEvent(new Event('input'));
    document.querySelector('#pivot-save').click();
    const dated = await wait(() => {
      const next = document.querySelector('#pivot-preview table');
      return next !== ranked && next;
    });
    const monthRule = await editFields('[data-date-field="5"] select');
    monthRule.value = 'M3';
    monthRule.dispatchEvent(new Event('change'));
    document.querySelector('#pivot-save').click();
    const march = await wait(() => {
      const next = document.querySelector('#pivot-preview table');
      return next !== dated && next;
    });
    const custom = await editFields('#pivot-row-subtotals [data-subtotal-controls="0"] details');
    custom.querySelector('summary').click();
    custom.querySelector('input[value="sum"]').click();
    custom.querySelector('input[value="count"]').click();
    document.querySelector('#pivot-save').click();
    const withCustom = await wait(() => {
      const next = document.querySelector('#pivot-preview table');
      return next !== march && next;
    });
    const inner = await editFields('#pivot-row-subtotals [data-subtotal-controls="5"] details');
    inner.querySelector('summary').click();
    inner.querySelector('input[value="sum"]').click();
    document.querySelector('#pivot-save').click();
    const withInner = await wait(() => {
      const next = document.querySelector('#pivot-preview table');
      return next !== withCustom && next;
    });
    return { header, last, vertical: [...vertical.rows].map(text), subtotals: [...subtotals.rows].map(text),
      filtered: [...filtered.rows].map(text), rule: saved.value, ranked: [...ranked.rows].map(text), dated: [...dated.rows].map(text),
      march: [...march.rows].map(text), custom: [...withCustom.rows].map(text), inner: [...withInner.rows].map(text) };
  })()`, true);
  const expected = ['Region', 'City', ...['Retail / Q1', 'Retail / Q2', 'Trade / Q1', 'Grand total'].flatMap(group =>
    [`${group} / Count nonempty of Amount`, `${group} / Total amount`])].join(',');
  if (values.header !== expected || values.last !== 'Grand total,,1,10,1,12,1,14,3,36') {
    throw new Error(`Unexpected hierarchical PivotTable preview: ${JSON.stringify(values)}`);
  }
  const vertical = [
    'Region,Values,City,Retail / Q1,Retail / Q2,Trade / Q1,Grand total',
    'East,Count nonempty of Amount,Metro,1,,,1',
    'East,Count nonempty of Amount,River,,1,,1',
    'East,Total amount,Metro,10,,,10',
    'East,Total amount,River,,12,,12',
    'West,Count nonempty of Amount,Coast,,,1,1',
    'West,Total amount,Coast,,,14,14',
    'Grand total,Count nonempty of Amount,,1,1,1,3',
    'Grand total,Total amount,,10,12,14,36',
  ];
  if (JSON.stringify(values.vertical) !== JSON.stringify(vertical)) {
    throw new Error(`Unexpected PivotTable with values on the row axis: ${JSON.stringify(values.vertical)}`);
  }
  if (values.subtotals[1] !== 'East Total,Count nonempty of Amount,,1,1,2,,,2'
    || values.subtotals.at(-1) !== 'Grand total,Total amount,,10,12,22,14,14,36') {
    throw new Error(`Unexpected PivotTable subtotal values: ${JSON.stringify(values.subtotals)}`);
  }
  if (values.filtered.some(row => row.includes('West')) || !values.filtered.at(-1).endsWith(',22') || values.rule !== 'EAS') {
    throw new Error(`Unexpected PivotTable label filter: ${JSON.stringify(values)}`);
  }
  if (values.ranked.some(row => row.includes('Metro')) || !values.ranked.some(row => row.includes('River'))
    || !values.ranked.at(-1).endsWith(',12')) {
    throw new Error(`Unexpected PivotTable value filter: ${JSON.stringify(values.ranked)}`);
  }
  if (!values.dated.some(row => row.includes('Metro,2024-02-29 18:00:00.000')) || values.dated.some(row => row.includes('River'))
    || !values.dated.at(-1).endsWith(',10')) {
    throw new Error(`Unexpected PivotTable date filter: ${JSON.stringify(values.dated)}`);
  }
  if (!values.march.some(row => row.includes('River,2024-03-01')) || values.march.some(row => row.includes('Metro'))
    || !values.march.at(-1).endsWith(',12')) {
    throw new Error(`Unexpected PivotTable month filter: ${JSON.stringify(values.march)}`);
  }
  if (!values.custom.some(row => row.startsWith('East Sum,') && row.endsWith(',12'))
    || !values.custom.some(row => row.startsWith('East Count,') && row.endsWith(',1'))) {
    throw new Error(`Unexpected custom PivotTable subtotal: ${JSON.stringify(values.custom)}`);
  }
  if (!values.inner.some(row => row.includes(',2024-03-01 Sum,') && row.endsWith(',12'))) {
    throw new Error(`Unexpected innermost PivotTable subtotal: ${JSON.stringify(values.inner)}`);
  }
}

function waitForWorkbookDownload(view, destination) {
  return new Promise((resolve, reject) => {
    let download;
    const stop = () => {
      clearTimeout(timer);
      view.session.removeListener('will-download', start);
      download?.removeListener('done', receive);
    };
    const receive = (_event, state) => {
      stop();
      if (state === 'completed') resolve();
      else reject(new Error(`The workbook download ${state}.`));
    };
    const start = (_event, item, owner) => {
      if (owner !== view || download) return;
      download = item;
      item.setSavePath(destination);
      item.once('done', receive);
    };
    const timer = setTimeout(() => {
      stop();
      download?.cancel();
      reject(new Error(download ? 'The workbook download started and did not finish.' : 'Electron did not start the workbook download.'));
    }, 25_000);
    view.session.on('will-download', start);
  });
}

async function testEncryptedWorkbook(window) {
  const view = window.webContents;
  const destination = path.join(profile, 'encrypted-smoke.xlsx');
  const password = 'Synthetic workbook encryption test';
  await Promise.all([waitForWorkbookDownload(view, destination), view.executeJavaScript(`(async () => {
    document.querySelector('#download').click();
    for (let attempt = 0; attempt < 120; attempt++) {
      const option = document.querySelector('dialog[open] #encrypt-download');
      if (option) {
        option.click();
        document.querySelector('#export-password').value = ${JSON.stringify(password)};
        document.querySelector('#export-password-confirm').value = ${JSON.stringify(password)};
        document.querySelector('#save-xlsx').click();
        for (let exportAttempt = 0; exportAttempt < 300; exportAttempt++) {
          const failure = document.querySelector('#save-excel-error');
          if (failure && !failure.hidden) throw new Error(failure.textContent);
          if (document.querySelector('#toast').textContent === 'Encrypted Excel workbook download started.') return;
          await new Promise(resolve => setTimeout(resolve, 50));
        }
        throw new Error('Encrypted Excel export stayed pending.');
      }
      await new Promise(resolve => setTimeout(resolve, 50));
    }
    throw new Error('The encrypted download controls did not open.');
  })()`, true)]);
  const bytes = readFileSync(destination);
  if (!bytes.subarray(0, 8).equals(Buffer.from('d0cf11e0a1b11ae1', 'hex'))) throw new Error('The downloaded file was not an encrypted Office container.');
  const storage = await view.executeJavaScript(`(async () => {
    const wait = async predicate => {
      for (let attempt = 0; attempt < 160; attempt++) {
        const state = predicate();
        if (state) return state;
        await new Promise(resolve => setTimeout(resolve, 50));
      }
      throw new Error(document.querySelector('#unlock-workbook [role=status]')?.textContent || 'Encrypted workbook verification did not finish.');
    };
    const file = document.querySelector('#file');
    const raw = Uint8Array.from(atob(${JSON.stringify(bytes.toString('base64'))}), value => value.charCodeAt(0));
    const transfer = new DataTransfer();
    transfer.items.add(new File([raw], 'encrypted-smoke.xlsx'));
    file.files = transfer.files;
    file.dispatchEvent(new Event('change'));
    const form = await wait(() => document.querySelector('#unlock-workbook'));
    form.querySelector('input').value = 'Incorrect test password';
    form.querySelector('button').click();
    await wait(() => form.querySelector('[role=status]').textContent === 'The Excel file password is incorrect.' && !form.querySelector('button').disabled);
    form.querySelector('input').value = ${JSON.stringify(password)};
    form.querySelector('button').click();
    await wait(() => document.querySelector('#save-state').textContent === 'Encrypted workbook · Session only');
    const name = document.querySelector('#document-name');
    name.value = 'Encrypted private draft';
    name.dispatchEvent(new Event('change'));
    await wait(() => document.querySelector('#save-state').textContent === 'Unsaved · Download encrypted workbook');
    document.querySelector('#library').click();
    await wait(() => document.querySelector('.workbook-list'));
    const database = await new Promise((resolve, reject) => {
      const request = indexedDB.open('clearcell');
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
    const read = store => new Promise((resolve, reject) => {
      const request = database.transaction(store).objectStore(store).getAll();
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
    try {
      const workbooks = await read('workbooks');
      const sources = await read('sources');
      return { workbooks: workbooks.map(result => result.workbook.name), sources: sources.map(result => result.name) };
    } finally {
      database.close();
    }
  })()`, true);
  if (storage.workbooks.some(name => name === 'encrypted-smoke' || name === 'Encrypted private draft') || storage.sources.includes('encrypted-smoke.xlsx')) {
    throw new Error('The encrypted workbook session was unexpectedly persisted to IndexedDB.');
  }
}
