const { app, BrowserWindow, Menu, shell } = require('electron');
const path = require('node:path');

const profileDirectory = app.commandLine.getSwitchValue('user-data-dir');
if (profileDirectory && path.isAbsolute(profileDirectory)) {
  app.setPath('userData', profileDirectory);
  app.setPath('sessionData', profileDirectory);
}

let window;
function createWindow() {
  const renderer = app.isPackaged ? path.join(process.resourcesPath, 'renderer') : process.env.CLEARCELL_BUILD_DIR;
  if (!renderer) throw new Error('Start the unpackaged desktop app with npm run desktop.');
  window = new BrowserWindow({
    width: 1440, height: 940, minWidth: 800, minHeight: 600,
    title: 'Clearcell', backgroundColor: '#f7faf8',
    webPreferences: { nodeIntegration: false, contextIsolation: true, sandbox: true },
  });
  window.webContents.setWindowOpenHandler(({ url }) => {
    if (/^https?:\/\//.test(url)) void shell.openExternal(url);
    return { action: 'deny' };
  });
  window.webContents.on('will-navigate', (event, url) => {
    if (url !== window.webContents.getURL()) { event.preventDefault(); if (/^https?:\/\//.test(url)) void shell.openExternal(url); }
  });
  window.webContents.session.on('will-download', (_event, item) => {
    item.setSaveDialogOptions({ title: 'Save workbook', defaultPath: path.join(app.getPath('documents'), item.getFilename()) });
  });
  void window.loadFile(path.join(renderer, 'index.html'));
  window.on('closed', () => { window = undefined; });
}
app.whenReady().then(() => {
  Menu.setApplicationMenu(Menu.buildFromTemplate([
    ...(process.platform === 'darwin' ? [{ role: 'appMenu' }] : []),
    { label: 'File', submenu: [{ label: 'Download workbook', accelerator: 'CmdOrCtrl+S', click: () => window?.webContents.executeJavaScript("document.querySelector('#download').click()") }, { role: 'close' }] },
    { role: 'editMenu' }, { role: 'viewMenu' }, { role: 'windowMenu' },
  ]));
  createWindow();
  app.on('activate', () => { if (BrowserWindow.getAllWindows().length === 0) createWindow(); });
});
app.on('window-all-closed', () => { if (process.platform !== 'darwin') app.quit(); });
