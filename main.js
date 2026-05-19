/**
 * Electron Main Process
 * Handles window creation, IPC communication, and file dialogs.
 */
const { app, BrowserWindow, ipcMain, dialog, shell } = require('electron');
const path = require('path');
const fs = require('fs');

let mainWindow;
let cancelFlag = false;

// ── Config persistence ──────────────────────────────────────────────
function getConfigPath() {
  return path.join(app.getPath('userData'), 'converter-config.json');
}

function loadConfig() {
  try {
    return JSON.parse(fs.readFileSync(getConfigPath(), 'utf-8'));
  } catch {
    return {};
  }
}

function saveConfig(config) {
  fs.writeFileSync(getConfigPath(), JSON.stringify(config, null, 2));
}

// ── Window ──────────────────────────────────────────────────────────
function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1280,
    height: 860,
    minWidth: 960,
    minHeight: 640,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
    },
    title: 'Document → Excel Converter',
    backgroundColor: '#0f0f1a',
    show: false,
  });

  mainWindow.loadFile('index.html');
  mainWindow.once('ready-to-show', () => mainWindow.show());
  mainWindow.setMenuBarVisibility(false);
}

// ── IPC Handlers ────────────────────────────────────────────────────
ipcMain.handle('get-settings', () => loadConfig());

ipcMain.handle('save-settings', (_event, settings) => {
  const config = loadConfig();
  Object.assign(config, settings);
  saveConfig(config);
  return true;
});

ipcMain.handle('select-output-path', async () => {
  const result = await dialog.showSaveDialog(mainWindow, {
    title: 'Save Excel File',
    defaultPath: path.join(
      app.getPath('desktop'),
      `Extracted_Data_${new Date().toISOString().slice(0, 10)}.xlsx`
    ),
    filters: [{ name: 'Excel Workbook', extensions: ['xlsx'] }],
  });
  return result.filePath || null;
});

ipcMain.handle('select-files', async () => {
  const result = await dialog.showOpenDialog(mainWindow, {
    title: 'Select Documents',
    filters: [
      { name: 'Supported Files', extensions: ['pdf', 'docx'] },
      { name: 'PDF Files', extensions: ['pdf'] },
      { name: 'Word Documents', extensions: ['docx'] },
    ],
    properties: ['openFile', 'multiSelections'],
  });
  return result.filePaths || [];
});

ipcMain.handle('process-files', async (_event, { filePaths, outputPath, apiKey, options }) => {
  cancelFlag = false;
  const { processFiles } = require('./src/converter');

  const progressCb = (data) => {
    if (mainWindow && !mainWindow.isDestroyed()) {
      mainWindow.webContents.send('conversion-progress', data);
    }
  };

  const cancelCheck = () => cancelFlag;

  try {
    const result = await processFiles(filePaths, outputPath, apiKey, options, progressCb, cancelCheck);
    return { success: true, ...result };
  } catch (err) {
    return { success: false, error: err.message };
  }
});

ipcMain.handle('cancel-processing', () => {
  cancelFlag = true;
  return true;
});

ipcMain.handle('open-file', (_event, filePath) => {
  shell.openPath(filePath);
});

ipcMain.handle('show-in-folder', (_event, filePath) => {
  shell.showItemInFolder(filePath);
});

// ── App lifecycle ───────────────────────────────────────────────────
app.whenReady().then(createWindow);
app.on('window-all-closed', () => app.quit());
app.on('activate', () => {
  if (BrowserWindow.getAllWindows().length === 0) createWindow();
});
