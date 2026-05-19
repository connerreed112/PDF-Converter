/**
 * Preload script – exposes a safe API to the renderer via contextBridge.
 */
const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('api', {
  // Settings
  getSettings: () => ipcRenderer.invoke('get-settings'),
  saveSettings: (s) => ipcRenderer.invoke('save-settings', s),

  // File selection
  selectFiles: () => ipcRenderer.invoke('select-files'),
  selectOutputPath: () => ipcRenderer.invoke('select-output-path'),

  // Conversion
  processFiles: (payload) => ipcRenderer.invoke('process-files', payload),
  cancelProcessing: () => ipcRenderer.invoke('cancel-processing'),

  // Shell helpers
  openFile: (p) => ipcRenderer.invoke('open-file', p),
  showInFolder: (p) => ipcRenderer.invoke('show-in-folder', p),

  // Progress listener
  onProgress: (callback) => {
    const handler = (_event, data) => callback(data);
    ipcRenderer.on('conversion-progress', handler);
    return () => ipcRenderer.removeListener('conversion-progress', handler);
  },
});
