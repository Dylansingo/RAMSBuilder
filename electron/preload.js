const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('electronAPI', {
  getTemplatesConfig: () => ipcRenderer.invoke('get-templates-config'),
  selectOutputFolder: () => ipcRenderer.invoke('select-output-folder'),
  generateRAMS: (payload) => ipcRenderer.invoke('generate-rams', payload),
  onProgress: (callback) => {
    ipcRenderer.on('generation-progress', (_event, message) => callback(message));
  },
  removeProgressListener: () => {
    ipcRenderer.removeAllListeners('generation-progress');
  },
});
