const { contextBridge, ipcRenderer, webUtils } = require('electron');

contextBridge.exposeInMainWorld('privateDocAPI', {
  selectFiles: (options) => ipcRenderer.invoke('dialog:selectFiles', options),
  inspectFiles: (filePaths) => ipcRenderer.invoke('files:inspect', filePaths),
  selectOutputDir: () => ipcRenderer.invoke('dialog:selectOutputDir'),
  showItemInFolder: (targetPath) => ipcRenderer.invoke('shell:showItemInFolder', targetPath),
  openPath: (targetPath) => ipcRenderer.invoke('shell:openPath', targetPath),
  batchConvert: (payload) => ipcRenderer.invoke('engine:batchConvert', payload),
  privacyProcess: (payload) => ipcRenderer.invoke('engine:privacyProcess', payload),
  applyWatermark: (payload) => ipcRenderer.invoke('engine:applyWatermark', payload),
  organizePdf: (payload) => ipcRenderer.invoke('engine:organizePdf', payload),
  cancelCurrentJob: () => ipcRenderer.invoke('engine:cancel'),
  getAppInfo: () => ipcRenderer.invoke('app:getInfo'),
  generateSampleFiles: () => ipcRenderer.invoke('demo:generateSampleFiles'),
  getSecurityStatus: () => ipcRenderer.invoke('security:getStatus'),
  getLicenseStatus: () => ipcRenderer.invoke('license:getStatus'),
  activateLicense: (key) => ipcRenderer.invoke('license:activate', key),
  deactivateLicense: () => ipcRenderer.invoke('license:deactivate'),
  openPurchasePage: () => ipcRenderer.invoke('license:openPurchasePage'),
  getPathForFile: (file) => {
    if (webUtils && typeof webUtils.getPathForFile === 'function') {
      return webUtils.getPathForFile(file);
    }
    return file.path || '';
  },
  onProgress: (callback) => {
    ipcRenderer.removeAllListeners('engine:progress');
    ipcRenderer.on('engine:progress', (_event, data) => callback(data));
  }
});
