const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('electronAPI', {
  openWord: () => ipcRenderer.invoke('open-word'),
  openReport: () => ipcRenderer.invoke('open-report'),
  applyBlueTheme: () => ipcRenderer.invoke('apply-blue-theme'),
  newBluePresentation: () => ipcRenderer.invoke('new-blue-presentation'),
  openYoutube: () => ipcRenderer.invoke('open-youtube')
});