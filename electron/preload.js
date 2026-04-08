const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('electronAPI', {
  enterTelecallerMode: () => ipcRenderer.invoke('enter-telecaller-mode'),
  exitTelecallerMode: () => ipcRenderer.invoke('exit-telecaller-mode')
});