const { contextBridge, ipcRenderer, webUtils } = require('electron');
const call = (name) => (...args) => ipcRenderer.invoke(name, ...args);

contextBridge.exposeInMainWorld('native', {
  openDialog: call('dialog:open'),
  saveDialog: call('dialog:save'),
  folderDialog: call('dialog:folder'),
  ask: call('dialog:ask'),
  read: call('file:read'),
  mtime: call('file:mtime'),
  write: call('file:write'),
  reveal: call('file:reveal'),
  recent: call('recent:list'),
  removeRecent: call('recent:remove'),
  hasOffice: call('office:available'),
  officeConvert: call('office:convert'),
  htmlToPdf: call('html:pdf'),
  readFont: call('font:read'),
  print: call('print'),
  openLink: call('link:open'),
  fullscreen: call('window:fullscreen'),
  theme: call('window:theme'),
  closeWindow: call('window:close'),
  ready: call('ready'),
  // Only real File objects from a drop have a path, so pages cannot invent one.
  pathForDrop: async (file) => { const p = webUtils.getPathForFile(file); return p ? ipcRenderer.invoke('file:allow', p) : null; },
  onOpenPath: (cb) => ipcRenderer.on('open-path', (_e, p) => cb(p)),
  onCloseRequest: (cb) => ipcRenderer.on('close-request', () => cb()),
});
