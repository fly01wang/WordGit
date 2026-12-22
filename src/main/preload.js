'use strict';

const { contextBridge, ipcRenderer } = require('electron');

function subscribe(channel, callback) {
  const listener = (_event, payload) => {
    try { callback(payload); } catch (err) { console.error(err); }
  };
  ipcRenderer.on(channel, listener);
  return () => ipcRenderer.removeListener(channel, listener);
}

contextBridge.exposeInMainWorld('wordgit', {
  bootstrap: () => ipcRenderer.invoke('app:bootstrap'),
  chooseWorkspace: () => ipcRenderer.invoke('workspace:choose'),
  openWorkspace: (folder) => ipcRenderer.invoke('workspace:open', folder),
  revealWorkspace: () => ipcRenderer.invoke('workspace:reveal'),
  getHistory: (rel) => ipcRenderer.invoke('history:get', rel),
  getDiff: (args) => ipcRenderer.invoke('diff:get', args),
  checkpoint: (args) => ipcRenderer.invoke('doc:checkpoint', args),
  restore: (args) => ipcRenderer.invoke('doc:restore', args),
  openDoc: (rel) => ipcRenderer.invoke('doc:open', rel),
  revealDoc: (rel) => ipcRenderer.invoke('doc:reveal', rel),
  editorLoad: (rel) => ipcRenderer.invoke('editor:load', rel),
  editorSave: (args) => ipcRenderer.invoke('editor:save', args),
  updateSettings: (args) => ipcRenderer.invoke('settings:update', args),
  onRepoUpdate: (cb) => subscribe('repo:update', cb),
  onDraftUpdate: (cb) => subscribe('draft:update', cb),
  onWordStatus: (cb) => subscribe('word:status', cb),
  onWatchError: (cb) => subscribe('watch:error', cb),
});