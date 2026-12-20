const { contextBridge, ipcRenderer, webUtils } = require("electron");
contextBridge.exposeInMainWorld("desktop", {
  saveXlsx: (name, bytes) => ipcRenderer.invoke("save-xlsx", name, bytes),
  saveMany: (files) => ipcRenderer.invoke("save-many", files),
  pickFiles: () => ipcRenderer.invoke("pick-files"),
  pathOf: (file) => webUtils.getPathForFile(file),
  readFile: (p) => ipcRenderer.invoke("read-file", p),
  openPath: (p) => ipcRenderer.invoke("open-path", p),
  bigInspect: (p) => ipcRenderer.invoke("big-inspect", p),
  bigStart: (job) => ipcRenderer.invoke("big-start", job),
  bigCancel: () => ipcRenderer.invoke("big-cancel"),
  onBig: (cb) => { const h = (_e, m) => cb(m); ipcRenderer.on("big-event", h); return () => ipcRenderer.removeListener("big-event", h); },
  licenseStatus: () => ipcRenderer.invoke("license-status"),
  licenseActivate: (key) => ipcRenderer.invoke("license-activate", key),
  licenseDeactivate: () => ipcRenderer.invoke("license-deactivate")
});
