const { app, BrowserWindow, ipcMain, dialog, Menu, shell } = require("electron");
const path = require("path");
const fs = require("fs");
const { Worker } = require("worker_threads");
const license = require("./license");
const WORKER = path.join(__dirname, "renderer", "dist", "worker.js");
let active = null, cancelled = false;

function createWindow() {
  const win = new BrowserWindow({
    width: 1500, height: 950, backgroundColor: "#0B1120", title: "AI Excel Data Cleaner & Deduplicator",
    webPreferences: { preload: path.join(__dirname, "preload.js"), contextIsolation: true, nodeIntegration: false }
  });
  Menu.setApplicationMenu(null);
  win.loadFile(path.join(__dirname, "renderer", "index.html"));
}
const send = (m) => { for (const w of BrowserWindow.getAllWindows()) w.webContents.send("big-event", m); };
const safe = (s) => String(s).replace(/[\\/:*?"<>|]/g, "_");

// Runs one job in a worker thread (keeps the window responsive, no memory limit of the renderer).
function runWorker(data, onMsg) {
  return new Promise((resolve, reject) => {
    const w = new Worker(WORKER, { workerData: data, resourceLimits: { maxOldGenerationSizeMb: 6144 } });
    active = w; let last = null;
    w.on("message", (m) => { last = m; if (m.type === "error") reject(new Error(m.message)); else if (onMsg) onMsg(m); });
    w.on("error", reject);
    w.on("exit", () => { if (active === w) active = null; resolve(last); });
  });
}

ipcMain.handle("save-xlsx", async (_e, name, bytes) => {
  const ext = path.extname(name).slice(1) || "xlsx";
  const r = await dialog.showSaveDialog({ defaultPath: name, filters: [{ name: ext.toUpperCase() + " file", extensions: [ext] }] });
  if (r.canceled || !r.filePath) return { canceled: true };
  try { fs.writeFileSync(r.filePath, Buffer.from(bytes)); return { path: r.filePath }; }
  catch (err) { return { error: err.message }; }
});
ipcMain.handle("save-many", async (_e, files) => {
  const r = await dialog.showOpenDialog({ properties: ["openDirectory", "createDirectory"], title: "Choose a folder for the cleaned files" });
  if (r.canceled || !r.filePaths[0]) return { canceled: true };
  try {
    let count = 0;
    for (const f of files) {
      const name = path.basename(f.name); let target = path.join(r.filePaths[0], name), i = 1;
      while (fs.existsSync(target)) target = path.join(r.filePaths[0], name.replace(/(\.[^.]+)$/, ` (${i++})$1`));
      fs.writeFileSync(target, Buffer.from(f.bytes)); count++;
    }
    return { dir: r.filePaths[0], count };
  } catch (err) { return { error: err.message }; }
});
ipcMain.handle("pick-files", async () => {
  const r = await dialog.showOpenDialog({ properties: ["openFile", "multiSelections"], filters: [{ name: "Spreadsheets", extensions: ["xlsx", "xls", "csv", "tsv"] }] });
  return r.canceled ? [] : r.filePaths.map((p) => ({ path: p, name: path.basename(p), size: fs.statSync(p).size }));
});
ipcMain.handle("read-file", (_e, p) => fs.readFileSync(p));
ipcMain.handle("open-path", (_e, p) => shell.openPath(p));
ipcMain.handle("big-inspect", async (_e, p) => {
  const m = await runWorker({ type: "inspect", file: p });
  if (!m || m.type !== "inspected") throw new Error("Could not read the file.");
  return m;
});
ipcMain.handle("big-start", async (_e, job) => {
  if (active) return { error: "A cleaning job is already running." };
  const r = await dialog.showOpenDialog({ title: "Choose where to save the cleaned files", properties: ["openDirectory", "createDirectory"] });
  if (r.canceled || !r.filePaths[0]) return { canceled: true };
  const licensed = license.status().licensed, base = r.filePaths[0], files = job.files;
  cancelled = false;
  (async () => {
    for (let i = 0; i < files.length && !cancelled; i++) {
      const name = path.basename(files[i]), d = new Date(), stamp = `${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, "0")}${String(d.getDate()).padStart(2, "0")}-${String(d.getHours()).padStart(2, "0")}${String(d.getMinutes()).padStart(2, "0")}${String(d.getSeconds()).padStart(2, "0")}`;
      const outDir = path.join(base, safe(name.replace(/\.[^.]+$/, "")) + "_cleaned_" + stamp);
      const tag = { fileIndex: i, fileCount: files.length, fileName: name };
      send({ type: "fileStart", ...tag });
      try {
        const m = await runWorker({ type: "process", file: files[i], outDir, licensed, settings: job.settings, fmt: job.fmt },
          (msg) => { if (msg.type === "progress") send({ ...msg, ...tag }); });
        if (cancelled) break;
        if (m && m.type === "done") send({ ...m, ...tag, outDir });
      } catch (e) { if (!cancelled) send({ type: "fileError", message: e.message, ...tag }); }
    }
    send({ type: cancelled ? "cancelled" : "allDone", outDir: base });
  })();
  return { started: true, licensed, outBase: base };
});
ipcMain.handle("license-status", () => license.status());
ipcMain.handle("license-activate", (_e, key) => license.activate(key));
ipcMain.handle("license-deactivate", () => license.deactivate());
ipcMain.handle("big-cancel", () => { cancelled = true; if (active) active.terminate(); return true; });

app.whenReady().then(() => { license.setDir(app.getPath("userData")); createWindow(); });
app.on("window-all-closed", () => { if (process.platform !== "darwin") app.quit(); });
