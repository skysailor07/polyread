const { app, BrowserWindow, ipcMain, dialog, shell, protocol, net, Menu } = require('electron');
const fs = require('node:fs');
const fsp = require('node:fs/promises');
const path = require('node:path');
const os = require('node:os');
const crypto = require('node:crypto');
const { execFile } = require('node:child_process');
const { pathToFileURL } = require('node:url');

const DIST = path.join(__dirname, '..', '..', 'dist');
const EXTS = ['pdf', 'docx', 'doc', 'xlsx', 'xls', 'csv', 'pptx', 'ppt'];
const FILTERS = {
  pdf: { name: 'PDF 文件', extensions: ['pdf'] },
  docx: { name: 'Word 文件', extensions: ['docx'] },
  doc: { name: 'Word 97-2003 文件', extensions: ['doc'] },
  xlsx: { name: 'Excel 活頁簿', extensions: ['xlsx'] },
  pptx: { name: 'PowerPoint 簡報', extensions: ['pptx'] },
};

let win = null;
let closeConfirmed = false;
let rendererReady = false;
const pendingOpen = [];

// The renderer may only touch files the user picked (dialog, drop, command line, recent list).
const allowed = new Set();
const key = (p) => path.resolve(p).toLowerCase();
const allow = (p) => { allowed.add(key(p)); return path.resolve(p); };
const assertAllowed = (p) => { if (typeof p !== 'string' || !allowed.has(key(p))) throw new Error('沒有存取這個檔案的權限'); };

protocol.registerSchemesAsPrivileged([
  { scheme: 'polyread', privileges: { standard: true, secure: true, supportFetchAPI: true, stream: true } },
]);

const recentFile = () => path.join(app.getPath('userData'), 'recent.json');
async function readRecent() {
  try {
    const list = JSON.parse(await fsp.readFile(recentFile(), 'utf8'));
    return list.filter((r) => typeof r?.path === 'string' && fs.existsSync(r.path));
  } catch { return []; }
}
async function addRecent(p) {
  const list = (await readRecent()).filter((r) => key(r.path) !== key(p));
  list.unshift({ path: p, time: Date.now() });
  await fsp.writeFile(recentFile(), JSON.stringify(list.slice(0, 20)));
}

function filesFromArgv(argv) {
  return argv.slice(1).filter((a) => !a.startsWith('-') && EXTS.includes(path.extname(a).slice(1).toLowerCase()) && fs.existsSync(a));
}
function openInRenderer(paths) {
  for (const p of paths) {
    const full = allow(p);
    if (rendererReady && win) win.webContents.send('open-path', full);
    else pendingOpen.push(full);
  }
}

/* ---------- Office conversion ---------- */
let officeQueue = Promise.resolve();
const officeScript = () => path.join(__dirname, 'office.ps1').replace('app.asar' + path.sep, 'app.asar.unpacked' + path.sep);

function runOffice(src, dst) {
  const job = () => new Promise((resolve, reject) => {
    execFile('powershell.exe',
      ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', officeScript(), '-Source', src, '-Target', dst],
      { timeout: 180000, windowsHide: true, encoding: 'utf8' },
      (err, stdout, stderr) => {
        const pid = err?.killed && /^PID (\d+)/m.exec(stdout)?.[1];
        if (pid) execFile('taskkill.exe', ['/F', '/PID', pid], { windowsHide: true }, () => {});
        if (err) reject(new Error(err.killed ? 'Office 轉檔逾時' : (stderr || err.message).trim()));
        else resolve();
      });
  });
  const result = officeQueue.then(job);
  officeQueue = result.catch(() => {});
  return result;
}

const officeCache = {};
function hasOffice(progId) {
  officeCache[progId] ??= new Promise((resolve) => {
    execFile('reg.exe', ['query', `HKCR\\${progId}\\CLSID`], { windowsHide: true }, (err) => resolve(!err));
  });
  return officeCache[progId];
}
const appFor = (ext) => (/^(doc|docx|pdf|rtf)$/.test(ext) ? 'Word.Application' : /^(xls|xlsx|csv)$/.test(ext) ? 'Excel.Application' : 'PowerPoint.Application');

async function officeConvert(bytes, from, to) {
  if (!EXTS.includes(from) || !EXTS.includes(to)) throw new Error('不支援的格式');
  if (!(await hasOffice(appFor(from)))) throw new Error('NO_OFFICE');
  const dir = await fsp.mkdtemp(path.join(os.tmpdir(), 'polyread-'));
  try {
    const src = path.join(dir, `source.${from}`), dst = path.join(dir, `result.${to}`);
    await fsp.writeFile(src, bytes);
    await runOffice(src, dst);
    return new Uint8Array(await fsp.readFile(dst));
  } finally {
    await fsp.rm(dir, { recursive: true, force: true, maxRetries: 5, retryDelay: 300 }).catch(() => {});
  }
}

/* ---------- HTML -> PDF (used when Office is not installed) ---------- */
async function htmlToPdf(html, widthPx, heightPx) {
  const id = crypto.randomUUID();
  const file = path.join(os.tmpdir(), `polyread-${id}.html`);
  const w = new BrowserWindow({ show: false, webPreferences: { sandbox: true, javascript: false } });
  try {
    await fsp.writeFile(file, html, 'utf8');
    await w.loadFile(file);
    const buf = await w.webContents.printToPDF({
      printBackground: true,
      pageSize: { width: widthPx / 96, height: heightPx / 96 },
      margins: { top: 0, bottom: 0, left: 0, right: 0 },
    });
    return new Uint8Array(buf);
  } finally {
    w.destroy();
    await fsp.rm(file, { force: true });
  }
}

/* ---------- IPC ---------- */
function handle(name, fn) {
  ipcMain.handle(name, async (event, ...args) => {
    if (!win || event.sender !== win.webContents) throw new Error('forbidden');
    return fn(...args);
  });
}

handle('dialog:open', async (kinds) => {
  const exts = Array.isArray(kinds) && kinds.length ? kinds.filter((k) => /^\w+$/.test(k)) : EXTS;
  const r = await dialog.showOpenDialog(win, {
    properties: ['openFile', 'multiSelections'],
    filters: [{ name: '支援的檔案', extensions: exts }],
  });
  return r.canceled ? [] : r.filePaths.map(allow);
});
handle('dialog:save', async (name, ext) => {
  const r = await dialog.showSaveDialog(win, { defaultPath: name, filters: FILTERS[ext] ? [FILTERS[ext]] : [] });
  if (r.canceled || !r.filePath) return null;
  const p = path.extname(r.filePath).toLowerCase() === `.${ext}` ? r.filePath : `${r.filePath}.${ext}`;
  // The dialog only confirmed overwriting the name the user typed, not the one with our extension.
  if (p !== r.filePath && fs.existsSync(p)) {
    const c = await dialog.showMessageBox(win, { type: 'warning', message: `「${path.basename(p)}」已經存在，要取代它嗎？`, buttons: ['取代', '取消'], cancelId: 1, defaultId: 1 });
    if (c.response !== 0) return null;
  }
  return allow(p);
});
/** Asks for a folder and returns a free path in it for each name, so batch output never overwrites anything. */
handle('dialog:folder', async (names) => {
  const r = await dialog.showOpenDialog(win, { properties: ['openDirectory', 'createDirectory'], title: '選擇輸出資料夾' });
  if (r.canceled) return null;
  const used = new Set();
  return names.map((n) => {
    const { name, ext } = path.parse(path.basename(n));
    let p, i = 1;
    do { p = path.join(r.filePaths[0], i === 1 ? `${name}${ext}` : `${name} (${i})${ext}`); i++; } while (used.has(key(p)) || fs.existsSync(p));
    used.add(key(p));
    return allow(p);
  });
});
handle('dialog:ask', async ({ message, detail, buttons, cancelId }) => {
  const r = await dialog.showMessageBox(win, { type: 'question', message, detail, buttons, cancelId, defaultId: 0, noLink: true });
  return r.response;
});
handle('file:allow', (p) => allow(p));
handle('file:read', async (p) => {
  assertAllowed(p);
  const [data, st] = [await fsp.readFile(p), await fsp.stat(p)];
  if (EXTS.includes(path.extname(p).slice(1).toLowerCase())) await addRecent(p);
  return { bytes: new Uint8Array(data), mtime: st.mtimeMs, name: path.basename(p) };
});
handle('file:mtime', async (p) => { assertAllowed(p); try { return (await fsp.stat(p)).mtimeMs; } catch { return null; } });
handle('file:write', async (p, bytes) => {
  assertAllowed(p);
  // Write next to the target, then swap, so a crash never leaves a half-written document.
  const tmp = path.join(path.dirname(p), `.${path.basename(p)}.${crypto.randomBytes(4).toString('hex')}.tmp`);
  try {
    await fsp.writeFile(tmp, bytes);
    await fsp.rename(tmp, p);
  } catch (e) {
    await fsp.rm(tmp, { force: true }).catch(() => {});
    if (['EBUSY', 'EPERM', 'EACCES'].includes(e.code)) throw new Error('檔案正被其他程式使用，或沒有寫入權限。請關閉其他程式後再試，或另存新檔。');
    throw e;
  }
  await addRecent(p);
  return { mtime: (await fsp.stat(p)).mtimeMs, name: path.basename(p) };
});
handle('file:reveal', (p) => { assertAllowed(p); shell.showItemInFolder(p); });
handle('recent:list', async () => { const l = await readRecent(); l.forEach((r) => allow(r.path)); return l; });
handle('recent:remove', async (p) => {
  await fsp.writeFile(recentFile(), JSON.stringify(p ? (await readRecent()).filter((r) => key(r.path) !== key(p)) : []));
});
handle('office:available', (ext) => hasOffice(appFor(ext)));
handle('office:convert', (bytes, from, to) => officeConvert(bytes, from, to));
handle('html:pdf', (html, w, h) => htmlToPdf(html, w, h));
handle('font:read', async (bold) => {
  const dir = path.join(process.env.WINDIR || 'C:\\Windows', 'Fonts');
  for (const f of bold ? ['msjhbd.ttc', 'msjh.ttc', 'arialbd.ttf'] : ['msjh.ttc', 'mingliu.ttc', 'arial.ttf']) {
    try { return { name: f, bytes: new Uint8Array(await fsp.readFile(path.join(dir, f))) }; } catch { /* try next */ }
  }
  throw new Error('找不到可用的系統字型');
});
handle('print', () => new Promise((resolve) => {
  win.webContents.print({ printBackground: true, margins: { marginType: 'none' } }, (ok, reason) => resolve(ok ? null : reason));
}));
handle('link:open', (url) => { if (/^(https?|mailto):/i.test(url)) shell.openExternal(url); });
handle('window:fullscreen', (on) => win.setFullScreen(!!on));
handle('window:theme', (dark) => win.setTitleBarOverlay({ color: dark ? '#1b1d21' : '#e6e8ec', symbolColor: dark ? '#e8eaed' : '#1f2328', height: 40 }));
handle('window:close', () => { closeConfirmed = true; win.close(); });
handle('ready', () => { rendererReady = true; return pendingOpen.splice(0); });

/* ---------- window ---------- */
function createWindow() {
  win = new BrowserWindow({
    width: 1320, height: 860, minWidth: 820, minHeight: 560,
    backgroundColor: '#f4f5f7', title: 'PolyRead',
    icon: path.join(__dirname, '..', '..', 'assets', 'icon.png'),
    titleBarStyle: 'hidden', titleBarOverlay: { color: '#e6e8ec', symbolColor: '#1f2328', height: 40 },
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, sandbox: true, nodeIntegration: false, spellcheck: false },
  });
  win.webContents.setWindowOpenHandler(({ url }) => {
    if (/^(https?|mailto):/i.test(url)) shell.openExternal(url);
    return { action: 'deny' };
  });
  win.webContents.on('will-navigate', (e) => e.preventDefault());
  win.on('close', (e) => {
    if (closeConfirmed || !rendererReady) return;
    e.preventDefault();
    win.webContents.send('close-request');
  });
  win.webContents.on('render-process-gone', () => { rendererReady = false; });
  win.on('closed', () => { win = null; });
  win.loadURL('polyread://app/index.html');
}

if (!app.requestSingleInstanceLock()) app.quit();
else {
  app.on('second-instance', (_e, argv) => {
    if (win) { if (win.isMinimized()) win.restore(); win.focus(); }
    openInRenderer(filesFromArgv(argv));
  });
  app.whenReady().then(() => {
    Menu.setApplicationMenu(null);
    protocol.handle('polyread', (req) => {
      const rel = decodeURIComponent(new URL(req.url).pathname).replace(/^\/+/, '');
      const file = path.join(DIST, rel);
      if (!file.startsWith(DIST + path.sep)) return new Response('Not found', { status: 404 });
      return net.fetch(pathToFileURL(file).toString());
    });
    openInRenderer(filesFromArgv(process.argv));
    createWindow();
  });
  app.on('window-all-closed', () => app.quit());
}
