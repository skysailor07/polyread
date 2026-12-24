import { _electron } from 'playwright-core';
import path from 'node:path'; import fs from 'node:fs'; import os from 'node:os';
export const root = path.resolve('.'); export const fx = (n) => path.join(root, 'test/fixtures', n); export const out = (n) => { fs.mkdirSync('test/out', { recursive: true }); return path.join(root, 'test/out', n); };
export async function start(files = [], { exe = process.env.POLY_EXE } = {}) {
  const data = fs.mkdtempSync(path.join(os.tmpdir(), 'pr-test-'));
  const args = [...(exe ? [] : ['.']), `--user-data-dir=${data}`, ...files];
  const app = await _electron.launch(exe ? { executablePath: exe, args } : { args });
  const page = await app.firstWindow(); const logs = [];
  page.on('console', (m) => { if (['error', 'warning'].includes(m.type())) logs.push(`${m.type()}: ${m.text()} @${m.location().url}:${m.location().lineNumber}`); }); page.on('pageerror', (e) => logs.push(`PAGEERROR ${e.stack || e.message}`));
  await page.waitForSelector('.home, .tab'); await page.evaluate(() => { const o = console.error; console.error = (...a) => o(...a.map((x) => x?.stack || x)); });
  return { app, page, logs, ed: (fn, arg) => page.evaluate(fn, arg),
    open: async (f, sel) => { await app.evaluate(({ dialog }, p) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [p] }); }, f); const n = await page.locator('.tab').count(); await page.keyboard.press('Control+o'); await page.waitForFunction((k) => document.querySelectorAll('.tab').length > k && !document.querySelector('.busy'), n, { timeout: 60000 }); if (sel) await page.locator(sel).filter({ visible: true }).first().waitFor(); await page.waitForTimeout(500); },
    saveAs: async (f) => { fs.rmSync(f, { force: true }); await app.evaluate(({ dialog }, p) => { dialog.showSaveDialog = async () => ({ canceled: false, filePath: p }); }, f); await page.keyboard.press('Control+Shift+s'); for (let i = 0; i < 300 && !fs.existsSync(f); i++) await page.waitForTimeout(100); await page.waitForFunction(() => !document.querySelector('.busy')); },
    stop: async () => { await app.evaluate(({ app: a }) => a.exit(0)).catch(() => {}); await app.close().catch(() => {}); fs.rmSync(data, { recursive: true, force: true, maxRetries: 5 }); } };
}
