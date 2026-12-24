// 轉檔測試：node test/e2e-convert.mjs office | builtin
import { start, fx, out } from './harness.mjs'; import assert from 'node:assert/strict'; import fs from 'node:fs';
const mode = process.argv[2], pre = mode === 'office' ? 'office' : 'fallback', t = await start(), p = t.page;
if (mode === 'builtin') await t.app.evaluate(({ ipcMain }) => { const orig = ipcMain._invokeHandlers.get('office:available'); ipcMain.removeHandler('office:available'); ipcMain.handle('office:available', async (...a) => { const r = await orig(...a); return r && typeof r === 'object' && 'value' in r ? { ...r, value: false } : false; }); });
async function conv(src, target, label) {
  fs.rmSync(target, { force: true });
  await t.app.evaluate(({ dialog }, [s, d]) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [s] }); dialog.showSaveDialog = async () => ({ canceled: false, filePath: d }); }, [src, target]);
  await p.locator('.home').first().isVisible(); await p.locator('.tb', { hasText: '轉檔' }).or(p.getByRole('button', { name: /轉檔/ })).filter({ visible: true }).first().click();
  const dlg = p.locator('dialog[open]'); await dlg.waitFor(); while (await dlg.locator('.src .tabx').count()) await dlg.locator('.src .tabx').first().click();
  await dlg.getByRole('button', { name: '加入檔案' }).click(); await dlg.locator('.src').waitFor(); await dlg.locator('select').selectOption(label);
  const t0 = Date.now(); await dlg.getByRole('button', { name: '開始轉檔' }).click();
  await Promise.race([dlg.waitFor({ state: 'detached', timeout: 90000 }), dlg.locator('.st.bad').waitFor({ timeout: 90000 })]).catch(() => {});
  assert.ok(fs.existsSync(target), `${target} ${await p.locator('.st.bad').allTextContents()}`); console.log(target.split(/[\\/]/).pop(), fs.statSync(target).size, `${Date.now() - t0}ms`); await p.waitForTimeout(1800);
}
await conv(fx('sample.docx'), out(`${pre}.pdf`), 'pdf'); await p.screenshot({ path: out(`${pre}-pdf.png`), scale: 'css' });
if (mode === 'builtin') await conv(fx('sample.pdf'), out(`${pre}.docx`), 'docx'); await p.screenshot({ path: out(`${pre}-docx.png`), scale: 'css' });
if (mode === 'builtin') { await conv(out('office-x.pdf'), out('fb-x.docx'), 'docx'); await p.screenshot({ path: out('fb-x.png'), scale: 'css' }); await conv(out('office-p.pdf'), out('fb-p.docx'), 'docx'); await p.screenshot({ path: out('fb-p.png'), scale: 'css' }); }
if (mode === 'office') { await conv(fx('sample.xlsx'), out('office-x.pdf'), 'pdf'); await conv(fx('sample.pptx'), out('office-p.pdf'), 'pdf'); await conv(fx('legacy.doc'), out('office-doc.pdf'), 'pdf'); }
console.log(t.logs.filter((l) => !/googleapis/.test(l)).join('\n')); await t.stop(); console.log('CONVERT OK', mode);
