// 測試免安裝版轉檔：node test/portable.mjs <docx> [explorer|twice]；twice 會在執行中再啟動一次，確認不會弄壞第一個
import { chromium } from 'playwright-core'; import { execFileSync, spawn } from 'node:child_process'; import fs from 'node:fs'; import os from 'node:os'; import path from 'node:path';
const [doc, how] = process.argv.slice(2), exe = path.resolve(`release/PolyRead-Portable-${JSON.parse(fs.readFileSync("package.json")).version}.exe`), data = fs.mkdtempSync(path.join(os.tmpdir(), 'pr-port-')), port = 9400 + Math.floor(Math.random() * 300);
const args = [`--user-data-dir=${data}`, `--remote-debugging-port=${port}`];
if (how === 'explorer') execFileSync('powershell.exe', ['-NoProfile', '-Command', `$w=(New-Object -ComObject Shell.Application).Windows(); $h=0; $d=$w.FindWindowSW(0,$null,8,[ref]$h,1); $d.Document.Application.ShellExecute('${exe}','${args.join(' ')}')`], { stdio: 'inherit' });
else spawn(exe, args, { detached: true, stdio: 'ignore' }).unref();
let b; for (let i = 0; i < 60 && !b; i++) { await new Promise((r) => setTimeout(r, 1000)); b = await chromium.connectOverCDP(`http://127.0.0.1:${port}`).catch(() => null); }
if (how === 'twice') await new Promise((r) => spawn(exe, args.slice(0, 1), { stdio: 'ignore' }).on('exit', r));
const p = b.contexts()[0].pages()[0]; await p.waitForSelector('.home'); const bytes = fs.readFileSync(doc).toString('base64');
console.log(how || 'direct', await p.evaluate(async (b64) => {
  const u = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)), o = {}, run = async (k, f) => { const t = Date.now(); try { const r = await f(); o[k] = `ok ${r.length ?? r}`; } catch (e) { o[k] = `FAIL ${e.message}`; } o[k] += ` ${Date.now() - t}ms`; };
  await run('hasOffice', async () => String(await native.hasOffice('docx'))); await run('office', () => native.officeConvert(u, 'docx', 'pdf')); await run('html', () => native.htmlToPdf('<!doctype html><p>hi 你好', 800, 1100)); await run('html again', () => native.htmlToPdf('<!doctype html><p>hi', 800, 1100)); return o;
}, bytes));
await p.evaluate(() => native.closeWindow()).catch(() => {}); await b.close().catch(() => {}); process.exit(0);
