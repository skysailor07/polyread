import { start, fx, out } from './harness.mjs';
const t = await start(); await t.page.screenshot({ path: out('home.png') });
for (const [f, sel] of [['sample.pdf', '.page .textLayer span'], ['sample.docx', '.layout-page'], ['sample.xlsx', '.gridfloat > *'], ['sample.pptx', '.pp-stage .slide']]) { try { await t.open(fx(f), sel); await t.page.waitForTimeout(700); } catch (e) { console.log(f, e.message.slice(0, 300), await t.page.locator('.toast').allTextContents()); } await t.page.screenshot({ path: out(`shot-${f.split('.')[1]}.png`) }); }
console.log(t.logs.slice(0, 20).join('\n')); console.log('dirty', await t.page.locator('.dot').count()); await t.stop();
