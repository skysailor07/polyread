import * as esbuild from 'esbuild';
import { cp, mkdir, readdir, readFile, rm, writeFile } from 'node:fs/promises';

await rm('dist', { recursive: true, force: true });
await mkdir('dist', { recursive: true });
const { metafile } = await esbuild.build({
  metafile: true,
  entryPoints: { app: 'src/renderer/app.js', 'pdf.worker': 'pdfjs-dist/build/pdf.worker.mjs' },
  bundle: true, format: 'esm', splitting: true, outdir: 'dist', minify: true, target: 'chrome140',
  jsx: 'automatic', loader: { '.woff2': 'file', '.woff': 'file', '.png': 'dataurl', '.svg': 'dataurl', '.gif': 'dataurl', '.cur': 'dataurl' },
  define: { 'process.env.NODE_ENV': '"production"', global: 'globalThis' },
  external: ['canvas', 'fs', 'path', 'url'], logLevel: 'warning',
});
await cp('src/renderer/index.html', 'dist/index.html');
for (const d of ['cmaps', 'standard_fonts', 'wasm', 'iccs']) await cp(`node_modules/pdfjs-dist/${d}`, `dist/pdfjs/${d}`, { recursive: true });
// Licence texts of every bundled package travel with the app.
const names = new Set(Object.keys(metafile.inputs).map((f) => /.*node_modules\/((?:@[^/]+\/)?[^/]+)/.exec(f)?.[0]).filter(Boolean)), notices = [];
for (const dir of [...names].sort()) {
  const pkg = JSON.parse(await readFile(`${dir}/package.json`, 'utf8').catch(() => '{}'));
  const file = (await readdir(dir)).find((f) => /^(licen[cs]e|copying)/i.test(f) && !/\.(js|json)$/.test(f));
  notices.push(`=== ${pkg.name ?? dir} ${pkg.version ?? ''} (${typeof pkg.license === 'string' ? pkg.license : 'see below'})\n\n${file ? await readFile(`${dir}/${file}`, 'utf8') : ''}`);
}
await writeFile('dist/THIRD-PARTY-LICENSES.txt', notices.join('\n\n'));
console.log('build ok');
