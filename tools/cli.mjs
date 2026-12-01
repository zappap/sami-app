// Tarayıcıdaki kodun aynısını Node'da çalıştırır (test için).
// Kullanım: node tools/cli.mjs <cikis|giris> <beyanname-no|-> <çıktı.xls> <pdf...>
// pdfjs-dist'in Node sürümü gerekir: npm install pdfjs-dist@4.10.38 (tools/ içinde)
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';
import { extractRows } from '../docs/js/pdf-extract.js';
import { toSheetRows } from '../docs/js/convert.js';
import { fillTemplate } from '../docs/js/xls-writer.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const require = createRequire(import.meta.url);
const CFB = require('../docs/vendor/cfb.min.js');
const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');

const [mode, belgeNo, outFile, ...pdfs] = process.argv.slice(2);
if (!outFile || !pdfs.length) {
  console.error('Kullanım: node tools/cli.mjs <cikis|giris> <beyanname-no|-> <çıktı.xls> <pdf...>');
  process.exit(1);
}
const all = [];
for (const f of pdfs) all.push(...(await extractRows(pdfjs, new Uint8Array(fs.readFileSync(f)))));
const rows = toSheetRows(all, { cikis: mode === 'cikis', belgeNo: belgeNo === '-' ? '' : belgeNo });
const tpl = new Uint8Array(fs.readFileSync(path.join(here, '../docs/sablon.xls')));
fs.writeFileSync(outFile, fillTemplate(tpl, rows, CFB));
console.log(`${rows.length} satır yazıldı -> ${outFile}`);
