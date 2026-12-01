// docs/sablon.xls'i üretir: Excel'in kaydettiği (sistemin kabul ettiği) bir çıktıdan
// veri satırlarını ve artık kullanılmayan metinleri siler. Özet bilgisi akışları
// (yazar, son kaydeden vb.) mavi.web.tr'den gelen orijinal şablondan alınır.
//
// Kullanım: node tools/make-base.mjs <excel-ile-kaydedilmis.xls> <mavi-sablon.xls> <cikti.xls>
import fs from 'node:fs';
import { createRequire } from 'node:module';
import { fillTemplate } from '../docs/js/xls-writer.js';
import { writeCFB } from '../docs/js/cfb-write.js';

const require = createRequire(import.meta.url);
const CFB = require('../docs/vendor/cfb.min.js');
const [excelSaved, mavi, out] = process.argv.slice(2);
if (!out) { console.error('Kullanım: node tools/make-base.mjs <excel-ile-kaydedilmis.xls> <mavi-sablon.xls> <cikti.xls>'); process.exit(1); }

const blank = fillTemplate(new Uint8Array(fs.readFileSync(excelSaved)), [], CFB);
const streams = (bytes) => {
  const c = CFB.read(bytes, { type: 'array' });
  const m = new Map();
  c.FileIndex.forEach((f, i) => { if (f.type === 2 && f.name !== '\u0001Sh33tJ5') m.set(c.FullPaths[i].split('/').slice(1).join('/'), Uint8Array.from(f.content).slice(0, f.size)); });
  return m;
};
const b = streams(blank), t = streams(new Uint8Array(fs.readFileSync(mavi)));
const entries = [...b.keys()].map((p) => ({ path: p, content: p === 'Workbook' || !t.has(p) ? b.get(p) : t.get(p) }));
fs.writeFileSync(out, writeCFB(entries));
console.log('yazıldı:', out);
