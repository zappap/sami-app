// Şablon .xls (BIFF8) dosyasının içine, Excel'in yazdığı şekilde veri satırı ekler.
//
// Dosyayı baştan üretmez: şablondaki tüm kayıtlar (stiller, fontlar, sütun
// genişlikleri, açıklama notu, yazıcı ayarları...) aynen kalır. Yalnızca:
//   - ilk sayfadaki 1. satırdan (başlığın altından) itibaren hücreler yazılır,
//   - SST (paylaşılan metinler) tablosuna yeni metinler eklenir,
//   - bunlara bağlı ofset kayıtları (BOUNDSHEET, EXTSST, INDEX, DBCELL,
//     DIMENSIONS) yeniden hesaplanır.
// Hücreler, Excel'in (xlwings ile) yazdığı gibi kodlanır: metinler LABELSST,
// sayılar RK; biçim olarak sütunun varsayılan biçimi (şablonda "@" metin) kullanılır.

import { writeCFB, EXCEL_CLSID } from './cfb-write.js';

const T = {
  BOF: 0x0809, EOF: 0x000a, CONTINUE: 0x003c, SST: 0x00fc, EXTSST: 0x00ff,
  BOUNDSHEET: 0x0085, INDEX: 0x020b, DBCELL: 0x00d7, DIMENSIONS: 0x0200,
  ROW: 0x0208, COLINFO: 0x007d, DEFCOLWIDTH: 0x0055,
  LABELSST: 0x00fd, RK: 0x027e, STRING: 0x0207,
};
// Satır bloğunun parçası olan hücre kayıtları
const CELL_TYPES = new Set([
  0x00fd, 0x0203, 0x027e, 0x0201, 0x00be, 0x00bd, 0x0204, 0x0205,
  0x0006, 0x0207, 0x0221, 0x04bc, 0x0236, 0x00d6,
]);
const MAX_REC = 8224;

// ---------- yardımcılar ----------
const u16 = (b, o) => b[o] | (b[o + 1] << 8);
const u32 = (b, o) => (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;
const w16 = (b, o, v) => { b[o] = v & 0xff; b[o + 1] = (v >>> 8) & 0xff; };
const w32 = (b, o, v) => { b[o] = v & 0xff; b[o + 1] = (v >>> 8) & 0xff; b[o + 2] = (v >>> 16) & 0xff; b[o + 3] = (v >>> 24) & 0xff; };

function parseRecords(buf, start, end) {
  const recs = [];
  let i = start;
  while (i + 4 <= end) {
    const type = u16(buf, i), len = u16(buf, i + 2);
    recs.push({ type, data: buf.slice(i + 4, i + 4 + len), pos: i });
    i += 4 + len;
    if (type === T.EOF) break;
  }
  return recs;
}

function concat(chunks) {
  let n = 0;
  for (const c of chunks) n += c.length;
  const out = new Uint8Array(n);
  let o = 0;
  for (const c of chunks) { out.set(c, o); o += c.length; }
  return out;
}

function rec(type, data) {
  const b = new Uint8Array(4 + data.length);
  w16(b, 0, type); w16(b, 2, data.length); b.set(data, 4);
  return b;
}
const recSize = (r) => 4 + r.data.length;

// ---------- SST ----------
// SST + CONTINUE kayıtlarını okuyup metin listesine çevirir (zengin metin
// ve fonetik ekleri bayt olarak korunur).
function readSST(sstRec, continues) {
  const parts = [sstRec.data, ...continues.map((r) => r.data)];
  let p = 0, o = 8;
  const total = u32(sstRec.data, 0), unique = u32(sstRec.data, 4);
  const cur = () => parts[p];
  const ensure = () => { while (p < parts.length && o >= cur().length) { p++; o = 0; } };
  const readBytes = (n) => {
    const out = new Uint8Array(n); let k = 0;
    while (k < n) {
      ensure();
      const take = Math.min(n - k, cur().length - o);
      out.set(cur().subarray(o, o + take), k); k += take; o += take;
    }
    return out;
  };
  const strings = [];
  for (let s = 0; s < unique; s++) {
    ensure();
    const h = readBytes(3);
    const cch = u16(h, 0); let flags = h[2];
    let cRun = 0, cbExt = 0;
    if (flags & 0x08) cRun = u16(readBytes(2), 0);
    if (flags & 0x04) cbExt = u32(readBytes(4), 0);
    let text = '';
    let left = cch;
    while (left > 0) {
      if (o >= cur().length) { p++; o = 0; flags = (flags & ~1) | (cur()[o] & 1); o++; }
      const wide = flags & 1;
      const avail = Math.floor((cur().length - o) / (wide ? 2 : 1));
      const take = Math.min(left, avail);
      for (let k = 0; k < take; k++) {
        text += String.fromCharCode(wide ? u16(cur(), o + 2 * k) : cur()[o + k]);
      }
      o += take * (wide ? 2 : 1); left -= take;
    }
    const runs = cRun ? readBytes(cRun * 4) : new Uint8Array(0);
    const ext = cbExt ? readBytes(cbExt) : new Uint8Array(0);
    strings.push({ text, runs, ext });
  }
  return { total, strings };
}

function encodeString({ text, runs, ext }) {
  const wide = [...text].some((ch) => ch.charCodeAt(0) > 0xff) || /[\uD800-\uDFFF]/.test(text);
  let flags = wide ? 1 : 0;
  if (runs.length) flags |= 0x08;
  if (ext.length) flags |= 0x04;
  const head = 3 + (runs.length ? 2 : 0) + (ext.length ? 4 : 0);
  const body = text.length * (wide ? 2 : 1);
  const b = new Uint8Array(head + body + runs.length + ext.length);
  w16(b, 0, text.length); b[2] = flags;
  let o = 3;
  if (runs.length) { w16(b, o, runs.length / 4); o += 2; }
  if (ext.length) { w32(b, o, ext.length); o += 4; }
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    if (wide) { w16(b, o, c); o += 2; } else { b[o++] = c; }
  }
  b.set(runs, o); o += runs.length;
  b.set(ext, o);
  return b;
}

// SST'yi kayıtlara böler. Metinler kayıt sınırında bölünmez (her metin
// tek bir SST/CONTINUE kaydının içinde kalır); bu, BIFF8'de geçerlidir.
// Dönüş: kayıt listesi + EXTSST için her metnin (kayıt no, kayıt içi ofset) bilgisi.
function buildSST(strings, total) {
  const records = [];
  const where = [];
  let chunks = [], size = 0, first = true;
  const head = new Uint8Array(8);
  w32(head, 0, total); w32(head, 4, strings.length);
  chunks.push(head); size = 8;
  const flush = () => {
    records.push({ type: first ? T.SST : T.CONTINUE, data: concat(chunks) });
    first = false; chunks = []; size = 0;
  };
  for (const s of strings) {
    const enc = encodeString(s);
    if (enc.length > MAX_REC - (first ? 8 : 0)) throw new Error('Metin çok uzun: ' + s.text.slice(0, 40));
    if (size + enc.length > MAX_REC) flush();
    where.push({ rec: records.length, off: 4 + size });
    chunks.push(enc); size += enc.length;
  }
  flush();
  return { records, where };
}

// ---------- hücre kayıtları ----------
function labelsst(row, col, xf, isst) {
  const d = new Uint8Array(10);
  w16(d, 0, row); w16(d, 2, col); w16(d, 4, xf); w32(d, 6, isst);
  return { type: T.LABELSST, data: d };
}

function rk(row, col, xf, num) {
  // Excel'in yaptığı gibi: double'ın üst 32 bitinden RK (tamsayı değeri 3 -> 0x40080000)
  const f = new DataView(new ArrayBuffer(8));
  f.setFloat64(0, num, true);
  let v;
  if (f.getUint32(0, true) === 0) {
    v = f.getUint32(4, true) & 0xfffffffc;
  } else if (Number.isInteger(num) && num >= -(2 ** 29) && num < 2 ** 29) {
    v = ((num << 2) | 2) >>> 0;
  } else {
    return null; // RK ile ifade edilemez
  }
  const d = new Uint8Array(10);
  w16(d, 0, row); w16(d, 2, col); w16(d, 4, xf); w32(d, 6, v);
  return { type: T.RK, data: d };
}

function number(row, col, xf, num) {
  const d = new Uint8Array(14);
  w16(d, 0, row); w16(d, 2, col); w16(d, 4, xf);
  new DataView(d.buffer).setFloat64(6, num, true);
  return { type: 0x0203, data: d };
}

function rowRecord(row, colMic, colMac, height = 0x00ff, flags = 0x000f0100) {
  const d = new Uint8Array(16);
  w16(d, 0, row); w16(d, 2, colMic); w16(d, 4, colMac); w16(d, 6, height);
  w32(d, 12, flags);
  return { type: T.ROW, data: d };
}

// ---------- ana fonksiyon ----------
/**
 * @param {Uint8Array} templateBytes şablon .xls
 * @param {Array<Array<string|number>>} rows 2. satırdan itibaren yazılacak değerler
 * @param {object} CFB SheetJS cfb kütüphanesi (yalnızca okumak için)
 * @returns {Uint8Array} yeni .xls
 */
export function fillTemplate(templateBytes, rows, CFB) {
  const cfb = CFB.read(templateBytes, { type: 'array' });
  const entry = CFB.find(cfb, 'Workbook');
  if (!entry) throw new Error('Şablonda Workbook akışı yok (BIFF8 .xls değil mi?)');
  const wb = Uint8Array.from(entry.content);

  // --- globals ---
  const globals = parseRecords(wb, 0, wb.length);
  const bofG = globals[0];
  if (bofG.type !== T.BOF || u16(bofG.data, 0) !== 0x0600) throw new Error('Şablon BIFF8 formatında değil');
  const sheetsInfo = globals.filter((r) => r.type === T.BOUNDSHEET).map((r) => u32(r.data, 0));

  // Globals'ı SST'siz yeniden kur (SST + CONTINUE ve EXTSST ayrıca üretilecek)
  let sstIdx = globals.findIndex((r) => r.type === T.SST);
  let sst = { total: 0, strings: [] };
  const gOut = [];
  for (let i = 0; i < globals.length; i++) {
    const r = globals[i];
    if (i === sstIdx) {
      const conts = [];
      while (globals[i + 1] && globals[i + 1].type === T.CONTINUE) conts.push(globals[++i]);
      sst = readSST(r, conts);
      gOut.push({ type: 'SST' });
      continue;
    }
    if (r.type === T.EXTSST) continue;
    gOut.push({ type: r.type, data: r.data });
  }
  if (sstIdx < 0) {
    // SST yoksa EOF'tan önce ekle
    gOut.splice(gOut.length - 1, 0, { type: 'SST' });
  }

  const strIndex = new Map();
  sst.strings.forEach((s, i) => { if (!s.runs.length && !s.ext.length && !strIndex.has(s.text)) strIndex.set(s.text, i); });
  const internStr = (text) => {
    if (strIndex.has(text)) return strIndex.get(text);
    const i = sst.strings.length;
    sst.strings.push({ text, runs: new Uint8Array(0), ext: new Uint8Array(0) });
    strIndex.set(text, i);
    return i;
  };

  // --- sayfalar ---
  const sheets = sheetsInfo.map((pos) => parseRecords(wb, pos, wb.length));
  const sheet = sheets[0];

  // Sütun varsayılan biçimleri (COLINFO)
  const colXf = new Map();
  for (const r of sheet) {
    if (r.type !== T.COLINFO) continue;
    const first = u16(r.data, 0), last = u16(r.data, 2), xf = u16(r.data, 6);
    for (let c = first; c <= Math.min(last, 255); c++) colXf.set(c, xf);
  }
  const xfFor = (c) => (colXf.has(c) ? colXf.get(c) : 15);

  // Sayfayı parçala: [önce] DIMENSIONS [hücre blokları] [sonra]
  const dimIdx = sheet.findIndex((r) => r.type === T.DIMENSIONS);
  if (dimIdx < 0) throw new Error('Şablonda DIMENSIONS kaydı yok');
  let k = dimIdx + 1;
  const keptRows = new Map(); // satır no -> {row: ROW kaydı, cells: [...]}
  let lastRow = -1;
  while (k < sheet.length && (sheet[k].type === T.ROW || sheet[k].type === T.DBCELL || CELL_TYPES.has(sheet[k].type))) {
    const r = sheet[k++];
    if (r.type === T.DBCELL) continue;
    const rw = r.type === T.STRING ? lastRow : u16(r.data, 0);
    if (r.type !== T.STRING) lastRow = rw;
    if (rw >= 1) continue; // başlık altındaki eski veriler silinir
    if (!keptRows.has(rw)) keptRows.set(rw, { row: null, cells: [] });
    if (r.type === T.ROW) keptRows.get(rw).row = { type: r.type, data: r.data };
    else keptRows.get(rw).cells.push({ type: r.type, data: Uint8Array.from(r.data) });
  }
  // Artık hiçbir hücrenin kullanmadığı metinleri SST'den at (Excel de kaydederken böyle yapar).
  // Böylece yeni metinler, Excel'in sırasıyla (ilk kullanım sırası) sona eklenir.
  {
    const refCells = [];
    for (const [, v] of keptRows) for (const c of v.cells) if (c.type === T.LABELSST) refCells.push(c);
    for (let s = 1; s < sheets.length; s++) {
      sheets[s] = sheets[s].map((r) => (r.type === T.LABELSST ? { ...r, data: Uint8Array.from(r.data) } : r));
      for (const r of sheets[s]) if (r.type === T.LABELSST) refCells.push(r);
    }
    const used = new Set(refCells.map((c) => u32(c.data, 6)));
    const remap = new Map();
    const pruned = [];
    sst.strings.forEach((str, i) => { if (used.has(i)) { remap.set(i, pruned.length); pruned.push(str); } });
    for (const c of refCells) w32(c.data, 6, remap.get(u32(c.data, 6)));
    sst.strings = pruned;
    strIndex.clear();
    sst.strings.forEach((str, i) => { if (!str.runs.length && !str.ext.length && !strIndex.has(str.text)) strIndex.set(str.text, i); });
  }

  const before = sheet.slice(0, dimIdx).map((r) => ({ type: r.type, data: r.data }));
  const after = sheet.slice(k).map((r) => ({ type: r.type, data: r.data }));

  // Yeni veri satırları
  let maxCol = 0;
  for (const [, v] of keptRows) for (const c of v.cells) maxCol = Math.max(maxCol, u16(c.data, 2) + 1);
  rows.forEach((vals, i) => {
    const rw = i + 1;
    const cells = [];
    vals.forEach((v, c) => {
      const xf = xfFor(c);
      if (typeof v === 'number') cells.push(rk(rw, c, xf, v) || number(rw, c, xf, v));
      else cells.push(labelsst(rw, c, xf, internStr(v == null ? '' : String(v))));
    });
    maxCol = Math.max(maxCol, vals.length);
    keptRows.set(rw, { row: rowRecord(rw, 0, vals.length), cells });
  });
  const rowNums = [...keptRows.keys()].sort((a, b) => a - b);
  for (const rw of rowNums) {
    const v = keptRows.get(rw);
    if (!v.row) {
      let mn = 255, mx = 0;
      for (const c of v.cells) { const col = u16(c.data, 2); mn = Math.min(mn, col); mx = Math.max(mx, col + 1); }
      v.row = rowRecord(rw, v.cells.length ? mn : 0, mx);
    }
  }

  // DIMENSIONS
  const dimOld = sheet[dimIdx].data;
  const dim = new Uint8Array(14);
  const rwMac = rowNums.length ? rowNums[rowNums.length - 1] + 1 : 0;
  w32(dim, 0, rowNums.length ? rowNums[0] : 0);
  w32(dim, 4, rwMac);
  w16(dim, 8, 0);
  w16(dim, 10, Math.max(u16(dimOld, 10), maxCol));

  // SST'deki toplam referans: tüm sayfalardaki LABELSST sayısı
  let totalRefs = 0;
  for (const rw of rowNums) for (const c of keptRows.get(rw).cells) if (c.type === T.LABELSST) totalRefs++;
  for (let s = 1; s < sheets.length; s++) for (const r of sheets[s]) if (r.type === T.LABELSST) totalRefs++;
  const sstBuilt = buildSST(sst.strings, totalRefs);

  // --- globals düzeni ---
  const gRecs = [];
  let sstStartInGlobals = -1;
  for (const r of gOut) {
    if (r.type === 'SST') {
      sstStartInGlobals = gRecs.length;
      gRecs.push(...sstBuilt.records);
      gRecs.push({ type: T.EXTSST, data: null }); // sonra doldurulacak
    } else gRecs.push(r);
  }
  const dsst = Math.max(8, Math.ceil(sst.strings.length / 128));
  const nBuckets = Math.ceil(sst.strings.length / dsst);
  gRecs.find((r) => r.type === T.EXTSST && r.data === null).data = new Uint8Array(2 + nBuckets * 8);

  const gPos = [];
  let pos = 0;
  for (const r of gRecs) { gPos.push(pos); pos += recSize(r); }
  const globalsSize = pos;

  // EXTSST
  const ext = gRecs.find((r) => r.type === T.EXTSST);
  w16(ext.data, 0, dsst);
  for (let b = 0; b < nBuckets; b++) {
    const w = sstBuilt.where[b * dsst];
    const recPos = gPos[sstStartInGlobals + w.rec];
    w32(ext.data, 2 + b * 8, recPos + w.off);
    w16(ext.data, 2 + b * 8 + 4, w.off);
  }

  // --- 1. sayfanın yeni içeriği ---
  // before: BOF, INDEX, ... DEFCOLWIDTH, COLINFO...
  const idxPos = before.findIndex((r) => r.type === T.INDEX);
  const nBlocks = Math.ceil(rowNums.length / 32) || 0;
  const blocks = [];
  for (let b = 0; b < nBlocks; b++) blocks.push(rowNums.slice(b * 32, b * 32 + 32));

  if (idxPos >= 0) {
    const idx = new Uint8Array(16 + nBlocks * 4);
    before[idxPos] = { type: T.INDEX, data: idx };
  }

  const sheet0 = [];
  for (const r of before) sheet0.push(r);
  sheet0.push({ type: T.DIMENSIONS, data: dim });
  const dbcellMarks = [];
  for (const blk of blocks) {
    const firstRowRec = sheet0.length;
    for (const rw of blk) sheet0.push(keptRows.get(rw).row);
    const firstCellRec = [];
    for (const rw of blk) {
      firstCellRec.push(keptRows.get(rw).cells.length ? sheet0.length : -1);
      for (const c of keptRows.get(rw).cells) sheet0.push(c);
    }
    dbcellMarks.push({ at: sheet0.length, firstRowRec, firstCellRec });
    sheet0.push({ type: T.DBCELL, data: new Uint8Array(4 + 2 * blk.length) });
  }
  for (const r of after) sheet0.push(r);

  // konumlar (sayfa başlangıcına göre)
  const sPos = [];
  pos = 0;
  for (const r of sheet0) { sPos.push(pos); pos += recSize(r); }
  const sheet0Size = pos;
  const sheet0Start = globalsSize;

  // DBCELL
  for (const m of dbcellMarks) {
    const d = sheet0[m.at].data;
    w32(d, 0, sPos[m.at] - sPos[m.firstRowRec]);
    // ilk değer, ikinci ROW kaydının başına (= ilk ROW kaydının sonuna) göredir
    let prev = sPos[m.firstRowRec] + recSize(sheet0[m.firstRowRec]);
    m.firstCellRec.forEach((ci, j) => {
      if (ci < 0) { w16(d, 4 + 2 * j, 0); return; }
      w16(d, 4 + 2 * j, sPos[ci] - prev);
      prev = sPos[ci];
    });
  }
  // INDEX
  if (idxPos >= 0) {
    const d = sheet0[idxPos].data;
    w32(d, 4, rowNums.length ? rowNums[0] : 0);
    w32(d, 8, rwMac);
    const dcw = sheet0.findIndex((r) => r.type === T.DEFCOLWIDTH);
    w32(d, 12, dcw >= 0 ? sheet0Start + sPos[dcw] : 0);
    dbcellMarks.forEach((m, j) => w32(d, 16 + 4 * j, sheet0Start + sPos[m.at]));
  }

  // --- diğer sayfalar (varsa) aynen, mutlak ofsetleri kaydırılarak ---
  const sheetBytes = [concat(sheet0.map((r) => rec(r.type, r.data)))];
  const starts = [sheet0Start];
  let next = sheet0Start + sheet0Size;
  for (let s = 1; s < sheets.length; s++) {
    const delta = next - sheetsInfo[s];
    const recs = sheets[s].map((r) => {
      if (r.type !== T.INDEX) return { type: r.type, data: r.data };
      const d = Uint8Array.from(r.data);
      if (u32(d, 12)) w32(d, 12, u32(d, 12) + delta);
      for (let o = 16; o + 4 <= d.length; o += 4) w32(d, o, u32(d, o) + delta);
      return { type: r.type, data: d };
    });
    const bytes = concat(recs.map((r) => rec(r.type, r.data)));
    starts.push(next);
    sheetBytes.push(bytes);
    next += bytes.length;
  }

  // BOUNDSHEET ofsetleri
  let bsI = 0;
  for (const r of gRecs) {
    if (r.type === T.BOUNDSHEET) {
      const d = Uint8Array.from(r.data);
      w32(d, 0, starts[bsI++]);
      r.data = d;
    }
  }

  const out = concat([concat(gRecs.map((r) => rec(r.type, r.data))), ...sheetBytes]);
  // Kabı yeniden yaz: diğer akışlar (özet bilgileri vb.) aynen, Workbook yeni haliyle
  const entries = [];
  cfb.FileIndex.forEach((f, i) => {
    if (f.type !== 2 || f.name === '\u0001Sh33tJ5') return;
    const p = cfb.FullPaths[i].split('/').slice(1).join('/');
    entries.push({ path: p, content: f === entry ? out : Uint8Array.from(f.content || []).slice(0, f.size) });
  });
  let clsid = EXCEL_CLSID;
  const c = cfb.FileIndex[0] && cfb.FileIndex[0].clsid;
  if (typeof c === 'string' && /^[0-9a-f]{32}$/i.test(c) && !/^0+$/.test(c)) {
    clsid = c.match(/../g).map((h) => parseInt(h, 16));
  }
  return writeCFB(entries, clsid);
}
