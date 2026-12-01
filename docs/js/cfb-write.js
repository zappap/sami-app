// Basit bir Compound File (OLE2, .xls kabı) yazıcısı, sürüm 3 / 512 baytlık sektör.
// Yalnızca verilen akışları yazar (cfb.js'in eklediği "Sh33tJ5" gibi ekstra akış yok).
// entries: [{ path: 'Workbook' | 'Klasör/Akış', content: Uint8Array }]

const SECT = 512, MINI = 64, CUTOFF = 4096;
const FREESECT = 0xffffffff, ENDOFCHAIN = 0xfffffffe, FATSECT = 0xfffffffd, NOSTREAM = 0xffffffff;
// Excel çalışma kitabı CLSID'si: 00020820-0000-0000-C000-000000000046
const EXCEL_CLSID = [0x20, 0x08, 0x02, 0x00, 0, 0, 0, 0, 0xc0, 0, 0, 0, 0, 0, 0, 0x46];

const w16 = (b, o, v) => { b[o] = v & 0xff; b[o + 1] = (v >>> 8) & 0xff; };
const w32 = (b, o, v) => { b[o] = v & 0xff; b[o + 1] = (v >>> 8) & 0xff; b[o + 2] = (v >>> 16) & 0xff; b[o + 3] = (v >>> 24) & 0xff; };

// Dizin ağacı sıralaması: önce isim uzunluğu, sonra büyük harfe çevrilmiş karşılaştırma
function cmpName(a, b) {
  if (a.length !== b.length) return a.length - b.length;
  const A = a.toUpperCase(), B = b.toUpperCase();
  return A < B ? -1 : A > B ? 1 : 0;
}

export function writeCFB(entries, rootClsid = EXCEL_CLSID) {
  // --- dizin düğümlerini kur ---
  const root = { name: 'Root Entry', type: 5, children: [], content: null };
  const nodes = [root];
  for (const e of entries) {
    const parts = e.path.split('/').filter(Boolean);
    let dir = root;
    for (let i = 0; i < parts.length; i++) {
      const last = i === parts.length - 1;
      let n = dir.children.find((c) => c.name === parts[i]);
      if (!n) {
        n = { name: parts[i], type: last ? 2 : 1, children: [], content: last ? e.content : null };
        dir.children.push(n); nodes.push(n);
      }
      dir = n;
    }
  }
  nodes.forEach((n, i) => { n.id = i; n.left = n.right = n.child = NOSTREAM; n.color = 1; });

  // Her klasörün çocuklarından dengeli ikili ağaç (kırmızı-siyah kurallarına uygun renklerle)
  const buildTree = (list) => {
    const sorted = [...list].sort((a, b) => cmpName(a.name, b.name));
    const placed = [];
    const rec = (lo, hi, depth) => {
      if (lo > hi) return NOSTREAM;
      const mid = (lo + hi) >> 1;
      const n = sorted[mid];
      n.depth = depth; placed.push(n);
      n.left = rec(lo, mid - 1, depth + 1);
      n.right = rec(mid + 1, hi, depth + 1);
      return n.id;
    };
    const top = rec(0, sorted.length - 1, 0);
    const maxD = Math.max(0, ...placed.map((n) => n.depth));
    const full = sorted.length === 2 ** (maxD + 1) - 1;
    for (const n of placed) n.color = !full && n.depth === maxD ? 0 : 1;
    return top;
  };
  for (const n of nodes) if (n.type !== 2) n.child = buildTree(n.children);

  // --- veri yerleşimi ---
  const streams = nodes.filter((n) => n.type === 2);
  const big = streams.filter((n) => n.content.length >= CUTOFF);
  const small = streams.filter((n) => n.content.length < CUTOFF);

  // Mini akış
  let miniSectors = 0;
  for (const n of small) { n.start = n.content.length ? miniSectors : ENDOFCHAIN; miniSectors += Math.ceil(n.content.length / MINI); }
  const miniStreamSize = miniSectors * MINI;
  const miniFat = new Array(miniSectors).fill(FREESECT);
  for (const n of small) {
    const cnt = Math.ceil(n.content.length / MINI);
    for (let i = 0; i < cnt; i++) miniFat[n.start + i] = i === cnt - 1 ? ENDOFCHAIN : n.start + i + 1;
  }

  const sectorsFor = (bytes) => Math.ceil(bytes / SECT);
  const bigSectors = big.reduce((s, n) => s + sectorsFor(n.content.length), 0);
  const miniStreamSectors = sectorsFor(miniStreamSize);
  const miniFatSectors = sectorsFor(miniFat.length * 4);
  const dirSectors = sectorsFor(nodes.length * 128);
  const dataSectors = bigSectors + miniStreamSectors + miniFatSectors + dirSectors;
  let fatSectors = 1;
  while (fatSectors * (SECT / 4) < dataSectors + fatSectors) fatSectors++;
  if (fatSectors > 109) throw new Error('Dosya çok büyük');

  const total = dataSectors + fatSectors;
  const fat = new Array(fatSectors * (SECT / 4)).fill(FREESECT);
  let next = 0;
  const chain = (count) => {
    if (!count) return ENDOFCHAIN;
    const start = next;
    for (let i = 0; i < count; i++) fat[next + i] = i === count - 1 ? ENDOFCHAIN : next + i + 1;
    next += count;
    return start;
  };
  for (const n of big) n.start = chain(sectorsFor(n.content.length));
  root.start = chain(miniStreamSectors);
  const miniFatStart = chain(miniFatSectors);
  // Excel'in sırası: FAT sektörleri, ardından dizin
  const fatStart = next;
  for (let i = 0; i < fatSectors; i++) fat[fatStart + i] = FATSECT;
  next += fatSectors;
  const dirStart = chain(dirSectors);

  // --- yaz ---
  const out = new Uint8Array(SECT + total * SECT);
  const sectorOff = (s) => SECT + s * SECT;

  // başlık
  out.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 0);
  w16(out, 24, 0x003e); w16(out, 26, 0x0003); w16(out, 28, 0xfffe);
  w16(out, 30, 9); w16(out, 32, 6);
  w32(out, 44, fatSectors); w32(out, 48, dirStart); w32(out, 52, 0);
  w32(out, 56, CUTOFF);
  w32(out, 60, miniFatSectors ? miniFatStart : ENDOFCHAIN); w32(out, 64, miniFatSectors);
  w32(out, 68, ENDOFCHAIN); w32(out, 72, 0);
  for (let i = 0; i < 109; i++) w32(out, 76 + i * 4, i < fatSectors ? fatStart + i : FREESECT);

  for (const n of big) out.set(n.content, sectorOff(n.start));
  if (miniStreamSectors) {
    const base = sectorOff(root.start);
    for (const n of small) if (n.content.length) out.set(n.content, base + n.start * MINI);
  }
  if (miniFatSectors) {
    const base = sectorOff(miniFatStart);
    for (let i = 0; i < miniFatSectors * (SECT / 4); i++) w32(out, base + i * 4, i < miniFat.length ? miniFat[i] : FREESECT);
  }
  // dizin
  const dbase = sectorOff(dirStart);
  for (let i = 0; i < dirSectors * (SECT / 128); i++) {
    const o = dbase + i * 128;
    const n = nodes[i];
    if (!n) { w32(out, o + 68, NOSTREAM); w32(out, o + 72, NOSTREAM); w32(out, o + 76, NOSTREAM); continue; }
    for (let k = 0; k < n.name.length; k++) w16(out, o + k * 2, n.name.charCodeAt(k));
    w16(out, o + 64, (n.name.length + 1) * 2);
    out[o + 66] = n.type; out[o + 67] = n.color;
    w32(out, o + 68, n.left); w32(out, o + 72, n.right); w32(out, o + 76, n.child);
    if (n === root) out.set(rootClsid, o + 80);
    const size = n === root ? miniStreamSize : n.type === 2 ? n.content.length : 0;
    const start = n === root ? (miniStreamSectors ? root.start : ENDOFCHAIN) : n.type === 2 ? (size ? n.start : ENDOFCHAIN) : 0;
    w32(out, o + 116, start); w32(out, o + 120, size); w32(out, o + 124, 0);
  }
  // FAT
  for (let i = 0; i < fat.length; i++) w32(out, sectorOff(fatStart) + i * 4, fat[i]);
  return out;
}

export { EXCEL_CLSID };
