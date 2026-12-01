// Kantar listesi PDF'inden tabloyu çıkarır (pdfplumber.extract_table() yerine).
// Başlık satırındaki her sütun adının yatay ortası bulunur; her metin parçası
// ortası en yakın sütuna atanır. Aynı yükseklikteki parçalar bir satırı oluşturur.

const norm = (s) => s.toLocaleLowerCase('tr').replace(/\s+/g, ' ').trim();

function groupLines(items, tol = 2) {
  const lines = [];
  for (const it of items) {
    let line = lines.find((l) => Math.abs(l.y - it.y) <= tol);
    if (!line) { line = { y: it.y, items: [] }; lines.push(line); }
    line.items.push(it);
  }
  lines.sort((a, b) => b.y - a.y); // yukarıdan aşağıya
  for (const l of lines) l.items.sort((a, b) => a.x - b.x);
  return lines;
}

/** Bir sayfanın metin parçalarından {headers, rows} çıkarır. */
export function extractTableFromItems(rawItems) {
  const items = rawItems
    .filter((it) => it.str && it.str.trim())
    .map((it) => ({ str: it.str.trim(), x: it.transform[4], y: it.transform[5], w: it.width }));
  const lines = groupLines(items);

  const headerLine = lines.find((l) => l.items.some((it) => norm(it.str) === 'araç plaka'));
  if (!headerLine) return null;
  const headers = headerLine.items.map((it) => ({ name: it.str, center: it.x + it.w / 2 }));

  const rows = [];
  for (const l of lines) {
    if (l.y >= headerLine.y) continue;
    const cells = headers.map(() => []);
    for (const it of l.items) {
      const c = it.x + it.w / 2;
      let best = 0;
      for (let h = 1; h < headers.length; h++) {
        if (Math.abs(headers[h].center - c) < Math.abs(headers[best].center - c)) best = h;
      }
      cells[best].push(it.str);
    }
    rows.push(cells.map((c) => c.join(' ')));
  }
  return { headers: headers.map((h) => h.name), rows };
}

/**
 * PDF'teki tüm sayfalardan plaka + ikinci tartım tarih/saatini okur.
 * @returns {Promise<Array<{plaka:string, tarih:string, saat:string}>>}
 */
export async function extractRows(pdfjs, data) {
  const doc = await pdfjs.getDocument({ data, isEvalSupported: false }).promise;
  const out = [];
  for (let p = 1; p <= doc.numPages; p++) {
    const page = await doc.getPage(p);
    const tc = await page.getTextContent();
    const table = extractTableFromItems(tc.items);
    if (!table) continue;
    const iPlaka = table.headers.findIndex((h) => norm(h) === 'araç plaka');
    const iSira = table.headers.findIndex((h) => norm(h) === 'sıra');
    const iLast = table.headers.length - 1; // son sütun: İkinci Tartım Tarih
    for (const r of table.rows) {
      const plaka = r[iPlaka];
      if (!plaka) continue;
      if (iSira >= 0 && !/^\d+$/.test(r[iSira])) continue; // toplam/alt bilgi satırlarını atla
      const [tarihRaw = '', saat = ''] = r[iLast].split(/\s+/);
      const tarih = tarihRaw.includes('/') ? tarihRaw : tarihRaw.replace(/\./g, '/');
      out.push({ plaka, tarih, saat });
    }
  }
  await doc.destroy();
  return out;
}
