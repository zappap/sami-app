// PDF satırlarını şablondaki sütun düzenine çevirir (eski programdaki DataFrame ile aynı).
// Sütunlar: YÖN | BELGE TÜRÜ | BELGE NO | PLAKA | DORSE 1 | DORSE 2 | TARİH | SAAT
export function toSheetRows(pdfRows, { cikis, belgeNo }) {
  const yon = cikis ? 'Ç' : 'G';
  const belgeTur = cikis ? 3 : '';
  const no = cikis ? (belgeNo || '').trim() : '';
  return pdfRows.map((r) => [yon, belgeTur, no, r.plaka, '', '', r.tarih, r.saat]);
}

export function outputFileName(d = new Date()) {
  const p = (n) => String(n).padStart(2, '0');
  return `Sami-${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}-${p(d.getHours())}-${p(d.getMinutes())}-${p(d.getSeconds())}.xls`;
}
