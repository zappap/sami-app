# Sami Plaka Aktarım

Kantar listesi PDF'lerini YGMS **Araç Giriş/Çıkış Aktarım Şablonu**'na (.xls) aktaran web sayfası.
Her şey tarayıcıda çalışır: sunucu yok, PDF'ler bilgisayardan dışarı çıkmaz.

## Kullanım
1. Çıkış / Giriş seç (Çıkış'ta Beyanname No yaz).
2. PDF'leri seç veya sürükle.
3. **Dönüştür ve İndir** → `Sami-YYYY-AA-GG-SS-DD-SS.xls` iner.

## Nasıl çalışıyor
- `docs/js/pdf-extract.js`: pdf.js ile tablodan **Araç Plaka** ve son sütundaki (İkinci Tartım) tarih/saati okur.
- `docs/js/xls-writer.js`: `docs/sablon.xls` dosyasını **yeniden üretmeden** içine hücre ekler (BIFF8).
  Şablondaki biçimler, sütun genişlikleri, not vb. aynen kalır. Hücreler, eski Excel/xlwings programının
  yazdığı gibi kodlanır: metinler sütunun "@" (Metin) biçimiyle, Belge Türü `3` sayı olarak.
- `docs/js/cfb-write.js`: .xls kabını (OLE2) yazar.
- `docs/vendor/`: pdf.js 4.10.38 (eski tarayıcılar için "legacy" sürüm) ve cfb.js 1.2.2 (yalnızca okuma için).

### Şablon (`docs/sablon.xls`)
Mavi sistemi, mavi.web.tr'deki ham şablonun üzerine yazılan dosyayı reddetti; Excel'in **kaydettiği** dosyayı kabul ediyor.
Bu yüzden `docs/sablon.xls`, Excel'le kaydedilmiş ve kabul edilmiş bir çıktıdan veri satırları silinerek üretildi
(`tools/make-base.mjs`). Bu şablonla üretilen dosya, eski exe'nin ürettiği dosyayla bayt bayt aynıdır
(yalnızca özet bilgisi akışları ve birkaç ROW kaydındaki önemsiz bir alan farklı).

Mavi şablonu değiştirirse: yeni şablonu Excel'de açıp bir satır veri girip `.xls` (Excel 97-2003) olarak kaydedin, sonra
```bash
node tools/make-base.mjs excel-ile-kaydedilen.xls yeni-mavi-sablon.xls docs/sablon.xls
```

## Yayınlama (GitHub Pages)
Settings → Pages → Source: *Deploy from a branch* → Branch: `main`, klasör: `/docs`.

## Node ile test
```bash
cd tools && npm install
node cli.mjs cikis 26351900IM00043166 cikti.xls kantar.pdf
```
