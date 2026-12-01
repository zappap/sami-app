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
- `docs/vendor/`: pdf.js 4.10.38 ve cfb.js 1.2.2 (yalnızca okuma için).

Şablon mavi.web.tr'den tarayıcıyla indirilemediği için (CORS/http) repoda tutulur. Mavi şablonu değiştirirse
`docs/sablon.xls` dosyasını güncellemek yeterli; ya da sayfadaki "Şablon ayarı" ile o seferlik yenisi seçilebilir.

## Yayınlama (GitHub Pages)
Settings → Pages → Source: *Deploy from a branch* → Branch: `main`, klasör: `/docs`.

## Node ile test
```bash
cd tools && npm install
node cli.mjs cikis 26351900IM00043166 cikti.xls kantar.pdf
```
