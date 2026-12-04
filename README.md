# Toplu Sertifika Hazırlama – Web Sürümü

Python/Windows uygulamasının (v0.9.2) tarayıcıda çalışan karşılığıdır. Sunucu yoktur:
Excel listesi, PDF şablonları ve öğrenci bilgileri **yalnızca kullanıcının kendi tarayıcısında** işlenir, hiçbir yere gönderilmez.

## Özellikler
- Excel (.xlsx) veya CSV ile öğrenci listesi (sütunlar: İSİM, SOYİSİM, OKUL, SEVİYE, isteğe bağlı Okul Müdürü)
- Okul bazında müdür adını düzenleme
- PDF şablonu üzerinde öğrenci ve müdür adı konumunu tıklayarak / sürükleyerek belirleme, ızgara, canlı yazı önizlemesi
- Yazı tipi: hazır Türkçe destekli paket, **bilgisayarınızdaki yazı tipleri** (Chrome/Edge: Arial, Times New Roman, Calibri… listeden seçilir) veya kendi .ttf dosyanız; punto ve renk
- Seviye – şablon eşleştirme (`10`, `10.`, `10. sınıf` aynı seviye sayılır)
- Test sertifikası (seçili öğrenci ile, sayfada önizlemeli)
- Toplu üretim: okul klasörleri içinde birleşik PDF'ler, tek ZIP olarak indirilir
- Yedek alma / yedekten yükleme (ayarlar + şablonlar + yazı tipleri)

## GitHub Pages ile yayınlama
1. GitHub'da yeni bir depo (repository) oluşturun.
2. Bu klasörün **içindeki** dosyaları (index.html, js/, css/, vendor/, fonts/ …) depoya yükleyin.
3. Depoda **Settings → Pages → Build and deployment**: Source = *Deploy from a branch*, Branch = `main`, klasör = `/ (root)` → Save.
4. Birkaç dakika sonra `https://KULLANICI-ADINIZ.github.io/DEPO-ADI/` adresinde yayında olur. Bu adresi paylaşın.

> Not: Ücretsiz GitHub hesaplarında Pages için depo herkese açık (public) olmalıdır; adresi bilen herkes uygulamayı açabilir.
> Depoda öğrenci verisi bulunmaz; veriler her kullanıcının kendi tarayıcısında kalır.

## Yerelde çalıştırma
Dosyaya çift tıklayarak açmak çalışmaz (tarayıcılar bunu engeller). Klasörde şunu çalıştırın:

    python -m http.server 8000

ve tarayıcıda `http://localhost:8000` adresini açın.

## Yazı tipi motoru (fontkit)
PDF'e özel yazı tipi gömmek için `fontkit` kütüphanesi gerekir. İlk kullanımda otomatik olarak jsDelivr CDN'inden yüklenir.
İnternetsiz kullanım için `fontkit.umd.min.js` dosyasını (npm paketi `@pdf-lib/fontkit@1.1.1`, `dist/` klasörü) `vendor/` klasörüne koyun; uygulama önce oradakini kullanır.

## Yazı tipleri hakkında
- Yalnızca TrueType (.ttf) tabanlı yazı tipleri PDF'e güvenle gömülür. CFF tabanlı .otf ve .ttc koleksiyonları reddedilir.
- Yazı tipi PDF'e tam olarak gömülür (alt küme değil); bu yüzden PDF dosyaları yazı tipi boyutu kadar büyür, ama metin her görüntüleyicide doğru görünür.
- Bilgisayardaki yazı tiplerini listeleme özelliği yalnızca Chrome ve Edge'de vardır ve izin ister. Seçilen yazı tipleri yalnızca o tarayıcıda saklanır.

## Sınırlamalar
- Eski `.xls` biçimi desteklenmez; Excel'de "Farklı Kaydet → .xlsx" yapın.
- Ayarlar tarayıcıya özeldir (başka bilgisayara taşımak için Yedek Al / Yedekten Yükle).
- Her şablonun yalnızca ilk sayfası kullanılır.
