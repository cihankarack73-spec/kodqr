# Kod QR

Excel, ODS, PDF, CSV, metin ve görsellerdeki kodlardan toplu QR etiketi üretir. Baştaki sıfırlar ve kod sırası korunur. A4 PDF, QR görselli Excel ve yazdırma çıktısı oluşturur.

## Mail tablosunu yapıştırma

Kod yaz / yapıştır sekmesindeki büyük alana, maildeki tabloyu BARKOD başlığıyla birlikte yapıştırın. HTML tablo varsa BARKOD sütunu doğrudan okunur. Outlook'un düz metne çevirdiği TF / 12 haneli sıra / 10 veya başında 0 bulunan 11 haneli barkod satırları da ayıklanır. Seri ve sıra numaraları QR listesine eklenmez. Tek kod alanına yapıştırılan çok satırlı bir tablo da listeye aktarılır.

Başta 0 ekleme seçeneği açıkken barkodlar bir kez 0 ile tamamlanır. Sonuçtaki barkodları satır satır almak için Barkodları kopyala düğmesini kullanın. Eksik bir tablo satırı varsa barkodları tahmin etmek yerine hata gösterilir. Sıradan kod listeleri aynı biçimde çalışmaya devam eder.

Uygulama statik HTML, CSS ve JavaScript dosyalarıyla çalışır. Sunucu, veritabanı, API anahtarı, Lovable hesabı veya derleme adımı gerektirmez. Gerekli açık kaynak kütüphaneler ve lisansları `vendor/` klasöründedir. Yüklenen dosyalar tarayıcıda işlenir.

## Yerel kullanım

Bu klasörde `python3 -m http.server 8080` çalıştırıp `http://localhost:8080` adresini açın. JavaScript modülleri ve PDF araçları için HTML dosyasını doğrudan çift tıklamak yerine HTTP sunucusu kullanın.

## Yayınlama

Klasörü herhangi bir statik web sunucusunda yayınlayabilirsiniz. GitHub Pages kullanırken yayın kaynağı olarak bu dosyaların bulunduğu dalın kök klasörünü seçin. Vercel kullanırken framework olarak Other, çıktı klasörü olarak `.` kullanın; derleme komutu gerekmez.

İlk açılışta dosyaların web sunucusundan yüklenmesi gerekir. Uygulama çevrimdışı kurulum veya kalıcı kayıt vaat etmez.

