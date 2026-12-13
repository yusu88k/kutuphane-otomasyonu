# Kütüphane Otomasyonu

Bahçeşehir <b><i>Borsa İstanbul Mesleki ve Teknik Anadolu Lisesi</i></b> için geliştirilmiş, barkod okuyucu destekli okul kütüphanesi yönetim sistemi.

**Platform:** Windows masaüstü, WPF (.NET Framework 4.7.2), Material Design arayüz
**Veritabanı:** SQLite (kurulumsuz) veya MySQL (XAMPP)

## Özellikler

- **Ana sayfa:** toplam kitap, üye, aktif ödünç ve geciken sayıları; en çok okunan kitaplar ve en aktif üyeler
- **Ödünç işlemleri:** barkod okuyucu ya da okul numarasıyla ödünç verme ve teslim alma, otomatik stok kontrolü
- **Geciken takibi:** teslim tarihi geçen kitaplar gecikme gün sayısıyla, renk kodlu
- **Kitap bilgisi otomatik çekme:** ISBN ile Open Library ve kitapçı sitelerinden kitap adı, yazar ve yayınevi
- **Excel'den toplu aktarım** (ExcelDataReader)
- **Yönetici modu:** şifreli giriş, sistem günlüğü, otomatik yedekleme

## Derleme

Visual Studio ile `KÜTÜPHANE WPF.slnx` dosyasını açın, NuGet paketlerini geri yükleyin ve çalıştırın. Varsayılan yönetici şifresi `admin`, ilk girişte Ayarlar'dan değiştirin.

### Geliştirenler

- [Yusuf Ziya Ayabakan](https://github.com/yusu88k): Yazılım geliştirme & Developer
- [Görkem Özer](https://github.com/gorke345): Tasarım & Maker

### Lisans

© Yusuf Ziya Ayabakan, tüm hakları saklıdır. Üretken yapay zeka araçları desteğiyle geliştirildi.
