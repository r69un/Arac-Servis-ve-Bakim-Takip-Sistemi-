# RAYAN AUTO SERVICE

**Araç Servis ve Bakım Takip Sistemi** — Python, PyQt5, Qt Designer ve MongoDB ile geliştirilmiş masaüstü uygulaması.

## Özellikler

- Güvenli giriş ekranı ve yazılan şifreyi gösterme/gizleme seçeneği
- Genel bakış ekranında müşteri, araç, servis ve gelir özetleri
- Yaklaşan bakım uyarıları ve son servis kayıtları
- Müşteri, araç ve servis/bakım kayıtları için ekleme, listeleme, güncelleme ve silme
- Plaka, müşteri ve servis bilgilerine göre arama
- MongoDB üzerinde kalıcı veri saklama
- Excel dosyasından müşteri aktarımı ve listelerin Excel'e aktarılması
- Tabloları yazdırma
- Tarih aralığına göre raporlama ve aylık gelir grafiği

## Gereksinimler

- Python 3.x
- MongoDB Community Server
- `requirements.txt` içindeki Python paketleri

## Kurulum

1. Proje klasörünü PyCharm veya Visual Studio Code ile açın.
2. Proje için bir sanal ortam oluşturun.
3. Terminalde aşağıdaki komutu çalıştırın:

```bash
python -m pip install -r requirements.txt
```

4. MongoDB Community Server hizmetinin çalıştığını doğrulayın. Varsayılan bağlantı adresi `mongodb://localhost:27017/` şeklindedir.
5. `main.py` dosyasını çalıştırın.

## Deneme girişi

- Kullanıcı adı: `admin`
- Şifre: `Rayan2026!`

Bu bilgiler yalnızca ders projesi ve yerel deneme içindir. Gerçek kullanım öncesinde değiştirilmelidir.

## Proje klasör yapısı

```text
RAYAN_AUTO_SERVICE/
├── assets/
│   ├── rayan_brand.png
│   ├── rayan_mark.png
│   └── workshop_banner.png
├── classes/
│   ├── __init__.py
│   └── models.py
├── data_exports/
│   └── musteri_aktarim_sablonu.xlsx
├── auth.py
├── database.py
├── excel_tools.py
├── login.ui
├── main.py
├── main.ui
├── print_tools.py
├── requirements.txt
└── style.qss
```

## Ekranlar

1. Güvenli Giriş
2. Genel Bakış
3. Müşteri Yönetimi
4. Araç Yönetimi
5. Servis ve Bakım
6. Raporlama ve İstatistik

## Notlar

- Arayüz metinleri Türkçedir.
- `main.ui` ve `login.ui` Qt Designer dosyalarıdır.
- Renkler, aralıklar, kartlar ve tablo stilleri `style.qss` dosyasından yönetilir.
- Görseller `assets/` klasöründe tutulur.
- Uygulama açılmadan önce MongoDB hizmeti çalışır durumda olmalıdır.
