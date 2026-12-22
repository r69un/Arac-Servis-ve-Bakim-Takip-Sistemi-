from datetime import datetime


# Müşteri bilgilerini temsil eden sınıf.
class Musteri:
    def __init__(self, ad_soyad, telefon, eposta="", adres=""):
        self.ad_soyad = ad_soyad.strip()
        self.telefon = telefon.strip()
        self.eposta = eposta.strip()
        self.adres = adres.strip()

    def to_document(self):
        return {
            "ad_soyad": self.ad_soyad,
            "telefon": self.telefon,
            "eposta": self.eposta,
            "adres": self.adres,
            "olusturma_tarihi": datetime.now(),
        }


# Araç bilgilerini ve araç sahibini temsil eden sınıf.
class Arac:
    def __init__(self, musteri_id, plaka, marka, model, yil, sasi_no=""):
        self.musteri_id = str(musteri_id)
        self.plaka = plaka.strip().upper()
        self.marka = marka.strip()
        self.model = model.strip()
        self.yil = int(yil)
        self.sasi_no = sasi_no.strip()

    def to_document(self, musteri_adi):
        return {
            "musteri_id": self.musteri_id,
            "musteri_adi": musteri_adi,
            "plaka": self.plaka,
            "marka": self.marka,
            "model": self.model,
            "yil": self.yil,
            "sasi_no": self.sasi_no,
        }


# Servis ve bakım işlemine ait ücretleri ve tarihleri temsil eden sınıf.
class BakimIslemi:
    def __init__(self, arac_id, tarih, islem_detayi, degisen_parca, parca_ucreti, iscilik_ucreti, sonraki_bakim, durum):
        self.arac_id = str(arac_id)
        self.tarih = tarih
        self.islem_detayi = islem_detayi.strip()
        self.degisen_parca = degisen_parca.strip()
        self.parca_ucreti = float(parca_ucreti)
        self.iscilik_ucreti = float(iscilik_ucreti)
        self.toplam_ucret = self.parca_ucreti + self.iscilik_ucreti
        self.sonraki_bakim = sonraki_bakim
        self.durum = durum

    def to_document(self, arac_bilgisi):
        return {
            "arac_id": self.arac_id,
            "plaka": arac_bilgisi.get("plaka", ""),
            "arac_bilgisi": arac_bilgisi.get("arac_bilgisi", ""),
            "musteri_adi": arac_bilgisi.get("musteri_adi", ""),
            "tarih": self.tarih,
            "islem_detayi": self.islem_detayi,
            "degisen_parca": self.degisen_parca,
            "parca_ucreti": self.parca_ucreti,
            "iscilik_ucreti": self.iscilik_ucreti,
            "toplam_ucret": self.toplam_ucret,
            "sonraki_bakim": self.sonraki_bakim,
            "durum": self.durum,
            "olusturma_tarihi": datetime.now(),
        }
