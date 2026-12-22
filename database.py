import re
from datetime import datetime, timedelta
from bson import ObjectId
from pymongo import MongoClient, ASCENDING, DESCENDING
from pymongo.errors import DuplicateKeyError, PyMongoError


# MongoDB bağlantısını ve proje koleksiyonlarını yönetir.
class VeritabaniYoneticisi:
    def __init__(self, baglanti_adresi="mongodb://localhost:27017/"):
        self.client = MongoClient(baglanti_adresi, serverSelectionTimeoutMS=3000)
        self.client.admin.command("ping")
        self.db = self.client["rayan_auto_service"]
        self.musteriler = self.db["musteriler"]
        self.araclar = self.db["araclar"]
        self.bakim_kayitlari = self.db["bakim_kayitlari"]
        self.musteriler.create_index([("telefon", ASCENDING)], unique=True)
        self.araclar.create_index([("plaka", ASCENDING)], unique=True)
        self.bakim_kayitlari.create_index([("arac_id", ASCENDING)])
        self.bakim_kayitlari.create_index([("sonraki_bakim", ASCENDING)])

    @staticmethod
    def kimlik(kimlik):
        return ObjectId(str(kimlik)) if not isinstance(kimlik, ObjectId) else kimlik

    @staticmethod
    def _arama_deseni(metin, alanlar):
        metin = (metin or "").strip()
        if not metin:
            return {}
        desen = re.escape(metin)
        return {"$or": [{alan: {"$regex": desen, "$options": "i"}} for alan in alanlar]}

    # Müşteri kayıtlarında ekleme, listeleme, güncelleme ve silme işlemlerini yapar.
    def musteri_listele(self, arama=""):
        sorgu = self._arama_deseni(arama, ["ad_soyad", "telefon", "eposta"])
        return list(self.musteriler.find(sorgu).sort("ad_soyad", ASCENDING))

    def musteri_ekle(self, belge):
        return self.musteriler.insert_one(belge).inserted_id

    def musteri_guncelle(self, kimlik, belge):
        belge.pop("olusturma_tarihi", None)
        self.musteriler.update_one({"_id": self.kimlik(kimlik)}, {"$set": belge})

    def musteri_sil(self, kimlik):
        musteri_id = str(kimlik)
        if self.araclar.count_documents({"musteri_id": musteri_id}) > 0:
            raise ValueError("Bu müşteriye bağlı araçlar var. Önce araç kayıtlarını siliniz.")
        self.musteriler.delete_one({"_id": self.kimlik(kimlik)})

    def excel_musteri_aktar(self, kayitlar):
        eklenen = 0
        atlanan = 0
        for kayit in kayitlar:
            try:
                sonuc = self.musteriler.update_one(
                    {"telefon": kayit["telefon"]},
                    {"$setOnInsert": kayit},
                    upsert=True,
                )
                if sonuc.upserted_id is not None:
                    eklenen += 1
                else:
                    atlanan += 1
            except DuplicateKeyError:
                atlanan += 1
        return eklenen, atlanan

    # Araç kayıtlarını müşteri bilgisiyle birlikte yönetir.
    def arac_listele(self, arama=""):
        sorgu = self._arama_deseni(arama, ["plaka", "marka", "model", "musteri_adi"])
        return list(self.araclar.find(sorgu).sort("plaka", ASCENDING))

    def arac_ekle(self, belge):
        return self.araclar.insert_one(belge).inserted_id

    def arac_guncelle(self, kimlik, belge):
        self.araclar.update_one({"_id": self.kimlik(kimlik)}, {"$set": belge})

    def arac_sil(self, kimlik):
        arac_id = str(kimlik)
        if self.bakim_kayitlari.count_documents({"arac_id": arac_id}) > 0:
            raise ValueError("Bu araca ait servis geçmişi var. Geçmiş kayıtları korumak için araç silinemez.")
        self.araclar.delete_one({"_id": self.kimlik(kimlik)})

    def arac_bul(self, kimlik):
        return self.araclar.find_one({"_id": self.kimlik(kimlik)})

    # Servis ve bakım kayıtlarının CRUD işlemlerini yönetir.
    def bakim_listele(self, arama="", baslangic=None, bitis=None, durum=None):
        sorgu = {}
        if arama.strip():
            sorgu.update(self._arama_deseni(arama, ["plaka", "musteri_adi", "islem_detayi", "degisen_parca", "durum"]))
        if baslangic or bitis:
            sorgu["tarih"] = {}
            if baslangic:
                sorgu["tarih"]["$gte"] = baslangic
            if bitis:
                sorgu["tarih"]["$lte"] = bitis
        if durum and durum != "Tümü":
            sorgu["durum"] = durum
        return list(self.bakim_kayitlari.find(sorgu).sort("tarih", DESCENDING))

    def bakim_ekle(self, belge):
        return self.bakim_kayitlari.insert_one(belge).inserted_id

    def bakim_guncelle(self, kimlik, belge):
        belge.pop("olusturma_tarihi", None)
        self.bakim_kayitlari.update_one({"_id": self.kimlik(kimlik)}, {"$set": belge})

    def bakim_sil(self, kimlik):
        self.bakim_kayitlari.delete_one({"_id": self.kimlik(kimlik)})

    # Ana sayfa için sayaçları ve yaklaşan bakım kayıtlarını getirir.
    def istatistikler(self):
        simdi = datetime.now()
        ay_baslangici = datetime(simdi.year, simdi.month, 1)
        musteriler = self.musteriler.count_documents({})
        araclar = self.araclar.count_documents({})
        bakimlar = self.bakim_kayitlari.count_documents({})
        aylik = list(self.bakim_kayitlari.find({"tarih": {"$gte": ay_baslangici}}))
        aylik_gelir = sum(float(k.get("toplam_ucret", 0) or 0) for k in aylik)
        return musteriler, araclar, bakimlar, aylik_gelir

    def yaklasan_bakimlar(self, gun=45):
        bugun = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
        son_tarih = bugun + timedelta(days=gun)
        return list(self.bakim_kayitlari.find({"sonraki_bakim": {"$gte": bugun, "$lte": son_tarih}}).sort("sonraki_bakim", ASCENDING))

    def son_bakimlar(self, limit=8):
        return list(self.bakim_kayitlari.find({}).sort("tarih", DESCENDING).limit(limit))

    def kapat(self):
        self.client.close()
