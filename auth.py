import hashlib
import hmac

# Varsayılan yönetici hesabı; sunumdan önce README içindeki yönergeyle değiştirilebilir.
KULLANICI_ADI = "admin"
SIFRE_SHA256 = "e60e5a2a7c8c774545f8c0e2c8e662750f7384a24ca1fc49fb2eab66ae97a303"

def giris_dogrula(kullanici_adi, sifre):
    girilen_hash = hashlib.sha256(sifre.encode("utf-8")).hexdigest()
    return kullanici_adi.strip() == KULLANICI_ADI and hmac.compare_digest(girilen_hash, SIFRE_SHA256)
