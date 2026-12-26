import hashlib
import hmac
import os

# Varsayılan yönetici hesabı; sunumdan önce değiştirilebilir.
KULLANICI_ADI = os.getenv("RAYAN_ADMIN_USER", "rayan")
SIFRE_SHA256 = os.getenv(
    "RAYAN_ADMIN_SHA256",
    "5994471abb01112afcc18159f6cc74b4f511b99806da59b3caf5a9c173cacfc5"
    ,
)


def sifre_hashle(sifre: str) -> str:
    return hashlib.sha256(sifre.encode("utf-8")).hexdigest()


def giris_dogrula(kullanici_adi: str, sifre: str) -> bool:
    if not isinstance(kullanici_adi, str) or not isinstance(sifre, str):
        return False

    temiz_kullanici = kullanici_adi.strip()
    if not temiz_kullanici or not sifre:
        return False

    kullanici_eslesiyor = hmac.compare_digest(
        temiz_kullanici.encode("utf-8"),
        KULLANICI_ADI.encode("utf-8"),
    )
    girilen_hash = sifre_hashle(sifre)
    sifre_eslesiyor = hmac.compare_digest(
        girilen_hash.encode("utf-8"),
        SIFRE_SHA256.encode("utf-8"),
    )
    return kullanici_eslesiyor and sifre_eslesiyor