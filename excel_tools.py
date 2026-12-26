import pandas as pd


# Excel dosyasındaki müşteri bilgilerini kontrol ederek kayıt listesi oluşturur.
def excelden_musteri_oku(dosya_yolu):
    df = pd.read_excel(dosya_yolu, dtype=str, keep_default_na=False)
    zorunlu_sutunlar = ["Ad Soyad", "Telefon", "E-posta", "Adres"]
    eksik = [sutun for sutun in zorunlu_sutunlar if sutun not in df.columns]
    if eksik:
        raise ValueError("Eksik sütun: " + ", ".join(eksik))
    df = df[zorunlu_sutunlar].copy()
    if df.empty:
        raise ValueError("Excel dosyası boş.")
    for sutun in zorunlu_sutunlar:
        df[sutun] = df[sutun].str.strip()
    bos_satirlar = df[["Ad Soyad", "Telefon"]].eq("").any(axis=1)
    if bos_satirlar.any():
        satirlar = [str(i + 2) for i, bos in enumerate(bos_satirlar.tolist()) if bos]
        raise ValueError("Ad Soyad ve Telefon alanları boş olamaz. Satır: " + ", ".join(satirlar))
    return [
        {
            "ad_soyad": row["Ad Soyad"],
            "telefon": row["Telefon"],
            "eposta": row["E-posta"],
            "adres": row["Adres"],
        }
        for row in df.to_dict("records")
    ]

def _excel_oku_ve_dogrula(dosya_yolu, zorunlu_sutunlar, bos_kontrol_sutunlari, sheet_adi=None):
    okuma_param = {"dtype": str, "keep_default_na": False}
    if sheet_adi:
        df = pd.read_excel(dosya_yolu, sheet_name=sheet_adi, **okuma_param)
    else:
        df = pd.read_excel(dosya_yolu, **okuma_param)

    df.columns = [str(c).strip() for c in df.columns]

    eksik = [sutun for sutun in zorunlu_sutunlar if sutun not in df.columns]
    if eksik:
        raise ValueError("Eksik sütun: " + ", ".join(eksik))

    df = df[zorunlu_sutunlar].copy()
    if df.empty:
        raise ValueError("Excel dosyası boş.")

    for sutun in zorunlu_sutunlar:
        df[sutun] = df[sutun].str.strip()

    if bos_kontrol_sutunlari:
        bos_satirlar = df[bos_kontrol_sutunlari].eq("").any(axis=1)
        if bos_satirlar.any():
            satirlar = [str(i + 2) for i, bos in enumerate(bos_satirlar.tolist()) if bos]
            raise ValueError(
                f"{', '.join(bos_kontrol_sutunlari)} alanları boş olamaz. Satır: "
                + ", ".join(satirlar)
            )

    return df


def _parse_tutar(deger, alan_adi, satir_no):
    temiz = str(deger).strip().replace("₺", "").replace(" ", "")
    if temiz == "":
        return 0.0
    if "," in temiz and "." in temiz:
        temiz = temiz.replace(".", "").replace(",", ".")
    else:
        temiz = temiz.replace(",", ".")
    try:
        return float(temiz)
    except ValueError:
        raise ValueError(f"{alan_adi} sayısal olmalı. Satır: {satir_no}")


def excelden_arac_oku(dosya_yolu, sheet_adi="Araclar"):
    zorunlu_sutunlar = [
        "Araç Sahibi",
        "Plaka",
        "Marka",
        "Model",
        "Şasi Numarası",
        "Model Yılı",
    ]
    df = _excel_oku_ve_dogrula(
        dosya_yolu,
        zorunlu_sutunlar=zorunlu_sutunlar,
        bos_kontrol_sutunlari=["Araç Sahibi", "Plaka", "Marka", "Model"],
        sheet_adi=sheet_adi,
    )

    kayitlar = []
    for idx, row in enumerate(df.to_dict("records"), start=2):
        yil_str = row["Model Yılı"].strip()
        model_yili = int(yil_str) if yil_str.isdigit() else None
        kayitlar.append(
            {
                "arac_sahibi": row["Araç Sahibi"],
                "plaka": row["Plaka"].upper(),
                "marka": row["Marka"],
                "model": row["Model"],
                "sasi_numarasi": row["Şasi Numarası"].upper(),
                "model_yili": model_yili,
            }
        )
    return kayitlar


def excelden_bakim_oku(dosya_yolu, sheet_adi="Bakim Kayitlari"):
    df_raw = pd.read_excel(dosya_yolu, sheet_name=sheet_adi, dtype=str, keep_default_na=False)
    df_raw.columns = [str(c).strip() for c in df_raw.columns]

    arac_kolonu = "Araç" if "Araç" in df_raw.columns else "Plaka"
    zorunlu_sutunlar = [
        arac_kolonu,
        "İşlem Tarihi",
        "Sonraki Bakım Tarihi",
        "İşlem Açıklaması",
        "Değişen Parçalar",
        "Parça Ücreti",
        "İşçilik Ücreti",
        "Durum",
    ]
    eksik = [s for s in zorunlu_sutunlar if s not in df_raw.columns]
    if eksik:
        raise ValueError("Eksik sütun: " + ", ".join(eksik))

    df = df_raw[zorunlu_sutunlar].copy()
    if df.empty:
        raise ValueError("Excel dosyası boş.")

    for s in zorunlu_sutunlar:
        df[s] = df[s].str.strip()

    bos_satirlar = df[[arac_kolonu, "İşlem Tarihi", "İşlem Açıklaması"]].eq("").any(axis=1)
    if bos_satirlar.any():
        satirlar = [str(i + 2) for i, bos in enumerate(bos_satirlar.tolist()) if bos]
        raise ValueError("Araç/Plaka, İşlem Tarihi ve İşlem Açıklaması boş olamaz. Satır: " + ", ".join(satirlar))

    kayitlar = []
    for idx, row in enumerate(df.to_dict("records"), start=2):
        parca = _parse_tutar(row["Parça Ücreti"], "Parça Ücreti", idx)
        iscilik = _parse_tutar(row["İşçilik Ücreti"], "İşçilik Ücreti", idx)
        kayitlar.append(
            {
                "arac_veya_plaka": row[arac_kolonu].upper(),
                "islem_tarihi": row["İşlem Tarihi"],
                "sonraki_bakim_tarihi": row["Sonraki Bakım Tarihi"],
                "islem_aciklamasi": row["İşlem Açıklaması"],
                "degisen_parcalar": row["Değişen Parçalar"],
                "parca_ucreti": parca,
                "iscilik_ucreti": iscilik,
                "toplam_ucret": parca + iscilik,
                "durum": row["Durum"] or "Tamamlandı",
            }
        )
    return kayitlar
# Arayüzde görünen tabloyu Excel çalışma kitabına aktarır.
def tabloyu_excel_kaydet(tablo, dosya_yolu):
    basliklar = [tablo.horizontalHeaderItem(i).text() if tablo.horizontalHeaderItem(i) else "" for i in range(tablo.columnCount())]
    satirlar = []
    for satir in range(tablo.rowCount()):
        satir_verisi = []
        for sutun in range(tablo.columnCount()):
            oge = tablo.item(satir, sutun)
            satir_verisi.append(oge.text() if oge else "")
        satirlar.append(satir_verisi)
    pd.DataFrame(satirlar, columns=basliklar).to_excel(dosya_yolu, index=False)
