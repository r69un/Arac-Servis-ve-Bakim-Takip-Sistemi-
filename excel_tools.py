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
