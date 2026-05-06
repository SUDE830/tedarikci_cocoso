import pandas as pd
import numpy as np
import requests
import re
from pathlib import Path
import matplotlib.pyplot as plt

# =====================================================
# DOSYA YOLLARI
# =====================================================

BASE_DIR = Path(__file__).parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "outputs"
OUTPUT_DIR.mkdir(exist_ok=True)

FORM_PATH = DATA_DIR / "form_verisi.xlsx"
FIYAT_PATH = DATA_DIR / "fiyat_verisi.xlsx"

OUTPUT_EXCEL = OUTPUT_DIR / "cocoso_sonuc.xlsx"
GRAFIK_K = OUTPUT_DIR / "cocoso_k_degerleri.png"
GRAFIK_SENARYO = OUTPUT_DIR / "senaryo_siralamalari.png"

# =====================================================
# TEMEL TANIMLAR
# =====================================================

TEDARIKCILER = {
    "ROSSI GÜÇ AKTARMA": "ROSSI",
    "GEA WESTFALIA": "GEA",
    "ERKAN ELEKTRİK": "ERKAN",
    "MERA İZMİR MOTOR": "MERA",
    "TUMER MAKİNE": "TUMER",
    "ADANA DÖKÜM": "ADANA",
}

KRITERLER = [
    "Maliyet",
    "Teslim Süresi",
    "Kalite",
    "Esneklik",
    "Güvenilirlik",
    "Finansal Koşullar",
    "Tedarik Riski",
]

MALIYET_KRITERLERI = ["Maliyet"]

# =====================================================
# YARDIMCI FONKSİYONLAR
# =====================================================

def temiz_sutun_adlari(df):
    df.columns = (
        df.columns.astype(str)
        .str.replace("\xa0", " ", regex=False)
        .str.replace("\n", " ", regex=False)
        .str.strip()
    )
    return df


def normalize_text(x):
    if pd.isna(x):
        return ""

    x = str(x).upper().strip()
    x = x.replace("İ", "I")
    x = x.replace("Ş", "S")
    x = x.replace("Ğ", "G")
    x = x.replace("Ü", "U")
    x = x.replace("Ö", "O")
    x = x.replace("Ç", "C")
    x = x.replace(".", "")
    x = x.replace(",", "")
    x = " ".join(x.split())
    return x


def sayiya_cevir(x):
    if pd.isna(x):
        return np.nan

    if isinstance(x, (int, float)):
        return float(x)

    x = str(x).strip()
    x = x.replace("(Çok iyi)", "")
    x = x.replace("(Çok kötü)", "")
    x = x.replace("Çok iyi", "")
    x = x.replace("Çok kötü", "")
    x = x.strip()

    if "," in x:
        x = x.replace(".", "")
        x = x.replace(",", ".")

    match = re.search(r"-?\d+(\.\d+)?", x)
    if match:
        return float(match.group(0))

    return np.nan


def sutun_bul(df, arananlar):
    for col in df.columns:
        col_norm = normalize_text(col)
        for aranan in arananlar:
            if normalize_text(aranan) == col_norm:
                return col

    for col in df.columns:
        col_norm = normalize_text(col)
        for aranan in arananlar:
            if normalize_text(aranan) in col_norm:
                return col

    raise KeyError(f"Sütun bulunamadı: {arananlar}")


def tedarikci_kisa_ad(cari):
    cari_norm = normalize_text(cari)

    if "ROSSI" in cari_norm:
        return "ROSSI"
    if "GEA" in cari_norm or "WESTFALIA" in cari_norm:
        return "GEA"
    if "ERKAN" in cari_norm:
        return "ERKAN"
    if "MERA" in cari_norm:
        return "MERA"
    if "TUMER" in cari_norm or "TÜMER" in cari_norm:
        return "TUMER"
    if "ADANA" in cari_norm:
        return "ADANA"

    return None


def get_try_to_eur_rate():
    try:
        url = "https://api.frankfurter.dev/v2/rates?base=TRY&quotes=EUR"
        r = requests.get(url, timeout=10)
        r.raise_for_status()
        data = r.json()
        return float(data["rates"]["EUR"]), data["date"]
    except Exception:
        manuel_kur = 1 / 37.0
        return manuel_kur, "MANUEL_KUR_1_EUR_37_TL"


# =====================================================
# KRİTER AĞIRLIKLARI
# =====================================================

def kriter_agirliklari_hesapla(df_form):
    kriter_sutun_map = {
        "Maliyet": "Maliyet kriterinin önem derecesini değerlendiriniz",
        "Kalite": "Kalite kriterinin önem derecesini değerlendiriniz",
        "Esneklik": "Esneklik",
        "Güvenilirlik": "Tedarikçi güvenilirliği",
        "Finansal Koşullar": "Finansal koşullar",
        "Tedarik Riski": "Tedarik riski",
        "Teslim Süresi": "Teslim süresi kriterinin önem derecesini değerlendiriniz",
    }

    ortalamalar = {}

    for kriter, ifade in kriter_sutun_map.items():
        ilgili_sutunlar = [c for c in df_form.columns if ifade.lower() in c.lower()]

        if not ilgili_sutunlar:
            raise KeyError(f"Kriter ağırlığı sütunu bulunamadı: {kriter}")

        col = ilgili_sutunlar[0]
        ortalamalar[kriter] = df_form[col].apply(sayiya_cevir).mean()

    agirlik_df = pd.DataFrame({
        "Kriter": list(ortalamalar.keys()),
        "Ortalama Önem": list(ortalamalar.values())
    })

    agirlik_df = agirlik_df.set_index("Kriter").loc[KRITERLER].reset_index()
    agirlik_df["Ağırlık"] = agirlik_df["Ortalama Önem"] / agirlik_df["Ortalama Önem"].sum()

    return agirlik_df


# =====================================================
# FORM VERİSİNDEN KARAR MATRİSİ
# =====================================================

def form_karar_matrisi_hesapla(df_form):
    kriter_soru_ifadeleri = {
        "Maliyet_Form_Puanı": "maliyet (fiyat uygunluğu)",
        "Teslim Süresi": "teslim süresi",
        "Kalite": "ürün/hizmet kalitesi",
        "Esneklik": "esneklik",
        "Güvenilirlik": "güvenilirlik",
        "Finansal Koşullar": "finansal koşullar",
        "Tedarik Riski": "tedarik riski",
    }

    rows = []

    for uzun_ad, kisa_ad in TEDARIKCILER.items():
        row = {"Tedarikçi": kisa_ad}

        for kriter, ifade in kriter_soru_ifadeleri.items():
            bulunan_sutunlar = []

            for col in df_form.columns:
                col_lower = col.lower()

                if ifade.lower() in col_lower and "[" in col and "]" in col:
                    if uzun_ad.lower() in col_lower:
                        bulunan_sutunlar.append(col)

            if bulunan_sutunlar:
                col = bulunan_sutunlar[0]
                row[kriter] = df_form[col].apply(sayiya_cevir).mean()
            else:
                row[kriter] = np.nan

        rows.append(row)

    return pd.DataFrame(rows)


# =====================================================
# FİYAT VERİSİ
# =====================================================

def fiyat_verisi_hesapla(df_fiyat):
    rate, rate_date = get_try_to_eur_rate()

    cari_col = sutun_bul(df_fiyat, ["CARİ", "CARI"])
    para_col = sutun_bul(df_fiyat, ["PARA BİRİMİ", "PARA BIRIMI"])
    adet_col = sutun_bul(df_fiyat, ["ADET"])
    birim_fiyat_col = sutun_bul(df_fiyat, ["ADET FİYATI", "ADET FIYATI"])
    toplam_col = sutun_bul(df_fiyat, ["TOPLAM TUTAR"])

    df = df_fiyat.copy()

    df["Tedarikçi"] = df[cari_col].apply(tedarikci_kisa_ad)
    df = df[df["Tedarikçi"].notna()].copy()

    df["Para Birimi Temiz"] = df[para_col].astype(str).str.upper().str.strip()
    df["Adet Temiz"] = df[adet_col].apply(sayiya_cevir)
    df["Birim Fiyat Temiz"] = df[birim_fiyat_col].apply(sayiya_cevir)
    df["Toplam Tutar Temiz"] = df[toplam_col].apply(sayiya_cevir)

    df = df[df["Adet Temiz"] > 0].copy()

    df["Birim Fiyat EUR"] = np.where(
        df["Para Birimi Temiz"].str.contains("TL", na=False),
        df["Birim Fiyat Temiz"] * rate,
        df["Birim Fiyat Temiz"]
    )

    df["Toplam Tutar EUR"] = np.where(
        df["Para Birimi Temiz"].str.contains("TL", na=False),
        df["Toplam Tutar Temiz"] * rate,
        df["Toplam Tutar Temiz"]
    )

    ozet = df.groupby("Tedarikçi", as_index=False).agg(
        Toplam_Adet=("Adet Temiz", "sum"),
        Toplam_Tutar_EUR=("Toplam Tutar EUR", "sum"),
        Ortalama_Birim_Fiyat_EUR=("Birim Fiyat EUR", "mean"),
        Islem_Sayisi=("Tedarikçi", "count")
    )

    ozet["Ağırlıklı_Ortalama_Fiyat_EUR"] = (
        ozet["Toplam_Tutar_EUR"] / ozet["Toplam_Adet"]
    )

    ozet["Kullanılan_TL_EUR_Kuru"] = rate
    ozet["Kur_Tarihi"] = rate_date

    return ozet, df


# =====================================================
# MAKALENİN CoCoSo MODELİ
# =====================================================

def makale_normalizasyon(karar_matrisi):
    df = karar_matrisi.copy()
    norm = df[["Tedarikçi"]].copy()

    for kriter in KRITERLER:
        x = df[kriter].astype(float)
        x_min = x.min()
        x_max = x.max()

        if x_max == x_min:
            norm[kriter] = 1
        else:
            if kriter in MALIYET_KRITERLERI:
                norm[kriter] = (x_max - x) / (x_max - x_min)
            else:
                norm[kriter] = (x - x_min) / (x_max - x_min)

    return norm


def cocoso_hesapla(karar_matrisi, agirlik_df):
    df = karar_matrisi.copy()

    for k in KRITERLER:
        if df[k].isna().any():
            df[k] = df[k].fillna(df[k].mean())

    agirliklar = dict(zip(agirlik_df["Kriter"], agirlik_df["Ağırlık"]))
    w = pd.Series(agirliklar)[KRITERLER]

    # TABLE II / III - Normalize matrix
    norm = makale_normalizasyon(df)

    # Sıfır değerleri Pi hesabını bozmasın diye çok küçük değere çekiyoruz
    norm_calc = norm.copy()
    norm_calc[KRITERLER] = norm_calc[KRITERLER].replace(0, 0.000001)

    # TABLE IV - weighted comparability sequence
    table_iv = norm.copy()
    for k in KRITERLER:
        table_iv[k] = norm_calc[k] * w[k]
    table_iv["Si"] = table_iv[KRITERLER].sum(axis=1)

    # TABLE V - exponentially weighted comparability sequence
    table_v = norm.copy()
    for k in KRITERLER:
        table_v[k] = norm_calc[k] ** w[k]
    table_v["Pi"] = table_v[KRITERLER].sum(axis=1)

    Si = table_iv["Si"]
    Pi = table_v["Pi"]

    # TABLE VI - aggregation
    Ka = (Si + Pi) / (Si + Pi).sum()
    Kb = (Si / Si.min()) + (Pi / Pi.min())

    lam = 0.5
    Kc = ((lam * Si) + ((1 - lam) * Pi)) / (
        (lam * Si.max()) + ((1 - lam) * Pi.max())
    )

    K = ((Ka * Kb * Kc) ** (1 / 3)) + ((Ka + Kb + Kc) / 3)

    sonuc = pd.DataFrame({
        "Tedarikçi": df["Tedarikçi"],
        "Ka": Ka,
        "Ka_Rank": Ka.rank(ascending=False, method="dense").astype(int),
        "Kb": Kb,
        "Kb_Rank": Kb.rank(ascending=False, method="dense").astype(int),
        "Kc": Kc,
        "Kc_Rank": Kc.rank(ascending=False, method="dense").astype(int),
        "K": K,
        "Final_Rank": K.rank(ascending=False, method="dense").astype(int),
    })

    sonuc = sonuc.sort_values("K", ascending=False).reset_index(drop=True)

    return sonuc, norm, table_iv, table_v


# =====================================================
# SENARYO ANALİZİ
# =====================================================

def senaryo_agirliklari_uret(agirlik_df):
    base = dict(zip(agirlik_df["Kriter"], agirlik_df["Ağırlık"]))

    senaryolar = {}

    # S1: mevcut ağırlık
    senaryolar["S1_Mevcut"] = base.copy()

    # Tek kriter baskın senaryolar
    for kriter in KRITERLER:
        w = base.copy()
        w[kriter] = w[kriter] * 1.50
        toplam = sum(w.values())
        w = {k: v / toplam for k, v in w.items()}
        senaryolar[f"S_{kriter}_Artis"] = w

    # Maliyet düşük hassasiyet
    w = base.copy()
    w["Maliyet"] = w["Maliyet"] * 0.50
    toplam = sum(w.values())
    senaryolar["S_Maliyet_Azalis"] = {k: v / toplam for k, v in w.items()}

    # Kalite + Güvenilirlik artışı
    w = base.copy()
    w["Kalite"] *= 1.35
    w["Güvenilirlik"] *= 1.35
    toplam = sum(w.values())
    senaryolar["S_Kalite_Guvenilirlik"] = {k: v / toplam for k, v in w.items()}

    # Teslim + Esneklik artışı
    w = base.copy()
    w["Teslim Süresi"] *= 1.35
    w["Esneklik"] *= 1.35
    toplam = sum(w.values())
    senaryolar["S_Teslim_Esneklik"] = {k: v / toplam for k, v in w.items()}

    # Risk + Finansal artışı
    w = base.copy()
    w["Tedarik Riski"] *= 1.35
    w["Finansal Koşullar"] *= 1.35
    toplam = sum(w.values())
    senaryolar["S_Risk_Finansal"] = {k: v / toplam for k, v in w.items()}

    return senaryolar


def senaryo_analizi(karar_matrisi, agirlik_df):
    senaryolar = senaryo_agirliklari_uret(agirlik_df)

    ranking_rows = []
    skor_rows = []

    for senaryo_adi, agirlik_dict in senaryolar.items():
        temp_agirlik = pd.DataFrame({
            "Kriter": list(agirlik_dict.keys()),
            "Ağırlık": list(agirlik_dict.values())
        })

        sonuc, _, _, _ = cocoso_hesapla(karar_matrisi, temp_agirlik)

        for _, row in sonuc.iterrows():
            ranking_rows.append({
                "Senaryo": senaryo_adi,
                "Tedarikçi": row["Tedarikçi"],
                "K": row["K"],
                "Sıralama": row["Final_Rank"]
            })

            skor_rows.append({
                "Senaryo": senaryo_adi,
                "Tedarikçi": row["Tedarikçi"],
                "K": row["K"]
            })

    ranking_df = pd.DataFrame(ranking_rows)
    skor_df = pd.DataFrame(skor_rows)

    return ranking_df, skor_df


# =====================================================
# GRAFİKLER
# =====================================================

def grafik_k_degerleri(sonuc):
    sirali = sonuc.sort_values("Final_Rank")

    plt.figure(figsize=(9, 5))
    x = sirali["Tedarikçi"]

    plt.plot(x, sirali["Ka"], marker="o", label="Ka")
    plt.plot(x, sirali["Kb"], marker="o", label="Kb")
    plt.plot(x, sirali["Kc"], marker="o", label="Kc")
    plt.plot(x, sirali["K"], marker="o", label="K")

    plt.title("CoCoSo Ka, Kb, Kc ve Final K Değerleri")
    plt.xlabel("Tedarikçiler")
    plt.ylabel("Skor")
    plt.legend()
    plt.grid(True)
    plt.tight_layout()
    plt.savefig(GRAFIK_K, dpi=300)
    plt.close()


def grafik_senaryo_siralamalari(senaryo_ranking):
    pivot = senaryo_ranking.pivot_table(
        index="Senaryo",
        columns="Tedarikçi",
        values="Sıralama",
        aggfunc="first"
    )

    plt.figure(figsize=(12, 6))

    for col in pivot.columns:
        plt.plot(pivot.index, pivot[col], marker="o", label=col)

    plt.gca().invert_yaxis()
    plt.title("Senaryo Analizine Göre Tedarikçi Sıralamaları")
    plt.xlabel("Senaryo")
    plt.ylabel("Sıralama")
    plt.xticks(rotation=45, ha="right")
    plt.legend()
    plt.grid(True)
    plt.tight_layout()
    plt.savefig(GRAFIK_SENARYO, dpi=300)
    plt.close()


# =====================================================
# ANA PROGRAM
# =====================================================

def main():
    print("Dosyalar okunuyor...")

    if not FORM_PATH.exists():
        raise FileNotFoundError(f"Form dosyası bulunamadı: {FORM_PATH}")

    if not FIYAT_PATH.exists():
        raise FileNotFoundError(f"Fiyat dosyası bulunamadı: {FIYAT_PATH}")

    df_form = pd.read_excel(FORM_PATH)
    df_fiyat = pd.read_excel(FIYAT_PATH)

    df_form = temiz_sutun_adlari(df_form)
    df_fiyat = temiz_sutun_adlari(df_fiyat)

    print("Kriter ağırlıkları hesaplanıyor...")
    agirlik_df = kriter_agirliklari_hesapla(df_form)

    print("Form karar matrisi oluşturuluyor...")
    form_matris = form_karar_matrisi_hesapla(df_form)

    print("Fiyat verisi işleniyor...")
    fiyat_ozet, fiyat_detay = fiyat_verisi_hesapla(df_fiyat)

    print("Karar matrisi birleştiriliyor...")
    karar_matrisi = form_matris.merge(fiyat_ozet, on="Tedarikçi", how="left")

    karar_matrisi["Maliyet"] = karar_matrisi["Ağırlıklı_Ortalama_Fiyat_EUR"]

    karar_matrisi = karar_matrisi[
        [
            "Tedarikçi",
            "Maliyet",
            "Teslim Süresi",
            "Kalite",
            "Esneklik",
            "Güvenilirlik",
            "Finansal Koşullar",
            "Tedarik Riski",
            "Maliyet_Form_Puanı",
            "Toplam_Adet",
            "Toplam_Tutar_EUR",
            "Ağırlıklı_Ortalama_Fiyat_EUR",
            "Islem_Sayisi",
            "Kullanılan_TL_EUR_Kuru",
            "Kur_Tarihi",
        ]
    ]

    print("CoCoSo hesaplanıyor...")
    table_vi, table_ii, table_iv, table_v = cocoso_hesapla(karar_matrisi, agirlik_df)

    print("Senaryo analizi oluşturuluyor...")
    senaryo_ranking, senaryo_skor = senaryo_analizi(karar_matrisi, agirlik_df)

    print("Grafikler oluşturuluyor...")
    grafik_k_degerleri(table_vi)
    grafik_senaryo_siralamalari(senaryo_ranking)

    print("Excel çıktısı oluşturuluyor...")

    with pd.ExcelWriter(OUTPUT_EXCEL, engine="openpyxl") as writer:
        df_form.to_excel(writer, sheet_name="HAM_FORM_VERISI", index=False)
        df_fiyat.to_excel(writer, sheet_name="HAM_FIYAT_VERISI", index=False)
        fiyat_detay.to_excel(writer, sheet_name="FIYAT_DETAY_EUR", index=False)
        fiyat_ozet.to_excel(writer, sheet_name="FIYAT_OZET", index=False)

        agirlik_df.to_excel(writer, sheet_name="KRITER_AGIRLIKLARI", index=False)
        form_matris.to_excel(writer, sheet_name="FORM_KARAR_MATRISI", index=False)

        karar_matrisi.to_excel(writer, sheet_name="TABLE_I_KARAR_MATRISI", index=False)
        table_ii.to_excel(writer, sheet_name="TABLE_II_NORMALIZE", index=False)
        table_iv.to_excel(writer, sheet_name="TABLE_IV_SI", index=False)
        table_v.to_excel(writer, sheet_name="TABLE_V_PI", index=False)
        table_vi.to_excel(writer, sheet_name="TABLE_VI_FINAL", index=False)

        senaryo_ranking.to_excel(writer, sheet_name="SENARYO_SIRALAMA", index=False)
        senaryo_skor.to_excel(writer, sheet_name="SENARYO_SKORLAR", index=False)

    print("\nİŞLEM TAMAMLANDI.")
    print(f"Excel çıktı: {OUTPUT_EXCEL}")
    print(f"Grafik 1: {GRAFIK_K}")
    print(f"Grafik 2: {GRAFIK_SENARYO}")

    print("\nCoCoSo Final Sıralama:")
    print(table_vi[["Tedarikçi", "K", "Final_Rank"]].to_string(index=False))


if __name__ == "__main__":
    main()