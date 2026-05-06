# =====================================================
# arayuz.py
# CoCoSo + Senaryo + Karar Ağacı Arayüzü
# =====================================================

import pandas as pd
import numpy as np
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go
from pathlib import Path

# =====================================================
# SAYFA AYARI
# =====================================================

st.set_page_config(
    page_title="CoCoSo Tedarikçi Seçim Sistemi",
    layout="wide"
)

# =====================================================
# DOSYA YOLLARI
# =====================================================

BASE_DIR = Path(__file__).parent
EXCEL_PATH = BASE_DIR / "outputs" / "cocoso_sonuc.xlsx"

# =====================================================
# KRİTERLER
# =====================================================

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
# VERİ OKUMA
# =====================================================

@st.cache_data
def veri_oku():

    karar_df = pd.read_excel(
        EXCEL_PATH,
        sheet_name="TABLE_I_KARAR_MATRISI"
    )

    agirlik_df = pd.read_excel(
        EXCEL_PATH,
        sheet_name="KRITER_AGIRLIKLARI"
    )

    return karar_df, agirlik_df

# =====================================================
# NORMALİZASYON
# =====================================================

def normalize_et(df):

    norm = df[["Tedarikçi"]].copy()

    for kriter in KRITERLER:

        x = df[kriter].astype(float)

        x_min = x.min()
        x_max = x.max()

        if x_max == x_min:

            norm[kriter] = 1

        else:

            # Maliyet kriteri
            if kriter in MALIYET_KRITERLERI:

                norm[kriter] = (
                    (x_max - x)
                    /
                    (x_max - x_min)
                )

            # Fayda kriteri
            else:

                norm[kriter] = (
                    (x - x_min)
                    /
                    (x_max - x_min)
                )

    # sıfır problemi
    norm[KRITERLER] = norm[KRITERLER].replace(
        0,
        0.000001
    )

    return norm

# =====================================================
# COCOSO HESAP
# =====================================================

def cocoso_hesapla(df, agirliklar):

    karar_df = df.copy()

    # =================================================
    # NORMALİZE MATRİS
    # =================================================

    norm = normalize_et(karar_df)

    # =================================================
    # TOPLAMSAL MANTIK (Si)
    # =================================================

    si_df = norm.copy()

    for k in KRITERLER:

        si_df[k] = (
            norm[k]
            *
            agirliklar[k]
        )

    si_df["Si"] = si_df[KRITERLER].sum(axis=1)

    # =================================================
    # ÇARPIMSAL / ÜSSEL MANTIK (Pi)
    # =================================================

    pi_df = norm.copy()

    for k in KRITERLER:

        pi_df[k] = (
            norm[k]
            **
            agirliklar[k]
        )

    pi_df["Pi"] = pi_df[KRITERLER].sum(axis=1)

    # =================================================
    # Si ve Pi
    # =================================================

    Si = si_df["Si"]
    Pi = pi_df["Pi"]

    # =================================================
    # Ka
    # =================================================

    Ka = (
        (Si + Pi)
        /
        (Si + Pi).sum()
    )

    # =================================================
    # Kb
    # =================================================

    Kb = (
        (Si / Si.min())
        +
        (Pi / Pi.min())
    )

    # =================================================
    # Kc
    # =================================================

    lamb = 0.5

    Kc = (
        (
            (lamb * Si)
            +
            ((1 - lamb) * Pi)
        )
        /
        (
            (lamb * Si.max())
            +
            ((1 - lamb) * Pi.max())
        )
    )

    # =================================================
    # FINAL K
    # =================================================

    K = (
        ((Ka * Kb * Kc) ** (1/3))
        +
        ((Ka + Kb + Kc) / 3)
    )

    # =================================================
    # SONUÇ
    # =================================================

    sonuc = pd.DataFrame({

        "Tedarikçi":
            karar_df["Tedarikçi"],

        "Si":
            Si,

        "Pi":
            Pi,

        "Ka":
            Ka,

        "Kb":
            Kb,

        "Kc":
            Kc,

        "K":
            K
    })

    sonuc["Sıralama"] = (
        sonuc["K"]
        .rank(
            ascending=False,
            method="dense"
        )
        .astype(int)
    )

    sonuc = sonuc.sort_values(
        "K",
        ascending=False
    )

    return sonuc, norm, si_df, pi_df

# =====================================================
# VERİLERİ AL
# =====================================================

karar_df, agirlik_df = veri_oku()

# =====================================================
# SIDEBAR
# =====================================================

st.sidebar.title("Senaryo Parametreleri")

# =====================================================
# KRİTER AĞIRLIKLARI
# =====================================================

st.sidebar.subheader("Kriter Ağırlıkları")

agirliklar = {}

for _, row in agirlik_df.iterrows():

    kriter = row["Kriter"]
    agirlik = row["Ağırlık"]

    agirliklar[kriter] = st.sidebar.slider(
        kriter,
        min_value=0.01,
        max_value=1.0,
        value=float(agirlik),
        step=0.01
    )

# normalize et
toplam = sum(agirliklar.values())

agirliklar = {
    k: v / toplam
    for k, v in agirliklar.items()
}

# =====================================================
# GENEL MALİYET SENARYOSU
# =====================================================

st.sidebar.subheader("Döviz / Maliyet Senaryosu")

genel_artis = st.sidebar.slider(
    "Genel maliyet artışı %",
    -50,
    200,
    0
)

# =====================================================
# TEDARİKÇİ SEÇ
# =====================================================

secili_tedarikci = st.sidebar.selectbox(
    "Özel senaryo uygulanacak tedarikçi",
    karar_df["Tedarikçi"].unique()
)

# =====================================================
# ÖZEL SENARYOLAR
# =====================================================

ozel_maliyet = st.sidebar.slider(
    f"{secili_tedarikci} maliyet değişimi %",
    -50,
    200,
    0
)

ozel_kalite = st.sidebar.slider(
    f"{secili_tedarikci} kalite değişimi",
    -3.0,
    3.0,
    0.0,
    0.5
)

ozel_teslim = st.sidebar.slider(
    f"{secili_tedarikci} teslim değişimi",
    -3.0,
    3.0,
    0.0,
    0.5
)

# =====================================================
# KARAR AĞACI
# =====================================================

st.sidebar.subheader("Karar Ağacı")

min_kalite = st.sidebar.slider(
    "Minimum kalite",
    1.0,
    5.0,
    1.0,
    0.5
)

min_guven = st.sidebar.slider(
    "Minimum güvenilirlik",
    1.0,
    5.0,
    1.0,
    0.5
)

max_maliyet = st.sidebar.number_input(
    "Maksimum maliyet",
    value=float(karar_df["Maliyet"].max())
)

# =====================================================
# SENARYO UYGULA
# =====================================================

senaryo_df = karar_df.copy()

# genel maliyet
senaryo_df["Maliyet"] = (
    senaryo_df["Maliyet"]
    *
    (1 + genel_artis / 100)
)

# özel tedarikçi
mask = (
    senaryo_df["Tedarikçi"]
    ==
    secili_tedarikci
)

# maliyet
senaryo_df.loc[mask, "Maliyet"] = (
    senaryo_df.loc[mask, "Maliyet"]
    *
    (1 + ozel_maliyet / 100)
)

# kalite
senaryo_df.loc[mask, "Kalite"] = (
    senaryo_df.loc[mask, "Kalite"]
    +
    ozel_kalite
)

# teslim
senaryo_df.loc[mask, "Teslim Süresi"] = (
    senaryo_df.loc[mask, "Teslim Süresi"]
    +
    ozel_teslim
)

# limitler
for col in [
    "Kalite",
    "Teslim Süresi",
    "Esneklik",
    "Güvenilirlik",
    "Finansal Koşullar",
    "Tedarik Riski"
]:

    senaryo_df[col] = senaryo_df[col].clip(
        lower=1,
        upper=5
    )

# =====================================================
# KARAR AĞACI ELEME
# =====================================================

senaryo_df["Durum"] = "Uygun"

# =========================================
# KARAR AĞACI DETAYLI ELEME
# =========================================

senaryo_df["Durum"] = "Uygun"

for idx, row in senaryo_df.iterrows():

    nedenler = []

    if row["Kalite"] < min_kalite:
        nedenler.append("Kalite düşük")

    if row["Güvenilirlik"] < min_guven:
        nedenler.append("Güvenilirlik düşük")

    if row["Maliyet"] > max_maliyet:
        nedenler.append("Maliyet yüksek")

    if len(nedenler) > 0:

        senaryo_df.loc[idx, "Durum"] = (
            "Elendi → "
            +
            ", ".join(nedenler)
        )

uygun_df = senaryo_df[
    senaryo_df["Durum"] == "Uygun"
].copy()

# =====================================================
# HESAPLA
# =====================================================

sonuc_df, norm_df, si_df, pi_df = cocoso_hesapla(
    uygun_df,
    agirliklar
)

# =====================================================
# BAŞLIK
# =====================================================

# =====================================================
# LOGO + BAŞLIK
# =====================================================

logo_path = BASE_DIR / "logo.jpg"

c1, c2 = st.columns([1, 5])

with c1:

    if logo_path.exists():

        st.image(
            str(logo_path),
            width=140
        )

with c2:

    st.markdown("""
    <h1 style='margin-top:20px;'>
    CoCoSo Tedarikçi Karar Destek Sistemi
    </h1>
    """, unsafe_allow_html=True)

st.markdown("""
Bu sistemde:

- gerçek satın alma verileri
- uzman görüşleri
- CoCoSo yöntemi
- karar ağacı
- dinamik senaryo analizi

birlikte kullanılmaktadır.
""")



# =====================================================
# KPI
# =====================================================

c1, c2, c3 = st.columns(3)

en_iyi = sonuc_df.iloc[0]

c1.metric(
    "En İyi Tedarikçi",
    en_iyi["Tedarikçi"]
)

c2.metric(
    "Final K",
    round(en_iyi["K"], 4)
)

c3.metric(
    "Uygun Tedarikçi",
    len(sonuc_df)
)

# =====================================================
# SONUÇ TABLOSU
# =====================================================

st.subheader("Final CoCoSo Sonucu")

st.dataframe(
    sonuc_df,
    use_container_width=True
)

# =====================================================
# FINAL K GRAFİĞİ
# =====================================================

fig = px.bar(
    sonuc_df,
    x="Tedarikçi",
    y="K",
    text="K",
    title="Final CoCoSo Skoru"
)

fig.update_traces(
    texttemplate="%{text:.3f}",
    textposition="outside"
)

st.plotly_chart(
    fig,
    use_container_width=True
)
# =====================================================
# OTOMATİK SONUÇ YORUMU
# =====================================================

st.subheader("Sonuç Yorumu")

birinci = sonuc_df.iloc[0]
ikinci = sonuc_df.iloc[1] if len(sonuc_df) > 1 else None

yorum = f"""
CoCoSo yöntemi sonucunda **{birinci['Tedarikçi']}** en yüksek **K skoru ({birinci['K']:.3f})** ile birinci sırada yer almıştır.

Bu sonuç, {birinci['Tedarikçi']} tedarikçisinin normalize edilmiş kriterler ve kriter ağırlıkları birlikte değerlendirildiğinde diğer alternatiflere göre daha avantajlı olduğunu göstermektedir.

Özellikle:
- **Si değeri**, tedarikçinin toplamsal performansını,
- **Pi değeri**, kriterler arasındaki dengeli performansını,
- **Ka, Kb ve Kc değerleri**, farklı uzlaşma skorlarını temsil etmektedir.

Final **K skoru** bu üç uzlaşma değerinin birleşimi olduğu için en yüksek K değerine sahip alternatif en uygun tedarikçi olarak seçilmiştir.
"""

if ikinci is not None:
    fark = birinci["K"] - ikinci["K"]
    yorum += f"""

İkinci sıradaki **{ikinci['Tedarikçi']}** tedarikçisinin K skoru **{ikinci['K']:.3f}** olmuştur.  
Birinci ile ikinci arasındaki skor farkı **{fark:.3f}** olduğu için, mevcut senaryo koşullarında **{birinci['Tedarikçi']} daha güçlü alternatif** olarak değerlendirilmektedir.
"""

st.info(yorum)
# =====================================================
# Si Pi GRAFİĞİ
# =====================================================

st.subheader("Toplamsal ve Çarpımsal Mantık")

fig2 = go.Figure()

fig2.add_trace(
    go.Scatter(
        x=sonuc_df["Tedarikçi"],
        y=sonuc_df["Si"],
        mode="lines+markers",
        name="Si (Toplamsal)"
    )
)

fig2.add_trace(
    go.Scatter(
        x=sonuc_df["Tedarikçi"],
        y=sonuc_df["Pi"],
        mode="lines+markers",
        name="Pi (Çarpımsal)"
    )
)

st.plotly_chart(
    fig2,
    use_container_width=True
)

# =====================================================
# Ka Kb Kc GRAFİĞİ
# =====================================================

st.subheader("CoCoSo Ara Skorlarının Karşılaştırılması")

fig3 = go.Figure()

fig3.add_trace(
    go.Scatter(
        x=sonuc_df["Tedarikçi"],
        y=sonuc_df["Ka"],
        mode="lines+markers",
        name="Ka (Genel Uzlaşma)"
    )
)

fig3.add_trace(
    go.Scatter(
        x=sonuc_df["Tedarikçi"],
        y=sonuc_df["Kb"],
        mode="lines+markers",
        name="Kb (En Kötüye Göre Üstünlük)"
    )
)

fig3.add_trace(
    go.Scatter(
        x=sonuc_df["Tedarikçi"],
        y=sonuc_df["Kc"],
        mode="lines+markers",
        name="Kc (Dengeli Performans)"
    )
)

fig3.add_trace(
    go.Scatter(
        x=sonuc_df["Tedarikçi"],
        y=sonuc_df["K"],
        mode="lines+markers",
        name="Final K (Nihai Karar Skoru)",
        line=dict(width=5)
    )
)

fig3.update_layout(
    title="CoCoSo Ara Skorları ve Nihai Karar Skoru",
    xaxis_title="Tedarikçiler",
    yaxis_title="Skor",
    height=600,
    legend_title="Parametreler"
)

st.plotly_chart(
    fig3,
    use_container_width=True
)

st.info("""
Ka : Genel uzlaşma performansı  
Kb : En kötü alternatife göre üstünlük seviyesi  
Kc : Dengeli performans değeri  
K  : Final CoCoSo karar skoru  
""")

# =====================================================
# TABLAR
# =====================================================

tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "Karar Matrisi",
    "Normalize Matris",
    "Si Matrisi",
    "Pi Matrisi",
    "Matematiksel Model"
])

with tab1:

    st.dataframe(
        uygun_df[
            ["Tedarikçi"] + KRITERLER
        ],
        use_container_width=True
    )

with tab2:

    st.dataframe(
        norm_df,
        use_container_width=True
    )

with tab3:

    st.dataframe(
        si_df,
        use_container_width=True
    )

with tab4:

    st.dataframe(
        pi_df,
        use_container_width=True
    )

# =====================================================
# KARAR AĞACI SONUCU
# =====================================================

st.subheader("Karar Ağacı Sonucu")

st.dataframe(
    senaryo_df[
        [
            "Tedarikçi",
            "Maliyet",
            "Kalite",
            "Güvenilirlik",
            "Durum"
        ]
    ],
    use_container_width=True
)
# =====================================================
# MATEMATİKSEL MODEL
# =====================================================

with tab5:

    st.header("CoCoSo Matematiksel Modeli")

    st.subheader("1. Karar Matrisi")

    st.markdown(r"""
Karar matrisi:

\[
X=[x_{ij}]
\]

- \(x_{ij}\): i alternatifinin j kriterindeki değeridir.
- Alternatifler: tedarikçiler
- Kriterler: maliyet, kalite, teslim süresi vb.
""")

    st.subheader("2. Kriter Ağırlıkları")

    st.markdown(r"""
Kriter ağırlıkları uzman görüşlerinden elde edilmiştir.

\[
w_j =
\frac{\bar{x}_j}
{\sum \bar{x}_j}
\]

- \(w_j\): j kriterinin ağırlığı
- \(\bar{x}_j\): uzmanlardan gelen ortalama önem puanı
""")

    st.subheader("3. Normalizasyon")

    st.markdown(r"""
### Fayda kriteri:

\[
r_{ij}=
\frac{x_{ij}-x_j^{min}}
{x_j^{max}-x_j^{min}}
\]

### Maliyet kriteri:

\[
r_{ij}=
\frac{x_j^{max}-x_{ij}}
{x_j^{max}-x_j^{min}}
\]

- \(r_{ij}\): normalize edilmiş değer
""")

    st.subheader("4. Toplamsal Mantık (Si)")

    st.markdown(r"""
\[
S_i=
\sum_{j=1}^{n}
w_j r_{ij}
\]

- \(S_i\): alternatifin toplamsal performansı
- ağırlıklı toplam yaklaşımıdır
""")

    st.dataframe(
        sonuc_df[
            ["Tedarikçi", "Si"]
        ],
        use_container_width=True
    )

    st.subheader("5. Çarpımsal / Üssel Mantık (Pi)")

    st.markdown(r"""
\[
P_i=
\sum_{j=1}^{n}
r_{ij}^{w_j}
\]

- \(P_i\): dengeli / üssel performans
- kriterler arası dengeyi ölçer
""")

    st.dataframe(
        sonuc_df[
            ["Tedarikçi", "Pi"]
        ],
        use_container_width=True
    )

    st.subheader("6. Ka Hesabı")

    st.markdown(r"""
\[
K_a=
\frac{S_i+P_i}
{\sum(S_i+P_i)}
\]

- Genel uzlaşma performansı
""")

    st.subheader("7. Kb Hesabı")

    st.markdown(r"""
\[
K_b=
\frac{S_i}{S_{min}}
+
\frac{P_i}{P_{min}}
\]

- En kötü alternatife göre üstünlük seviyesi
""")

    st.subheader("8. Kc Hesabı")

    st.markdown(r"""
\[
K_c=
\frac{
\lambda S_i + (1-\lambda)P_i
}{
\lambda S_{max} + (1-\lambda)P_{max}
}
\]

\[
\lambda=0.5
\]

- Dengeli uzlaşma performansı
""")

    st.subheader("9. Final CoCoSo Skoru")

    st.markdown(r"""
\[
K_i=
(K_a K_b K_c)^{1/3}
+
\frac{K_a+K_b+K_c}{3}
\]

- Final karar skorudur.
- En büyük \(K_i\) değeri en iyi alternatifi gösterir.
""")

    st.dataframe(
        sonuc_df[
            [
                "Tedarikçi",
                "Ka",
                "Kb",
                "Kc",
                "K",
                "Sıralama"
            ]
        ],
        use_container_width=True
    )

    st.success("""
Sonuç:
En yüksek Final K skoruna sahip tedarikçi,
CoCoSo yöntemine göre en uygun alternatif olarak seçilmiştir.
""")