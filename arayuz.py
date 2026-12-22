import io
import math
import re
import tempfile
import pandas as pd
import streamlit as st
import ifcopenshell
import ifcopenshell.util.element as el
from openpyxl.styles import Font


SI_HACIM_CARPANLARI = {
    None: (1.0, "m³"),
    "DECI": (1e-3, "dm³ → m³"),
    "CENTI": (1e-6, "cm³ → m³"),
    "MILLI": (1e-9, "mm³ → m³"),
}

STANDART_C_SINIFLARI = {"16", "20", "25", "30", "35", "40", "45", "50", "55", "60"}


def betonsu(malzeme):
    ad = (malzeme.Name or "").lower() if malzeme else ""
    return "concrete" in ad or "beton" in ad


def hacim_birim_carpani(model):
    """IFC modelinin hacim birimini algılayıp m³ dönüşüm çarpanını döndürür."""
    try:
        for atama in model.by_type("IfcUnitAssignment"):
            for birim in atama.Units or []:
                if getattr(birim, "UnitType", None) != "VOLUMEUNIT":
                    continue
                if birim.is_a("IfcSIUnit") and getattr(birim, "Name", None) == "CUBIC_METRE":
                    return SI_HACIM_CARPANLARI.get(getattr(birim, "Prefix", None), (1.0, "m³"))
                if birim.is_a("IfcConversionBasedUnit"):
                    birim_adi = getattr(birim, "Name", "Özel Birim") or "Özel Birim"
                    faktor = getattr(birim, "ConversionFactor", None)
                    if faktor and getattr(faktor, "ValueComponent", None) is not None:
                        deger = getattr(faktor.ValueComponent, "wrappedValue", faktor.ValueComponent)
                        hedef = getattr(faktor, "UnitComponent", None)
                        si_carpan = 1.0
                        if hedef and hedef.is_a("IfcSIUnit"):
                            si_carpan = SI_HACIM_CARPANLARI.get(getattr(hedef, "Prefix", None), (1.0, ""))[0]
                        return float(deger) * si_carpan, f"{birim_adi} → m³"
    except Exception:
        pass
    return 1.0, "m³ (varsayılan)"


def metinden_dayanim_bul(metin, kisa_c_izni=True):
    """Metin içinden beton dayanım sınıfını (C30/37, 28 MPa, 4000 PSI, C30 vb.) ayıklar."""
    if not metin:
        return None
    s = str(metin)

    # 1) Eurocode / TS 500 formatı: C25/30, C30/37, C35/45
    eslesme = re.search(r"\bC\s*(\d{2})\s*/\s*(\d{2})\b", s, flags=re.IGNORECASE)
    if eslesme:
        return f"C{eslesme.group(1)}/{eslesme.group(2)}"

    # 2) MPa formatı: 28 MPa, 35 MPa, 32.5 MPa
    eslesme = re.search(r"(\d+(?:[.,]\d+)?)\s*mpa\b", s, flags=re.IGNORECASE)
    if eslesme:
        sayi_str = eslesme.group(1).replace(",", ".")
        sayi = float(sayi_str)
        temiz = str(int(sayi)) if sayi.is_integer() else f"{sayi:g}"
        return f"{temiz} MPa"

    # 3) PSI formatı: 4000 psi, 5000 PSI
    eslesme = re.search(r"(\d{3,5})\s*psi\b", s, flags=re.IGNORECASE)
    if eslesme:
        return f"{eslesme.group(1)} PSI"

    # 4) Kısa C sınıfı (yalnızca malzeme/özellik metinlerinde, kolon adı C20 ile karışmaması için)
    if kisa_c_izni:
        eslesme = re.search(r"\bC(\d{2})\b", s, flags=re.IGNORECASE)
        if eslesme and eslesme.group(1) in STANDART_C_SINIFLARI:
            return f"C{eslesme.group(1)}"

    return None


def beton_sinifi_oku(eleman, oran):
    """Elemanın beton dayanım sınıfını malzeme adları ve özellik setlerinden okur."""
    if oran == 0.0:
        return "Beton Dışı"

    siniflar = []

    # 1) Öncelik: beton malzemelerinin adları
    for malzeme in el.get_materials(eleman):
        if betonsu(malzeme):
            bulunan = metinden_dayanim_bul(malzeme.Name, kisa_c_izni=True)
            if bulunan and bulunan not in siniflar:
                siniflar.append(bulunan)

    if siniflar:
        return " / ".join(siniflar)

    # 2) Malzeme adında yoksa özellik setlerinde (Pset) dayanım/sınıf ara
    try:
        psetler = el.get_psets(eleman, psets_only=True)
        for pset in psetler.values():
            for anahtar, deger in pset.items():
                anahtar_k = str(anahtar).lower()
                if any(k in anahtar_k for k in ("strength", "grade", "sinif", "sınıf", "dayanim", "dayanım", "concrete", "beton")):
                    bulunan = metinden_dayanim_bul(deger, kisa_c_izni=True)
                    if bulunan:
                        return bulunan
    except Exception:
        pass

    # 3) Son çare: eleman/tip adında açık Cxx/yy veya MPa ifadesi (kısa Cxx hariç)
    bulunan = metinden_dayanim_bul(f"{eleman_adi(eleman)} {eleman.Name or ''}", kisa_c_izni=False)
    if bulunan:
        return bulunan

    return "Sınıf Belirtilmemiş"


def eleman_adi(eleman):
    tip = el.get_type(eleman)
    if tip and tip.Name:
        return tip.Name
    return eleman.Name or "İsimsiz"


def eleman_turu(eleman, varsayilan):
    """IfcSlab olarak yanlış ihraç edilen temel ve kazıkları ad/tip bilgisinden ayırır."""
    obj_type = getattr(eleman, "ObjectType", None) or ""
    metin = f"{eleman_adi(eleman)} {eleman.Name or ''} {obj_type}".lower()
    if eleman.is_a("IfcSlab"):
        if "pile cap" in metin or "kazık başlığ" in metin or "kazik baslig" in metin:
            return "Temel (Kazık Başlığı)", "IfcSlab olarak kayıtlı (IfcFooting olmalı)"
        if "pile" in metin or "kazık" in metin or "kazik" in metin:
            return "Kazık", "IfcSlab olarak kayıtlı (IfcPile olmalı)"
        if "footing" in metin or "temel" in metin:
            return "Temel", "IfcSlab olarak kayıtlı (IfcFooting olmalı)"
    return varsayilan, ""


def beton_orani(eleman):
    """Elemanın beton oranını (0..1 veya None) ve açıklamasını döndürür."""
    m = el.get_material(eleman, should_skip_usage=True)
    if m and m.is_a("IfcMaterialLayerSet"):
        katmanlar = m.MaterialLayers or []
        beton_var = any(betonsu(k.Material) for k in katmanlar)
        disi_var = any(not betonsu(k.Material) for k in katmanlar)
        if not beton_var:
            return 0.0, ""
        if beton_var and disi_var:
            if any((k.LayerThickness or 0) <= 0 for k in katmanlar):
                return None, "Kompozit katmanda kalınlık eksik"
        toplam = sum((k.LayerThickness or 0) for k in katmanlar)
        beton = sum((k.LayerThickness or 0) for k in katmanlar if betonsu(k.Material))
        if toplam <= 0:
            return None, "Katman toplam kalınlığı sıfır"
        not_metni = "Katman kalınlığına göre hesaplandı" if disi_var else ""
        return beton / toplam, not_metni

    if m and m.is_a("IfcMaterialConstituentSet"):
        parcalar = m.MaterialConstituents or []
        betonlar = [p for p in parcalar if betonsu(p.Material)]
        if not betonlar:
            return 0.0, ""
        if len(betonlar) == len(parcalar):
            return 1.0, ""
        if all(p.Fraction is not None for p in betonlar):
            return sum(p.Fraction for p in betonlar), "Malzeme oranına göre hesaplandı"
        return None, "Karışık malzeme, beton oranı yazılmamış"

    malzemeler = el.get_materials(eleman)
    if not malzemeler:
        return None, "Malzeme tanımlanmamış"
    beton_sayisi = sum(1 for x in malzemeler if betonsu(x))
    if beton_sayisi == 0:
        return 0.0, ""
    if beton_sayisi == len(malzemeler):
        return 1.0, ""
    return None, "Birden fazla malzeme var, oran belirsiz"


def hacim_oku(eleman, carpan=1.0):
    """Önce NetVolume, yoksa GrossVolume değerini okur ve m³ cinsine çevirir."""
    miktar = el.get_psets(eleman, qtos_only=True)
    for anahtar in ("NetVolume", "GrossVolume"):
        for q in miktar.values():
            if anahtar in q and q[anahtar] is not None:
                return float(q[anahtar]) * carpan, anahtar
    return None, ""


st.set_page_config(page_title="Beton Metrajı", layout="wide")
st.title("Beton Metrajı ve IFC Kalite Kontrol")

ayar1, ayar2, ayar3 = st.columns(3)
fiyat = ayar1.number_input("Varsayılan beton birim fiyatı (TL/m³)", value=3000, min_value=0, step=100)
fire_orani = ayar2.number_input("Beton firesi (%)", value=5.0, min_value=0.0, max_value=30.0, step=0.5)
mikser_kapasitesi = ayar3.number_input("Transmikser kapasitesi (m³)", value=10.0, min_value=1.0, max_value=20.0, step=0.5)

with st.expander("Manuel Tablo ile Metraj (elemanlar.csv)", expanded=False):
    veri = pd.read_csv("elemanlar.csv")
    veri = st.data_editor(veri, num_rows="dynamic")
    sayilar = veri[["en", "derinlik", "boy", "adet", "kat"]].apply(pd.to_numeric, errors="coerce")
    hatali = sayilar.isna().any(axis=1)
    if hatali.any():
        st.warning(f"{hatali.sum()} satır eksik ya da hatalı, hesaba katılmadı.")
    s = sayilar[~hatali].copy()
    s["Beton (m3)"] = s["en"] * s["derinlik"] * s["boy"] * s["adet"]
    katlar = s.groupby("kat")["Beton (m3)"].sum()
    mc1, mc2 = st.columns(2)
    mc1.metric("Toplam beton (CSV)", f"{katlar.sum():.2f} m³")
    mc2.metric("Maliyet (CSV - Net)", f"{katlar.sum() * fiyat:,.0f} TL")
    st.bar_chart(katlar)

st.header("IFC Modelinden Beton Metrajı ve Kalite Kontrol")
yuklenen = st.file_uploader("IFC dosyası yükle", type="ifc")

if yuklenen:
    with tempfile.NamedTemporaryFile(suffix=".ifc") as gecici:
        gecici.write(yuklenen.getvalue())
        gecici.flush()
        model = ifcopenshell.open(gecici.name)

    hacim_carpani, birim_etiketi = hacim_birim_carpani(model)
    st.caption(f"Algılanan model hacim birimi: **{birim_etiketi}** (m³ dönüşüm çarpanı: `{hacim_carpani:g}`)")

    ifc_turleri = [
        ("IfcColumn", "Kolon"),
        ("IfcBeam", "Kiriş"),
        ("IfcSlab", "Döşeme"),
        ("IfcWall", "Duvar/Perde"),
        ("IfcFooting", "Temel"),
        ("IfcPile", "Kazık"),
    ]

    satirlar = []
    kontrol_satirlari = []

    for ifc_sinifi, varsayilan_tur in ifc_turleri:
        for eleman in model.by_type(ifc_sinifi):
            yer = el.get_container(eleman)
            kat_adi = yer.Name if yer else "Belirsiz"
            tur_adi, sinif_uyarisi = eleman_turu(eleman, varsayilan_tur)
            ad = eleman_adi(eleman)
            malzeme_listesi = ", ".join(
                sorted({(x.Name or "İsimsiz") for x in el.get_materials(eleman)})
            ) or "Tanımsız"

            hacim, hacim_kaynagi = hacim_oku(eleman, hacim_carpani)
            oran, oran_notu = beton_orani(eleman)
            sinif_adi = beton_sinifi_oku(eleman, oran)

            beton, disi, belirsiz = 0.0, 0.0, 0.0
            durumlar = []
            notlar = []

            if sinif_uyarisi:
                durumlar.append("Sınıf Uyarısı")
                notlar.append(sinif_uyarisi)

            if hacim is None:
                durumlar.append("Hacim Eksik")
                notlar.append("Modelde NetVolume/GrossVolume yok")
            elif oran is None:
                belirsiz = hacim
                durumlar.append("Belirsiz Malzeme")
                notlar.append(oran_notu or "Oran belirsiz")
            else:
                beton = hacim * oran
                disi = hacim * (1.0 - oran)
                if oran == 0:
                    durumlar.append("Beton Dışı")
                    notlar.append("Beton harici malzeme, metraj dışı")
                elif 0 < oran < 1:
                    durumlar.append("Kısmi Beton")
                    notlar.append(f"%{oran * 100:.0f} beton ({oran_notu})")

            if (oran is None or oran > 0) and sinif_adi == "Sınıf Belirtilmemiş":
                durumlar.append("Dayanım Sınıfı Eksik")
                notlar.append("Malzeme/özelliklerde beton dayanım sınıfı yazmıyor")

            if hacim_kaynagi == "GrossVolume":
                notlar.append("NetVolume yok, GrossVolume kullanıldı")

            satirlar.append({
                "Kat": kat_adi,
                "Tür": tur_adi,
                "Beton_Sinifi": sinif_adi,
                "Hacim": hacim,
                "Beton": beton if hacim is not None else None,
                "Disi": disi if hacim is not None else None,
                "Belirsiz": belirsiz if hacim is not None else None,
            })

            if durumlar:
                kontrol_satirlari.append({
                    "Durum": " / ".join(durumlar),
                    "GlobalId": getattr(eleman, "GlobalId", ""),
                    "Kat": kat_adi,
                    "IFC_Sinifi": ifc_sinifi,
                    "Atanan_Tur": tur_adi,
                    "Beton_Sinifi": sinif_adi,
                    "Eleman_Adi": ad,
                    "Malzemeler": malzeme_listesi,
                    "Hacim_m3": round(hacim, 3) if hacim is not None else None,
                    "Aciklama": "; ".join(n for n in notlar if n),
                })

    if satirlar:
        tablo = pd.DataFrame(satirlar)
        fire_carpani = 1.0 + (fire_orani / 100.0)

        # Modelde tespit edilen beton sınıflarına göre ayrı birim fiyat girişi
        beton_siniflari = sorted(
            [s_ad for s_ad in tablo["Beton_Sinifi"].unique() if s_ad != "Beton Dışı"]
        )
        sinif_fiyatlari = {"Beton Dışı": 0.0}

        if beton_siniflari:
            if "son_varsayilan_fiyat" not in st.session_state:
                st.session_state["son_varsayilan_fiyat"] = int(fiyat)
            if st.session_state["son_varsayilan_fiyat"] != int(fiyat):
                for s_ad in beton_siniflari:
                    st.session_state[f"birim_fiyat_{s_ad}"] = int(fiyat)
                st.session_state["son_varsayilan_fiyat"] = int(fiyat)

            with st.expander("Beton Dayanım Sınıfına Göre Birim Fiyatlar (TL/m³)", expanded=True):
                sutunlar = st.columns(min(len(beton_siniflari), 4))
                for idx, sinif_ad in enumerate(beton_siniflari):
                    hedef_sutun = sutunlar[idx % len(sutunlar)]
                    sinif_fiyatlari[sinif_ad] = hedef_sutun.number_input(
                        f"{sinif_ad} (TL/m³)",
                        value=int(fiyat),
                        min_value=0,
                        step=100,
                        key=f"birim_fiyat_{sinif_ad}",
                    )

        tablo["Fireli_Siparis"] = tablo["Beton"].fillna(0.0) * fire_carpani
        tablo["Birim_Fiyat"] = tablo["Beton_Sinifi"].map(sinif_fiyatlari).fillna(float(fiyat))
        tablo["Siparis_Maliyeti"] = tablo["Fireli_Siparis"] * tablo["Birim_Fiyat"]

        ozet = (
            tablo.groupby(["Kat", "Tür", "Beton_Sinifi"])
            .agg(
                Adet=("Tür", "size"),
                Toplam_m3=("Hacim", "sum"),
                Net_Beton_m3=("Beton", "sum"),
                Fireli_Siparis_m3=("Fireli_Siparis", "sum"),
                Beton_Disi_m3=("Disi", "sum"),
                Belirsiz_m3=("Belirsiz", "sum"),
                Birim_Fiyat_TL=("Birim_Fiyat", "first"),
                Siparis_Maliyeti_TL=("Siparis_Maliyeti", "sum"),
            )
            .reset_index()
        )

        # Beton dayanım sınıfı bazında sipariş özeti
        sinif_df = tablo[tablo["Beton_Sinifi"] != "Beton Dışı"]
        if not sinif_df.empty:
            sinif_ozet = (
                sinif_df.groupby("Beton_Sinifi")
                .agg(
                    Eleman_Adedi=("Tür", "size"),
                    Net_Beton_m3=("Beton", "sum"),
                    Fireli_Siparis_m3=("Fireli_Siparis", "sum"),
                    Belirsiz_m3=("Belirsiz", "sum"),
                    Birim_Fiyat_TL=("Birim_Fiyat", "first"),
                    Siparis_Maliyeti_TL=("Siparis_Maliyeti", "sum"),
                )
                .reset_index()
            )
            sinif_ozet["Transmikser_Adedi"] = sinif_ozet["Fireli_Siparis_m3"].apply(
                lambda x: math.ceil(x / mikser_kapasitesi) if x > 0 else 0
            )
            sinif_ozet = sinif_ozet[
                [
                    "Beton_Sinifi",
                    "Eleman_Adedi",
                    "Net_Beton_m3",
                    "Fireli_Siparis_m3",
                    "Transmikser_Adedi",
                    "Belirsiz_m3",
                    "Birim_Fiyat_TL",
                    "Siparis_Maliyeti_TL",
                ]
            ]
        else:
            sinif_ozet = pd.DataFrame(
                columns=[
                    "Beton_Sinifi",
                    "Eleman_Adedi",
                    "Net_Beton_m3",
                    "Fireli_Siparis_m3",
                    "Transmikser_Adedi",
                    "Belirsiz_m3",
                    "Birim_Fiyat_TL",
                    "Siparis_Maliyeti_TL",
                ]
            )

        # Kat bazında sipariş & mikser özeti
        kat_siparis = (
            tablo.groupby("Kat")
            .agg(
                Net_Beton_m3=("Beton", "sum"),
                Fireli_Siparis_m3=("Fireli_Siparis", "sum"),
                Belirsiz_m3=("Belirsiz", "sum"),
                Siparis_Maliyeti_TL=("Siparis_Maliyeti", "sum"),
            )
            .reset_index()
        )
        kat_siparis["Transmikser_Adedi"] = kat_siparis["Fireli_Siparis_m3"].apply(
            lambda x: math.ceil(x / mikser_kapasitesi) if x > 0 else 0
        )

        toplam_beton = float(tablo["Beton"].sum())
        toplam_fireli = float(tablo["Fireli_Siparis"].sum())
        toplam_maliyet = float(tablo["Siparis_Maliyeti"].sum())
        toplam_disi = float(tablo["Disi"].sum())
        toplam_belirsiz = float(tablo["Belirsiz"].sum())
        eksik_hacim = int(tablo["Hacim"].isna().sum())
        toplam_mikser = math.ceil(toplam_fireli / mikser_kapasitesi) if toplam_fireli > 0 else 0

        c1, c2, c3, c4, c5 = st.columns(5)
        c1.metric("Kesin Beton (Net)", f"{toplam_beton:,.2f} m³")
        c2.metric(
            f"Sipariş (%{fire_orani:g} Fireli)",
            f"{toplam_fireli:,.2f} m³",
            f"~{toplam_mikser} mikser ({mikser_kapasitesi:g} m³)",
            delta_color="off",
        )
        c3.metric("Sipariş Maliyeti", f"{toplam_maliyet:,.0f} TL")
        c4.metric("Belirsiz (Kontrol Et)", f"{toplam_belirsiz:,.2f} m³")
        c5.metric("Beton Dışı", f"{toplam_disi:,.2f} m³")

        if eksik_hacim > 0:
            st.warning(f"{eksik_hacim} elemanın hacim bilgisi modelde yok (Kalite Kontrol sekmesine bakın).")

        sekme1, sekme2, sekme3, sekme4 = st.tabs([
            "Metraj Tablosu",
            "Beton Sınıfı & Sipariş",
            "Kat Grafiği",
            f"Kalite Kontrol ({len(kontrol_satirlari)})",
        ])

        with sekme1:
            st.dataframe(ozet, hide_index=True)
            st.caption(
                "Malzeme adında 'concrete' veya 'beton' geçen kısımlar sayılır. "
                "IfcSlab olarak kayıtlı kazık ve kazık başlıkları ad/tip bilgisinden ayrıştırılır. "
                "Maliyet sütunu fireli sipariş hacmi × ilgili beton sınıfının birim fiyatı üzerinden hesaplanır."
            )

        with sekme2:
            st.subheader("Beton Dayanım Sınıfına Göre Sipariş Dökümü")
            st.dataframe(sinif_ozet, hide_index=True)
            if not sinif_ozet.empty:
                st.bar_chart(sinif_ozet.set_index("Beton_Sinifi")[["Net_Beton_m3", "Fireli_Siparis_m3"]])

            st.subheader("Kat Bazında Beton Siparişi ve Transmikser Sayısı")
            st.dataframe(kat_siparis, hide_index=True)
            st.caption(
                "Not: Satır bazlı transmikser adetleri her döküm grubu için yukarı yuvarlandığından, "
                "satır toplamları genel mikser sayısından birkaç adet fazla çıkabilir."
            )

        with sekme3:
            kat_grafik = ozet.groupby("Kat")[["Net_Beton_m3", "Belirsiz_m3", "Beton_Disi_m3"]].sum()
            st.bar_chart(kat_grafik)

        with sekme4:
            if kontrol_satirlari:
                kontrol_df = pd.DataFrame(kontrol_satirlari)
                kontrol_ozet = (
                    kontrol_df.groupby(["Durum", "Kat", "Atanan_Tur", "Beton_Sinifi", "Eleman_Adi", "Malzemeler"])
                    .agg(Adet=("GlobalId", "size"), Toplam_Hacim_m3=("Hacim_m3", "sum"))
                    .reset_index()
                    .sort_values("Toplam_Hacim_m3", ascending=False)
                )
                st.subheader("Özet Anomali / Kontrol Listesi")
                st.dataframe(kontrol_ozet, hide_index=True)
                with st.expander("Tüm Eleman Detayları (GlobalId bazlı)"):
                    st.dataframe(kontrol_df, hide_index=True)
            else:
                kontrol_df = pd.DataFrame(
                    columns=[
                        "Durum", "GlobalId", "Kat", "IFC_Sinifi", "Atanan_Tur",
                        "Beton_Sinifi", "Eleman_Adi", "Malzemeler", "Hacim_m3", "Aciklama",
                    ]
                )
                st.success("Kontrol gerektiren eleman bulunmadı.")

        # 3 sayfalı Excel raporu oluştur
        tampon = io.BytesIO()
        with pd.ExcelWriter(tampon, engine="openpyxl") as yazici:
            ozet.to_excel(yazici, index=False, sheet_name="Metraj")
            sinif_ozet.to_excel(yazici, index=False, sheet_name="Beton_Sinifi_Ozeti")
            kontrol_df.to_excel(yazici, index=False, sheet_name="Kalite_Kontrol")

            kalin = Font(bold=True)

            # 1) Metraj sayfası biçimlendirme + TOPLAM satırı
            sayfa = yazici.sheets["Metraj"]
            son_veri = len(ozet) + 1
            toplam_satiri = son_veri + 1
            sayfa.cell(row=toplam_satiri, column=1, value="TOPLAM").font = kalin
            for col_idx, col_harf in [(4, "D"), (5, "E"), (6, "F"), (7, "G"), (8, "H"), (9, "I"), (11, "K")]:
                hucre = sayfa.cell(
                    row=toplam_satiri,
                    column=col_idx,
                    value=f"=SUM({col_harf}2:{col_harf}{son_veri})",
                )
                hucre.font = kalin

            genislikler = {
                "A": 20, "B": 24, "C": 20, "D": 10, "E": 15,
                "F": 15, "G": 18, "H": 15, "I": 15, "J": 16, "K": 20,
            }
            for harf, genislik in genislikler.items():
                sayfa.column_dimensions[harf].width = genislik

            for satir in sayfa.iter_rows(min_row=2, max_row=toplam_satiri):
                satir[3].number_format = "#,##0"
                for hucre in satir[4:9]:
                    hucre.number_format = "#,##0.00"
                satir[9].number_format = "#,##0"
                satir[10].number_format = "#,##0"

            # 2) Beton_Sinifi_Ozeti sayfası biçimlendirme + TOPLAM satırı
            ssayfa = yazici.sheets["Beton_Sinifi_Ozeti"]
            if len(sinif_ozet) > 0:
                s_son = len(sinif_ozet) + 1
                s_top = s_son + 1
                ssayfa.cell(row=s_top, column=1, value="TOPLAM").font = kalin
                for col_idx, col_harf in [(2, "B"), (3, "C"), (4, "D"), (5, "E"), (6, "F"), (8, "H")]:
                    hucre = ssayfa.cell(
                        row=s_top,
                        column=col_idx,
                        value=f"=SUM({col_harf}2:{col_harf}{s_son})",
                    )
                    hucre.font = kalin
                for satir in ssayfa.iter_rows(min_row=2, max_row=s_top):
                    satir[1].number_format = "#,##0"
                    satir[2].number_format = "#,##0.00"
                    satir[3].number_format = "#,##0.00"
                    satir[4].number_format = "#,##0"
                    satir[5].number_format = "#,##0.00"
                    satir[6].number_format = "#,##0"
                    satir[7].number_format = "#,##0"

            s_genislikler = {"A": 22, "B": 14, "C": 16, "D": 18, "E": 18, "F": 15, "G": 16, "H": 20}
            for harf, genislik in s_genislikler.items():
                ssayfa.column_dimensions[harf].width = genislik

            # 3) Kalite_Kontrol sayfası biçimlendirme
            ksayfa = yazici.sheets["Kalite_Kontrol"]
            k_genislikler = {
                "A": 28, "B": 24, "C": 18, "D": 14, "E": 22,
                "F": 20, "G": 34, "H": 34, "I": 12, "J": 38,
            }
            for harf, genislik in k_genislikler.items():
                ksayfa.column_dimensions[harf].width = genislik
            for satir in ksayfa.iter_rows(min_row=2, min_col=9, max_col=9):
                for hucre in satir:
                    hucre.number_format = "#,##0.00"

        st.download_button(
            "Raporu indir (Excel - 3 Sayfa)",
            tampon.getvalue(),
            file_name="beton_metraji.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.warning("Bu modelde yapısal eleman bulunamadı.")
