import io
import tempfile
import pandas as pd
import streamlit as st
import ifcopenshell
import ifcopenshell.util.element as el
from openpyxl.styles import Font


def betonsu(malzeme):
    ad = (malzeme.Name or "").lower() if malzeme else ""
    return "concrete" in ad or "beton" in ad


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
            # Karışık katmanlı yapıda herhangi bir katmanın kalınlığı 0/eksikse oran güvenilir değil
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


def hacim_oku(eleman):
    """Önce NetVolume, yoksa GrossVolume değerini okur."""
    miktar = el.get_psets(eleman, qtos_only=True)
    for anahtar in ("NetVolume", "GrossVolume"):
        for q in miktar.values():
            if anahtar in q and q[anahtar] is not None:
                return float(q[anahtar]), anahtar
    return None, ""


st.set_page_config(page_title="Beton Metrajı", layout="wide")
st.title("Beton Metrajı")

fiyat = st.number_input("Beton birim fiyatı (TL/m3)", value=3000, min_value=0)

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
    mc1.metric("Toplam beton (CSV)", f"{katlar.sum():.2f} m3")
    mc2.metric("Maliyet (CSV)", f"{katlar.sum() * fiyat:,.0f} TL")
    st.bar_chart(katlar)

st.header("IFC Modelinden Beton Metrajı ve Kalite Kontrol")
yuklenen = st.file_uploader("IFC dosyası yükle", type="ifc")

if yuklenen:
    with tempfile.NamedTemporaryFile(suffix=".ifc") as gecici:
        gecici.write(yuklenen.getvalue())
        gecici.flush()
        model = ifcopenshell.open(gecici.name)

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

            hacim, hacim_kaynagi = hacim_oku(eleman)
            oran, oran_notu = beton_orani(eleman)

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

            if hacim_kaynagi == "GrossVolume":
                notlar.append("NetVolume yok, GrossVolume kullanıldı")

            satirlar.append({
                "Kat": kat_adi,
                "Tür": tur_adi,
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
                    "Eleman_Adi": ad,
                    "Malzemeler": malzeme_listesi,
                    "Hacim_m3": round(hacim, 3) if hacim is not None else None,
                    "Aciklama": "; ".join(n for n in notlar if n),
                })

    if satirlar:
        tablo = pd.DataFrame(satirlar)
        ozet = (
            tablo.groupby(["Kat", "Tür"])
            .agg(
                Adet=("Tür", "size"),
                Toplam_m3=("Hacim", "sum"),
                Beton_m3=("Beton", "sum"),
                Beton_Disi_m3=("Disi", "sum"),
                Belirsiz_m3=("Belirsiz", "sum"),
            )
            .reset_index()
        )
        ozet["Beton_Maliyeti_TL"] = ozet["Beton_m3"] * fiyat

        toplam_beton = float(tablo["Beton"].sum())
        toplam_disi = float(tablo["Disi"].sum())
        toplam_belirsiz = float(tablo["Belirsiz"].sum())
        eksik_hacim = int(tablo["Hacim"].isna().sum())

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Kesin Beton", f"{toplam_beton:,.2f} m3")
        c2.metric("Tahmini Beton Maliyeti", f"{toplam_beton * fiyat:,.0f} TL")
        c3.metric("Belirsiz (Kontrol Et)", f"{toplam_belirsiz:,.2f} m3")
        c4.metric("Beton Dışı", f"{toplam_disi:,.2f} m3")

        if eksik_hacim > 0:
            st.warning(f"{eksik_hacim} elemanın hacim bilgisi modelde yok (Kalite Kontrol sekmesine bakın).")

        sekme1, sekme2, sekme3 = st.tabs([
            "Metraj Tablosu",
            "Kat Grafiği",
            f"Kalite Kontrol ({len(kontrol_satirlari)})",
        ])

        with sekme1:
            st.dataframe(ozet, hide_index=True)
            st.caption(
                "Malzeme adında 'concrete' veya 'beton' geçen kısımlar sayılır. "
                "IfcSlab olarak kayıtlı kazık ve kazık başlıkları ad/tip bilgisinden ayrıştırılır. "
                "Katman oranı belirsiz karışık elemanlar 'Belirsiz' olarak işaretlenir."
            )

        with sekme2:
            kat_grafik = ozet.groupby("Kat")[["Beton_m3", "Belirsiz_m3", "Beton_Disi_m3"]].sum()
            st.bar_chart(kat_grafik)

        with sekme3:
            if kontrol_satirlari:
                kontrol_df = pd.DataFrame(kontrol_satirlari)
                kontrol_ozet = (
                    kontrol_df.groupby(["Durum", "Kat", "Atanan_Tur", "Eleman_Adi", "Malzemeler"])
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
                    columns=["Durum", "GlobalId", "Kat", "IFC_Sinifi", "Atanan_Tur",
                             "Eleman_Adi", "Malzemeler", "Hacim_m3", "Aciklama"]
                )
                st.success("Kontrol gerektiren eleman bulunmadı.")

        # 2 sayfalı Excel raporu oluştur
        tampon = io.BytesIO()
        with pd.ExcelWriter(tampon, engine="openpyxl") as yazici:
            ozet.to_excel(yazici, index=False, sheet_name="Metraj")
            kontrol_df.to_excel(yazici, index=False, sheet_name="Kalite_Kontrol")

            sayfa = yazici.sheets["Metraj"]
            son_veri_satiri = len(ozet) + 1
            toplam_satiri = son_veri_satiri + 1
            kalin = Font(bold=True)

            sayfa.cell(row=toplam_satiri, column=1, value="TOPLAM").font = kalin
            for col_idx, col_harf in [(3, "C"), (4, "D"), (5, "E"), (6, "F"), (7, "G"), (8, "H")]:
                hucre = sayfa.cell(
                    row=toplam_satiri,
                    column=col_idx,
                    value=f"=SUM({col_harf}2:{col_harf}{son_veri_satiri})",
                )
                hucre.font = kalin

            genislikler = {"A": 20, "B": 24, "C": 10, "D": 15, "E": 15, "F": 16, "G": 15, "H": 20}
            for harf, genislik in genislikler.items():
                sayfa.column_dimensions[harf].width = genislik

            for satir in sayfa.iter_rows(min_row=2, max_row=toplam_satiri):
                satir[2].number_format = "#,##0"
                for hucre in satir[3:7]:
                    hucre.number_format = "#,##0.00"
                satir[7].number_format = "#,##0"

            ksayfa = yazici.sheets["Kalite_Kontrol"]
            k_genislikler = {"A": 22, "B": 24, "C": 18, "D": 14, "E": 22, "F": 34, "G": 34, "H": 12, "I": 34}
            for harf, genislik in k_genislikler.items():
                ksayfa.column_dimensions[harf].width = genislik
            for satir in ksayfa.iter_rows(min_row=2, min_col=8, max_col=8):
                for hucre in satir:
                    hucre.number_format = "#,##0.00"

        st.download_button(
            "Raporu indir (Excel - 2 Sayfa)",
            tampon.getvalue(),
            file_name="beton_metraji.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.warning("Bu modelde yapısal eleman bulunamadı.")
