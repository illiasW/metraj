import io
import tempfile
import pandas as pd
import streamlit as st
import ifcopenshell
import ifcopenshell.util.element as el


def betonsu(malzeme):
    ad = (malzeme.Name or "").lower() if malzeme else ""
    return "concrete" in ad or "beton" in ad


def beton_orani(eleman):
    """Elemanın hacminin ne kadarı beton (0 ile 1 arası)."""
    m = el.get_material(eleman, should_skip_usage=True)
    if m and m.is_a("IfcMaterialLayerSet"):
        toplam = sum(k.LayerThickness for k in m.MaterialLayers)
        beton = sum(k.LayerThickness for k in m.MaterialLayers if betonsu(k.Material))
        return beton / toplam if toplam else 0
    if m and m.is_a("IfcMaterialConstituentSet"):
        parcalar = m.MaterialConstituents or []
        betonlar = [p for p in parcalar if betonsu(p.Material)]
        if not betonlar:
            return 0
        if len(betonlar) == len(parcalar):
            return 1
        if all(p.Fraction is not None for p in betonlar):
            return sum(p.Fraction for p in betonlar)
        return None  # karışık malzeme, oran yazılmamış
    return 1 if any(betonsu(x) for x in el.get_materials(eleman)) else 0


st.title("Beton Metrajı")

veri = pd.read_csv("elemanlar.csv")
veri = st.data_editor(veri, num_rows="dynamic")
fiyat = st.number_input("Beton birim fiyatı (TL/m3)", value=3000, min_value=0)

sayilar = veri[["en", "derinlik", "boy", "adet", "kat"]].apply(pd.to_numeric, errors="coerce")
hatali = sayilar.isna().any(axis=1)
if hatali.any():
    st.warning(f"{hatali.sum()} satır eksik ya da hatalı, hesaba katılmadı.")

s = sayilar[~hatali].copy()
s["Beton (m3)"] = s["en"] * s["derinlik"] * s["boy"] * s["adet"]
katlar = s.groupby("kat")["Beton (m3)"].sum()
st.metric("Toplam beton", f"{katlar.sum():.2f} m3")
st.metric("Maliyet", f"{katlar.sum() * fiyat:,.0f} TL")
st.bar_chart(katlar)

st.header("IFC modelinden beton metrajı")
yuklenen = st.file_uploader("IFC dosyası yükle", type="ifc")

if yuklenen:
    with tempfile.NamedTemporaryFile(suffix=".ifc") as gecici:
        gecici.write(yuklenen.getvalue())
        gecici.flush()
        model = ifcopenshell.open(gecici.name)

    satirlar = []
    for tur, ad in [("IfcColumn", "Kolon"), ("IfcBeam", "Kiriş"), ("IfcSlab", "Döşeme/Temel")]:
        for eleman in model.by_type(tur):
            yer = el.get_container(eleman)
            miktar = el.get_psets(eleman, qtos_only=True)
            hacimler = [q["NetVolume"] for q in miktar.values() if "NetVolume" in q]
            hacim = hacimler[0] if hacimler else None
            oran = beton_orani(eleman)
            beton, disi, belirsiz = None, None, None
            if hacim is not None and oran is None:
                belirsiz = hacim
            elif hacim is not None:
                beton, disi = hacim * oran, hacim * (1 - oran)
            satirlar.append({"Kat": yer.Name if yer else "Belirsiz", "Tür": ad,
                             "Hacim": hacim, "Beton": beton,
                             "Disi": disi, "Belirsiz": belirsiz})

    if satirlar:
        tablo = pd.DataFrame(satirlar)
        ozet = tablo.groupby(["Kat", "Tür"]).agg(
            Adet=("Tür", "size"), Toplam_m3=("Hacim", "sum"), Beton_m3=("Beton", "sum"),
            Belirsiz_m3=("Belirsiz", "sum"))
        st.dataframe(ozet)
        st.metric("IFC beton hacmi", f"{tablo['Beton'].sum():.2f} m3")
        st.metric("Beton dışı (sayılmadı)", f"{tablo['Disi'].sum():.2f} m3")
        st.metric("Belirsiz (elle kontrol et)", f"{tablo['Belirsiz'].sum():.2f} m3")
        st.metric("Hacmi olmayan eleman", int(tablo["Hacim"].isna().sum()))
        st.caption("Malzeme adında 'concrete' ya da 'beton' geçen kısımlar sayılır. "
                   "Katmanlı elemanlarda pay, katman kalınlığına göre hesaplanır. "
                   "Oranı yazılmamış karışık malzemeler 'belirsiz' sayılır.")
    else:
        st.warning("Bu modelde kolon, kiriş ya da döşeme yok.")

    if satirlar:
        tampon = io.BytesIO()
        with pd.ExcelWriter(tampon, engine="openpyxl") as yazici:
            ozet.reset_index().to_excel(yazici, index=False, sheet_name="Metraj")
            sayfa = yazici.sheets["Metraj"]
            for harf in "ABCDEF":
                sayfa.column_dimensions[harf].width = 18
            for satir in sayfa.iter_rows(min_row=2, min_col=4):
                for hucre in satir:
                    hucre.number_format = "0.00"
        st.download_button("Raporu indir (Excel)", tampon.getvalue(),
                           file_name="beton_metraji.xlsx")
