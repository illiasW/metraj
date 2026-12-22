import pandas as pd
import streamlit as st

st.title("Beton Metrajı")

veri = pd.read_csv("elemanlar.csv")
veri = st.data_editor(veri, num_rows="dynamic")
fiyat = st.number_input("Beton birim fiyatı (TL/m3)", value=3000, min_value=0)

sutunlar = ["en", "derinlik", "boy", "adet", "kat"]
sayilar = veri[sutunlar].apply(pd.to_numeric, errors="coerce")
hatali = sayilar.isna().any(axis=1)
if hatali.any():
    st.warning(f"{hatali.sum()} satır eksik ya da hatalı, hesaba katılmadı.")

s = sayilar[~hatali].copy()
s["Beton (m3)"] = s["en"] * s["derinlik"] * s["boy"] * s["adet"]
katlar = s.groupby("kat")["Beton (m3)"].sum()
toplam = katlar.sum()

st.metric("Toplam beton", f"{toplam:.2f} m3")
st.metric("Maliyet", f"{toplam * fiyat:,.0f} TL")
st.bar_chart(katlar)

import tempfile
import ifcopenshell
import ifcopenshell.util.element as el

st.header("IFC modelinden kolon metrajı")
yuklenen = st.file_uploader("IFC dosyası yükle", type="ifc")

if yuklenen:
    with tempfile.NamedTemporaryFile(suffix=".ifc") as gecici:
        gecici.write(yuklenen.getvalue())
        gecici.flush()
        model = ifcopenshell.open(gecici.name)

    satirlar = []
    for kolon in model.by_type("IfcColumn"):
        yer = el.get_container(kolon)
        miktar = el.get_psets(kolon, qtos_only=True)
        hacimler = [q["NetVolume"] for q in miktar.values() if "NetVolume" in q]
        satirlar.append({"Kat": yer.Name if yer else "Belirsiz",
                         "Hacim": hacimler[0] if hacimler else None})

    if satirlar:
        tablo = pd.DataFrame(satirlar)
        ozet = tablo.groupby("Kat")["Hacim"].agg(Kolon="size", Beton_m3="sum")
        st.dataframe(ozet)
        st.metric("Kolon betonu", f"{ozet['Beton_m3'].sum():.2f} m3")
        st.metric("Hacmi olmayan kolon", int(tablo["Hacim"].isna().sum()))
    else:
        st.warning("Bu modelde kolon yok.")
