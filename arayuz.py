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
