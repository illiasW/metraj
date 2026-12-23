import io
import math
import os
import re
import tempfile
import xml.etree.ElementTree as ET
import numpy as np
import pandas as pd
import streamlit as st
import ifcopenshell
import ifcopenshell.util.element as el
from openpyxl.styles import Font

try:
    import altair as alt
except ImportError:
    alt = None


SI_HACIM_CARPANLARI = {
    None: (1.0, "m³"),
    "DECI": (1e-3, "dm³ → m³"),
    "CENTI": (1e-6, "cm³ → m³"),
    "MILLI": (1e-9, "mm³ → m³"),
}

SI_ALAN_CARPANLARI = {
    None: (1.0, "m²"),
    "DECI": (1e-2, "dm² → m²"),
    "CENTI": (1e-4, "cm² → m²"),
    "MILLI": (1e-6, "mm² → m²"),
}

SI_UZUNLUK_CARPANLARI = {
    None: (1.0, "m"),
    "DECI": (1e-1, "dm → m"),
    "CENTI": (1e-2, "cm → m"),
    "MILLI": (1e-3, "mm → m"),
}

# IFC'de SI kütle taban birimi GRAM'dır (KILO + GRAM = kg)
SI_KUTLE_CARPANLARI = {
    "KILO": (1.0, "kg"),
    None: (1e-3, "g → kg"),
    "MILLI": (1e-6, "mg → kg"),
    "MEGA": (1000.0, "ton → kg"),
}

CELIK_YOGUNLUK = 7850.0  # kg/m³ (donatı çeliği)

STANDART_C_SINIFLARI = {"16", "20", "25", "30", "35", "40", "45", "50", "55", "60"}

VARSAYILAN_DONATI_ORANLARI = {
    "Kolon": 130,
    "Kiriş": 110,
    "Döşeme": 85,
    "Duvar/Perde": 100,
    "Temel": 90,
    "Temel (Kazık Başlığı)": 90,
    "Kazık": 100,
}

IFC_TURLERI = [
    ("IfcColumn", "Kolon"),
    ("IfcBeam", "Kiriş"),
    ("IfcSlab", "Döşeme"),
    ("IfcWall", "Duvar/Perde"),
    ("IfcFooting", "Temel"),
    ("IfcPile", "Kazık"),
]


YIGMA_HARIC_KELIMELER = (
    "concrete block",
    "masonry",
    "cmu",
    "briket",
    "concrete masonry",
)

VARSAYILAN_MALZEME_ADLARI = {
    "",
    "<unnamed>",
    "unnamed",
    "default",
    "default wall",
    "default roof",
    "default floor",
    "default slab",
    "by category",
    "unknown",
    "none",
    "tanımsız",
}


def dosya_koku(dosya_adi, varsayilan="model"):
    """Yüklenen IFC dosya adından Excel çıktısı için temiz bir dosya kökü üretir."""
    if not dosya_adi:
        return varsayilan
    kok, _ = os.path.splitext(os.path.basename(dosya_adi))
    kok = re.sub(r"[^\w\-ğüşöçıİĞÜŞÖÇ]+", "_", kok).strip("_")
    return kok or varsayilan


def betonsu(malzeme):
    ad = (malzeme.Name or "").lower() if malzeme else ""
    if any(k in ad for k in YIGMA_HARIC_KELIMELER):
        return False
    return "concrete" in ad or "beton" in ad


MEMBRAN_KELIMELER = (
    "damp-proof",
    "damp proof",
    "dampproof",
    "dpm",
    "vapor",
    "vapour",
    "membrane",
    "membran",
    "nem kesici",
    "nem yalıtım",
    "nem yalitim",
    "buhar kesici",
    "buhar dengeleyici",
    "su yalıtım",
    "su yalitim",
    "waterproof",
    "bitüm",
    "bitum",
    "bitumen",
    "polyethylene",
    "polietilen",
    "geotextile",
    "geotekstil",
    "air barrier",
    "hava bariyeri",
    "foil",
    "felt",
    "keçe",
    "kece",
    "primer",
    "astar",
    "paint",
    "boya",
)


def varsayilan_malzeme_mi(malzeme):
    ad = (malzeme.Name or "").strip().lower() if malzeme else ""
    return ad in VARSAYILAN_MALZEME_ADLARI or ad.startswith("default ")


def membran_mi(katman):
    """0 kalınlıklı nem/buhar kesici membran katmanlarını yapısal katmanlardan ayırır."""
    parcalar = []
    malzeme = getattr(katman, "Material", None)
    if malzeme and getattr(malzeme, "Name", None):
        parcalar.append(str(malzeme.Name))
    for alan in ("Name", "Category", "Description"):
        val = getattr(katman, alan, None)
        if val:
            parcalar.append(str(val))
    metin = " ".join(parcalar).lower()
    return any(k in metin for k in MEMBRAN_KELIMELER)


def birim_carpani_oku(model, unit_type, si_tablo, si_adi, varsayilan_etiket):
    """IFC modelinin hacim/alan birimini algılayıp SI (m³ / m²) dönüşüm çarpanını döndürür."""
    try:
        for atama in model.by_type("IfcUnitAssignment"):
            for birim in atama.Units or []:
                if getattr(birim, "UnitType", None) != unit_type:
                    continue
                if birim.is_a("IfcSIUnit") and getattr(birim, "Name", None) == si_adi:
                    return si_tablo.get(getattr(birim, "Prefix", None), (1.0, varsayilan_etiket))
                if birim.is_a("IfcConversionBasedUnit"):
                    birim_adi = getattr(birim, "Name", "Özel Birim") or "Özel Birim"
                    faktor = getattr(birim, "ConversionFactor", None)
                    if faktor and getattr(faktor, "ValueComponent", None) is not None:
                        deger = getattr(faktor.ValueComponent, "wrappedValue", faktor.ValueComponent)
                        hedef = getattr(faktor, "UnitComponent", None)
                        si_carpan = 1.0
                        if hedef and hedef.is_a("IfcSIUnit"):
                            si_carpan = si_tablo.get(getattr(hedef, "Prefix", None), (1.0, ""))[0]
                        return float(deger) * si_carpan, f"{birim_adi} → {varsayilan_etiket}"
    except Exception:
        pass
    return 1.0, f"{varsayilan_etiket} (varsayılan)"


def hacim_birim_carpani(model):
    return birim_carpani_oku(model, "VOLUMEUNIT", SI_HACIM_CARPANLARI, "CUBIC_METRE", "m³")


def alan_birim_carpani(model):
    return birim_carpani_oku(model, "AREAUNIT", SI_ALAN_CARPANLARI, "SQUARE_METRE", "m²")


def uzunluk_birim_carpani(model):
    return birim_carpani_oku(model, "LENGTHUNIT", SI_UZUNLUK_CARPANLARI, "METRE", "m")


def kutle_birim_carpani(model):
    return birim_carpani_oku(model, "MASSUNIT", SI_KUTLE_CARPANLARI, "GRAM", "kg")


def metinden_dayanim_bul(metin, kisa_c_izni=True):
    """Metin içinden beton dayanım sınıfını (C30/37, 28 MPa, 4000 PSI, C30 vb.) ayıklar."""
    if not metin:
        return None
    s = str(metin)

    eslesme = re.search(r"\bC\s*(\d{2})\s*/\s*(\d{2})\b", s, flags=re.IGNORECASE)
    if eslesme:
        return f"C{eslesme.group(1)}/{eslesme.group(2)}"

    eslesme = re.search(r"(\d+(?:[.,]\d+)?)\s*mpa\b", s, flags=re.IGNORECASE)
    if eslesme:
        sayi = float(eslesme.group(1).replace(",", "."))
        temiz = str(int(sayi)) if sayi.is_integer() else f"{sayi:g}"
        return f"{temiz} MPa"

    eslesme = re.search(r"(\d{3,5})\s*psi\b", s, flags=re.IGNORECASE)
    if eslesme:
        return f"{eslesme.group(1)} PSI"

    if kisa_c_izni:
        eslesme = re.search(r"\bC(\d{2})\b", s, flags=re.IGNORECASE)
        if eslesme and eslesme.group(1) in STANDART_C_SINIFLARI:
            return f"C{eslesme.group(1)}"

    return None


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
        if not beton_var:
            if katmanlar and all(varsayilan_malzeme_mi(k.Material) for k in katmanlar):
                return None, "Varsayılan/isimsiz katman malzemesi"
            return 0.0, ""

        # 0 kalınlıklı nem/buhar membran katmanları (örn. Damp-proofing) hacim kaplamaz;
        # bunları kalınlık kontrolünden hariç tut, gerçek yapısal/kaplama katmanlarını koru.
        membran_atlandi = False
        etkin_katmanlar = []
        for k in katmanlar:
            kalinlik = float(k.LayerThickness or 0)
            if kalinlik <= 0 and (not betonsu(k.Material)) and membran_mi(k):
                membran_atlandi = True
                continue
            etkin_katmanlar.append(k)

        etkin_disi_var = any(not betonsu(k.Material) for k in etkin_katmanlar)
        if etkin_disi_var:
            if any(float(k.LayerThickness or 0) <= 0 for k in etkin_katmanlar):
                return None, "Kompozit katmanda kalınlık eksik"

        toplam = sum(float(k.LayerThickness or 0) for k in etkin_katmanlar)
        beton = sum(float(k.LayerThickness or 0) for k in etkin_katmanlar if betonsu(k.Material))
        if toplam <= 0:
            return None, "Katman toplam kalınlığı sıfır"

        oran = beton / toplam
        notlar = []
        if etkin_disi_var:
            notlar.append("Katman kalınlığına göre hesaplandı")
        if membran_atlandi:
            notlar.append("0 mm membran katmanı hariç")
        return oran, "; ".join(notlar)

    if m and m.is_a("IfcMaterialConstituentSet"):
        parcalar = m.MaterialConstituents or []
        betonlar = [p for p in parcalar if betonsu(p.Material)]
        if not betonlar:
            if parcalar and all(varsayilan_malzeme_mi(p.Material) for p in parcalar):
                return None, "Varsayılan/isimsiz bileşen malzemesi"
            return 0.0, ""
        if len(betonlar) == len(parcalar):
            return 1.0, ""
        if all(p.Fraction is not None for p in betonlar):
            return sum(p.Fraction for p in betonlar), "Malzeme oranına göre hesaplandı"
        return None, "Karışık malzeme, beton oranı yazılmamış"

    malzemeler = el.get_materials(eleman)
    if not malzemeler:
        return None, "Malzeme tanımlanmamış"
    if all(varsayilan_malzeme_mi(x) for x in malzemeler):
        return None, "Varsayılan/isimsiz malzeme tanımlı"
    beton_sayisi = sum(1 for x in malzemeler if betonsu(x))
    if beton_sayisi == 0:
        return 0.0, ""
    if beton_sayisi == len(malzemeler):
        return 1.0, ""
    return None, "Birden fazla malzeme var, oran belirsiz"


def beton_sinifi_oku(eleman, oran):
    """Elemanın beton dayanım sınıfını malzeme adları ve özellik setlerinden okur."""
    if oran == 0.0:
        return "Beton Dışı"

    siniflar = []
    for malzeme in el.get_materials(eleman):
        if betonsu(malzeme):
            bulunan = metinden_dayanim_bul(malzeme.Name, kisa_c_izni=True)
            if bulunan and bulunan not in siniflar:
                siniflar.append(bulunan)
    if siniflar:
        return " / ".join(siniflar)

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

    bulunan = metinden_dayanim_bul(f"{eleman_adi(eleman)} {eleman.Name or ''}", kisa_c_izni=False)
    if bulunan:
        return bulunan

    return "Sınıf Belirtilmemiş"


def hacim_oku(qtolar, carpan=1.0):
    """Önce NetVolume, yoksa GrossVolume değerini okur ve m³ cinsine çevirir."""
    for anahtar in ("NetVolume", "GrossVolume"):
        for q in qtolar.values():
            if anahtar in q and q[anahtar] is not None:
                return float(q[anahtar]) * carpan, anahtar
    return None, ""


def kalip_alani_qto_oku(qtolar, tur_adi, alan_carpani=1.0, uzunluk_carpani=1.0, hacim_m3=None):
    """Eleman türüne uygun kalıp temas alanını (m²) IFC Qto özelliklerinden okur."""
    def bul(anahtarlar):
        for anahtar in anahtarlar:
            for q in qtolar.values():
                if anahtar in q and q[anahtar] is not None and float(q[anahtar]) > 0:
                    return float(q[anahtar]), anahtar
        return None, ""

    if tur_adi == "Duvar/Perde":
        val, anahtar = bul(("NetSideArea", "GrossSideArea"))
        if val is not None:
            return val * 2.0 * alan_carpani, f"2×{anahtar}"
        return None, ""

    if tur_adi == "Döşeme":
        val, anahtar = bul(("NetArea", "GrossArea"))
        if val is not None:
            # Kenar kalıbı: çevre × kalınlık (yalnızca bu alanlardan hesaplanır)
            olculer = {"q": {k: v for q in qtolar.values() for k, v in q.items()
                             if k in ("Perimeter", "NetArea", "GrossArea")}}
            kenar, _ = kalip_alani_qto_oku(olculer, "Temel", alan_carpani, uzunluk_carpani, hacim_m3)
            if kenar is not None:
                return val * alan_carpani + kenar, f"{anahtar}+kenar"
            return val * alan_carpani, anahtar
        return None, ""

    if tur_adi in ("Temel", "Temel (Kazık Başlığı)"):
        val, anahtar = bul(("OuterSurfaceArea", "NetSideArea", "GrossSideArea"))
        if val is not None:
            return val * alan_carpani, anahtar
        # Çevre × kalınlık (Hacim / Alan) ile yan kalıp hesabı
        cevre, _ = bul(("Perimeter",))
        alan, _ = bul(("NetArea", "GrossArea"))
        if cevre is not None and alan is not None and hacim_m3 is not None and alan > 0:
            alan_m2 = alan * alan_carpani
            cevre_m = cevre * uzunluk_carpani
            # Bazı IFC dışa aktarımlarında LENGTHUNIT ile Perimeter birimi tutarsız (mm/m) olabilir;
            # izoperimetrik sınır (P >= 2*sqrt(pi*A) ≈ 3.54*sqrt(A)) ile otomatik düzeltme:
            kok_alan = math.sqrt(alan_m2) if alan_m2 > 0 else 0.0
            kaynak_etiketi = "Çevre×Kalınlık"
            if kok_alan > 0:
                p_orani = cevre_m / kok_alan
                if p_orani > 100.0 and (cevre_m / 1000.0) / kok_alan >= 3.0:
                    cevre_m = cevre_m / 1000.0
                    kaynak_etiketi = "Çevre×Kalınlık (mm→m)"
                elif p_orani < 3.0 and (cevre_m * 1000.0) / kok_alan <= 50.0:
                    cevre_m = cevre_m * 1000.0
                    kaynak_etiketi = "Çevre×Kalınlık (m→mm)"
            kalinlik_m = hacim_m3 / alan_m2 if alan_m2 > 0 else 0.0
            if kalinlik_m > 0:
                return cevre_m * kalinlik_m, kaynak_etiketi
        return None, ""

    if tur_adi in ("Kolon", "Kiriş", "Kazık"):
        val, anahtar = bul(("OuterSurfaceArea", "NetSideArea", "GrossSideArea", "NetSurfaceArea", "GrossSurfaceArea"))
        if val is not None:
            return val * alan_carpani, anahtar
        return None, ""

    return None, ""


def mesh_hacim_ve_kalip(verts, faces, tur_adi):
    """Üçgen ağdan (m cinsinden) hacim (m³) ve eleman türüne göre kalıp alanı (m²) hesaplar."""
    if len(verts) == 0 or len(faces) == 0:
        return None, None
    v = np.asarray(verts, dtype=float).reshape(-1, 3)
    f = np.asarray(faces, dtype=int).reshape(-1, 3)
    v0, v1, v2 = v[f[:, 0]], v[f[:, 1]], v[f[:, 2]]
    cross = np.cross(v1 - v0, v2 - v0)

    # İşaretli tetrahedron hacmi (kapalı 3B mesh)
    hacim = abs(float(np.sum(np.einsum("ij,ij->i", v0, cross)) / 6.0))

    # Üçgen alanları ve birim normaller ile kalıp yüzeyi
    norm_uzunluk = np.linalg.norm(cross, axis=1)
    gecerli = norm_uzunluk > 1e-12
    if not np.any(gecerli):
        return (hacim if hacim > 1e-9 else None), None

    alanlar = 0.5 * norm_uzunluk[gecerli]
    nz = cross[gecerli, 2] / norm_uzunluk[gecerli]

    if tur_adi == "Döşeme":
        kalip = float(np.sum(alanlar[nz < -0.5]))
    elif tur_adi == "Kiriş":
        kalip = float(np.sum(alanlar[nz < 0.3]))  # yan yüzler + alt yüz
    else:
        # Kolon, Duvar/Perde, Temel, Kazık: düşey yan yüzler
        kalip = float(np.sum(alanlar[np.abs(nz) < 0.3]))

    return (hacim if hacim > 1e-9 else None), (kalip if kalip > 1e-6 else None)


def geometri_ayarlari_olustur():
    """ifcopenshell.geom ayar nesnesini güvenli biçimde hazırlar."""
    try:
        import ifcopenshell.geom as geom
        ayar = geom.settings()
        try:
            ayar.set("use-world-coords", True)
        except Exception:
            ayar.set(ayar.USE_WORLD_COORDS, True)
        return geom, ayar
    except Exception:
        return None, None


def geometriden_hesapla(eleman, tur_adi, geom_mod, geom_ayar):
    """Qto verisi eksik olan eleman için 3B geometriden hacim (m³) ve kalıp alanı (m²) hesaplar."""
    if geom_mod is None or geom_ayar is None:
        return None, None
    try:
        sekil = geom_mod.create_shape(geom_ayar, eleman)
        geometri = sekil.geometry
        return mesh_hacim_ve_kalip(geometri.verts, geometri.faces, tur_adi)
    except Exception:
        return None, None


def cap_mm_normalize(deger, uzunluk_carpani=1.0):
    """IFC'den okunan donatı çapını mm cinsine çevirir (4..60 mm aralığı korumasıyla)."""
    if deger is None:
        return None
    try:
        v = float(deger)
    except (TypeError, ValueError):
        return None
    if v <= 0:
        return None
    mm = v * uzunluk_carpani * 1000.0
    # Bazı ihracatlarda çap doğrudan mm ya da m yazılmış olabilir
    if mm < 2.0 and 4.0 <= v <= 60.0:
        mm = v
    elif mm > 100.0 and 4.0 <= mm / 1000.0 <= 60.0:
        mm = mm / 1000.0
    elif mm < 2.0 and 4.0 <= mm * 1000.0 <= 60.0:
        mm = mm * 1000.0
    return round(mm, 1) if 3.0 <= mm <= 80.0 else None


def metinden_cap_mm_bul(metin):
    """Donatı ad/tip/referans metninden çap (mm) tahmin eder (örn. 12mm, 12M, N16, Ø14, D20)."""
    if not metin:
        return None
    s = str(metin)
    # 1) 12mm, 16 mm, 12.5mm
    m = re.search(r"(\d{1,2}(?:[.,]5)?)\s*mm\b", s, flags=re.IGNORECASE)
    if m:
        val = float(m.group(1).replace(",", "."))
        if 4.0 <= val <= 50.0:
            return val
    # 2) Ø12, Q12, N16, T16, H12, D16, R10, B12, 12M
    m = re.search(r"(?:[ØøΦφNTHDRQ]\s*(\d{1,2})\b|\b(\d{1,2})M\b)", s)
    if m:
        val = float(m.group(1) or m.group(2))
        if 6.0 <= val <= 50.0:
            return val
    return None


def donati_host_ve_kat_bul(eleman):
    """Donatının bağlı olduğu katı ve (varsa) taşıyıcı eleman türünü bulur."""
    kat_adi = None
    host_tur = "Belirtilmemiş"
    ifc_tur_esleme = dict(IFC_TURLERI)

    try:
        yer = el.get_container(eleman)
        if yer and getattr(yer, "Name", None):
            kat_adi = yer.Name
    except Exception:
        pass

    # IfcRelAggregates / IfcRelNests üzerinden bağlı üst elemanı kontrol et
    try:
        ust = el.get_aggregate(eleman)
        if ust is None:
            for rel in getattr(eleman, "Decomposes", []) or []:
                ust = getattr(rel, "RelatingObject", None)
                if ust is not None:
                    break
        if ust is not None:
            for sinif, tur_ad in ifc_tur_esleme.items():
                if ust.is_a(sinif):
                    host_tur, _ = eleman_turu(ust, tur_ad)
                    break
            if not kat_adi:
                ust_yer = el.get_container(ust)
                if ust_yer and getattr(ust_yer, "Name", None):
                    kat_adi = ust_yer.Name
    except Exception:
        pass

    return kat_adi or "Belirsiz", host_tur



def profil_cap_mm_bul(eleman, uzunluk_carpani=1.0):
    """IfcReinforcingBarType, HasAssociations (TypeObject) ve Representation (SweptDiskSolid / CircleProfile) üzerinden çap (mm) arar."""
    # 1) IfcRelDefinesByType üzerinden tip nesnesi
    try:
        for rel in getattr(eleman, "IsDefinedBy", []) or []:
            if rel.is_a("IfcRelDefinesByType"):
                tip = getattr(rel, "RelatingType", None)
                if tip is not None:
                    cap = cap_mm_normalize(getattr(tip, "NominalDiameter", None), uzunluk_carpani)
                    if cap is not None:
                        return cap, "Type.NominalDiameter"
                    # Tip Pset'lerinde çap
                    for p in (el.get_psets(tip) or {}).values():
                        if isinstance(p, dict):
                            for k, v in p.items():
                                kl = str(k).lower()
                                if "diameter" in kl or "çap" in kl or "cap" in kl:
                                    cap = cap_mm_normalize(v, uzunluk_carpani)
                                    if cap is not None:
                                        return cap, "Type.Pset"
                    # Tip adında çap
                    cap = metinden_cap_mm_bul(getattr(tip, "Name", "") or "")
                    if cap is not None:
                        return cap, "Type.Name"
                    # Tip RepresentationMaps içindeki SweptDiskSolid / CircleProfile
                    for rep_map in getattr(tip, "RepresentationMaps", []) or []:
                        mapped = getattr(rep_map, "MappedRepresentation", None)
                        for item in getattr(mapped, "Items", []) or []:
                            if item.is_a("IfcSweptDiskSolid"):
                                r = getattr(item, "Radius", None)
                                if r is not None:
                                    cap = cap_mm_normalize(float(r) * 2.0, uzunluk_carpani)
                                    if cap is not None:
                                        return cap, "Type.SweptDiskSolid"
    except Exception:
        pass

    # 2) Doğrudan eleman Representation içindeki IfcSweptDiskSolid
    try:
        rep = getattr(eleman, "Representation", None)
        for r_item in getattr(rep, "Representations", []) or []:
            for item in getattr(r_item, "Items", []) or []:
                if item.is_a("IfcSweptDiskSolid"):
                    r = getattr(item, "Radius", None)
                    if r is not None:
                        cap = cap_mm_normalize(float(r) * 2.0, uzunluk_carpani)
                        if cap is not None:
                            return cap, "Geom.SweptDiskSolid"
    except Exception:
        pass

    return None, ""

def donatilari_analiz_et(model, hacim_carpani, alan_carpani, uzunluk_carpani, kutle_carpani, geom_mod, geom_ayar):
    """IFC modelindeki IfcReinforcingBar ve IfcReinforcingMesh elemanlarını okuyup ağırlık/çap dökümü çıkarır."""
    donati_satirlari = []
    donati_siniflari = [
        ("IfcReinforcingBar", "Çubuk Donatı"),
        ("IfcReinforcingMesh", "Hasır Çelik"),
    ]

    for ifc_sinifi, donati_tipi in donati_siniflari:
        try:
            elemanlar = model.by_type(ifc_sinifi)
        except Exception:
            elemanlar = []

        for bar in elemanlar:
            kat_adi, host_tur = donati_host_ve_kat_bul(bar)
            ad = eleman_adi(bar)
            global_id = getattr(bar, "GlobalId", "") or ""
            qtolar = el.get_psets(bar, qtos_only=True)
            psetler = el.get_psets(bar, psets_only=True)

            # Çelik kalitesi ve rolü
            celik_sinifi = getattr(bar, "SteelGrade", None) or ""
            if not celik_sinifi:
                mats = [x.Name for x in el.get_materials(bar) if getattr(x, "Name", None)]
                celik_sinifi = ", ".join(sorted(set(mats))) if mats else "Belirtilmemiş"
            rol = getattr(bar, "BarRole", None) or getattr(bar, "PredefinedType", None) or "-"

            # Çap (mm)
            cap_mm = cap_mm_normalize(getattr(bar, "NominalDiameter", None), uzunluk_carpani)
            if cap_mm is None:
                for pset in psetler.values():
                    for k, v in pset.items():
                        kl = str(k).lower()
                        if "diameter" in kl or "çap" in kl or "cap" in kl:
                            cap_mm = cap_mm_normalize(v, uzunluk_carpani)
                            if cap_mm is not None:
                                break
                    if cap_mm is not None:
                        break
            cap_kaynagi = "NominalDiameter" if cap_mm is not None else ""
            if cap_mm is None:
                ref_metinler = [ad, getattr(bar, "Name", "") or "", getattr(bar, "ObjectType", "") or ""]
                for d in (qtolar, psetler):
                    for p in d.values():
                        if isinstance(p, dict) and p.get("Reference"):
                            ref_metinler.append(str(p["Reference"]))
                cap_mm = metinden_cap_mm_bul(" ".join(ref_metinler))
                if cap_mm is not None:
                    cap_kaynagi = "Ad/Referans"
            if cap_mm is None:
                cap_mm, cap_kaynagi = profil_cap_mm_bul(bar, uzunluk_carpani)

            # Adet (Count / Quantity)
            adet = 1
            for kaynak_sozluk in (qtolar, psetler):
                for d in kaynak_sozluk.values():
                    for k, v in d.items():
                        kl = str(k).lower()
                        if kl in ("count", "quantity", "number of bars", "bar count", "adet"):
                            try:
                                c_val = int(round(float(v)))
                                if c_val > 0:
                                    adet = c_val
                                    break
                            except (TypeError, ValueError):
                                pass

            # Uzunluk (m) — önce Pset toplam uzunluk, sonra Qto Length, sonra BarLength attr
            toplam_uzunluk_m = None
            tekil_uzunluk_m = None
            for d in psetler.values():
                for k, v in d.items():
                    kl = str(k).lower()
                    if any(x in kl for x in ("total bar length", "totallength", "total length", "toplam uzunluk")):
                        try:
                            lv = float(v) * uzunluk_carpani
                            if lv > 0:
                                toplam_uzunluk_m = lv
                        except (TypeError, ValueError):
                            pass
                    elif kl in ("bar length", "barlength", "length") and tekil_uzunluk_m is None:
                        try:
                            lv = float(v) * uzunluk_carpani
                            if lv > 0:
                                tekil_uzunluk_m = lv
                        except (TypeError, ValueError):
                            pass

            if toplam_uzunluk_m is None:
                for q in qtolar.values():
                    if "Length" in q and q["Length"] is not None:
                        try:
                            lv = float(q["Length"]) * uzunluk_carpani
                            if lv > 0:
                                # Qto Length çoğu yazılımda toplam uzunluk veya adet=1 için tekil uzunluktur
                                toplam_uzunluk_m = lv * adet if (adet > 1 and tekil_uzunluk_m and abs(lv - tekil_uzunluk_m) < 1e-3) else lv
                                break
                        except (TypeError, ValueError):
                            pass

            if toplam_uzunluk_m is None:
                bar_len_attr = getattr(bar, "BarLength", None)
                if bar_len_attr is None:
                    for p in psetler.values():
                        if isinstance(p, dict) and p.get("BarLength") is not None:
                            bar_len_attr = p["BarLength"]
                            break
                if bar_len_attr is not None:
                    try:
                        lv = float(bar_len_attr) * uzunluk_carpani
                        if lv > 0:
                            toplam_uzunluk_m = lv * adet
                    except (TypeError, ValueError):
                        pass
                elif tekil_uzunluk_m is not None:
                    toplam_uzunluk_m = tekil_uzunluk_m * adet

            # Kütle (kg) — 4 kademeli doğruluk şelalesi:
            # 1) Qto/Pset Weight  2) Qto Volume × 7850  3) Uzunluk × Kesit × 7850  4) 3B Geometri × 7850
            kutle_kg = None
            kaynak = ""

            # 1) Qto Weight
            for q in qtolar.values():
                for anahtar in ("Weight", "NetWeight", "GrossWeight"):
                    if anahtar in q and q[anahtar] is not None:
                        try:
                            w_val = float(q[anahtar]) * kutle_carpani
                            if w_val > 0:
                                kutle_kg = w_val
                                kaynak = f"Qto {anahtar}"
                                break
                        except (TypeError, ValueError):
                            pass
                if kutle_kg is not None:
                    break

            # 1b) Pset Weight / Mass
            if kutle_kg is None:
                for p in psetler.values():
                    for k, v in p.items():
                        kl = str(k).lower()
                        if kl in ("weight", "total weight", "totalweight", "netweight", "grossweight", "mass", "ağırlık", "agirlik"):
                            try:
                                w_val = float(v) * kutle_carpani
                                if w_val > 0:
                                    kutle_kg = w_val
                                    kaynak = f"Pset {k}"
                                    break
                            except (TypeError, ValueError):
                                pass
                    if kutle_kg is not None:
                        break

            # 2) Qto Volume × 7850
            if kutle_kg is None:
                bar_hacim, h_kaynak = hacim_oku(qtolar, hacim_carpani)
                if bar_hacim is not None and bar_hacim > 0:
                    kutle_kg = bar_hacim * CELIK_YOGUNLUK
                    kaynak = f"Qto {h_kaynak}"

            # 3) Uzunluk × Kesit Alanı × 7850
            if kutle_kg is None and toplam_uzunluk_m is not None and toplam_uzunluk_m > 0:
                kesit_m2 = None
                csa = getattr(bar, "CrossSectionArea", None)
                if csa is not None:
                    try:
                        c_val = float(csa) * alan_carpani
                        # Bazı modeller CrossSectionArea'yı mm² yazabilir
                        if c_val > 0.05 and float(csa) * 1e-6 < 0.01:
                            c_val = float(csa) * 1e-6
                        if 0 < c_val < 0.01:
                            kesit_m2 = c_val
                    except (TypeError, ValueError):
                        pass
                if kesit_m2 is None and cap_mm is not None:
                    kesit_m2 = math.pi * ((cap_mm / 1000.0) ** 2) / 4.0
                if kesit_m2 is not None:
                    kutle_kg = toplam_uzunluk_m * kesit_m2 * CELIK_YOGUNLUK
                    kaynak = "Uzunluk×Kesit"

            # 4) 3B Geometri (ifcopenshell.geom) yedek motoru
            if kutle_kg is None and geom_mod is not None and geom_ayar is not None:
                g_hacim, _ = geometriden_hesapla(bar, "Kolon", geom_mod, geom_ayar)
                if g_hacim is not None and g_hacim > 0:
                    kutle_kg = g_hacim * CELIK_YOGUNLUK
                    kaynak = "3B Geometri"

            # Uzunluk eksik ama kütle ve çap biliniyorsa tahmini boyu tamamla
            if toplam_uzunluk_m is None and kutle_kg is not None and cap_mm is not None:
                birim_kg_m = math.pi * ((cap_mm / 1000.0) ** 2) / 4.0 * CELIK_YOGUNLUK
                if birim_kg_m > 0:
                    toplam_uzunluk_m = kutle_kg / birim_kg_m

            cap_etiket = f"Ø{int(cap_mm)}" if (cap_mm is not None and float(cap_mm).is_integer()) else (
                f"Ø{cap_mm:g}" if cap_mm is not None else "Belirsiz"
            )

            donati_satirlari.append({
                "GlobalId": global_id,
                "Kat": kat_adi,
                "Donati_Tipi": donati_tipi,
                "Bagli_Eleman": host_tur,
                "Cap": cap_etiket,
                "Cap_mm": cap_mm,
                "Celik_Sinifi": celik_sinifi,
                "Rol": str(rol),
                "Adet": adet,
                "Toplam_Uzunluk_m": round(toplam_uzunluk_m, 2) if toplam_uzunluk_m is not None else None,
                "Kutle_kg": round(kutle_kg, 2) if kutle_kg is not None else None,
                "Kutle_ton": round(kutle_kg / 1000.0, 4) if kutle_kg is not None else None,
                "Cap_Kaynagi": cap_kaynagi or "Belirsiz",
                "Hesap_Kaynagi": kaynak or "Hesaplanamadı",
                "Eleman_Adi": ad,
            })

    return pd.DataFrame(donati_satirlari)


def model_analiz_et(
    dosya_baytlari,
    geometri_hacim_yedek=True,
    geometri_kalip_yedek=False,
):
    """Tek bir IFC dosyasını okuyup eleman tablosu, kalite kontrol listesi ve meta bilgileri döndürür."""
    with tempfile.NamedTemporaryFile(suffix=".ifc") as gecici:
        gecici.write(dosya_baytlari)
        gecici.flush()
        model = ifcopenshell.open(gecici.name)

    hacim_carpani, hacim_birim_etiketi = hacim_birim_carpani(model)
    alan_carpani, alan_birim_etiketi = alan_birim_carpani(model)
    uzunluk_carpani, uzunluk_birim_etiketi = uzunluk_birim_carpani(model)
    kutle_carpani, kutle_birim_etiketi = kutle_birim_carpani(model)

    geom_mod, geom_ayar = geometri_ayarlari_olustur()

    satirlar = []
    kontrol_satirlari = []
    geom_hacim_sayisi = 0
    geom_kalip_sayisi = 0

    # Döşeme içeren en alt kat: buradaki döşemeler zemine oturuyor kabul edilir
    doseme_kotlari = []
    for d in model.by_type("IfcSlab"):
        kat = el.get_container(d)
        if eleman_turu(d, "Döşeme")[0] == "Döşeme" and getattr(kat, "Elevation", None) is not None:
            doseme_kotlari.append(kat.Elevation)
    en_alt_kot = min(doseme_kotlari, default=None)

    for ifc_sinifi, varsayilan_tur in IFC_TURLERI:
        for eleman in model.by_type(ifc_sinifi):
            yer = el.get_container(eleman)
            kat_adi = yer.Name if yer else "Belirsiz"
            tur_adi, sinif_uyarisi = eleman_turu(eleman, varsayilan_tur)
            ad = eleman_adi(eleman)
            global_id = getattr(eleman, "GlobalId", "") or ""
            malzeme_listesi = ", ".join(
                sorted({(x.Name or "İsimsiz") for x in el.get_materials(eleman)})
            ) or "Tanımsız"

            qtolar = el.get_psets(eleman, qtos_only=True)
            hacim, hacim_kaynagi = hacim_oku(qtolar, hacim_carpani)
            oran, oran_notu = beton_orani(eleman)
            sinif_adi = beton_sinifi_oku(eleman, oran)

            zeminde = tur_adi == "Döşeme" and (
                getattr(eleman, "PredefinedType", None) == "BASESLAB"
                or (en_alt_kot is not None and getattr(yer, "Elevation", None) == en_alt_kot)
            )
            # Zemine oturan döşemede alt kalıp yok; temel gibi yalnızca kenar hesaplanır
            kalip_tur = "Temel" if zeminde else tur_adi

            kalip_m2 = None
            kalip_kaynagi = ""
            if oran is not None and oran > 0:
                kalip_m2, kalip_kaynagi = kalip_alani_qto_oku(
                    qtolar, kalip_tur, alan_carpani, uzunluk_carpani, hacim_m3=hacim
                )

            # Gerektiğinde 3B geometriden yedek hesap
            geom_lazim_hacim = geometri_hacim_yedek and hacim is None
            geom_lazim_kalip = geometri_kalip_yedek and (oran is not None and oran > 0) and kalip_m2 is None
            if geom_lazim_hacim or geom_lazim_kalip:
                g_hacim, g_kalip = geometriden_hesapla(eleman, kalip_tur, geom_mod, geom_ayar)
                if geom_lazim_hacim and g_hacim is not None:
                    hacim = g_hacim
                    hacim_kaynagi = "3B Geometri"
                    geom_hacim_sayisi += 1
                    # Hacim yeni geldiyse Qto çevre×kalınlık hesabını tekrar dene
                    if kalip_m2 is None and oran is not None and oran > 0:
                        kalip_m2, kalip_kaynagi = kalip_alani_qto_oku(
                            qtolar, kalip_tur, alan_carpani, uzunluk_carpani, hacim_m3=hacim
                        )
                if geom_lazim_kalip and kalip_m2 is None and g_kalip is not None:
                    kalip_m2 = g_kalip
                    kalip_kaynagi = "3B Geometri"
                    geom_kalip_sayisi += 1

            beton, disi, belirsiz = 0.0, 0.0, 0.0
            durumlar = []
            notlar = []

            if sinif_uyarisi:
                durumlar.append("Sınıf Uyarısı")
                notlar.append(sinif_uyarisi)

            if hacim_kaynagi == "3B Geometri":
                durumlar.append("Geometriden Hesaplandı")
                notlar.append("Qto hacmi yoktu, 3B mesh geometrisinden hesaplandı")

            if hacim is None:
                durumlar.append("Hacim Eksik")
                notlar.append("Modelde NetVolume/GrossVolume yok ve geometriden okunamadı")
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
                "GlobalId": global_id,
                "Kat": kat_adi,
                "IFC_Sinifi": ifc_sinifi,
                "Tür": tur_adi,
                "Eleman_Adi": ad,
                "Beton_Sinifi": sinif_adi,
                "Hacim": hacim,
                "Beton": beton if hacim is not None else None,
                "Disi": disi if hacim is not None else None,
                "Belirsiz": belirsiz if hacim is not None else None,
                "Kalip_m2": kalip_m2,
                "Kalip_Kaynagi": kalip_kaynagi,
                "Hacim_Kaynagi": hacim_kaynagi,
            })

            if durumlar:
                kontrol_satirlari.append({
                    "Durum": " / ".join(durumlar),
                    "GlobalId": global_id,
                    "Kat": kat_adi,
                    "IFC_Sinifi": ifc_sinifi,
                    "Atanan_Tur": tur_adi,
                    "Beton_Sinifi": sinif_adi,
                    "Eleman_Adi": ad,
                    "Malzemeler": malzeme_listesi,
                    "Hacim_m3": round(hacim, 3) if hacim is not None else None,
                    "Aciklama": "; ".join(n for n in notlar if n),
                })

    donati_df = donatilari_analiz_et(
        model,
        hacim_carpani,
        alan_carpani,
        uzunluk_carpani,
        kutle_carpani,
        geom_mod if geometri_hacim_yedek else None,
        geom_ayar if geometri_hacim_yedek else None,
    )

    meta = {
        "hacim_carpani": hacim_carpani,
        "hacim_birimi": hacim_birim_etiketi,
        "alan_carpani": alan_carpani,
        "alan_birimi": alan_birim_etiketi,
        "uzunluk_carpani": uzunluk_carpani,
        "uzunluk_birimi": uzunluk_birim_etiketi,
        "kutle_carpani": kutle_carpani,
        "kutle_birimi": kutle_birim_etiketi,
        "geom_hacim_sayisi": geom_hacim_sayisi,
        "geom_kalip_sayisi": geom_kalip_sayisi,
        "donati_eleman_sayisi": len(donati_df),
    }
    return pd.DataFrame(satirlar), pd.DataFrame(kontrol_satirlari), donati_df, meta


def maliyet_ve_metraj_hesapla(tablo, fire_orani, sinif_fiyatlari, varsayilan_fiyat, kalip_fiyat, donati_fiyat, donati_oranlari):
    """Eleman tablosuna fireli beton, tahmini donatı ve kaba yapı maliyetlerini ekler."""
    df = tablo.copy()
    fire_carpani = 1.0 + (fire_orani / 100.0)
    df["Fireli_Siparis"] = df["Beton"].fillna(0.0) * fire_carpani
    df["Birim_Fiyat"] = df["Beton_Sinifi"].map(sinif_fiyatlari).fillna(float(varsayilan_fiyat))
    df["Beton_Maliyeti"] = df["Fireli_Siparis"] * df["Birim_Fiyat"]
    df["Kalip_Maliyeti"] = df["Kalip_m2"].fillna(0.0) * float(kalip_fiyat)
    df["Donati_Orani_kg_m3"] = df["Tür"].map(donati_oranlari).fillna(100.0)
    df["Tahmini_Donati_ton"] = (df["Beton"].fillna(0.0) * df["Donati_Orani_kg_m3"]) / 1000.0
    df["Donati_Maliyeti"] = df["Tahmini_Donati_ton"] * float(donati_fiyat)
    df["Kaba_Maliyet"] = df["Beton_Maliyeti"] + df["Kalip_Maliyeti"] + df["Donati_Maliyeti"]
    return df


def revizyon_karsilastir(df_v1, df_v2):
    """İki IFC revizyonunu GlobalId üzerinden karşılaştırıp fark tablosu üretir."""
    v1_cols = ["GlobalId", "Kat", "Tür", "Eleman_Adi", "Beton_Sinifi", "Hacim", "Beton", "Kalip_m2", "Tahmini_Donati_ton", "Kaba_Maliyet"]
    a = df_v1[v1_cols].copy()
    b = df_v2[v1_cols].copy()

    # Aynı GlobalId varsa (bozuk model koruması) tekilleştir
    a = a.drop_duplicates(subset=["GlobalId"])
    b = b.drop_duplicates(subset=["GlobalId"])

    birlesik = pd.merge(a, b, on="GlobalId", how="outer", suffixes=("_v1", "_v2"), indicator=True)

    fark_satirlari = []
    for _, r in birlesik.iterrows():
        v1_beton = float(r["Beton_v1"]) if pd.notna(r["Beton_v1"]) else 0.0
        v2_beton = float(r["Beton_v2"]) if pd.notna(r["Beton_v2"]) else 0.0
        v1_hacim = float(r["Hacim_v1"]) if pd.notna(r["Hacim_v1"]) else 0.0
        v2_hacim = float(r["Hacim_v2"]) if pd.notna(r["Hacim_v2"]) else 0.0
        v1_kalip = float(r["Kalip_m2_v1"]) if pd.notna(r["Kalip_m2_v1"]) else 0.0
        v2_kalip = float(r["Kalip_m2_v2"]) if pd.notna(r["Kalip_m2_v2"]) else 0.0
        v1_donati = float(r["Tahmini_Donati_ton_v1"]) if pd.notna(r["Tahmini_Donati_ton_v1"]) else 0.0
        v2_donati = float(r["Tahmini_Donati_ton_v2"]) if pd.notna(r["Tahmini_Donati_ton_v2"]) else 0.0
        v1_mal = float(r["Kaba_Maliyet_v1"]) if pd.notna(r["Kaba_Maliyet_v1"]) else 0.0
        v2_mal = float(r["Kaba_Maliyet_v2"]) if pd.notna(r["Kaba_Maliyet_v2"]) else 0.0

        fark_beton = v2_beton - v1_beton
        fark_hacim = v2_hacim - v1_hacim
        fark_kalip = v2_kalip - v1_kalip
        fark_donati = v2_donati - v1_donati
        fark_mal = v2_mal - v1_mal

        if r["_merge"] == "right_only":
            durum = "Eklendi"
        elif r["_merge"] == "left_only":
            durum = "Silindi"
        else:
            degisti = (
                abs(fark_hacim) > 0.001
                or abs(fark_beton) > 0.001
                or abs(fark_kalip) > 0.01
                or r["Kat_v1"] != r["Kat_v2"]
                or r["Tür_v1"] != r["Tür_v2"]
                or r["Beton_Sinifi_v1"] != r["Beton_Sinifi_v2"]
            )
            durum = "Değişti" if degisti else "Değişmedi"

        fark_satirlari.append({
            "Degisim": durum,
            "GlobalId": r["GlobalId"],
            "Kat_v1": r["Kat_v1"] if pd.notna(r["Kat_v1"]) else "-",
            "Kat_v2": r["Kat_v2"] if pd.notna(r["Kat_v2"]) else "-",
            "Tur": r["Tür_v2"] if pd.notna(r["Tür_v2"]) else r["Tür_v1"],
            "Eleman_Adi": r["Eleman_Adi_v2"] if pd.notna(r["Eleman_Adi_v2"]) else r["Eleman_Adi_v1"],
            "Sinif_v1": r["Beton_Sinifi_v1"] if pd.notna(r["Beton_Sinifi_v1"]) else "-",
            "Sinif_v2": r["Beton_Sinifi_v2"] if pd.notna(r["Beton_Sinifi_v2"]) else "-",
            "Beton_v1_m3": round(v1_beton, 3),
            "Beton_v2_m3": round(v2_beton, 3),
            "Fark_Beton_m3": round(fark_beton, 3),
            "Fark_Kalip_m2": round(fark_kalip, 2),
            "Fark_Donati_ton": round(fark_donati, 3),
            "Fark_Maliyet_TL": round(fark_mal, 0),
        })

    return pd.DataFrame(fark_satirlari)


# ===================== ARAYÜZ YARDIMCILARI =====================

@st.cache_data(show_spinner=False)
def analiz_onbellekli(dosya_baytlari, geometri_hacim_yedek, geometri_kalip_yedek):
    """Aynı IFC dosyasında fiyat/filtre değişince modeli baştan okumamak için önbellekler."""
    return model_analiz_et(
        dosya_baytlari,
        geometri_hacim_yedek=geometri_hacim_yedek,
        geometri_kalip_yedek=geometri_kalip_yedek,
    )


def bim_saglik_skoru_hesapla(tablo, kontrol_df):
    """Modelin veri kalitesini 0-100 arası puanlar ve alt kırılımları döndürür."""
    toplam_eleman = len(tablo)
    if toplam_eleman == 0:
        return 0, {}

    toplam_hacim = float(tablo["Hacim"].fillna(0.0).sum())
    belirsiz_hacim = float(tablo["Belirsiz"].fillna(0.0).sum())
    eksik_hacim_n = int(tablo["Hacim"].isna().sum())

    if kontrol_df.empty:
        sinif_uyarisi_n = 0
        dayanim_eksik_n = 0
    else:
        durum_str = kontrol_df["Durum"].fillna("")
        sinif_uyarisi_n = int(durum_str.str.contains("Sınıf Uyarısı", regex=False).sum())
        dayanim_eksik_n = int(durum_str.str.contains("Dayanım Sınıfı Eksik", regex=False).sum())

    beton_aday_n = int((tablo["Beton_Sinifi"] != "Beton Dışı").sum())

    p_hacim = 30.0 * (1.0 - eksik_hacim_n / toplam_eleman)
    p_malzeme = 30.0 * (1.0 - (belirsiz_hacim / toplam_hacim if toplam_hacim > 0 else 0.0))
    p_sinif = 20.0 * (1.0 - sinif_uyarisi_n / toplam_eleman)
    p_dayanim = 20.0 * (1.0 - (dayanim_eksik_n / beton_aday_n if beton_aday_n > 0 else 0.0))

    skor = int(round(max(0.0, min(100.0, p_hacim + p_malzeme + p_sinif + p_dayanim))))
    detay = {
        "Hacim Doluluğu (30)": round(p_hacim, 1),
        "Malzeme Netliği (30)": round(p_malzeme, 1),
        "Doğru IFC Sınıfı (20)": round(p_sinif, 1),
        "Beton Sınıfı Doluluğu (20)": round(p_dayanim, 1),
    }
    return skor, detay


def excel_rapor_olustur(ozet, sinif_ozet, kaba_ozet, kontrol_df, donati_df, donati_karsilastirma, cap_ozet, cap_kaynak_ozet=None):
    """4 (veya modelde donatı varsa 5) sayfalı biçimlendirilmiş Excel (.xlsx) raporu üretir."""
    tampon = io.BytesIO()
    with pd.ExcelWriter(tampon, engine="openpyxl") as yazici:
        ozet.to_excel(yazici, index=False, sheet_name="Metraj")
        sinif_ozet.to_excel(yazici, index=False, sheet_name="Beton_Sinifi_Ozeti")
        kaba_ozet.to_excel(yazici, index=False, sheet_name="Kaba_Yapi_Ozeti")
        if not donati_df.empty:
            donati_karsilastirma.to_excel(yazici, index=False, sheet_name="Donati_Analizi", startrow=0)
            cap_start = len(donati_karsilastirma) + 3
            cap_ozet.to_excel(
                yazici,
                index=False,
                sheet_name="Donati_Analizi",
                startrow=cap_start,
            )
            if cap_kaynak_ozet is not None and not cap_kaynak_ozet.empty:
                kaynak_start = cap_start + len(cap_ozet) + 3
                cap_kaynak_ozet.to_excel(
                    yazici,
                    index=False,
                    sheet_name="Donati_Analizi",
                    startrow=kaynak_start,
                )
        kontrol_df.to_excel(yazici, index=False, sheet_name="Kalite_Kontrol")

        kalin = Font(bold=True)

        # 1) Metraj
        sayfa = yazici.sheets["Metraj"]
        son_veri = len(ozet) + 1
        toplam_satiri = son_veri + 1
        sayfa.cell(row=toplam_satiri, column=1, value="TOPLAM").font = kalin
        for col_idx, col_harf in [
            (4, "D"), (5, "E"), (6, "F"), (7, "G"), (8, "H"),
            (9, "I"), (10, "J"), (11, "K"), (12, "L"), (13, "M"), (14, "N"), (15, "O"),
        ]:
            hucre = sayfa.cell(
                row=toplam_satiri,
                column=col_idx,
                value=f"=SUM({col_harf}2:{col_harf}{son_veri})",
            )
            hucre.font = kalin

        genislikler = {
            "A": 20, "B": 24, "C": 20, "D": 10, "E": 14, "F": 15, "G": 17,
            "H": 15, "I": 14, "J": 14, "K": 18, "L": 18, "M": 18, "N": 18, "O": 22,
        }
        for harf, g in genislikler.items():
            sayfa.column_dimensions[harf].width = g
        for satir in sayfa.iter_rows(min_row=2, max_row=toplam_satiri):
            satir[3].number_format = "#,##0"
            for h in satir[4:11]:
                h.number_format = "#,##0.00"
            for h in satir[11:15]:
                h.number_format = "#,##0"

        # 2) Beton_Sinifi_Ozeti
        ssayfa = yazici.sheets["Beton_Sinifi_Ozeti"]
        if len(sinif_ozet) > 0:
            s_son = len(sinif_ozet) + 1
            s_top = s_son + 1
            ssayfa.cell(row=s_top, column=1, value="TOPLAM").font = kalin
            for col_idx, col_harf in [(2, "B"), (3, "C"), (4, "D"), (5, "E"), (6, "F"), (8, "H")]:
                ssayfa.cell(row=s_top, column=col_idx, value=f"=SUM({col_harf}2:{col_harf}{s_son})").font = kalin
            for satir in ssayfa.iter_rows(min_row=2, max_row=s_top):
                satir[1].number_format = "#,##0"
                satir[2].number_format = "#,##0.00"
                satir[3].number_format = "#,##0.00"
                satir[4].number_format = "#,##0"
                satir[5].number_format = "#,##0.00"
                satir[6].number_format = "#,##0"
                satir[7].number_format = "#,##0"
        for harf, g in {"A": 22, "B": 14, "C": 16, "D": 18, "E": 18, "F": 15, "G": 16, "H": 20}.items():
            ssayfa.column_dimensions[harf].width = g

        # 3) Kaba_Yapi_Ozeti
        ky = yazici.sheets["Kaba_Yapi_Ozeti"]
        ky_top = len(kaba_ozet) + 2
        ky.cell(row=ky_top, column=1, value="TOPLAM KABA YAPI").font = kalin
        ky.cell(row=ky_top, column=4, value=f"=SUM(D2:D{ky_top - 1})").font = kalin
        ky.cell(row=ky_top, column=5, value=f"=SUM(E2:E{ky_top - 1})").font = kalin
        for harf, g in {"A": 32, "B": 14, "C": 10, "D": 20, "E": 12}.items():
            ky.column_dimensions[harf].width = g
        for satir in ky.iter_rows(min_row=2, max_row=ky_top):
            satir[1].number_format = "#,##0.00"
            satir[3].number_format = "#,##0"
            satir[4].number_format = "0.0"

        # 3b) Donati_Analizi
        if not donati_df.empty and "Donati_Analizi" in yazici.sheets:
            dsayfa = yazici.sheets["Donati_Analizi"]
            for harf, g in {"A": 30, "B": 14, "C": 22, "D": 16, "E": 18, "F": 18, "G": 15, "H": 15}.items():
                dsayfa.column_dimensions[harf].width = g
            for satir in dsayfa.iter_rows(min_row=2, max_row=len(donati_karsilastirma) + 1):
                satir[1].number_format = "#,##0.0"
                satir[2].number_format = "#,##0.000"
                satir[3].number_format = "#,##0.0"
                satir[4].number_format = "#,##0"
            cap_baslangic = len(donati_karsilastirma) + 5
            cap_son = cap_baslangic + len(cap_ozet) - 1
            if len(cap_ozet) > 0:
                cap_top = cap_son + 1
                dsayfa.cell(row=cap_top, column=1, value="TOPLAM MODEL DONATISI").font = kalin
                for col_idx, col_harf in [(4, "D"), (5, "E"), (6, "F"), (7, "G"), (8, "H")]:
                    dsayfa.cell(
                        row=cap_top,
                        column=col_idx,
                        value=f"=SUM({col_harf}{cap_baslangic}:{col_harf}{cap_son})",
                    ).font = kalin
                for satir in dsayfa.iter_rows(min_row=cap_baslangic, max_row=cap_top):
                    satir[3].number_format = "#,##0"
                    satir[4].number_format = "#,##0"
                    satir[5].number_format = "#,##0.00"
                    satir[6].number_format = "#,##0.00"
                    satir[7].number_format = "#,##0.000"

                    if cap_kaynak_ozet is not None and not cap_kaynak_ozet.empty:
                        # pandas to_excel(startrow=kaynak_start) başlığı kaynak_start+1 satırına,
                        # veri satırlarını kaynak_start+2 .. kaynak_start+1+len(cap_kaynak_ozet) aralığına yazar.
                        k_baslangic = kaynak_start + 2
                        k_son = kaynak_start + 1 + len(cap_kaynak_ozet)
                        k_top = k_son + 1
                        dsayfa.cell(row=k_top, column=1, value="TOPLAM KAYNAK").font = kalin
                        for col_idx, col_harf in [(2, "B"), (3, "C"), (4, "D"), (5, "E")]:
                            dsayfa.cell(
                                row=k_top,
                                column=col_idx,
                                value=f"=SUM({col_harf}{k_baslangic}:{col_harf}{k_son})",
                            ).font = kalin
                        for satir in dsayfa.iter_rows(min_row=k_baslangic, max_row=k_top):
                            satir[1].number_format = "#,##0"
                            satir[2].number_format = "#,##0"
                            satir[3].number_format = "#,##0.00"
                            satir[4].number_format = "#,##0.000"

        # 4) Kalite_Kontrol
        ksayfa = yazici.sheets["Kalite_Kontrol"]
        for harf, g in {
            "A": 28, "B": 24, "C": 18, "D": 14, "E": 22,
            "F": 20, "G": 34, "H": 34, "I": 12, "J": 40,
        }.items():
            ksayfa.column_dimensions[harf].width = g
        for satir in ksayfa.iter_rows(min_row=2, min_col=9, max_col=9):
            for h in satir:
                h.number_format = "#,##0.00"

    return tampon.getvalue()


def kat_hacim_grafigi_ciz(ozet):
    """Kat bazında Kesin Beton / Belirsiz / Beton Dışı dağılım grafiği çizer."""
    kat_df = (
        ozet.groupby("Kat")[["Net_Beton_m3", "Belirsiz_m3", "Beton_Disi_m3"]]
        .sum()
        .reset_index()
    )
    if alt is None or kat_df.empty:
        st.bar_chart(kat_df.set_index("Kat"))
        return

    uzun = kat_df.melt(
        id_vars="Kat",
        value_vars=["Net_Beton_m3", "Belirsiz_m3", "Beton_Disi_m3"],
        var_name="Kategori",
        value_name="Hacim_m3",
    )
    etiket_map = {
        "Net_Beton_m3": "Kesin Beton",
        "Belirsiz_m3": "Belirsiz (Kontrol)",
        "Beton_Disi_m3": "Beton Dışı",
    }
    uzun["Kategori"] = uzun["Kategori"].map(etiket_map)

    grafik = (
        alt.Chart(uzun)
        .mark_bar(cornerRadiusTopLeft=4, cornerRadiusTopRight=4)
        .encode(
            x=alt.X("Kat:N", title="Kat", axis=alt.Axis(labelAngle=-15)),
            y=alt.Y("Hacim_m3:Q", title="Hacim (m³)"),
            color=alt.Color(
                "Kategori:N",
                scale=alt.Scale(
                    domain=["Kesin Beton", "Belirsiz (Kontrol)", "Beton Dışı"],
                    range=["#2563EB", "#F59E0B", "#94A3B8"],
                ),
                legend=alt.Legend(orient="top", title=None),
            ),
            tooltip=[
                alt.Tooltip("Kat:N", title="Kat"),
                alt.Tooltip("Kategori:N", title="Kategori"),
                alt.Tooltip("Hacim_m3:Q", title="Hacim (m³)", format=",.2f"),
            ],
        )
        .properties(height=340)
    )
    st.altair_chart(grafik, use_container_width=True)


def kaba_maliyet_donut_ciz(kaba_ozet):
    """Kaba yapı maliyet payları için halka (donut) grafik çizer."""
    veri = kaba_ozet[kaba_ozet["Maliyet_TL"] > 0].copy()
    if alt is None or veri.empty:
        if not veri.empty:
            st.bar_chart(veri.set_index("Kalem")["Maliyet_TL"])
        return

    grafik = (
        alt.Chart(veri)
        .mark_arc(innerRadius=62, outerRadius=112, padAngle=0.02, cornerRadius=4)
        .encode(
            theta=alt.Theta("Maliyet_TL:Q", stack=True),
            color=alt.Color(
                "Kalem:N",
                scale=alt.Scale(range=["#2563EB", "#0EA5E9", "#F59E0B"]),
                legend=alt.Legend(orient="bottom", columns=1, title=None),
            ),
            tooltip=[
                alt.Tooltip("Kalem:N", title="Kalem"),
                alt.Tooltip("Maliyet_TL:Q", title="Maliyet (TL)", format=",.0f"),
                alt.Tooltip("Pay_%:Q", title="Pay (%)", format=".1f"),
            ],
        )
        .properties(height=310)
    )
    st.altair_chart(grafik, use_container_width=True)


def basit_bar_grafik_ciz(df, x_col, y_col, x_baslik, y_baslik, renk="#2563EB", yukseklik=280):
    """Tek serili temiz Altair sütun grafiği çizer."""
    if alt is None or df.empty:
        if not df.empty:
            st.bar_chart(df.set_index(x_col)[y_col])
        return

    grafik = (
        alt.Chart(df)
        .mark_bar(color=renk, cornerRadiusTopLeft=5, cornerRadiusTopRight=5)
        .encode(
            x=alt.X(f"{x_col}:N", title=x_baslik, sort="-y", axis=alt.Axis(labelAngle=0)),
            y=alt.Y(f"{y_col}:Q", title=y_baslik),
            tooltip=[
                alt.Tooltip(f"{x_col}:N", title=x_baslik),
                alt.Tooltip(f"{y_col}:Q", title=y_baslik, format=",.2f"),
            ],
        )
        .properties(height=yukseklik)
    )
    st.altair_chart(grafik, use_container_width=True)


def stil_enjekte_et():
    """Açık ve koyu Streamlit temalarının ikisiyle de uyumlu modern tasarım CSS'i uygular."""
    st.markdown(
        """
        <style>
        .block-container {
            padding-top: 1.5rem;
            padding-bottom: 2.5rem;
            max-width: 1380px;
        }
        .hero-box {
            padding: 1.15rem 1.4rem;
            border-radius: 14px;
            border: 1px solid rgba(128, 128, 128, 0.22);
            border-left: 5px solid #2563EB;
            background: linear-gradient(135deg, rgba(37, 99, 235, 0.08) 0%, rgba(14, 165, 233, 0.03) 100%);
            margin-bottom: 1.1rem;
        }
        .hero-title {
            font-size: 1.55rem;
            font-weight: 700;
            letter-spacing: -0.02em;
            margin: 0 0 0.25rem 0;
        }
        .hero-sub {
            font-size: 0.93rem;
            opacity: 0.78;
            margin: 0;
        }
        .pill-row {
            display: flex;
            flex-wrap: wrap;
            gap: 0.45rem;
            align-items: center;
            margin: 0.35rem 0 0.85rem 0;
        }
        .bim-pill {
            display: inline-flex;
            align-items: center;
            gap: 0.35rem;
            padding: 0.28rem 0.72rem;
            border-radius: 999px;
            font-size: 0.80rem;
            font-weight: 500;
            border: 1px solid rgba(128, 128, 128, 0.25);
            background: rgba(128, 128, 128, 0.08);
        }
        .bim-pill-blue {
            border-color: rgba(37, 99, 235, 0.35);
            background: rgba(37, 99, 235, 0.12);
        }
        .bim-pill-ok {
            border-color: rgba(16, 185, 129, 0.40);
            background: rgba(16, 185, 129, 0.14);
        }
        .bim-pill-warn {
            border-color: rgba(245, 158, 11, 0.45);
            background: rgba(245, 158, 11, 0.15);
        }
        .bim-pill-err {
            border-color: rgba(239, 68, 68, 0.45);
            background: rgba(239, 68, 68, 0.15);
        }
        div[data-testid="stMetric"] {
            padding: 0.25rem 0.1rem;
        }
        div[data-testid="stMetricLabel"] p {
            font-size: 0.83rem !important;
            font-weight: 600 !important;
            opacity: 0.78;
        }
        div[data-testid="stMetricValue"] {
            font-size: 1.55rem !important;
            font-weight: 700 !important;
            letter-spacing: -0.02em;
        }
        button[data-baseweb="tab"] {
            font-weight: 600 !important;
            font-size: 0.92rem !important;
            padding-top: 0.55rem !important;
            padding-bottom: 0.55rem !important;
        }
        .sb-brand {
            padding: 0.75rem 0.9rem;
            border-radius: 12px;
            background: rgba(37, 99, 235, 0.10);
            border: 1px solid rgba(37, 99, 235, 0.25);
            margin-bottom: 0.9rem;
        }
        .sb-brand-title {
            font-size: 1.05rem;
            font-weight: 700;
            margin: 0;
        }
        .sb-brand-sub {
            font-size: 0.78rem;
            opacity: 0.75;
            margin: 0.15rem 0 0 0;
        }
        .feature-card {
            padding: 1rem 1.1rem;
            border-radius: 12px;
            border: 1px solid rgba(128, 128, 128, 0.22);
            background: rgba(128, 128, 128, 0.04);
            height: 100%;
        }
        .feature-title {
            font-size: 0.98rem;
            font-weight: 700;
            margin: 0 0 0.35rem 0;
        }
        .feature-desc {
            font-size: 0.85rem;
            opacity: 0.80;
            margin: 0;
            line-height: 1.45;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def elle_oran_uygula(tablo, girisler):
    """Belirsiz elemanlara kullanıcının girdiği beton oranını (%) uygular."""
    df = tablo.copy()
    for _, g in girisler.dropna(subset=["Beton_%"]).iterrows():
        oran = float(g["Beton_%"]) / 100.0
        maske = (tablo["Belirsiz"] > 0) & (tablo["Tür"] == g["Tür"]) & (tablo["Eleman_Adi"] == g["Eleman_Adi"])
        df.loc[maske, "Beton"] = df.loc[maske, "Hacim"] * oran
        df.loc[maske, "Disi"] = df.loc[maske, "Hacim"] * (1.0 - oran)
        df.loc[maske, "Belirsiz"] = 0.0
        if oran == 0:
            df.loc[maske, "Beton_Sinifi"] = "Beton Dışı"
    return df


def fatura_oku(baytlar):
    """e-Fatura (UBL-TR XML) içinden m³ (MTQ) birimli satırları okur."""
    kok = ET.fromstring(baytlar)
    if kok.findtext("{*}DocumentCurrencyCode", "TRY").strip() != "TRY":
        raise ValueError("fatura TL değil")
    miktar, tutar = 0.0, 0.0
    for satir in kok.findall("{*}InvoiceLine"):
        adet = satir.find("{*}InvoicedQuantity")
        if adet is not None and adet.get("unitCode") == "MTQ":
            miktar += float(adet.text)
            tutar += float(satir.findtext("{*}LineExtensionAmount", "0"))
    if miktar <= 0:
        raise ValueError("m³ birimli satır yok")
    return {
        "No": kok.findtext("{*}ID", "-"),
        "Firma": kok.findtext("{*}AccountingSupplierParty/{*}Party/{*}PartyName/{*}Name", "Tedarikçi"),
        "m3": miktar,
        "Beton_TL": tutar,
        "Odenecek_TL": float(kok.findtext("{*}LegalMonetaryTotal/{*}PayableAmount", "0")),
    }


# ===================== STREAMLIT ARAYÜZ =====================

st.set_page_config(
    page_title="BIM Metraj & Kalite Kontrol",
    page_icon="🏗️",
    layout="wide",
    initial_sidebar_state="expanded",
)
stil_enjekte_et()

# ---------- SIDEBAR: TÜM PARAMETRELER VE AYARLAR ----------
with st.sidebar:
    st.markdown(
        """
        <div class="sb-brand">
            <p class="sb-brand-title">BIM Metraj & Kalite Kontrol</p>
            <p class="sb-brand-sub">IFC Kaba Yapı Analiz Platformu</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("##### 1. Beton fiyatı")
    st.caption("Aldığın teklifleri gir (KDV hariç). Sayfa yenilenince silinir.")
    teklifler = st.data_editor(
        pd.DataFrame({"Firma": pd.Series(dtype="str"), "TL_m3": pd.Series(dtype="float")}),
        num_rows="dynamic",
        hide_index=True,
        key="teklifler",
        column_config={
            "Firma": st.column_config.TextColumn("Firma"),
            "TL_m3": st.column_config.NumberColumn("TL/m³", min_value=0),
        },
    ).dropna()
    teklifler = teklifler[teklifler["Firma"].str.strip() != ""]

    # Faturalar
    dosyalar = st.file_uploader("e-Fatura yükle (XML)", type="xml", accept_multiple_files=True)
    faturalar = []
    for d in dosyalar or []:
        try:
            faturalar.append(fatura_oku(d.getvalue()))
        except (ValueError, TypeError, ET.ParseError) as hata:
            st.error(f"{d.name}: okunamadı ({hata})")
    if faturalar:
        fdf = pd.DataFrame(faturalar).drop_duplicates(["Firma", "No"])
        st.metric("Faturalardaki beton", f"{fdf['m3'].sum():,.2f} m³")
        st.metric("Beton tutarı (KDV hariç)", f"{fdf['Beton_TL'].sum():,.0f} TL")
        st.metric("Fatura ödenecek toplam", f"{fdf['Odenecek_TL'].sum():,.0f} TL")
        ort = fdf.groupby("Firma", as_index=False)[["m3", "Beton_TL"]].sum()
        ort["TL_m3"] = ort["Beton_TL"] / ort["m3"]
        ort["Firma"] = "Fatura ort: " + ort["Firma"]
        teklifler = pd.concat([teklifler, ort[["Firma", "TL_m3"]]])
    teklifler = teklifler.drop_duplicates("Firma")
    teklifler["TL_m3"] = teklifler["TL_m3"].astype(float)
    secim = st.selectbox("Hesapta kullanılacak fiyat", ["Elle giriş"] + teklifler["Firma"].tolist())
    if secim == "Elle giriş":
        fiyat = st.number_input("Beton (TL/m³)", value=3000, min_value=0, step=100)
    else:
        fiyat = int(teklifler.loc[teklifler["Firma"] == secim, "TL_m3"].iloc[0])
        st.caption(f"{secim}: {fiyat:,} TL/m³")
    st.markdown("##### 2. Sipariş ve diğer birim fiyatlar")
    sc1, sc2 = st.columns(2)
    fire_orani = sc1.number_input("Fire (%)", value=5.0, min_value=0.0, max_value=30.0, step=0.5)
    mikser_kapasitesi = sc2.number_input("Mikser (m³)", value=10.0, min_value=1.0, max_value=20.0, step=0.5)

    sc3, sc4 = st.columns(2)
    kalip_fiyat = sc3.number_input("Kalıp (TL/m²)", value=450, min_value=0, step=50)
    donati_fiyat = sc4.number_input("Donatı (TL/ton)", value=28000, min_value=0, step=500)

    with st.expander("Donatı Ön Metraj Oranları (kg/m³)", expanded=False):
        donati_oranlari = {}
        d_c1, d_c2 = st.columns(2)
        donati_kalemleri = [
            ("Kolon", 130),
            ("Kiriş", 110),
            ("Döşeme", 85),
            ("Duvar/Perde", 100),
            ("Temel", 90),
            ("Kazık", 100),
        ]
        for idx, (tur_ad, vars_kg) in enumerate(donati_kalemleri):
            hedef = d_c1 if idx % 2 == 0 else d_c2
            donati_oranlari[tur_ad] = hedef.number_input(
                tur_ad, value=vars_kg, min_value=0, max_value=400, step=5
            )
        donati_oranlari["Temel (Kazık Başlığı)"] = donati_oranlari["Temel"]

    with st.expander("3B Geometri ve Analiz Motoru", expanded=False):
        geometri_hacim_yedek = st.checkbox(
            "Hacmi eksik elemanlarda 3B geometri kullan",
            value=True,
            help="Modelde NetVolume/GrossVolume yoksa ifcopenshell.geom üzerinden hacim hesaplar.",
        )
        geometri_kalip_yedek = st.checkbox(
            "Kalıp alanı eksik betonlarda 3B geometri kullan",
            value=False,
            help="Büyük modellerde analiz süresini uzatabilir.",
        )

    st.divider()
    st.caption("Desteklenen sınıflar: Kolon, Kiriş, Döşeme, Perde, Temel, Kazık, Donatı (IFC2x3 / IFC4).")

# ---------- ÜST BAŞLIK ----------
st.title("Beton Metrajı")
st.caption("IFC modelini yükle, metrajı gör, Excel olarak indir. Fiyat ve ayarlar sol menüde.")

ana_sekme1, ana_sekme2, ana_sekme3 = st.tabs([
    "Tek Model Analizi",
    "Revizyon Karşılaştırma (v1 vs v2)",
    "Manuel Metraj (CSV)",
])

# ==================== SEKME 1: TEK MODEL ANALİZİ ====================
with ana_sekme1:
    yuklenen = st.file_uploader(
        "Analiz etmek istediğiniz IFC dosyasını sürükleyip bırakın veya seçin",
        type="ifc",
        key="tek_ifc",
    )

    if not yuklenen:
        st.info("Başlamak için yukarıdan bir .ifc dosyası yükle.")
    else:
        with st.spinner("IFC modeli çözümleniyor..."):
            ham_tablo, kontrol_df, donati_df, meta = analiz_onbellekli(
                yuklenen.getvalue(),
                geometri_hacim_yedek,
                geometri_kalip_yedek,
            )

        if ham_tablo.empty:
            st.warning("Bu modelde desteklenen yapısal eleman bulunamadı.")
        else:
            model_tablosu = ham_tablo
            girisler = pd.DataFrame(columns=["Tür", "Eleman_Adi", "Adet", "Hacim_m3", "Beton_%"])
            belirsizler = ham_tablo[ham_tablo["Belirsiz"] > 0]
            if not belirsizler.empty:
                grup = (
                    belirsizler.groupby(["Tür", "Eleman_Adi"])
                    .agg(Adet=("Hacim", "size"), Hacim_m3=("Belirsiz", "sum"))
                    .reset_index()
                    .sort_values("Hacim_m3", ascending=False)
                )
                grup["Beton_%"] = float("nan")
                with st.expander(f"Belirsiz elemanlara beton oranı gir ({len(grup)} grup)"):
                    st.caption(
                        "Boş bırakılan satır belirsiz kalır. 100 = tamamı beton, 0 = beton değil. "
                        "Elle girilen hacimlere kalıp alanı eklenmez."
                    )
                    girisler = st.data_editor(
                        grup,
                        key=f"oran_{yuklenen.name}",
                        hide_index=True,
                        disabled=["Tür", "Eleman_Adi", "Adet", "Hacim_m3"],
                        column_config={
                            "Hacim_m3": st.column_config.NumberColumn("Hacim (m³)", format="%.2f"),
                            "Beton_%": st.column_config.NumberColumn("Beton (%)", min_value=0, max_value=100),
                        },
                    )
                ham_tablo = elle_oran_uygula(model_tablosu, girisler)
            girilenler = girisler.dropna(subset=["Beton_%"])

            # Dayanım sınıfı bazlı fiyatlar (Session State uyarısı olmadan senkron)
            beton_siniflari = sorted(
                [s_ad for s_ad in ham_tablo["Beton_Sinifi"].unique() if s_ad != "Beton Dışı"]
            )
            sinif_fiyatlari = {"Beton Dışı": 0.0}

            if beton_siniflari:
                if "son_varsayilan_fiyat" not in st.session_state:
                    st.session_state["son_varsayilan_fiyat"] = int(fiyat)
                varsayilan_degisti = st.session_state["son_varsayilan_fiyat"] != int(fiyat)
                if varsayilan_degisti:
                    st.session_state["son_varsayilan_fiyat"] = int(fiyat)

                for s_ad in beton_siniflari:
                    anahtar = f"birim_fiyat_{s_ad}"
                    if varsayilan_degisti or anahtar not in st.session_state:
                        st.session_state[anahtar] = int(fiyat)
                    sinif_fiyatlari[s_ad] = float(st.session_state[anahtar])

            tablo = maliyet_ve_metraj_hesapla(
                ham_tablo, fire_orani, sinif_fiyatlari, fiyat, kalip_fiyat, donati_fiyat, donati_oranlari
            )

            ozet = (
                tablo.groupby(["Kat", "Tür", "Beton_Sinifi"])
                .agg(
                    Adet=("Tür", "size"),
                    Toplam_m3=("Hacim", "sum"),
                    Net_Beton_m3=("Beton", "sum"),
                    Fireli_Siparis_m3=("Fireli_Siparis", "sum"),
                    Beton_Disi_m3=("Disi", "sum"),
                    Belirsiz_m3=("Belirsiz", "sum"),
                    Kalip_m2=("Kalip_m2", "sum"),
                    Tahmini_Donati_ton=("Tahmini_Donati_ton", "sum"),
                    Beton_Maliyeti_TL=("Beton_Maliyeti", "sum"),
                    Kalip_Maliyeti_TL=("Kalip_Maliyeti", "sum"),
                    Donati_Maliyeti_TL=("Donati_Maliyeti", "sum"),
                    Kaba_Yapi_Maliyeti_TL=("Kaba_Maliyet", "sum"),
                )
                .reset_index()
            )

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
                        Beton_Maliyeti_TL=("Beton_Maliyeti", "sum"),
                    )
                    .reset_index()
                )
                sinif_ozet["Transmikser_Adedi"] = sinif_ozet["Fireli_Siparis_m3"].apply(
                    lambda x: math.ceil(x / mikser_kapasitesi) if x > 0 else 0
                )
                sinif_ozet = sinif_ozet[
                    [
                        "Beton_Sinifi", "Eleman_Adedi", "Net_Beton_m3", "Fireli_Siparis_m3",
                        "Transmikser_Adedi", "Belirsiz_m3", "Birim_Fiyat_TL", "Beton_Maliyeti_TL",
                    ]
                ]
            else:
                sinif_ozet = pd.DataFrame(
                    columns=[
                        "Beton_Sinifi", "Eleman_Adedi", "Net_Beton_m3", "Fireli_Siparis_m3",
                        "Transmikser_Adedi", "Belirsiz_m3", "Birim_Fiyat_TL", "Beton_Maliyeti_TL",
                    ]
                )

            kat_siparis = (
                tablo.groupby("Kat")
                .agg(
                    Net_Beton_m3=("Beton", "sum"),
                    Fireli_Siparis_m3=("Fireli_Siparis", "sum"),
                    Kalip_m2=("Kalip_m2", "sum"),
                    Tahmini_Donati_ton=("Tahmini_Donati_ton", "sum"),
                    Kaba_Yapi_Maliyeti_TL=("Kaba_Maliyet", "sum"),
                )
                .reset_index()
            )
            kat_siparis["Transmikser_Adedi"] = kat_siparis["Fireli_Siparis_m3"].apply(
                lambda x: math.ceil(x / mikser_kapasitesi) if x > 0 else 0
            )

            toplam_beton = float(tablo["Beton"].sum())
            toplam_fireli = float(tablo["Fireli_Siparis"].sum())
            toplam_kalip = float(tablo["Kalip_m2"].sum())
            toplam_donati = float(tablo["Tahmini_Donati_ton"].sum())
            toplam_beton_mal = float(tablo["Beton_Maliyeti"].sum())
            toplam_kalip_mal = float(tablo["Kalip_Maliyeti"].sum())
            toplam_donati_mal = float(tablo["Donati_Maliyeti"].sum())
            toplam_disi = float(tablo["Disi"].sum())
            toplam_belirsiz = float(tablo["Belirsiz"].sum())
            eksik_hacim = int(tablo["Hacim"].isna().sum())
            eksik_kalip = int(tablo[(tablo["Beton"].fillna(0) > 0) & (tablo["Kalip_m2"].isna())].shape[0])
            toplam_mikser = math.ceil(toplam_fireli / mikser_kapasitesi) if toplam_fireli > 0 else 0

            gercek_donati_var = (not donati_df.empty) and (donati_df["Kutle_kg"].fillna(0.0).sum() > 0)
            gercek_donati_kg = float(donati_df["Kutle_kg"].fillna(0.0).sum()) if not donati_df.empty else 0.0
            gercek_donati_ton = gercek_donati_kg / 1000.0
            gercek_donati_mal = gercek_donati_ton * float(donati_fiyat)

            gercek_donati_kullan = False
            if gercek_donati_var:
                gercek_donati_kullan = st.toggle(
                    f"Kaba yapı özetinde tahmini ({toplam_donati:,.2f} t) yerine modeldeki gerçek donatıyı ({gercek_donati_ton:,.2f} t) esas al",
                    value=False,
                )

            secili_donati_ton = gercek_donati_ton if gercek_donati_kullan else toplam_donati
            secili_donati_mal = gercek_donati_mal if gercek_donati_kullan else toplam_donati_mal
            secili_donati_etiket = (
                "Modeldeki Gerçek Donatı (IFC)" if gercek_donati_kullan else "Tahmini İnşaat Demiri (Donatı)"
            )
            secili_kaba_mal = toplam_beton_mal + toplam_kalip_mal + secili_donati_mal

            kaba_ozet = pd.DataFrame([
                {
                    "Kalem": f"Hazır Beton (%{fire_orani:g} Fireli)",
                    "Miktar": round(toplam_fireli, 2),
                    "Birim": "m³",
                    "Maliyet_TL": round(toplam_beton_mal, 0),
                    "Pay_%": round((toplam_beton_mal / secili_kaba_mal * 100), 1) if secili_kaba_mal > 0 else 0.0,
                },
                {
                    "Kalem": "Kalıp İşçilik + Malzeme",
                    "Miktar": round(toplam_kalip, 2),
                    "Birim": "m²",
                    "Maliyet_TL": round(toplam_kalip_mal, 0),
                    "Pay_%": round((toplam_kalip_mal / secili_kaba_mal * 100), 1) if secili_kaba_mal > 0 else 0.0,
                },
                {
                    "Kalem": secili_donati_etiket,
                    "Miktar": round(secili_donati_ton, 2),
                    "Birim": "ton",
                    "Maliyet_TL": round(secili_donati_mal, 0),
                    "Pay_%": round((secili_donati_mal / secili_kaba_mal * 100), 1) if secili_kaba_mal > 0 else 0.0,
                },
            ])

            tahmini_yogunluk = (toplam_donati * 1000.0 / toplam_beton) if toplam_beton > 0 else 0.0
            gercek_yogunluk = (gercek_donati_kg / toplam_beton) if toplam_beton > 0 else 0.0
            fark_donati_ton = gercek_donati_ton - toplam_donati
            fark_donati_yuzde = (fark_donati_ton / toplam_donati * 100.0) if toplam_donati > 0 else 0.0

            donati_karsilastirma = pd.DataFrame([
                {
                    "Yontem": "Tahmini Ön Metraj (kg/m³)",
                    "Agirlik_kg": round(toplam_donati * 1000.0, 1),
                    "Agirlik_ton": round(toplam_donati, 3),
                    "Yogunluk_kg_m3": round(tahmini_yogunluk, 1),
                    "Maliyet_TL": round(toplam_donati_mal, 0),
                },
                {
                    "Yontem": "Modeldeki Gerçek Donatı (IFC)",
                    "Agirlik_kg": round(gercek_donati_kg, 1),
                    "Agirlik_ton": round(gercek_donati_ton, 3),
                    "Yogunluk_kg_m3": round(gercek_yogunluk, 1),
                    "Maliyet_TL": round(gercek_donati_mal, 0),
                },
            ])

            if not donati_df.empty:
                cap_ozet = (
                    donati_df.groupby(["Donati_Tipi", "Cap", "Celik_Sinifi"])
                    .agg(
                        Eleman_Sayisi=("GlobalId", "size"),
                        Toplam_Cubuk_Adedi=("Adet", "sum"),
                        Toplam_Uzunluk_m=("Toplam_Uzunluk_m", "sum"),
                        Agirlik_kg=("Kutle_kg", "sum"),
                    )
                    .reset_index()
                    .sort_values("Agirlik_kg", ascending=False)
                )
                cap_ozet["Agirlik_ton"] = (cap_ozet["Agirlik_kg"] / 1000.0).round(3)
            else:
                cap_ozet = pd.DataFrame(
                    columns=[
                        "Donati_Tipi", "Cap", "Celik_Sinifi", "Eleman_Sayisi",
                        "Toplam_Cubuk_Adedi", "Toplam_Uzunluk_m", "Agirlik_kg", "Agirlik_ton",
                    ]
                )

            if not donati_df.empty and "Cap_Kaynagi" in donati_df.columns:
                cap_kaynak_ozet = (
                    donati_df.groupby("Cap_Kaynagi")
                    .agg(
                        Eleman_Sayisi=("GlobalId", "size"),
                        Toplam_Cubuk_Adedi=("Adet", "sum"),
                        Agirlik_kg=("Kutle_kg", "sum"),
                    )
                    .reset_index()
                    .sort_values("Eleman_Sayisi", ascending=False)
                )
                cap_kaynak_ozet["Agirlik_ton"] = (cap_kaynak_ozet["Agirlik_kg"] / 1000.0).round(3)
            else:
                cap_kaynak_ozet = pd.DataFrame(
                    columns=["Cap_Kaynagi", "Eleman_Sayisi", "Toplam_Cubuk_Adedi", "Agirlik_kg", "Agirlik_ton"]
                )

            if kontrol_df.empty:
                kontrol_export_df = pd.DataFrame(
                    columns=[
                        "Durum", "GlobalId", "Kat", "IFC_Sinifi", "Atanan_Tur",
                        "Beton_Sinifi", "Eleman_Adi", "Malzemeler", "Hacim_m3", "Aciklama",
                    ]
                )
            else:
                kontrol_export_df = kontrol_df

            saglik_skoru, saglik_detay = bim_saglik_skoru_hesapla(model_tablosu, kontrol_df)
            skor_sinif = (
                "bim-pill-ok" if saglik_skoru >= 80 else ("bim-pill-warn" if saglik_skoru >= 50 else "bim-pill-err")
            )
            rapor_adi = f"{dosya_koku(yuklenen.name, 'beton_metraji')}_metraj.xlsx"
            sayfa_sayisi = 5 if not donati_df.empty else 4
            excel_verisi = excel_rapor_olustur(
                ozet, sinif_ozet, kaba_ozet, kontrol_export_df, donati_df, donati_karsilastirma, cap_ozet, cap_kaynak_ozet
            )

            if not girilenler.empty:
                ek = io.BytesIO(excel_verisi)
                with pd.ExcelWriter(ek, engine="openpyxl", mode="a") as ey:
                    girilenler.to_excel(ey, index=False, sheet_name="Elle_Girilenler")
                    for harf, g in {"A": 16, "B": 45, "C": 10, "D": 14, "E": 12}.items():
                        ey.sheets["Elle_Girilenler"].column_dimensions[harf].width = g
                excel_verisi = ek.getvalue()
                sayfa_sayisi += 1
                st.info(f"{girilenler['Hacim_m3'].sum():,.2f} m³ için beton oranı elle girildi (modelden değil).")

            # Üst Durum & Aksiyon Çubuğu
            bar_sol, bar_sag = st.columns([3.2, 1.3], vertical_alignment="center")
            with bar_sol:
                ek_rozetler = ""
                if meta["donati_eleman_sayisi"]:
                    ek_rozetler += f'<span class="bim-pill bim-pill-blue">Donatı: {meta["donati_eleman_sayisi"]} kayıt</span>'
                if meta["geom_hacim_sayisi"]:
                    ek_rozetler += f'<span class="bim-pill">3B Hacim: {meta["geom_hacim_sayisi"]}</span>'
                st.markdown(
                    f"""
                    <div class="pill-row">
                        <span class="bim-pill bim-pill-blue"><b>{yuklenen.name}</b></span>
                        <span class="bim-pill">{len(tablo):,} yapısal eleman</span>
                        <span class="bim-pill">Birimler: {meta['hacim_birimi']} · {meta['alan_birimi']} · {meta['uzunluk_birimi']}</span>
                        {ek_rozetler}
                        <span class="bim-pill {skor_sinif}">BIM Sağlık Skoru: <b>{saglik_skoru}/100</b></span>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
            with bar_sag:
                st.download_button(
                    f"Excel İndir ({sayfa_sayisi} Sayfa)",
                    excel_verisi,
                    file_name=rapor_adi,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True,
                )

            if not teklifler.empty:
                st.markdown("##### Teklif karşılaştırması (yalnızca fireli beton)")
                kars = teklifler.copy()
                kars["Tutar_TL"] = kars["TL_m3"] * toplam_fireli
                kars["Fark_TL"] = kars["Tutar_TL"] - kars["Tutar_TL"].min()
                st.dataframe(
                    kars.sort_values("Tutar_TL"),
                    hide_index=True,
                    column_config={
                        "TL_m3": st.column_config.NumberColumn("TL/m³", format="%.0f"),
                        "Tutar_TL": st.column_config.NumberColumn("Tutar (TL)", format="%.0f"),
                        "Fark_TL": st.column_config.NumberColumn("En ucuza fark (TL)", format="%.0f"),
                    },
                )

            # KPI Kartları (2 satır × 3 çerçeveli kart)
            k_satir1 = st.columns(3)
            with k_satir1[0]:
                with st.container(border=True):
                    st.metric(
                        "Kesin Beton (Net)",
                        f"{toplam_beton:,.2f} m³",
                        f"Sipariş (%{fire_orani:g} fire): {toplam_fireli:,.2f} m³ · ~{toplam_mikser} mikser",
                        delta_color="off",
                    )
            with k_satir1[1]:
                with st.container(border=True):
                    st.metric(
                        "Kalıp Alanı",
                        f"{toplam_kalip:,.2f} m²",
                        f"Kalıp bütçesi: {toplam_kalip_mal:,.0f} TL",
                        delta_color="off",
                    )
            with k_satir1[2]:
                with st.container(border=True):
                    if gercek_donati_var:
                        st.metric(
                            "Donatı (Gerçek / Tahmini)",
                            f"{gercek_donati_ton:,.2f} / {toplam_donati:,.2f} t",
                            f"Fark: {fark_donati_ton:+,.2f} t ({fark_donati_yuzde:+.1f}%)",
                            delta_color="off",
                        )
                    else:
                        st.metric(
                            "Tahmini Donatı",
                            f"{toplam_donati:,.2f} ton",
                            f"Donatı bütçesi: {toplam_donati_mal:,.0f} TL",
                            delta_color="off",
                        )

            k_satir2 = st.columns(3)
            with k_satir2[0]:
                with st.container(border=True):
                    st.metric(
                        "Toplam Kaba Yapı Maliyeti",
                        f"{secili_kaba_mal:,.0f} TL",
                        f"Beton: {toplam_beton_mal:,.0f} TL",
                        delta_color="off",
                    )
            with k_satir2[1]:
                with st.container(border=True):
                    toplam_h = float(tablo["Hacim"].fillna(0.0).sum())
                    belirsiz_oran = (toplam_belirsiz / toplam_h * 100.0) if toplam_h > 0 else 0.0
                    st.metric(
                        "Belirsiz (Elle Kontrol)",
                        f"{toplam_belirsiz:,.2f} m³",
                        f"Model hacminin %{belirsiz_oran:.1f}'i",
                        delta_color="off",
                    )
            with k_satir2[2]:
                with st.container(border=True):
                    st.metric(
                        "Beton Dışı (Metraj Dışı)",
                        f"{toplam_disi:,.2f} m³",
                        f"{len(kontrol_df)} kontrol kaydı",
                        delta_color="off",
                    )

            if eksik_hacim > 0:
                st.warning(f"{eksik_hacim} elemanın hacim bilgisi okunamadı (Kalite Kontrol sekmesini inceleyin).")
            if eksik_kalip > 0:
                st.info(
                    f"{eksik_kalip} beton elemanda Qto kalıp alanı bulunamadı. "
                    "Sol menüdeki 3B Geometri ayarından yedek kalıp hesabını açabilirsiniz."
                )

            donati_sekme_etiketi = (
                f"Donatı ({gercek_donati_ton:,.2f} t)" if gercek_donati_var else "Donatı (Tahmini)"
            )
            alt1, alt2, alt3, alt4, alt5 = st.tabs([
                "Genel Bakış",
                "Detaylı Metraj",
                "Beton Sınıfı & Sipariş",
                donati_sekme_etiketi,
                f"Kalite Kontrol ({len(kontrol_df)})",
            ])

            # --- ALT SEKME 1: GENEL BAKIŞ ---
            with alt1:
                g_sol, g_sag = st.columns([1.45, 1.0])
                with g_sol:
                    with st.container(border=True):
                        st.markdown("##### Kat Bazında Hacim Dağılımı")
                        kat_hacim_grafigi_ciz(ozet)
                with g_sag:
                    with st.container(border=True):
                        st.markdown("##### Kaba Yapı Maliyet Payları")
                        kaba_maliyet_donut_ciz(kaba_ozet)

                st.markdown("##### Kaba Yapı Bütçe Özeti")
                st.dataframe(
                    kaba_ozet,
                    hide_index=True,
                    use_container_width=True,
                    column_config={
                        "Kalem": st.column_config.TextColumn("İş Kalemi"),
                        "Miktar": st.column_config.NumberColumn("Miktar", format="%.2f"),
                        "Birim": st.column_config.TextColumn("Birim", width="small"),
                        "Maliyet_TL": st.column_config.NumberColumn("Maliyet (TL)", format="%,.0f ₺"),
                        "Pay_%": st.column_config.ProgressColumn(
                            "Bütçe Payı", min_value=0, max_value=100, format="%.1f%%"
                        ),
                    },
                )

                st.markdown("##### Kat Bazında Döküm ve Lojistik Planı")
                st.dataframe(
                    kat_siparis,
                    hide_index=True,
                    use_container_width=True,
                    column_config={
                        "Kat": st.column_config.TextColumn("Kat"),
                        "Net_Beton_m3": st.column_config.NumberColumn("Net Beton", format="%.2f m³"),
                        "Fireli_Siparis_m3": st.column_config.NumberColumn("Fireli Sipariş", format="%.2f m³"),
                        "Transmikser_Adedi": st.column_config.NumberColumn("Mikser", format="%d adet"),
                        "Kalip_m2": st.column_config.NumberColumn("Kalıp Alanı", format="%.2f m²"),
                        "Tahmini_Donati_ton": st.column_config.NumberColumn("Tahmini Donatı", format="%.2f t"),
                        "Kaba_Yapi_Maliyeti_TL": st.column_config.NumberColumn("Kaba Yapı Maliyeti", format="%,.0f ₺"),
                    },
                )

            # --- ALT SEKME 2: DETAYLI METRAJ ---
            with alt2:
                f_c1, f_c2, f_c3 = st.columns([1.2, 1.2, 1.0])
                kat_secenekleri = sorted(ozet["Kat"].unique().tolist())
                tur_secenekleri = sorted(ozet["Tür"].unique().tolist())
                secili_katlar = f_c1.multiselect("Kat filtresi", kat_secenekleri, default=kat_secenekleri)
                secili_turler = f_c2.multiselect("Eleman türü filtresi", tur_secenekleri, default=tur_secenekleri)
                sadece_beton = f_c3.checkbox("Yalnızca beton içeren satırlar", value=False)

                filtreli_ozet = ozet[
                    ozet["Kat"].isin(secili_katlar) & ozet["Tür"].isin(secili_turler)
                ]
                if sadece_beton:
                    filtreli_ozet = filtreli_ozet[filtreli_ozet["Net_Beton_m3"] > 0]

                st.dataframe(
                    filtreli_ozet,
                    hide_index=True,
                    use_container_width=True,
                    column_config={
                        "Kat": st.column_config.TextColumn("Kat"),
                        "Tür": st.column_config.TextColumn("Eleman Türü"),
                        "Beton_Sinifi": st.column_config.TextColumn("Beton Sınıfı"),
                        "Adet": st.column_config.NumberColumn("Adet", format="%d"),
                        "Toplam_m3": st.column_config.NumberColumn("Toplam", format="%.2f m³"),
                        "Net_Beton_m3": st.column_config.NumberColumn("Net Beton", format="%.2f m³"),
                        "Fireli_Siparis_m3": st.column_config.NumberColumn("Sipariş", format="%.2f m³"),
                        "Beton_Disi_m3": st.column_config.NumberColumn("Beton Dışı", format="%.2f m³"),
                        "Belirsiz_m3": st.column_config.NumberColumn("Belirsiz", format="%.2f m³"),
                        "Kalip_m2": st.column_config.NumberColumn("Kalıp", format="%.2f m²"),
                        "Tahmini_Donati_ton": st.column_config.NumberColumn("Donatı (T.)", format="%.2f t"),
                        "Beton_Maliyeti_TL": st.column_config.NumberColumn("Beton TL", format="%,.0f ₺"),
                        "Kalip_Maliyeti_TL": st.column_config.NumberColumn("Kalıp TL", format="%,.0f ₺"),
                        "Donati_Maliyeti_TL": st.column_config.NumberColumn("Donatı TL", format="%,.0f ₺"),
                        "Kaba_Yapi_Maliyeti_TL": st.column_config.NumberColumn("Kaba Toplam", format="%,.0f ₺"),
                    },
                )
                st.caption(
                    "Kalıp hesabı: Perdelerde 2×NetSideArea, döşemelerde NetArea+kenar (zemine oturanlarda yalnızca kenar), kolon/kirişlerde OuterSurfaceArea, "
                    "temellerde yan yüzey (OuterSurfaceArea veya Çevre×Kalınlık) kullanılır. Excel çıktısı her zaman tüm modeli içerir."
                )

            # --- ALT SEKME 3: BETON SINIFI & SİPARİŞ ---
            with alt3:
                if beton_siniflari:
                    with st.container(border=True):
                        st.markdown("##### Beton Sınıfına Özel Birim Fiyatlar (TL/m³)")
                        sutunlar = st.columns(min(len(beton_siniflari), 4))
                        for idx, sinif_ad in enumerate(beton_siniflari):
                            sutunlar[idx % len(sutunlar)].number_input(
                                f"{sinif_ad} (TL/m³)",
                                min_value=0,
                                step=100,
                                key=f"birim_fiyat_{sinif_ad}",
                            )

                st.markdown("##### Dayanım Sınıfına Göre Beton Sipariş Dökümü")
                st.dataframe(
                    sinif_ozet,
                    hide_index=True,
                    use_container_width=True,
                    column_config={
                        "Beton_Sinifi": st.column_config.TextColumn("Beton Sınıfı"),
                        "Eleman_Adedi": st.column_config.NumberColumn("Eleman", format="%d"),
                        "Net_Beton_m3": st.column_config.NumberColumn("Net Beton", format="%.2f m³"),
                        "Fireli_Siparis_m3": st.column_config.NumberColumn("Fireli Sipariş", format="%.2f m³"),
                        "Transmikser_Adedi": st.column_config.NumberColumn("Transmikser", format="%d adet"),
                        "Belirsiz_m3": st.column_config.NumberColumn("Belirsiz", format="%.2f m³"),
                        "Birim_Fiyat_TL": st.column_config.NumberColumn("Birim Fiyat", format="%,.0f ₺"),
                        "Beton_Maliyeti_TL": st.column_config.NumberColumn("Sipariş Tutarı", format="%,.0f ₺"),
                    },
                )
                if not sinif_ozet.empty:
                    with st.container(border=True):
                        st.markdown("##### Dayanım Sınıfı Bazlı Sipariş Hacmi")
                        basit_bar_grafik_ciz(
                            sinif_ozet, "Beton_Sinifi", "Fireli_Siparis_m3",
                            "Beton Sınıfı", "Fireli Sipariş (m³)", renk="#2563EB",
                        )

            # --- ALT SEKME 4: DONATI ANALİZİ ---
            with alt4:
                if not donati_df.empty:
                    dc = st.columns(4)
                    with dc[0]:
                        with st.container(border=True):
                            st.metric("Gerçek Donatı (IFC)", f"{gercek_donati_ton:,.3f} t", f"{gercek_donati_kg:,.0f} kg", delta_color="off")
                    with dc[1]:
                        with st.container(border=True):
                            st.metric("Tahmini Donatı", f"{toplam_donati:,.3f} t", f"{toplam_donati * 1000:,.0f} kg", delta_color="off")
                    with dc[2]:
                        with st.container(border=True):
                            st.metric("Fark (Gerçek − Tahmini)", f"{fark_donati_ton:+,.3f} t", f"{fark_donati_yuzde:+.1f}%", delta_color="off")
                    with dc[3]:
                        with st.container(border=True):
                            st.metric("Gerçekleşen Yoğunluk", f"{gercek_yogunluk:,.1f} kg/m³", f"Tahmini: {tahmini_yogunluk:,.1f} kg/m³", delta_color="off")

                    if gercek_yogunluk > 0 and gercek_yogunluk < 40:
                        st.info(
                            "Modeldeki toplam donatı yoğunluğu 40 kg/m³'ün altında. Bu durum genellikle "
                            "modelde tüm yapının değil, yalnızca seçili elemanların donatılarının modellendiğini gösterir."
                        )

                    st.markdown("##### Yöntem Karşılaştırması")
                    st.dataframe(
                        donati_karsilastirma,
                        hide_index=True,
                        use_container_width=True,
                        column_config={
                            "Yontem": st.column_config.TextColumn("Yöntem"),
                            "Agirlik_kg": st.column_config.NumberColumn("Ağırlık (kg)", format="%,.1f kg"),
                            "Agirlik_ton": st.column_config.NumberColumn("Ağırlık (ton)", format="%.3f t"),
                            "Yogunluk_kg_m3": st.column_config.NumberColumn("Yoğunluk", format="%.1f kg/m³"),
                            "Maliyet_TL": st.column_config.NumberColumn("Maliyet", format="%,.0f ₺"),
                        },
                    )

                    d_sol, d_sag = st.columns([1.3, 1.0])
                    with d_sol:
                        st.markdown("##### Çap ve Çelik Sınıfına Göre Döküm")
                        st.dataframe(
                            cap_ozet,
                            hide_index=True,
                            use_container_width=True,
                            column_config={
                                "Donati_Tipi": st.column_config.TextColumn("Tip"),
                                "Cap": st.column_config.TextColumn("Çap"),
                                "Celik_Sinifi": st.column_config.TextColumn("Çelik"),
                                "Eleman_Sayisi": st.column_config.NumberColumn("Kayıt", format="%d"),
                                "Toplam_Cubuk_Adedi": st.column_config.NumberColumn("Çubuk", format="%d"),
                                "Toplam_Uzunluk_m": st.column_config.NumberColumn("Uzunluk", format="%,.2f m"),
                                "Agirlik_kg": st.column_config.NumberColumn("Ağırlık (kg)", format="%,.2f kg"),
                                "Agirlik_ton": st.column_config.NumberColumn("Ağırlık (t)", format="%.3f t"),
                            },
                        )
                    with d_sag:
                        with st.container(border=True):
                            st.markdown("##### Çap Bazında Ağırlık (kg)")
                            cap_grafik = cap_ozet.groupby("Cap", as_index=False)["Agirlik_kg"].sum()
                            basit_bar_grafik_ciz(cap_grafik, "Cap", "Agirlik_kg", "Çap", "Ağırlık (kg)", renk="#0EA5E9")

                    if not cap_kaynak_ozet.empty:
                        st.markdown("##### Çap Okuma Kaynağı Özeti")
                        st.dataframe(
                            cap_kaynak_ozet,
                            hide_index=True,
                            use_container_width=True,
                            column_config={
                                "Cap_Kaynagi": st.column_config.TextColumn("Çap Kaynağı"),
                                "Eleman_Sayisi": st.column_config.NumberColumn("Kayıt", format="%d"),
                                "Toplam_Cubuk_Adedi": st.column_config.NumberColumn("Çubuk", format="%d"),
                                "Agirlik_kg": st.column_config.NumberColumn("Ağırlık (kg)", format="%,.2f kg"),
                                "Agirlik_ton": st.column_config.NumberColumn("Ağırlık (t)", format="%.3f t"),
                            },
                        )

                    with st.expander(f"Tüm Donatı Kayıtları ve Hesap Kaynağı ({len(donati_df)} eleman)"):
                        st.dataframe(donati_df, hide_index=True, use_container_width=True)
                else:
                    st.info(
                        "Bu IFC modelinde modellenmiş donatı elemanı (IfcReinforcingBar / IfcReinforcingMesh) bulunamadı. "
                        "Aşağıda eleman türüne göre ön metraj (kg/m³) tahmini gösterilmektedir."
                    )
                    tur_donati = (
                        tablo[tablo["Beton"].fillna(0) > 0]
                        .groupby("Tür")
                        .agg(
                            Net_Beton_m3=("Beton", "sum"),
                            Oran_kg_m3=("Donati_Orani_kg_m3", "first"),
                            Tahmini_Donati_ton=("Tahmini_Donati_ton", "sum"),
                            Donati_Maliyeti_TL=("Donati_Maliyeti", "sum"),
                        )
                        .reset_index()
                    )
                    st.dataframe(
                        tur_donati,
                        hide_index=True,
                        use_container_width=True,
                        column_config={
                            "Tür": st.column_config.TextColumn("Eleman Türü"),
                            "Net_Beton_m3": st.column_config.NumberColumn("Net Beton", format="%.2f m³"),
                            "Oran_kg_m3": st.column_config.NumberColumn("Ön Metraj Oranı", format="%.0f kg/m³"),
                            "Tahmini_Donati_ton": st.column_config.NumberColumn("Tahmini Donatı", format="%.2f t"),
                            "Donati_Maliyeti_TL": st.column_config.NumberColumn("Maliyet", format="%,.0f ₺"),
                        },
                    )

            # --- ALT SEKME 5: KALİTE KONTROL ---
            with alt5:
                with st.container(border=True):
                    st.markdown(f"##### BIM Model Sağlık Skoru: **{saglik_skoru} / 100**")
                    sd_cols = st.columns(4)
                    for idx, (baslik, puan) in enumerate(saglik_detay.items()):
                        maks = int(baslik.split("(")[1].replace(")", ""))
                        sd_cols[idx].metric(baslik.split(" (")[0], f"{puan:g} / {maks}")

                if not kontrol_df.empty:
                    kf1, kf2 = st.columns([1.4, 1.0])
                    durum_secenekleri = sorted(kontrol_df["Durum"].unique().tolist())
                    secili_durumlar = kf1.multiselect("Uyarı türü filtresi", durum_secenekleri, default=durum_secenekleri)
                    arama_metni = kf2.text_input("GlobalId, eleman adı veya malzeme ara", placeholder="Örn. Pile Cap, 345 MPa...")

                    filtreli_kk = kontrol_df[kontrol_df["Durum"].isin(secili_durumlar)].copy()
                    if arama_metni.strip():
                        q = arama_metni.strip().lower()
                        maske = (
                            filtreli_kk["GlobalId"].str.lower().str.contains(q, na=False)
                            | filtreli_kk["Eleman_Adi"].str.lower().str.contains(q, na=False)
                            | filtreli_kk["Malzemeler"].str.lower().str.contains(q, na=False)
                            | filtreli_kk["Aciklama"].str.lower().str.contains(q, na=False)
                        )
                        filtreli_kk = filtreli_kk[maske]

                    kontrol_ozet = (
                        filtreli_kk.groupby(["Durum", "Kat", "Atanan_Tur", "Beton_Sinifi", "Eleman_Adi", "Malzemeler"])
                        .agg(Adet=("GlobalId", "size"), Toplam_Hacim_m3=("Hacim_m3", "sum"))
                        .reset_index()
                        .sort_values("Toplam_Hacim_m3", ascending=False)
                    )
                    st.markdown(f"##### Gruplanmış Anomali Özeti ({len(filtreli_kk)} kayıt)")
                    st.dataframe(
                        kontrol_ozet,
                        hide_index=True,
                        use_container_width=True,
                        column_config={
                            "Durum": st.column_config.TextColumn("Uyarı Türü"),
                            "Kat": st.column_config.TextColumn("Kat"),
                            "Atanan_Tur": st.column_config.TextColumn("Atanan Tür"),
                            "Beton_Sinifi": st.column_config.TextColumn("Beton Sınıfı"),
                            "Eleman_Adi": st.column_config.TextColumn("Eleman / Tip Adı"),
                            "Malzemeler": st.column_config.TextColumn("Malzemeler"),
                            "Adet": st.column_config.NumberColumn("Adet", format="%d"),
                            "Toplam_Hacim_m3": st.column_config.NumberColumn("Toplam Hacim", format="%.2f m³"),
                        },
                    )
                    with st.expander(f"Tüm Eleman Detayları — GlobalId Listesi ({len(filtreli_kk)} satır)"):
                        st.dataframe(filtreli_kk, hide_index=True, use_container_width=True)
                else:
                    st.success("Tebrikler! Modelde kalite kontrol uyarısı gerektiren eleman bulunmadı.")

# ==================== SEKME 2: REVİZYON KARŞILAŞTIRMA ====================
with ana_sekme2:
    st.markdown(
        "İki farklı proje revizyonunu **GlobalId** üzerinden karşılaştırın; eklenen, silinen ve değişen "
        "elemanların metraj ile kaba yapı bütçesine etkisini anında görün."
    )
    u1, u2 = st.columns(2)
    with u1:
        with st.container(border=True):
            dosya_v1 = st.file_uploader("Eski Revizyon (v1)", type="ifc", key="rev_v1")
    with u2:
        with st.container(border=True):
            dosya_v2 = st.file_uploader("Yeni Revizyon (v2)", type="ifc", key="rev_v2")

    if dosya_v1 and dosya_v2:
        with st.spinner("İki revizyon karşılaştırılıyor..."):
            t1_ham, _, _, m1 = analiz_onbellekli(dosya_v1.getvalue(), geometri_hacim_yedek, geometri_kalip_yedek)
            t2_ham, _, _, m2 = analiz_onbellekli(dosya_v2.getvalue(), geometri_hacim_yedek, geometri_kalip_yedek)

        if t1_ham.empty or t2_ham.empty:
            st.warning("Dosyalardan birinde yapısal eleman bulunamadı.")
        else:
            sinif_fiyat_rev = {"Beton Dışı": 0.0}
            df1 = maliyet_ve_metraj_hesapla(
                t1_ham, fire_orani, sinif_fiyat_rev, fiyat, kalip_fiyat, donati_fiyat, donati_oranlari
            )
            df2 = maliyet_ve_metraj_hesapla(
                t2_ham, fire_orani, sinif_fiyat_rev, fiyat, kalip_fiyat, donati_fiyat, donati_oranlari
            )

            fark_df = revizyon_karsilastir(df1, df2)
            degisenler = fark_df[fark_df["Degisim"] != "Değişmedi"].copy()

            b1, b2 = float(df1["Beton"].sum()), float(df2["Beton"].sum())
            k1, k2 = float(df1["Kalip_m2"].sum()), float(df2["Kalip_m2"].sum())
            d1, d2 = float(df1["Tahmini_Donati_ton"].sum()), float(df2["Tahmini_Donati_ton"].sum())
            c1_m, c2_m = float(df1["Kaba_Maliyet"].sum()), float(df2["Kaba_Maliyet"].sum())

            kat1 = df1.groupby("Kat")[["Beton", "Kalip_m2", "Tahmini_Donati_ton", "Kaba_Maliyet"]].sum()
            kat2 = df2.groupby("Kat")[["Beton", "Kalip_m2", "Tahmini_Donati_ton", "Kaba_Maliyet"]].sum()
            kat_fark = kat1.join(kat2, how="outer", lsuffix="_v1", rsuffix="_v2").fillna(0.0)
            kat_fark["Fark_Beton_m3"] = kat_fark["Beton_v2"] - kat_fark["Beton_v1"]
            kat_fark["Fark_Kalip_m2"] = kat_fark["Kalip_m2_v2"] - kat_fark["Kalip_m2_v1"]
            kat_fark["Fark_Donati_ton"] = kat_fark["Tahmini_Donati_ton_v2"] - kat_fark["Tahmini_Donati_ton_v1"]
            kat_fark["Fark_Maliyet_TL"] = kat_fark["Kaba_Maliyet_v2"] - kat_fark["Kaba_Maliyet_v1"]
            kat_fark_tablo = kat_fark.reset_index()[
                ["Kat", "Beton_v1", "Beton_v2", "Fark_Beton_m3", "Fark_Kalip_m2", "Fark_Donati_ton", "Fark_Maliyet_TL"]
            ]

            ozet_fark = pd.DataFrame([
                {"Metrik": "Kesin Beton (m³)", "v1": round(b1, 2), "v2": round(b2, 2), "Fark": round(b2 - b1, 2)},
                {"Metrik": "Kalıp Alanı (m²)", "v1": round(k1, 2), "v2": round(k2, 2), "Fark": round(k2 - k1, 2)},
                {"Metrik": "Tahmini Donatı (ton)", "v1": round(d1, 2), "v2": round(d2, 2), "Fark": round(d2 - d1, 2)},
                {"Metrik": "Kaba Yapı Maliyeti (TL)", "v1": round(c1_m, 0), "v2": round(c2_m, 0), "Fark": round(c2_m - c1_m, 0)},
            ])
            rev_tampon = io.BytesIO()
            with pd.ExcelWriter(rev_tampon, engine="openpyxl") as ry:
                ozet_fark.to_excel(ry, index=False, sheet_name="Ozet_Fark")
                kat_fark_tablo.to_excel(ry, index=False, sheet_name="Kat_Farki")
                degisenler.to_excel(ry, index=False, sheet_name="Eleman_Degisiklikleri")
                for sayfa_ad in ry.sheets:
                    ws = ry.sheets[sayfa_ad]
                    for col in ws.columns:
                        ws.column_dimensions[col[0].column_letter].width = 18

            rev_rapor_adi = f"{dosya_koku(dosya_v1.name, 'v1')}_vs_{dosya_koku(dosya_v2.name, 'v2')}_fark.xlsx"

            rb_sol, rb_sag = st.columns([3.0, 1.4], vertical_alignment="center")
            sayim = fark_df["Degisim"].value_counts()
            with rb_sol:
                st.markdown(
                    f"""
                    <div class="pill-row">
                        <span class="bim-pill bim-pill-ok">Eklendi: <b>{int(sayim.get('Eklendi', 0))}</b></span>
                        <span class="bim-pill bim-pill-err">Silindi: <b>{int(sayim.get('Silindi', 0))}</b></span>
                        <span class="bim-pill bim-pill-warn">Değişti: <b>{int(sayim.get('Değişti', 0))}</b></span>
                        <span class="bim-pill">Değişmedi: <b>{int(sayim.get('Değişmedi', 0))}</b></span>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
            with rb_sag:
                st.download_button(
                    "Fark Raporu İndir (Excel)",
                    rev_tampon.getvalue(),
                    file_name=rev_rapor_adi,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True,
                )

            rk = st.columns(4)
            with rk[0]:
                with st.container(border=True):
                    st.metric("Kesin Beton (v2)", f"{b2:,.2f} m³", f"{b2 - b1:+,.2f} m³")
            with rk[1]:
                with st.container(border=True):
                    st.metric("Kalıp Alanı (v2)", f"{k2:,.2f} m²", f"{k2 - k1:+,.2f} m²")
            with rk[2]:
                with st.container(border=True):
                    st.metric("Tahmini Donatı (v2)", f"{d2:,.2f} ton", f"{d2 - d1:+,.2f} ton")
            with rk[3]:
                with st.container(border=True):
                    st.metric("Kaba Yapı Maliyeti (v2)", f"{c2_m:,.0f} TL", f"{c2_m - c1_m:+,.0f} TL")

            st.markdown("##### Kat Bazında Revizyon Farkı")
            st.dataframe(
                kat_fark_tablo,
                hide_index=True,
                use_container_width=True,
                column_config={
                    "Kat": st.column_config.TextColumn("Kat"),
                    "Beton_v1": st.column_config.NumberColumn("Beton v1", format="%.2f m³"),
                    "Beton_v2": st.column_config.NumberColumn("Beton v2", format="%.2f m³"),
                    "Fark_Beton_m3": st.column_config.NumberColumn("Δ Beton", format="%+.2f m³"),
                    "Fark_Kalip_m2": st.column_config.NumberColumn("Δ Kalıp", format="%+.2f m²"),
                    "Fark_Donati_ton": st.column_config.NumberColumn("Δ Donatı", format="%+.2f t"),
                    "Fark_Maliyet_TL": st.column_config.NumberColumn("Δ Maliyet", format="%+,.0f ₺"),
                },
            )
            with st.container(border=True):
                basit_bar_grafik_ciz(
                    kat_fark_tablo, "Kat", "Fark_Beton_m3",
                    "Kat", "Beton Farkı (m³)", renk="#2563EB", yukseklik=260,
                )

            st.markdown(f"##### Eleman Bazlı Değişiklik Listesi ({len(degisenler)})")
            if degisenler.empty:
                st.success("İki revizyon arasında yapısal fark tespit edilmedi.")
            else:
                deg_filtre = st.multiselect(
                    "Değişiklik türü",
                    ["Eklendi", "Silindi", "Değişti"],
                    default=["Eklendi", "Silindi", "Değişti"],
                )
                st.dataframe(
                    degisenler[degisenler["Degisim"].isin(deg_filtre)],
                    hide_index=True,
                    use_container_width=True,
                )

# ==================== SEKME 3: MANUEL CSV TABLOSU ====================
with ana_sekme3:
    st.markdown("Hızlı ön hesap için `elemanlar.csv` tablosunu doğrudan düzenleyebilirsiniz.")
    veri = pd.read_csv("elemanlar.csv")
    veri = st.data_editor(veri, num_rows="dynamic", use_container_width=True)
    sayilar = veri[["en", "derinlik", "boy", "adet", "kat"]].apply(pd.to_numeric, errors="coerce")
    hatali = sayilar.isna().any(axis=1)
    if hatali.any():
        st.warning(f"{hatali.sum()} satır eksik ya da hatalı, hesaba katılmadı.")
    s = sayilar[~hatali].copy()
    s["Beton (m3)"] = s["en"] * s["derinlik"] * s["boy"] * s["adet"]
    katlar = s.groupby("kat", as_index=False)["Beton (m3)"].sum()
    katlar["kat"] = katlar["kat"].astype(str)

    mc1, mc2, mc3 = st.columns(3)
    with mc1:
        with st.container(border=True):
            st.metric("Toplam Beton (Net)", f"{katlar['Beton (m3)'].sum():,.2f} m³")
    with mc2:
        with st.container(border=True):
            fireli_csv = katlar["Beton (m3)"].sum() * (1.0 + fire_orani / 100.0)
            st.metric(f"Sipariş (%{fire_orani:g} Fireli)", f"{fireli_csv:,.2f} m³")
    with mc3:
        with st.container(border=True):
            st.metric("Maliyet (Net)", f"{katlar['Beton (m3)'].sum() * fiyat:,.0f} TL")

    if not katlar.empty:
        with st.container(border=True):
            basit_bar_grafik_ciz(katlar, "kat", "Beton (m3)", "Kat", "Beton (m³)", renk="#2563EB")
