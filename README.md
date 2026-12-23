# IFC Beton Metrajı, Kaba Yapı ve BIM Kalite Kontrol

Streamlit ve `ifcopenshell` tabanlı BIM metraj (QTO), kaba yapı maliyet tahmini, donatı analizi ve revizyon karşılaştırma uygulaması.

Canlı uygulama: **https://iekmetraj.streamlit.app**

## Öne Çıkan Özellikler

- **Tek Model Analizi (IFC2x3 / IFC4):** Kat, eleman türü ve beton dayanım sınıfına göre net hacim, fireli sipariş, transmikser adedi, kalıp alanı ve donatı tonajı çıkarır.
- **Birim ve Geometri Düzeltmeleri:** `VOLUMEUNIT`, `AREAUNIT`, `LENGTHUNIT` ve `MASSUNIT` dönüşümleri; `Perimeter` için izoperimetrik `mm/m` kontrolü; `NetVolume`/`GrossVolume` eksikliğinde `ifcopenshell.geom` 3B yedek motoru.
- **Malzeme ve Katman Filtreleri:** Yığma/briket (`Masonry - Concrete Block`, `CMU`) ayrımı, varsayılan/isimsiz malzeme (`<Unnamed>`, `Default Wall`) uyarısı ve `0 mm` membran (`Damp-proofing`) katmanlarının kalınlık hesabından düşülmesi.
- **Gerçek Donatı vs. Ön Metraj:** `IfcReinforcingBar` ve `IfcReinforcingMesh` elemanlarından çap (`NominalDiameter`, ad/referans ve `IfcSweptDiskSolid` profil/geometri) ve kütle okuma; `kg/m³` ön metraj tahmini ile karşılaştırma ve kaba yapı özetinde seçilebilir kullanım.
- **BIM Sağlık Skoru ve Kalite Kontrol:** `IfcSlab` olarak kayıtlı temel/kazık uyarıları, eksik dayanım sınıfları ve `GlobalId` bazlı arama/filtreleme.
- **Revizyon Karşılaştırma (v1 vs v2):** `GlobalId` eşleştirmesiyle *Eklendi*, *Silindi*, *Değişti* ve *Değişmedi* farkları, kat bazlı değişim grafiği ve 3 sayfalı Excel fark raporu (`Ozet_Fark`, `Kat_Farki`, `Eleman_Degisiklikleri`).
- **Çok Sayfalı Excel Raporu:** Dinamik `=SUM` formüllü `Metraj`, `Beton_Sinifi_Ozeti`, `Kaba_Yapi_Ozeti`, `Kalite_Kontrol` ve modelde donatı varsa `Donati_Analizi` (yöntem karşılaştırması, çap dökümü ve `TOPLAM KAYNAK` dahil kaynak özeti).

## Bağımlılıklar (`requirements.txt`)



## Yerel Çalıştırma

