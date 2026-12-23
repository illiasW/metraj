# Beton Metrajı

IFC (BIM) modelinden kat ve eleman bazında beton, kalıp ve tahmini donatı metrajı çıkaran web uygulaması.

Dene: https://iekmetraj.streamlit.app

## Neler yapıyor

- Modeldeki hacimleri okur, beton olmayan malzemeyi ayırır.
- Beton oranı belli olmayan elemanları "belirsiz" gösterir; oran elle girilebilir.
- Model eksiklerini listeler, Excel raporu verir.
- Girilen tekliflerle ya da e-Fatura (XML) ortalamasıyla maliyet hesaplar.

## Bilinen eksikler

- Sonuçlar modelin doğruluğuna bağlıdır. Sipariş öncesi elle kontrol gerekir.
- Donatı (kg/m³) ve birim fiyatlar varsayımdır.
- Kalıp hesabı yaklaşıktır; kirişle birleşen döşeme kenarları düşülmez.
- "Zemine oturan döşeme" tahmini, döşeme bulunan en alt kata göre yapılır.
- Elle oran girilen elemanlara kalıp eklenmez.
- e-Fatura okuma gerçek bir faturayla denenmedi.

## Çalıştırma

    pip install -r requirements.txt
    streamlit run arayuz.py
