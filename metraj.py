import csv

toplam = 0
katlar = {}

with open("elemanlar.csv") as dosya:
    for satir_no, k in enumerate(csv.DictReader(dosya), start=2):
        try:
            hacim = float(k["en"]) * float(k["derinlik"]) * float(k["boy"]) * int(k["adet"])
        except (ValueError, TypeError):
            print(f"UYARI: {satir_no}. satır ({k['ad']}) hatalı, hesaba katılmadı.")
            continue
        kat = k["kat"]
        katlar[kat] = katlar.get(kat, 0) + hacim
        toplam += hacim

for kat, hacim in katlar.items():
    print(f"Kat {kat}: {hacim:.2f} m3")

birim_fiyat = 3000
print(f"Toplam beton: {toplam:.2f} m3")
print(f"Beton maliyeti: {toplam * birim_fiyat:,.0f} TL")
def tr(sayi):
    return f"{sayi:.2f}".replace(".", ",")

with open("rapor.csv", "w", newline="", encoding="utf-8-sig") as dosya:
    yaz = csv.writer(dosya, delimiter=";")
    yaz.writerow(["Kat", "Beton (m3)", "Maliyet (TL)"])
    for kat, hacim in katlar.items():
        yaz.writerow([kat, tr(hacim), tr(hacim * birim_fiyat)])
    yaz.writerow(["TOPLAM", tr(toplam), tr(toplam * birim_fiyat)])

print("Rapor hazır: rapor.csv")