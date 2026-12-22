import ifcopenshell
import ifcopenshell.util.element as el

model = ifcopenshell.open("model.ifc")
kolonlar = model.by_type("IfcColumn")
toplam = 0
eksik = 0

for kolon in kolonlar:
    miktar = el.get_psets(kolon, qtos_only=True)
    hacimler = [q["NetVolume"] for q in miktar.values() if "NetVolume" in q]
    if hacimler:
        toplam += hacimler[0]
    else:
        eksik += 1

print(f"Kolon sayısı: {len(kolonlar)}")
print(f"Hacmi olmayan kolon: {eksik}")
print(f"Toplam (modelin kendi biriminde): {toplam:.2f}")

katlar = {}
for kolon in kolonlar:
    yer = el.get_container(kolon)
    kat = yer.Name if yer else "Katı belirsiz"
    miktar = el.get_psets(kolon, qtos_only=True)
    hacim = sum(q.get("NetVolume", 0) for q in miktar.values())
    adet, toplam_hacim = katlar.get(kat, (0, 0))
    katlar[kat] = (adet + 1, toplam_hacim + hacim)

print()
for kat, (adet, hacim) in katlar.items():
    print(f"{kat}: {adet} kolon, {hacim:.2f} m3")
