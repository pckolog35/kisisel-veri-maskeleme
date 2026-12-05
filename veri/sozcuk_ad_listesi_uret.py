"""
Sözcük, yer ya da kurum adı da olan ad ve soyad listelerini (sozcuk-adlar.txt, sozcuk-soyadlar.txt) üretir.
- Kaynak: MIT lisanslı açık ad listesi düz CSV'leri; yalnız dizgi alınır, kişi sayısı ve sıra alınmaz. Ana listelerde bulunanlar
  (adlar.txt, adlar-nadir.txt, soyadlar.txt) çıkarılır. Bu dizgiler yalnız öteki sözcük kesin adsa kullanılır.
- Kullanım: python -I veri/sozcuk_ad_listesi_uret.py <açık ad listesi klasörü>   (ana listeler üretildikten sonra)
"""
import csv
import sys
from pathlib import Path

VERI = Path(__file__).resolve().parent
sys.path.insert(0, str(VERI.parent))
import kurallar as K  # noqa: E402

sys.stdout.reconfigure(encoding="utf-8")
if len(sys.argv) != 2:
    sys.exit("Kullanım: python -I veri/sozcuk_ad_listesi_uret.py <açık ad listesi klasörü>")
EKL = Path(sys.argv[1])


def oku(ad):
    with next(EKL.glob(ad)).open(encoding="utf-8") as f:
        return {K.katla(r[0]) for r in list(csv.reader(f))[1:]}


sik, nadir, soyad = K._ad_listeleri()
soyadlar = sorted(x for x in oku("*all_last.csv")
                  if x not in soyad and len(x) >= 2 and x not in K.HITAP and x not in K.KURUM_SONEKI)
adlar = sorted(x for x in oku("*female_first.csv") | oku("*_male_first.csv")
               if x not in sik and x not in nadir and len(x) >= 3 and x not in K.HITAP)
BAS = ("# MIT lisanslı açık ad listeleri (ad-listesi-LICENSE.txt) içinde en az 100 kişide görülen, sözcük, yer ya da kurum adı da olduğu için\n"
       "# {} listesine alınmayan dizgiler; sayı ve sıra alınmadı, alfabetik. Yalnız öteki sözcük kesin adsa kullanılır. Üretim: 24.11.2026.\n")
for ad, tur, liste in (("sozcuk-soyadlar.txt", "soyad", soyadlar), ("sozcuk-adlar.txt", "ad", adlar)):
    (VERI / ad).write_text(BAS.format(tur) + "\n".join(liste) + "\n", encoding="utf-8", newline="\n")
print("sözcük soyad:", len(soyadlar), "| sözcük ad:", len(adlar))
