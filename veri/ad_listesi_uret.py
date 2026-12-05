"""
Kişisel Veri Maskeleme ad/soyad veri dosyalarını üretir: adlar.txt, adlar-nadir.txt, soyadlar.txt.
- Ana kaynak: Wikidata (CC0) kişi kayıtları (`veri/wikidata_cek.py` ile indirilen CSV'ler). Sıralama yalnız buradan
  gelir: adlar kadın ve erkek içinde ayrı paylanır, doğum on yılına göre ağırlıklanır, iki cins eşit tartılır.
- Ek kaynak (isteğe bağlı): MIT lisanslı açık ad listesi düz CSV'leri. Buradan YALNIZ ad dizgisi alınır; kişi sayısı ve
  sıra taşınmaz. En az 100 kişide görülen ve Wikidata listesinde olmayan adlar alfabetik sırayla sona eklenir
  (1.000+ kişi ana listeye, 100-999 nadir listeye); Wikidata'da nadir kalan ama 1.000+ kişide görülen ad ana listeye
  geçer; en az 100 kişide görülen soyadlar soyad listesine eklenir. Sözlükte geçen sözcük için eşik Wikidata'da
  3 kişi, açık listede 1.000 kişidir; ana listedeki ad açık listede ancak 1.000+ kişide soyad olarak görülürse soyad olur.
- Kullanım: python -I veri/ad_listesi_uret.py <wikidata klasörü> [açık ad listesi klasörü]

Son güncelleme: 2026-11-17
"""
import csv
import re
import sys
from collections import Counter
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")
if len(sys.argv) < 2 or not (Path(sys.argv[1]) / "kisi.csv").is_file():
    sys.exit("Kullanım: python -I veri/ad_listesi_uret.py <wikidata klasörü> [açık ad listesi klasörü]")
W = Path(sys.argv[1])
EKL = Path(sys.argv[2]) if len(sys.argv) > 2 else None
HEDEF = Path(__file__).resolve().parent
sys.path.insert(0, str(HEDEF.parent))
import kurallar as K  # noqa: E402

ANA = 4500            # sıralı Wikidata listesinden ana listeye giren ad sayısı
EK_ESIK = 100        # açık liste dizgisinin alınması için en az kişi sayısı
EK_NUFUS = 49_611_709
TR = re.compile(r"^[A-ZÇĞİÖŞÜÂÎÛ][a-zçğıöşüâîû]+$")
UNVAN = set("paşa paşazade bey beyi efendi hanım hatun sultan ağa hoca şeyh dede baba molla çelebi bin binti han hazretleri "
            "sir dr prof".split())
ERKEK, KADIN = "Q6581097", "Q6581072"
# nüfus yaş yapısına yakın on yıl ağırlıkları
ONYIL = {1910: .03, 1920: .05, 1930: .08, 1940: .12, 1950: .15, 1960: .17, 1970: .16, 1980: .13, 1990: .08, 2000: .03}
# Ad diye maskelenmemesi gereken sözcükler: yer/kurum sözcükleri, ay adları, yaygın sözcükler
ORTAK = set("""ay can deniz devlet ekim kasim mart nur ozan sevgi umut yildiz gul bahar baris su hak il ilce merkez vali
kara kurt aslan arslan demir celik dogan kaya yildirim aydin koc kocak tas toprak bulut gunes yaman sari ak bas tek bal
ates kus inan akin sen er ok tan ucar yigit erdem ozer uysal tekin cevik dag ova gol nehir koy kent vatan millet bayrak
yurt yol iyi guzel kuzey guney dogu bati yazici kalkan kilic kaplan altin gumus tuncer ozel genel yeni eski buyuk kucuk
""".split())
# Bölge, deniz, ülke ve kurum adında geçen sözcükler: mevzuatta "Anadolu Isuzu", "Orta Karadeniz", "Haşimi Krallığı",
# "Gülhane Askeri Tıp", "Yüce Divan", "Saint Lucia", "ILO" kişi sanılıyordu (17.11.2026 mevzuat sürüm kıyası)
COGRAFYA = set("""anadolu rumeli trakya karadeniz akdeniz marmara kafkas kafkasya mezopotamya hasimi gulhane askeri
divan saint lucia ilo elbistan eregli""".split())
HARIC = ORTAK | set(K.YER_KURUM) | set(K.KISALTMALAR) | COGRAFYA
HARIC_SOYAD = set(K.YER_KURUM) | set(K.KISALTMALAR) | set(
    "ay su il ilce merkez vali hak yeni eski genel ozel buyuk kucuk iyi guzel".split()) | set(K.HITAP) | {"efendi", "sultan"}     | COGRAFYA
# hitap sözcüğü soyad sayılırsa "Mehmet Bey" ad + soyad öbeği olur ve hitap tanınmaz


def satirlar(ad):
    with (W / ad).open(encoding="utf-8") as f:
        yield from csv.DictReader(f)


def qid(x):
    return (x or "").rsplit("/", 1)[-1]


# Kişi etiketi: Türkçe harf taşıyan etiket öncelikli
etiket = {}
for r in satirlar("kisi.csv"):
    q, l = qid(r["k"]), (r["l"] or "").strip()
    p = 1 if re.search(r"[çğıöşüÇĞİÖŞÜ]", l) else 0
    if q.startswith("Q") and (q not in etiket or p > etiket[q][0]):
        etiket[q] = (p, l)
cins = {qid(r["k"]): qid(r["g"]) for r in satirlar("cins.csv")}
yil = {}
for r in satirlar("yil.csv"):
    try:
        yil[qid(r["k"])] = int(r["y"]) // 10 * 10
    except ValueError:
        pass

kisiler = []
for q, (_, l) in etiket.items():
    t = l.split()
    if 2 <= len(t) <= 4 and all(TR.match(x) for x in t) and not any(x.lower() in UNVAN for x in t):
        kisiler.append((cins.get(q), [K.katla(x) for x in t[:-1]], K.katla(t[-1]), yil.get(q)))

# cinsiyeti bilinmeyen kişide ilk adın çoğunluk cinsiyeti kullanılır
ilk = {}
for g, adlar, _, _ in kisiler:
    if g in (ERKEK, KADIN):
        ilk.setdefault(adlar[0], Counter())[g] += 1
say = {ERKEK: Counter(), KADIN: Counter()}
grup = {}
soyad = Counter()
for g, adlar, s, y in kisiler:
    if g not in (ERKEK, KADIN):
        c = ilk.get(adlar[0])
        g = c.most_common(1)[0][0] if c else ERKEK
    for a in set(adlar):
        say[g][a] += 1
        if y in ONYIL:
            grup.setdefault((g, y), Counter())[a] += 1
    soyad[s] += 1

te, tk = sum(say[ERKEK].values()), sum(say[KADIN].values())
pay = Counter()
for a in set(say[ERKEK]) | set(say[KADIN]):
    pay[a] = 1e-6 * (say[ERKEK][a] / te + say[KADIN][a] / tk)   # yılı bilinmeyenler yalnız eşitlik bozucu
for (g, y), c in grup.items():
    t = sum(c.values())
    for a, v in c.items():
        pay[a] += 0.5 * ONYIL[y] * v / t
# özellik tabanlı ad öğeleri (P735) listeye girer, sıralamayı değiştirmez
for r in satirlar("ad.csv"):
    a = (r["ad"] or "").strip()
    if TR.match(a):
        pay.setdefault(K.katla(a), 0.0)
for r in satirlar("soyad.csv"):
    s = (r["soyad"] or "").strip()
    if TR.match(s):
        k = K.katla(s)
        soyad[k] = max(soyad[k], int(r["n"]))

# Soyadı önde yazılmış etiketler ("Karakaya Ali") soyadı ad gibi gösterir: en çok 2 kişide ad olarak görülüp
# daha çok kişide soyad olarak görülen sözcük ad listesine alınmaz
kisi_ad = say[ERKEK] + say[KADIN]
soyad_once = {s for s, v in soyad.items() if kisi_ad[s] <= 2 and v > kisi_ad[s]}
# Sözlükte geçen sözcük ("güvenlik", "şoför") ancak en az 3 kişide görülürse ad ya da soyad sayılır
SOZLUK_ESIK = 3
sirali = [a for a, _ in sorted(pay.items(), key=lambda x: (-x[1], x[0]))
          if len(a) >= 3 and a not in HARIC and a not in soyad_once
          and not (K.sozluk_sozcugu(a) and kisi_ad[a] < SOZLUK_ESIK)]
ad_ana, ad_nadir = sirali[:ANA], sirali[ANA:]
# Ad olarak soyaddan en az 5 kat sık görülen sözcük ("Mehmet", "Ali") ters yazılmış etiketten gelir, soyad sayılmaz
soyadlar = [s for s, v in sorted(soyad.items(), key=lambda x: (-x[1], x[0])) if len(s) >= 3 and s not in HARIC_SOYAD
            and not (K.sozluk_sozcugu(s) and v < SOZLUK_ESIK) and kisi_ad[s] < 5 * v]

ek = (0, 0, 0, 0)
if EKL:
    def oku(ad):
        # quantile sütunu birikimli paydır; ardışık fark kişi sayısına çevrilir (yalnız eşik için)
        out, onceki = {}, 0.0
        with next(EKL.glob(ad)).open(encoding="utf-8") as f:
            for r in csv.DictReader(f):
                q = float(r["quantile"])
                k = K.katla(list(r.values())[0])
                out[k] = out.get(k, 0) + (q - onceki) * EK_NUFUS
                onceki = q
        return out
    ka, ea, so = oku("*female_first.csv"), oku("*_male_first.csv"), oku("*all_last.csv")
    kisi = {k: ka.get(k, 0) / 2 + ea.get(k, 0) / 2 for k in set(ka) | set(ea)}
    var = set(sirali)
    yeni_ana = sorted(k for k, v in kisi.items() if v >= 10 * EK_ESIK and len(k) >= 3 and k not in HARIC and k not in var)
    # 100-999 kişilik dizgi sözlük sözcüğüyse alınmaz; sözlük sözcüğü ad ya da soyad için 1.000 kişi gerekir
    yeni_nadir = sorted(k for k, v in kisi.items() if EK_ESIK <= v < 10 * EK_ESIK and len(k) >= 3
                        and k not in HARIC and k not in var and not K.sozluk_sozcugu(k))
    # Wikidata sırasında geride kalan ama en az 1.000 kişide görülen ad nadir listeden ana listeye geçer (sıra değişmez)
    terfi = [k for k in ad_nadir if kisi.get(k, 0) >= 10 * EK_ESIK]
    ad_nadir = [k for k in ad_nadir if kisi.get(k, 0) < 10 * EK_ESIK]
    ad_ana = ad_ana + terfi
    vs, ana_k = set(soyadlar), set(ad_ana)
    yeni_soyad = sorted(k for k, v in so.items() if v >= EK_ESIK and len(k) >= 3 and k not in HARIC_SOYAD and k not in vs
                        and (v >= 10 * EK_ESIK or not (K.sozluk_sozcugu(k) or k in ana_k)))
    ad_ana, ad_nadir, soyadlar = ad_ana + yeni_ana, ad_nadir + yeni_nadir, soyadlar + yeni_soyad
    ek = (len(yeni_ana), len(yeni_nadir), len(yeni_soyad), len(terfi))
    (HEDEF / "ad-listesi-LICENSE.txt").write_bytes((EKL / "LICENSE").read_bytes())

bas = ("# Kaynak: Wikidata (CC0) Türkiye ve Osmanlı vatandaşı ya da Türkiye doğumlu kişi kayıtları; sıra buradan gelir.\n"
       "# Sona alfabetik eklenenler: MIT lisanslı açık ad listeleri (ad-listesi-LICENSE.txt) içinde en az 100 kişide görülen ad\n"
       "# dizgileri; sayı ve sıra alınmadı. Türkçe→ASCII katlanmış, il/kurum/yaygın sözcükler çıkarılmış. Üretim: 17.11.2026.\n")
(HEDEF / "adlar.txt").write_text(bas + "# Ana ad listesi (önce Wikidata sırası, sonra en az 1.000 kişide görülen ekler)\n"
                                 + "\n".join(ad_ana) + "\n", encoding="utf-8")
(HEDEF / "adlar-nadir.txt").write_text(bas + "# Daha az görülen adlar: yalnız ardından listede bir soyad gelirse ad sayılır\n"
                                       + "\n".join(ad_nadir) + "\n", encoding="utf-8")
(HEDEF / "soyadlar.txt").write_text(bas + "# Soyadlar\n" + "\n".join(soyadlar) + "\n", encoding="utf-8")
print("Wikidata kişi:", len(kisiler), "| ad:", len(ad_ana), "nadir ad:", len(ad_nadir), "soyad:", len(soyadlar),
      "| açık liste eki ana/nadir/soyad/terfi:", *ek)
