"""
Ad listesi üretimi için Wikidata (CC0) kişi kayıtlarını QLever SPARQL ucundan CSV olarak indirir.
- Kapsam: Türkiye (Q43) ya da Osmanlı (Q12560) vatandaşı veya Türkiye'de doğmuş insan (Q5) kayıtları.
- Çıktı (hedef klasöre): kisi.csv (kayıt, tr/en etiket), cins.csv (P21), yil.csv (doğum yılı),
  ad.csv (P735 ad öğesi etiketi ve kişi sayısı), soyad.csv (P734 soyad öğesi etiketi ve kişi sayısı).
- Kullanım: python -I veri/wikidata_cek.py <hedef klasör>   ardından   python -I veri/ad_listesi_uret.py <hedef klasör> [açık ad listesi klasörü]

Son güncelleme: 2026-11-17
"""
import sys
import time
import urllib.parse
import urllib.request
from pathlib import Path

UC = "https://qlever.dev/api/wikidata"
ON = ("PREFIX wd: <http://www.wikidata.org/entity/> PREFIX wdt: <http://www.wikidata.org/prop/direct/> "
      "PREFIX rdfs: <http://www.w3.org/2000/01/rdf-schema#> ")
KAPSAM = "{ ?k wdt:P27 wd:Q43 } UNION { ?k wdt:P27 wd:Q12560 } UNION { ?k wdt:P19 ?y0 . ?y0 wdt:P17 wd:Q43 }"
SORGULAR = {
    "kisi.csv": f"SELECT DISTINCT ?k ?l WHERE {{ ?k wdt:P31 wd:Q5 . {KAPSAM} ?k rdfs:label ?l . "
                 "FILTER(LANG(?l)=\"tr\" || LANG(?l)=\"en\") }",
    "cins.csv": f"SELECT DISTINCT ?k ?g WHERE {{ ?k wdt:P31 wd:Q5 . ?k wdt:P21 ?g . {KAPSAM} }}",
    "yil.csv": f"SELECT DISTINCT ?k (YEAR(?d) AS ?y) WHERE {{ ?k wdt:P31 wd:Q5 . ?k wdt:P569 ?d . {KAPSAM} }}",
    "ad.csv": "SELECT ?ad (COUNT(DISTINCT ?k) AS ?n) WHERE { ?k wdt:P27 wd:Q43 ; wdt:P31 wd:Q5 ; wdt:P735 ?a . "
              "?a rdfs:label ?ad . FILTER(LANG(?ad)=\"tr\") } GROUP BY ?ad",
    "soyad.csv": "SELECT ?soyad (COUNT(DISTINCT ?k) AS ?n) WHERE { ?k wdt:P27 wd:Q43 ; wdt:P31 wd:Q5 ; wdt:P734 ?a . "
                 "?a rdfs:label ?soyad . FILTER(LANG(?soyad)=\"tr\" || LANG(?soyad)=\"en\") } GROUP BY ?soyad",
}

if len(sys.argv) < 2:
    sys.exit("Kullanım: python -I veri/wikidata_cek.py <hedef klasör>")
HEDEF = Path(sys.argv[1])
HEDEF.mkdir(parents=True, exist_ok=True)
for ad, q in SORGULAR.items():
    istek = urllib.request.Request(UC, data=urllib.parse.urlencode({"query": ON + q}).encode(),
                                   headers={"Accept": "text/csv", "User-Agent": "kvkk-tarama-ad-listesi/1.0"})
    with urllib.request.urlopen(istek, timeout=600) as y:
        veri = y.read()
    (HEDEF / ad).write_bytes(veri)
    print(ad, veri.count(b"\n") - 1, "satır")
    time.sleep(2)
