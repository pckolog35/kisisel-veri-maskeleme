"""
Kişisel Veri Maskeleme kuralları — hangi bilgi silinir, hangi belge hiç gönderilmez (mevzuat dayanağıyla)
- Kaynak: 6698 KVKK m.3, m.4, m.6, m.9 · 657 DMK m.31 · TCK m.135-137, m.239, m.258 · Gizlilik Dereceli Belgelerde
          Uygulanacak Usul ve Esaslar Hakkında Yönetmelik (CB Kararı 5529, RG 26/4/2022-31821) · 2019/12 sayılı
          Cumhurbaşkanlığı Genelgesi (RG 6/7/2019-30823) · 3628 m.9 · 4734 m.9, m.61 · Kişisel Verileri Koruma Kurumu
          Üretken Yapay Zekâ ve Kişisel Verilerin Korunması Rehberi (Yayın No 113, Kasım 2025) · üç sınıflı veri ayrımı
- Çıktı: bulgular() (silinecek değerler) · siniflandir() (KIRMIZI / SARI / YEŞİL) · excel_sutun_karari() ·
         uyarilar() (durdurmayan dikkat notu) · MASKE_DAYANAK (maske türü başına dayanak)
- Bu dosya programın "ne yapacağını" tek yerde toplar; hukukçu ve Bilgi İşlem yalnız bunu okuyarak kuralı denetler.
  Yapay zekâ yoktur: her karar aşağıdaki sabit listeler ve örüntülerle verilir.

Son güncelleme: 2026-11-13
"""
import json
import os
import re
import sys
import unicodedata
from collections import Counter
from functools import lru_cache
from pathlib import Path

# ------------------------------------------------------------------ ayarlar: kuruma özel bilgi programın içinde tutulmaz
# Kullanıcının uygulama veri klasöründe (Windows: %APPDATA%\KVKK-Tarama) durur, temiz belge klasörüne girmez. Ortam
# değişkeni KVKK_TARAMA_AYAR başka klasör gösterir (sınamalar uydurma ayarla çalışır). ayarlar.json alanları:
#   "personel_listesi": kurum personeli listesi (.xlsx: "Adı Soyadı" ve isteğe bağlı "Unvan" sütunu; .txt/.csv: her
#                       satırda "Ad SOYAD" ya da "Ad SOYAD;Unvan"). Bu kişilerin adı YEŞİL belgede kalır, unvan sayımı
#                       tek kişilik unvanı bulur. Yoksa her ad maskelenir.
#   "kurum_eposta_alanlari": maskelenmeyen kurum e-posta alanları ["ornek.gov.tr", ...]. Yoksa kişi adresleri maskelenir.
#   "temiz_klasor": temiz kopyaların yazılacağı klasör (yoksa Masaüstü\KVKK Temiz Belgeler).
#   "dosya_no": true yazılırsa esas, karar, soruşturma ve icra dosyası numarası da maskelenir (varsayılan kapalı).
#   "hukuk_belgesi": true yazılırsa avukat ve hukuk belgesi ayarı açılır (varsayılan kapalı; ayrıntı kirmizi_sebepleri).
#   "gunluk": false yazılırsa yerel tarama günlüğü (tarama-gunlugu.jsonl: zaman, belge özeti, karar, sayılar) tutulmaz.
#   "gunluk_gun": günlük satırının kaç gün duracağı (varsayılan 180, 0 = süresiz).


def _ayar_klasoru() -> Path:
    """Ayar klasörü. Kullanıcı klasörü yalnız gerekince sorulur: ev dizini tanımsız hizmet hesabında Path.home() hata
    verip programı açılışta düşürüyordu; boş APPDATA da çalışma klasörünü gösteriyordu (22.12.2026)."""
    if v := os.environ.get("KVKK_TARAMA_AYAR"):
        return Path(v)
    if v := os.environ.get("APPDATA"):
        return Path(v) / "KVKK-Tarama"
    try:
        return Path.home() / "KVKK-Tarama"
    except RuntimeError:
        return Path(__file__).resolve().parent / "KVKK-Tarama"


AYAR_KLASORU = _ayar_klasoru()
AYAR_DOSYASI = AYAR_KLASORU / "ayarlar.json"


@lru_cache(maxsize=1)
def ayarlar() -> dict:
    try:
        d = json.loads(_ayar_metni(AYAR_DOSYASI.read_bytes()))      # bozuksa ayar_sorunu() belgeyi durdurur
    except (OSError, ValueError):
        return {}
    return d if isinstance(d, dict) else {}


def _ayar_yolu(ad: str):
    v = ayarlar().get(ad)
    if not v:
        return None
    y = Path(os.path.expandvars(os.path.expanduser(str(v))))
    return y if y.is_absolute() else AYAR_KLASORU / y


def kurum_alanlari() -> tuple:
    v = ayarlar().get("kurum_eposta_alanlari") or []         # null da boş liste sayılır (22.12.2026)
    v = [v] if isinstance(v, str) else v if isinstance(v, list) else []      # başka türü ayar_sorunu() bildirir
    return tuple(str(a).strip().lower().lstrip("@.") for a in v if a and str(a).strip(" @."))


def kurum_kisi_epostalari(metin: str) -> list:
    """Ayardaki kurum alanında kişiye ait adres (rol adresi değil): [(başlangıç, bitiş, değer)]. bulgular() bu adresleri
    kurum adresi diye bırakır; kurum personelinin adı da maskelendiğinde (SARI belge, gelen kutusu) ad.soyad@kurum adresi
    adı geri verir, Maskeleyici bunları da siler (01.12.2026: Bakanlık üst yazısında "e-posta:ad.soyad@…" açık kaldı)."""
    alanlar, out = kurum_alanlari(), []
    for m in RE_EPOSTA.finditer(metin):
        kadi, _, alan = m.group(0).partition("@")
        alan_k = alan.lower()
        if any(alan_k == a or alan_k.endswith("." + a) for a in alanlar) and katla(kadi) not in ROL_ADRESLERI:
            out.append((m.start(), m.end(), m.group(0)))
    return out

# ------------------------------------------------------------------ katlama: ı/İ, ş, ğ… ve OCR'ın ASCII okuması aynı sayılır
_KATLA = str.maketrans({"ş": "s", "Ş": "s", "ğ": "g", "Ğ": "g", "ı": "i", "İ": "i", "ö": "o", "Ö": "o",
                        "ü": "u", "Ü": "u", "ç": "c", "Ç": "c", "â": "a", "Â": "a", "î": "i", "Î": "i", "û": "u", "Û": "u",
                        "ê": "e", "Ê": "e", "ô": "o", "Ô": "o"})   # ê, ô: Kürtçe ve Zazaca adlar (09.11.2026)


@lru_cache(maxsize=65536)
def _katla_kisa(s: str) -> str:
    return s.translate(_KATLA).lower()


def katla(s: str) -> str:
    if s.__class__ is str and len(s) < 48:         # sözcük: önbellekten (aynı sözcük metinde yüzlerce kez katlanır)
        return _katla_kisa(s)
    return str(s or "").translate(_KATLA).lower()


class _EsitTablo(dict):
    """katla_esit çeviri tablosu: her harfin katlanmış ilk harfi; görülmemiş harf ilk kullanımda hesaplanır."""
    def __missing__(self, kod):
        c = chr(kod)
        self[kod] = v = (str(c).translate(_KATLA).lower() or c)[0]
        return v


_ESIT = _EsitTablo()


def katla_esit(s: str) -> str:
    """Uzunluğu değişmeyen katlama: konumla eşleştirmede (etiketli alan) kullanılır."""
    return str(s or "").translate(_ESIT)


# ================================================================== 1) SİLİNEN DEĞERLER (her belgede)
# KVKK m.3/1-d: kimliği belirli ya da belirlenebilir gerçek kişiye ilişkin her bilgi kişisel veridir.
# Biçimi kesin olanlar her belgede silinir; numaralı etiket ([TC#1]) aynı değerin eşitliğini gösterir.
_YB = r"[^\S\r\n]"                       # yatay boşluk: numara satır sınırını aşamaz (sahte birleşme yok)
_AYR = r"(?:[^\S\r\n]|-)?"
_IB = r"(?:[^\S\r\n]{1,3}|[^\S\r\n]?\r?\n|[-./_\u2010-\u2015])?"      # tire ve nokta da grup ayracı: "TR33-0006-…" (09.11.2026 kırmızı takım)
RE_TC = re.compile(r"(?<!\d)\d{11}(?!\d)")
# OCR ve elle yazım TC'yi bölebilir ("123 456 789 01", "100-000-001-46"); ayraçlı biçim yalnız algoritma tutarsa sayılır.
# Haneler arası 1-3 boşluk: kutulu form alanından kopyalanan metin "1  2  3 …" (09.11.2026)
RE_TC_AYRIK = re.compile(r"(?<![\d\-\u2010-\u2015\u2212])\d(?:(?:[^\S\r\n]{1,3}|[-\u2010-\u2015\u2212])?\d){10}(?![\d\-\u2010-\u2015\u2212])")   # Unicode tire de ayraçtır (27.11.2026 dış denetim)
# Noktalı yazım "123.456.789.01" (09.11.2026 zor biçim sınaması): binlik ayraçlı tutar son grubu 3 hane yazar, karışmaz
RE_TC_NOKTALI = re.compile(r"(?<![\d.])\d{3}\.\d{3}\.\d{3}\.\d{2}(?![\d.])")
RE_TC_ETIKETLI = re.compile(r"(?<![a-z])(?:t\.?[ \t]*c\.?[ \t]*(?:kimlik[ \t]*)?(?:no|numarasi)|kimlik[ \t]*(?:no|numarasi)|tckn"
                            r"|tc[ \t]*kimlik)[a-z]{0,3}[ \t]*(?:[:：.\-][ \t]*)?(\d{11})(?!\d)")
# Etiketli ve gruplu 11 hane hane denetimi tutmasa da silinir (25.11.2026). Son hanesi tek başına duran
# "987 654 3210 1" ve "9876543210 1" VKN ile ardından gelen rakamdır, sayılmaz (tek tek ayrılmış haneler sayılır).
# "Vergi kimlik no" dışarıda değildir: şahıs firmasının vergi numarası T.C. numarasıdır.
RE_TC_ETIKETLI_AYRIK = re.compile(r"(?<![a-z])(?:t\.?[ \t]*c\.?[ \t]*(?:kimlik[ \t]*)?(?:no|numarasi)"
                                  r"|kimlik[ \t]*(?:no|numarasi)|tckn|tc[ \t]*kimlik)[a-z]{0,3}[ \t]*(?:[:：.\-][ \t]*)?"
                                  r"([1-9](?:(?:[ \t]{1,3}|[.\-/\u2010-\u2015\u2212])?\d){10})(?!\d|[ \t]*(?:tl\b|lira|₺))")
RE_TC_BINLIK = re.compile(r"(?<![\d.,])\d{2}([.,])\d{3}\1\d{3}\1\d{3}(?![\d.,]|[ \t]*(?:tl\b|lira|₺))")
# Bütçe cetvelinde 11 haneli tutar yüzde bir olasılıkla T.C. hane denetimini tutar (12.11.2026 mevzuat ölçümü: 389 metinde
# 86 yanlış T.C., hepsi bütçe kanunu cetveli; yanlış T.C. metni mevzuat istisnasından da düşürüyordu). Binlik yazımlı 11
# hane şu hâllerde tutardır: solunda tutar etiketi varsa; 120 karakter çevresinde 11 haneli olmayan milyar basamaklı bir
# binlikli sayı (ya da milyon basamaklı iki sayı) duruyorsa; çevredeki 11 haneli sayıların çoğu hane denetimini
# tutmuyorsa (en az iki). T.C. listesinde hatalı yazılmış tek numara komşularını tutar saydırmaz. Solunda T.C. etiketi
# olan numara her hâlde T.C. sayılır.
RE_BINLIK_SAYI = re.compile(r"(?<![\d.,])\d{1,3}(?:[.,]\d{3}){2,}(?!\d)")
RE_TUTAR_ETIKETI = re.compile(r"(?:odenek|odenegi|tutar|butce|bedel|maliyet|fiyat|gelir|gider|harcama|bakiye|matrah)[a-z]*"
                              r"[ \t]*(?:[:=][ \t]*)?$")
# etiket numaraya bitişiktir ("T.C.: …", "T.C. Kimlik No: …", "Kimlik No …"); "T.C. Sağlık Bakanlığı 12.345…" kurum adıdır
RE_TC_ETIKET_SOLU = re.compile(r"(?<![a-z])(?:t\.?[ \t]*c\.?(?:[ \t]*kimlik)?(?:[ \t]*(?:no|numarasi))?"
                               r"|kimlik(?:[ \t]*(?:no|numarasi))?|tckn)[a-z]{0,3}[ \t]*(?:[:：.\-][ \t]*)?$")
TUTAR_CEVRESI = 120


def _binlik_tc_araliklari(kat: str, atlanan: list | None = None) -> list:
    """Binlik ayraçlı yazılmış T.C. numaralarının [(başlangıç, bitiş, sade numara)] listesi; tutarlar ayıklanır.
    atlanan: liste verilirse hane denetimini tuttuğu hâlde tutar sayılıp bırakılan sayıların konumu eklenir."""
    aday = [(m.start(), m.end(), sade) for m in RE_TC_BINLIK.finditer(kat)
            if tc_gecerli(sade := re.sub(r"\D", "", m.group(0)))]
    if not aday:
        return []
    # çevredeki binlikli sayılar: (başlangıç, bitiş, hane sayısı, 11 haneli ve hane denetimini tutuyor mu)
    sayilar = [(x.start(), x.end(), len(h), len(h) == 11 and tc_gecerli(h)) for x in RE_BINLIK_SAYI.finditer(kat)
               if (h := re.sub(r"\D", "", x.group(0)))]
    out = []
    for a, b, sade in aday:
        sol = kat[max(0, a - 40):a]
        if not RE_TC_ETIKET_SOLU.search(sol):
            if RE_TUTAR_ETIKETI.search(sol):
                if atlanan is not None:
                    atlanan.append((a, b))
                continue
            komsu = [(n, g) for x, y, n, g in sayilar
                     if y > a - TUTAR_CEVRESI and x < b + TUTAR_CEVRESI and (x, y) != (a, b)]
            diger = [n for n, g in komsu if n != 11]
            gecersiz = sum(1 for n, g in komsu if n == 11 and not g)
            gecerli = sum(1 for n, g in komsu if n == 11 and g)
            if any(n >= 10 for n in diger) or len(diger) >= 2 or (gecersiz >= 2 and gecersiz > gecerli):
                if atlanan is not None:
                    atlanan.append((a, b))
                continue
        out.append((a, b, sade))
    return out
# Yabancı IBAN (ülke kodu + 2 denetim hanesi + 11-30 harf/rakam, dörtlü gruplu ya da bitişik); mod 97 şart
RE_IBAN_YABANCI = re.compile(r"(?i)(?<![A-Za-z0-9])(?!TR)[A-Z]{2}\d{2}(?:[ \t]?[A-Z0-9]{4}){2,7}(?:[ \t]?[A-Z0-9]{1,3})?(?![A-Za-z0-9])")
RE_TC_OCR_ETIKET = re.compile(r"(?:(?<![a-z])(?:t\.?\s*c\.?\s*)?kimlik\s*no(?:su)?|(?<![a-z])t\.?[ \t]*c\.?[ \t]*no(?:su)?"
                              r"|t\.[ \t]*c\.[ \t]*no(?:su)?)"   # kaşede önündeki sözcüğe yapışan etiket: "KKVDT.C. No"
                              r"[ \t:.\-]*((?:\S*\d\S*[ \t]*){1,3})")
# VKN (10 hane): rastgele 10 hanenin yaklaşık %10'u algoritmayı geçer; bu yüzden yalnız "vergi no / VKN" etiketiyle
# aranır (python-stdnum tr/vkn ve Telveguard yaklaşımı, 31.10.2026 araştırması; kod alınmadı, algoritma yeniden yazıldı)
RE_VKN = re.compile(r"(?<![a-z])(?:vkn|v\.k\.n\.?|vergi\s*(?:kimlik\s*)?(?:no|numarasi))\s*(?:[:：.\-][ \t]*)?(\d{10})(?!\d)")
# Etiketin ardında parantezli açıklama ("VKN (10 hane): …") ve vergi dairesi yazımı ("Kadıköy V.D. — …",
# "Vergi Dairesi / No: Kadıköy …"). "vd." (ve devamı) tek noktalıdır, sayılmaz; denetim hanesi yine aranır.
RE_VKN_EK = re.compile(r"(?<![a-z])(?:(?:vkn|vergi[ \t]*(?:kimlik[ \t]*)?(?:no|numarasi))[ \t]*\([^)\n]{0,25}\)"
                       r"|v\.[ \t]?d\.|vergi[ \t]+daires[a-z]{0,4})[^\d\n]{0,40}?(?<!\d)(\d{10})(?!\d)")
RE_IBAN = re.compile(r"\bTR" + _IB + r"\d{2}(?:" + _IB + r"\d{4}){5}" + _IB + r"\d{2}\b", re.I)
# Gruplaması kaymış yazım ("TR 7800 0100 0800 …", 01.11.2026 sözleşme örneği): 24 hane, araya tek boşluk; mod 97 şart
# alt çizgi ve satır sonu da ayraçtır ("TR33_0006_…", kaymış grupla alt satıra taşan numara; 22.12.2026)
RE_IBAN_SERBEST = re.compile(r"\bTR(?:[ \t.\-/_\u2010-\u2015]{0,3}(?:\r?\n[ \t]{0,3})?\d){24}(?!\d)", re.I)
RE_IBAN_OCR = re.compile(r"\bTR[0-9Oo][0-9Oo \t]{18,34}[0-9Oo]", re.I)   # OCR'da 0↔O karışır
# Bozuk OCR'lı IBAN (26.11.2026, taranmış e-Arşiv faturası bildirimi): "TR 33 0006 1OO5 l978 …", "TRS3 …", virgül ya da
# dik çizgi ayracı, "1R33". Her öbek en az bir gerçek rakam taşır (sözcük yutulmaz: "… 26 ZİRAAT"); toplam 22-26 rakam
# benzeri, en az 18 gerçek rakam aranır. Yalnız OCR metninde; etiketli biçim ("IBAN:" ardından TR'siz) her metinde.
_IB_OBEK = r"(?=[OoIl|SsBZ]{0,5}\d)[0-9OoIl|SsBZ]{1,6}"
_IB_AYRAC = r"[ \t.,;:|\-/]{0,2}"
RE_IBAN_OCR_GENIS = re.compile(r"(?<![A-Za-z0-9])[T7Il1][RK][A-Za-z$]?" + _IB_AYRAC + r"(?:" + _IB_OBEK + _IB_AYRAC + r"){3,26}")
# Boşluk kümeleri birbirine bitişik yazılmaz: "iban" + uzun sekme dizisinde aynı boşlukları paylaşan
# ardışık [ \t]* kübik geri izleme yapar (test_uzun_bosluk_dogrusal, 26.11.2026). Her küme ancak
# kendinden sonra gelen sabit bir parçayla (no, iki nokta) birlikte denenir; gövde boşlukla başlamaz.
# 27.11.2026 zor evrak denemesi: "IBAN; TRE 4165 9099 …" (noktalı virgül ayracı; TR'den sonraki iki hane "E" okunmuş)
RE_IBAN_ETIKETLI = re.compile(r"(?i)(?<![a-z])iban(?:[ \t]*(?:no|numaras[iı]))?(?:[ \t]*[:;.\-])?[ \t]*"
                              r"((?:[T7Il1][RK][A-Za-z$]?)?[.,;:|\-/]{0,2}[ \t]?(?:" + _IB_OBEK + _IB_AYRAC + r"){3,26})")
_IB_HARF = str.maketrans("OoIl|SsBZ", "001115582")


def _iban_ocr_aday(s: str, etiketli: bool = False) -> str | None:
    """Bozuk okunmuş IBAN adayını TR + rakamlara çevirir; tutmazsa None. Gerçek rakam en az 18 olmalı. Etiketsizde
    23-25 rakam benzeri aranır (22 haneli fatura/belge numarası IBAN sayılmaz), "IBAN" etiketlide 22-26."""
    govde = re.sub(r"^[T7Il1][RK][A-Za-z$]?", "", s.strip(), flags=re.I) if re.match(r"(?i)[T7Il1][RK]", s.strip()) else s
    alt, ust = (22, 26) if etiketli else (23, 25)
    benzer = re.sub(r"[^0-9OoIl|SsBZ]", "", govde)
    if len(benzer) > ust:               # dik çizgi ayraç olarak okunmuş olabilir ("0006|1005|…")
        benzer = benzer.replace("|", "")
    if not alt <= len(benzer) <= ust or sum(c.isdigit() for c in benzer) < 18:
        return None
    return "TR" + benzer.translate(_IB_HARF)
# "+90 (5xx) …" parantezli yazım (08.11.2026 ölçümünde maskelenmeden geçtiği görüldü)
_AYR_G = r"(?:[^\S\r\n]|[-./*_\u2010-\u2015])?"         # telefonda nokta da ayraçtır ("0532.418.77.28", 09.11.2026)
# Nokta yalnız rakamdan sonra geliyorsa numarayı böler ("Tel.0532…" etikettir). Baştaki 0'dan sonra nokta, eğik çizgi ya
# da yıldız ancak numaranın kalanı da gruplu yazılmışsa ayraçtır ("0.5321112233" ondalık sayıdır; 22.12.2026)
RE_GSM = re.compile(r"(?<!\d)(?<!\d\.)(?:(?:\+90|0090)" + _AYR_G + r"|0(?:" + _YB + r"|-|[./*_](?=\(?5\d{2}[^0-9A-Za-z\s]))?)\(?5\d{2}\)?" + _AYR_G + r"\d{3}" + _AYR_G + r"\d{2}" + _AYR_G
                    + r"\d{2}(?!\d)(?!\.\d)")
# Alışılmadık gruplama (09.11.2026 kırmızı takım): "0532 1234 569", kutulu formdan "0 5 3 2  1 2 3  4 5  6 7"
RE_GSM_SERBEST = re.compile(r"(?<!\d)(?<!\d[.,])(?:\+?90|0090|0)[ \t]?\(?5(?:\)?[ \t.\-*_]{0,2}\d){9}(?!\d)(?![.,]\d)")
# Başında 0 olmayan numara yalnız telefon etiketiyle sayılır (10 haneli VKN 5 ile başlayabilir); etiket alt satırda olabilir
RE_GSM_ETIKETLI = re.compile(r"(?i)(?<![A-Za-zÇĞİÖŞÜçğıöşü])(?:tel|telefon|gsm|cep|mobil|irtibat)[a-zçğıöşü]{0,3}(?:[ \t]*(?:no|numarası|numarasi|nosu|tel|telefonu))?[\s:.|]{1,8}(5\d{2}" + _AYR_G + r"\d{3}" + _AYR_G + r"\d{2}" + _AYR_G + r"\d{2})(?!\d)")
# OCR telefonun bir hanesini işarete/harfe çevirebilir ("0505 /77 14 20", 08.11.2026 bozulma sınaması): yalnız OCR
# metninde, telefon etiketinin yanındaki 5 ile başlayan 10 haneli, en az 7 rakamı okunmuş değer silinir (sabit hat değil)
RE_GSM_OCR_ETIKET = re.compile(r"(?<![a-z])(?:cep|gsm|tel|telefon|mobil)[a-z]{0,3}[ \t]*(?:(?:no|numarasi|tel)[a-z]{0,2}[ \t]*)?"
                               r"(?:[:;.,][ \t]*)?((?:\+?[ \t]*90[ \t]*|[0o][ \t]*)?\(?[5s$](?:[ \t.\-()]{0,2}[0-9oils$%&#§|/\\]){9})"
                               r"(?![0-9])")
RE_EPOSTA = re.compile(r"\b[a-zA-Z0-9çğıöşüÇĞİÖŞÜ._%+-]{1,64}@[a-zA-Z0-9çğıöşüÇĞİÖŞÜ.-]{1,253}\.[a-zA-Z]{2,}\b")
# Örümcekten saklanan yazım: "ad.soyad [at] gmail [dot] com", "ad (et) gmail (nokta) com" (09.11.2026)
RE_EPOSTA_GIZLI = re.compile(r"(?i)\b[a-z0-9._%+-]{1,64}[ \t]*[\[({][ \t]*(?:at|et|@)[ \t]*[\])}][ \t]*[a-z0-9-]+"
                             r"(?:[ \t]*(?:[\[(][ \t]*(?:dot|nokta)[ \t]*[\])]|\.)[ \t]*[a-z]{2,})+"
                             # parantezsiz "ad at gmail dot com" (09.11.2026 kırmızı takım; "et" fiil olduğu için yalnız "at")
                             r"|\b[a-z0-9._%+-]{1,64}[ \t]+at[ \t]+[a-z0-9-]+(?:[ \t]+(?:dot|nokta)[ \t]+[a-z]{2,})+"
                             # "@" çevresinde boşluk: "veli.demir @ gmail.com" (12.11.2026 kırmızı takım 3. tur)
                             r"|\b[a-z0-9._%+-]{1,64}(?:[ \t]+@[ \t]*|[ \t]*@[ \t]+)[a-z0-9-]+(?:\.[a-z0-9-]+)*\.[a-z]{2,}\b")
# OCR "@" işaretini "©", "(", "®", "?2D" okuyabilir ya da hiç okumaz (27.11.2026 zor evrak denemesi 2: parlama, el
# yazısına yakın ve Comic yazı tipi). Yalnız OCR metninde: (a) e-posta etiketinden sonraki değer, kurum alanı değilse;
# (b) etiketsiz, kişisel posta servisi adına bitişik sözcük ("ad.soyad44©gmail.com", "adsoyad?2Dgmail.com")
RE_EPOSTA_OCR_ETIKET = re.compile(r"(?i)(?<![a-z])(?:e[ \t]*-?[ \t]*posta(?:s[iı])?|e-?mail|mail[ \t]*adresi?)[ \t]*[:;.]?[ \t]*"
                                  r"([^\s:;][^\s]{4,}(?:[ \t]+[^\s]{2,}){0,2})")
RE_EPOSTA_OCR_SERVIS = re.compile(r"(?i)(?<![a-z0-9._%+-])[a-z0-9][a-z0-9._%+-]{2,}[ \t]?[^\sa-z0-9]{0,3}[a-z0-9]{0,2}[ \t]?"
                                  r"(?:g[mn]ai[l1I]|hotmai[l1I]|out[l1I]ook|yahoo|ic[l1I]oud|yandex|windows[l1I]ive)"
                                  r"(?:[ \t]?[.,][ \t]?(?:com|net)(?:[.,]tr)?)?(?![a-z])")
# Ödeme kartı numarası (12.11.2026 kırmızı takım 3. tur): 15, 16 ya da 19 hane, Luhn sağlaması ve kart kuruluşu öneki
# (Visa 4, Mastercard 51-55 ve 2221-2720, Amex 34/37, Troy 9792). Rastgele 16 hanenin onda biri Luhn'dan geçtiği için
# önek de aranır; MERSİS numarası 0 ile başladığından tutmaz.
RE_KART = re.compile(r"(?<!\d)(?<!\d[.,])\d(?:[ \t\-._/]?\d){14,18}(?!\d)(?![.,]\d)")     # nokta, alt çizgi: 22.12.2026
_KART_DORTLU = re.compile(r"\d{4}([ \t\-._/])\d{4}\1\d{4}\1\d{4}(?!\d)")


def kart_araliklari(metin: str) -> list:
    """[(başlangıç, bitiş)]. Numaranın ardına güvenlik kodu ya da son kullanma tarihi yazılmışsa ("… 1111 123") dizi
    uzadığı için sağlama tutmuyordu; ilk dört dörtlü ayrıca denenir (22.12.2026)."""
    out = []
    for m in RE_KART.finditer(metin):
        if kart_gecerli(m.group(0)):
            out.append((m.start(), m.end()))
        elif (k := _KART_DORTLU.match(metin, m.start())) and kart_gecerli(k.group(0)):
            out.append((k.start(), k.end()))
    return out


def kart_gecerli(s: str) -> bool:
    # gruplama kartın yazılışı olmalı: bitişik ya da 4-4-4-4, 4-6-5 (Amex), 4-4-4-4-3; tablo satırındaki
    # "1200 3400 560 7800" gibi sayı dizisi kart sayılmaz
    gruplar = [len(g) for g in re.split(r"[ \t\-._/]", s.strip()) if g]
    if len(gruplar) > 1 and gruplar not in ([4, 4, 4, 4], [4, 6, 5], [4, 4, 4, 4, 3]):
        return False
    s = re.sub(r"\D", "", s)
    if len(s) not in (15, 16, 19):
        return False
    onek = (s[0] == "4" or 51 <= int(s[:2]) <= 55 or 2221 <= int(s[:4]) <= 2720 or s[:4] in ("9792", "6011")
            or 3528 <= int(s[:4]) <= 3589 and len(s) == 16
            or (len(s) == 15 and s[:2] in ("34", "37")))
    if not onek or len(s) == 15 and s[:2] not in ("34", "37"):
        return False
    t = 0
    for i, c in enumerate(reversed(s)):
        d = int(c) * (2 if i % 2 else 1)
        t += d - 9 if d > 9 else d
    return t % 10 == 0


# "14 Mart 1985 doğumlu", "14.03.1985 doğumlu": tarih ardından gelen "doğumlu" sözcüğüyle doğum tarihidir
# UYAP karar başlığı yeri de araya alır: "01/01/1980 ANKARA doğumlu", "01/01/1980 Ankara / Çankaya doğumlu" (26.11.2026,
# gerçek UYAP kararı denemesi: tarih ve yer açık kalıyordu). Yer en çok üç sözcüktür; maskeye tarihle birlikte girer.
RE_DOGUMLU = re.compile(r"(?<![0-9])((?:\d{1,2}[./-]\d{1,2}[./-](?:\d{4}|\d{2}(?!\d))|\d{1,2}[ \t]+(?:ocak|subat|mart|nisan|mayis|haziran"
                        r"|temmuz|agustos|eylul|ekim|kasim|aralik)[ \t]+\d{4})(?:[ \t]*[,/-]?[ \t]*[a-z]{2,}){0,3})[ \t]*,?[ \t]+dogumlu")
# UYAP karar imza satırı: "HAKİM : Ad SOYAD 123456", "KATİP : Ad SOYAD 123456": adın ardındaki sayı sicil numarasıdır
RE_UYAP_SICIL = re.compile(r"(?m)^[ \t]*(?:hakim|katip|zabit[ \t]+katibi|baskan|uye(?:[ \t]+hakim)?|(?:cumhuriyet[ \t]+)?savci)"
                           r"(?:[ \t]*[:：][ \t]*(?:[a-z.]+[ \t]+){1,4}(\d{5,7})(?!\d)|[ \t]+(\d{5,7})[ \t]*(?:$|¸))")
# "Ali ve Ayşe oğlu", "ALİ ve AYŞE kızı": UYAP kimlik satırında baba ve anne adı (kişinin adının ardından gelir)
_AD_B = r"[A-ZÇĞİÖŞÜ][a-zçğıöşüA-ZÇĞİÖŞÜ]+"
RE_ANNE_BABA = re.compile(rf"(?<![\w])({_AD_B}(?:[ \t]+{_AD_B})?)[ \t]+(?:ve|VE|Ve)[ \t]+({_AD_B}(?:[ \t]+{_AD_B})?)[ \t]+(?:oğlu|kızı|OĞLU|KIZI"
                          r"|Oğlu|Kızı|oğ\.|kız\.)(?![\w])")


_AILE_ETIKETI = frozenset("ana anne baba es esinin".split())
# kişi alanından sonra gelen alan etiketi: "Hasta: Ayten Kocabaş Yaş: 45" (Yaş adın parçası değil, 30.11.2026)
_ALAN_SOZU = frozenset("yas yasi meslek meslegi sinif sinifi unvan unvani gorev gorevi birim birimi tarih imza adres telefon tel".split())
_ETIKET_BASI = _AILE_ETIKETI | frozenset("""davaci davali sanik tanik musteki katilan sikayetci vekil vekili mudafi
hakim katip savci bilirkisi muhatap alici gonderen""".split())


def _anne_baba_adli(m) -> bool:
    """Büyük harfli "VE" ile yazılmış satırda iki ad da ad listesinde olmalı: "KARAR VE GEREKÇE KIZI" kişi değildir."""
    if "VE" not in m.group(0).split():
        return True
    sik, nadir, _ = _ad_listeleri()
    return all(katla(m.group(g).split()[0]) in YAYGIN_ADLAR | sik | nadir for g in (1, 2))

# ---- Dolaylı tanımlayıcılar (12.11.2026 kırmızı takım 4. tur). Kişiyi tek başına göstermeyen ama bir kayıtla
# eşleştirilince gösteren numaralar: cihaz, araç, ağ adresi, sosyal medya hesabı, abonelik (KVKK m.3/1-d "belirlenebilir").
RE_IMEI = re.compile(r"(?<![\d.,])(?:35|86|01|99)\d{13}(?!\d)")                   # Luhn ayrıca; etiketliyi aşağıdaki kapsar
RE_IMEI_ETIKET = re.compile(r"(?<![a-z])imei[a-z]{0,3}(?:[ \t]+(?:no|numarasi))?[ \t]*(?:[:.][ \t]*)?(\d{15})(?!\d)")
# Şasi numarası (VIN, ISO 3779): 17 karakter, I-O-Q yok; Avrupa üretiminde son 6 hane sıra numarasıdır
RE_VIN = re.compile(r"(?<![A-Za-z0-9])([A-HJ-NPR-Z0-9]{11}\d{6})(?![A-Za-z0-9])")
RE_IP = re.compile(r"(?<![\d.])((?:25[0-5]|2[0-4]\d|1?\d?\d)(?:\.(?:25[0-5]|2[0-4]\d|1?\d?\d)){3})(?![\d]|\.\d)")
RE_MAC = re.compile(r"(?<![0-9A-Fa-f:-])((?:[0-9A-Fa-f]{2}[:-]){5}[0-9A-Fa-f]{2})(?![0-9A-Fa-f:-])")
# 22.11.2026 bağımsız denetimde kaçan biçimler: Cisco yazımlı MAC "0011.2233.4455", IPv6, tireli plaka "34-ABC-123",
# sabit hat ("Tel: 0312 231 45 67", "+90 312 …"), satır sonuyla bölünmüş etiketli T.C. ve tek harfle bölünmüş T.C.
RE_MAC_NOKTALI = re.compile(r"(?<![0-9A-Fa-f.])([0-9A-Fa-f]{4}\.[0-9A-Fa-f]{4}\.[0-9A-Fa-f]{4})(?![0-9A-Fa-f]|\.[0-9A-Fa-f])")
RE_IPV6 = re.compile(r"(?<![0-9A-Fa-f:])((?:[0-9A-Fa-f]{1,4}:){7}[0-9A-Fa-f]{1,4}"
                     r"|(?:[0-9A-Fa-f]{1,4}:){1,6}(?::[0-9A-Fa-f]{1,4}){1,6})(?![0-9A-Fa-f:])")
# noktalı yazım ("34.ABC.123") da aynı kurala bağlıdır: yalnız araç bağlamında plakadır (22.12.2026)
RE_PLAKA_TIRE = re.compile(r"(?<![\w-])(?<!\d[.,])(0[1-9]|[1-7]\d|8[01])[-.]([A-PR-VYZ]{1,3})[-.](\d{2,5})(?![\w-]|[.,]\d)")
_AYR_S = r"(?:[ \t]|[-./])?"
RE_SABIT_TEL_ETIKETLI = re.compile(r"(?<![a-z])(?:cep|gsm|tel|telefon|faks|fax|irtibat|sabit[ \t]*hat|santral)[a-z]{0,3}"
                                   r"[ \t]*(?:(?:no|numarasi|nosu)[ \t]*)?(?:[:.][ \t]*)?"
                                   r"(\(?(?:\+?90[ \t]?|0)?\(?[2-4]\d{2}\)?" + _AYR_S + r"\d{3}" + _AYR_S + r"\d{2}" + _AYR_S
                                   + r"\d{2})(?!\d)")
RE_SABIT_TEL_90 = re.compile(r"(?<!\d)(?<!\d\.)(?:\+90|0090)[ \t-]?\(?[2-4]\d{2}\)?" + _AYR_S + r"\d{3}" + _AYR_S + r"\d{2}"
                             + _AYR_S + r"\d{2}(?!\d)")
RE_TC_ETIKETLI_SATIR = re.compile(r"(?<![a-z])(?:t\.?[ \t]*c\.?[ \t]*(?:kimlik[ \t]*)?(?:no|numarasi)|kimlik[ \t]*(?:no|numarasi)"
                                  r"|tckn|tc[ \t]*kimlik)[a-z]{0,3}(?:[ \t]*[:：.\-])?\s*(\d(?:\s{0,3}\d){10})(?!\d)")
RE_TC_HARFLI = re.compile(r"(?<![\dA-Za-z])(\d+[A-Za-z]\d+)(?![\dA-Za-z])")
RE_PASAPORT = re.compile(r"(?<![A-Za-z0-9])([USZ][ \t]?\d{8})(?![A-Za-z0-9])")             # Türk pasaportu; yanında "pasaport" olmalı
# Yazılım metnindeki işaret sözcükleri ("@Override", "@media") hesap adı değildir; "netflix.com" içindeki "x.com" da
# (22.12.2026)
RE_SOSYAL = re.compile(r"(?<![\w@.])@(?!(?:[Oo]verride|media|import|charset|keyframes|supports|font-face|param|returns?|throws|see"
                       r"|[Dd]eprecated|SuppressWarnings|Autowired|Test|staticmethod|classmethod|dataclass|property)\b(?!\.\w))([A-Za-z0-9_][A-Za-z0-9_.]{1,28}[A-Za-z0-9_])(?![\w@])")
RE_PROFIL = re.compile(r"(?i)(?<![a-z0-9çğıöşü-])(?:https?://)?(?:www\.|tr\.|m\.)?(?:linkedin\.com/in|facebook\.com|instagram\.com|twitter\.com|x\.com"
                       r"|tiktok\.com|youtube\.com)/@?(?:0[2-5]\d{2}(?:[ .\-]\d{2,4}){2,3}(?!\d)|[A-Za-z0-9_.%\-]{2,}/?)")
# Etiketsiz plaka: il kodu, 1-3 harf (Q, W, X ve Türkçe harf yok), harf sayısına göre 2-5 hane; birim kısaltması değil
# Virgül ve nokta yalnız rakamdan sonra engeldir ("1,34 ABC"); "araç,34 ABC 123" plakadır (22.12.2026)
RE_PLAKA_SERBEST = re.compile(r"(?<!\w)(?<!\d[.,])(0[1-9]|[1-7]\d|8[01])[ \t]([A-PR-VYZ]{1,3})[ \t](\d{2,5})(?![\w]|[.,]\d)")
_PLAKA_DEGIL = {"TL", "KG", "KM", "LT", "CM", "MM", "M", "G", "T", "AD", "NO", "KW", "MW", "GR", "ML", "HA", "DA", "SA",
                "DK", "AY", "TON", "KVA", "KWH", "BIN", "MT", "ADT", "DE", "DA", "VE", "ILE", "BU", "EN", "PM", "AM", "MS",
                "SN", "OR", "YA", "LTD", "AS", "TC", "RG", "SK", "MD", "MAD", "KHK", "CB", "BKZ", "S", "SY", "NR", "YD", "MV", "KV"}
# Site, apartman, blok, daire: "Tepebaşı Konutları B Blok Kat 3 Daire 9"
RE_ADRES_BLOK = re.compile(r"(?:\b(?P<on>(?:[a-z0-9]+[ \t]+){0,3})(?:konutlari|sitesi|apartmani|apt\.?|evleri|rezidans|residence)[ \t]+)?"
                           r"\b[a-z0-9]{1,2}[ \t]*blok[ \t,]*(?:no[ \t]*(?:[:.][ \t]*)?\d+[ \t,]*)?(?:kat[ \t]*(?:[:.][ \t]*)?\d+[ \t,]*)?"
                           r"(?:daire|d\.|d(?=[ \t]*:))[ \t]*(?:[:.][ \t]*)?\d+")


def ip_mi(s: str) -> bool:
    gr = s.split(".")
    # binlik ayraçlı tutar ("100.200.250.255") ve madde numarası ("4.1.2.3") ağ adresi sayılmaz
    # bütçe ekonomik kodu ("03.02.01.01") ağ adresi sayılmaz: başında 0 olan grup ya da hepsi iki haneli (2.558 yanlış
    # alarm, mevzuat ölçümü 12.11.2026)
    if any(len(g) > 1 and g[0] == "0" for g in gr) or all(len(g) == 2 for g in gr):
        return False
    return not all(len(g) == 3 for g in gr[1:]) and sum(len(g) for g in gr) >= 7


def imei_gecerli(s: str) -> bool:
    if len(s) != 15 or not s.isdigit():
        return False
    t = 0
    for i, c in enumerate(reversed(s)):
        d = int(c) * (2 if i % 2 else 1)
        t += d - 9 if d > 9 else d
    return t % 10 == 0


def plaka_serbest_mi(m) -> bool:
    harf, hane = m.group(2), m.group(3)
    if harf in _PLAKA_DEGIL:
        return False
    return (len(harf) == 1 and len(hane) in (4, 5)) or (len(harf) == 2 and len(hane) in (3, 4)) \
        or (len(harf) == 3 and len(hane) in (2, 3))


# Görünmez biçim karakterleri (sıfır genişlikli boşluk, yumuşak tire, sözcük birleştirici, yön işaretleri) numarayı ve
# adı örüntüden kaçırır; ekranda görünmezler. Benzer görünen Kiril/Yunan harfi ("\u0422R" IBAN, "\u041aORKMAZ") Latin harf ya da
# rakam taşıyan sözcükte Latin karşılığına çevrilir; yalnız Kiril yazılmış sözcüğe dokunulmaz (12.11.2026 kırmızı takım).
_GORUNMEZ = re.compile("[\u00ad\u034f\u061c\u115f\u1160\u17b4\u17b5\u180e\u200b-\u200f\u202a-\u202e\u2060-\u2064"
                       "\u2066-\u206f\u3164\ufeff\uffa0]")
_BENZER_K, _BENZER_L = ("\u0410\u0412\u0415\u041a\u041c\u041d\u041e\u0420\u0421\u0422\u0425\u0430\u0435\u043e\u0440\u0441\u0443\u0445\u0456\u0458\u0455\u04c0\u0405\u0406\u0408\u0423\u04ae\u043a\u0501\u051b\u051d\u04bb\u04cf\u0261\u03f9\u03f2\u03f3\u0391\u0392\u0395\u0396\u0397\u0399\u039a\u039c\u039d\u039f\u03a1\u03a4\u03a7\u03a5\u03bf", "ABEKMHOPCTXaeopcyxijsISIJYYkdqwhlgCcjABEZHIKMNOPTXYo")
_BENZER = str.maketrans(_BENZER_K, _BENZER_L)
_KARMA = re.compile(r"\S+")


@lru_cache(maxsize=1)
def _sil_tablosu() -> dict:
    """Unicode kategorisiyle silinecek karakterler: biçim (Cf), denetim (Cc; satır sonu ve sekme dışında), birleşen işaret
    (Mn, Me). Liste elle tutulunca yeni kod noktası kaçıyordu (12.11.2026 bağımsız denetim)."""
    kalan = (10, 13, 9)             # satır sonu, satır başı, sekme
    return {cp: None for cp in range(sys.maxunicode + 1)
            if cp not in kalan and unicodedata.category(chr(cp)) in ("Cf", "Cc", "Mn", "Me")}


# Satırı ya da hücreyi bölen denetim karakterleri silinmez, satır sonuna (sekmeye) çevrilir: silinince iki sözcük
# birleşip adı ve etiketi gizliyordu. Kalan denetim karakterleri düz ASCII metinde de silinir (22.12.2026).
_BOLEN = str.maketrans({**dict.fromkeys("\x0b\x0c\x1c\x1d\x1e\x85\u2028\u2029", "\n"), "\x07": "\t", "\x1f": "\t"})
_DENETIM = re.compile("[\x00-\x08\x0e-\x1b\x7f-\x9f]")
# Haneleri tek tek ayıran ayırıcı satır sonu değildir, silinir; alt alta iki tam numara birleşmez (22.12.2026)
_HANE_ARASI = re.compile("(?<![0-9])[0-9](?:[\x07\x0b\x0c\x1c-\x1f\x85\u2028\u2029][0-9]){4,}(?![0-9])")


def gorunmez_temizle(s: str) -> str:
    s = _HANE_ARASI.sub(lambda m: re.sub("[^0-9]", "", m.group(0)), _GORUNMEZ.sub("", s))
    s = _DENETIM.sub("", s.translate(_BOLEN))
    if not s.isascii():
        s = unicodedata.normalize("NFC", s).translate(_sil_tablosu())   # "S"+U+0327 → "Ş" (27.11.2026 dış denetim)

    def cevir(m):
        t = m.group(0)
        if any(c in _BENZER_K for c in t) and re.search(r"[0-9A-Za-zÇĞİÖŞÜçğıöşü]", t):
            return t.translate(_BENZER)
        return t
    return _KARMA.sub(cevir, s)
# Maske etiketinde gösterilebilecek alan adları: kişisel alan adı ("ad@soyadailesi.com") kişiyi gösterir (12.11.2026 denetim)
GENEL_EPOSTA = re.compile(r"(?:^|\.)(?:gmail\.com|hotmail\.com|outlook\.com|outlook\.com\.tr|yahoo\.com|yahoo\.com\.tr|icloud\.com"
                          r"|yandex\.com|yandex\.com\.tr|windowslive\.com|live\.com|msn\.com|mynet\.com|proton\.me"
                          r"|protonmail\.com|[a-z0-9-]+\.(?:gov|edu|k12|bel|pol|tsk|av|dr)\.tr|gov\.tr|edu\.tr)$")
# Serbest e-posta: ayardaki kurum alanları (kurum_alanlari) ile kamu alanındaki birim (rol) adresi. Başka kurumun
# ad.soyad@…gov.tr adresi gerçek kişinin iş adresidir, maskelenir (01.11.2026). Rol adresi yalnız kamu alanında açık
# kalır (11.12.2026): gerçek kişi işletmesinin kendi alan adındaki "satinalma@…" ya da genel sağlayıcıdaki
# "muhasebe@gmail.com" kişiyi gösterir; alan adından tüzel kişi ile gerçek kişi ayırt edilemediği için maskelenir.
KAMU_ALANI = re.compile(r"(?:^|\.)(?:gov|edu|k12|bel|pol|tsk)\.tr$")
ROL_ADRESLERI = {"info", "bilgi", "iletisim", "destek", "basvuru", "evrak", "kep", "yazi", "musterihizmetleri", "detsis",
                 "halklailiskiler", "ik", "insankaynaklari", "satinalma", "muhasebe", "arge", "basin", "sikayet",
                 "cagrimerkezi", "noreply", "ornek", "example", "test", "placeholder"}

# Etiketli alanlar: etiketin kendisi kalır, DEĞERİ silinir ("Doğum Tarihi: [silindi]").
# (tür, etiket örüntüsü, değer örüntüsü). Etiketler Türkçe/ASCII ve büyük/küçük harf duyarsız yazılır.
# Yalnız doğum etiketinin yanında aranır. Ayraç çevresinde boşluk ("12 / 03 / 1985"), ayraçlı ay adı ("12-Mart-1985") ve
# bitişik sekiz hane ("12031985", "19850312") 22.12.2026'da eklendi.
_T_AY = r"(?:ocak|subat|mart|nisan|mayis|haziran|temmuz|agustos|eylul|ekim|kasim|aralik)"
_T_AYR = r"[ \t]{0,3}[./-][ \t]{0,3}"
_TARIH4 = (r"\d{4}" + _T_AYR + r"\d{1,2}" + _T_AYR + r"\d{1,2}|\d{1,2}" + _T_AYR + r"\d{1,2}" + _T_AYR + r"\d{4}"
           r"|\d{1,2}[ \t./-]{1,3}" + _T_AY + r"[ \t./-]{1,3}\d{4}"      # "14 Mart 1991" (09.11.2026)
           r"|\d{1,2}[ \t]\d{1,2}[ \t](?:19|20)\d{2}(?!\d)"     # "1 11 1985": yalnız etiket yanında (26.11.2026)
           r"|(?:0[1-9]|[12]\d|3[01])(?:0[1-9]|1[0-2])(?:19|20)\d{2}(?!\d)|(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])(?!\d)")
_TARIH = _TARIH4 + r"|\d{1,2}" + _T_AYR + r"\d{1,2}" + _T_AYR + r"\d{2}"
# Yalın yıl: "2000 ve sonrası", "1990 yılından önce" gibi koşul cümlesi değer değildir
_DOGUM_YILI = (r"(?:19|20)\d{2}(?![\d./'\u2019-])(?![ \t]*(?:[-–]|(?:ve(?:ya)?|ile|yil[a-z]*|once[a-z]*|sonra[a-z]*|ila|olan[a-z]*)(?![a-z])))")
_SATIR = r"[^\n]{2,120}"
# değer, iki noktayla biten bir sonraki etikette durur: "Baba Adı: ALİ  Ana Adı: AYŞE" (28.11.2026)
_KELIMELER = (r"[a-z]+(?:[ \t]+(?![a-z]+(?:[ \t]+[a-z]+)?[ \t]*[:：])"
               r"(?!(?:anne|ana|baba|es|esinin)[ \t]+adi(?![a-z]))[a-z]+){0,2}")
ETIKETLI_ALANLAR = [   # katlanmış (ASCII, küçük harf) metinde aranır; değer asıl metinden aynı konumla alınır
    # "Doğum Tarihi ve Yeri" / "Doğum Yeri ve Tarihi": değer yer, tarih ya da ikisi (01.11.2026, doldurulmuş form sınaması)
    ("DOĞUM", r"dogum\s*(?:tarihi|yeri)\s*(?:ve|/|-)\s*(?:yeri|tarihi)(?=[ \t]*[:：])", _SATIR),   # iki nokta şart: cümle değer sanılmasın
    ("DOĞUM", r"dogum\s*(?:tarihi|t\.|yeri\s*(?:ve|/)\s*tarihi)|d\.\s*tarihi|d\.[ \t]?t\.", _TARIH + "|" + _DOGUM_YILI),
    ("DOĞUM", r"dogum\s*yili", _DOGUM_YILI),
    # yalın "Doğum:" ve "Doğ. Tar.:" (09.11.2026 kırmızı takım); değer tarih olmalı
    ("DOĞUM", r"dogum(?=[ \t]*[:：])|dog\.[ \t]*tar\.?|d\.[ \t]?t(?=[ \t]*[:：])", _TARIH),
    # "Nüfusa Kayıtlı Olduğu İl / İlçe: …" (12.11.2026 bağımsız denetim)
    ("DOĞUM", r"nufusa\s*kayitli\s*oldugu\s*(?:il|ilce|yer|mahalle|koy)(?:[ \t]*[/-][ \t]*[a-z]+)?", _KELIMELER),
    ("DOĞUM", r"dogum\s*yeri", _KELIMELER),
    # "Adres:" iki noktalı etiket (ev/ikamet/tebligat adresi dâhil); "web adresi", "e-posta adresi" değil. İki nokta
    # şarttır: mevzuattaki "ikametgah adresi beyanı" cümlesi değer sanılmasın (01.11.2026). Tablo hücresinde etiket
    # Maskeleyici.etiketli ile iki noktalı hâle getirilir; etiketsiz açık adresi RE_ADRES yakalar.
    ("ADRES", r"(?:(?:ev|ikamet(?:gah)?|acik|yazisma|tebligat)\s*)?(?<![a-z-])(?<!web )(?<!internet )(?<!ip )(?<!mac )adres(?:i)?(?=\s*[:：])", _SATIR),
    ("ADRES", r"ikamet(?:gah)?(?:\s*yeri)?(?=\s*[:：])", _SATIR),      # "İkamet:" (09.11.2026)
    ("AİLE", r"(?:anne|ana|baba)\s*adi(?:\s*soyadi)?(?![ \t]*soyad)", _KELIMELER),   # "Ana Adı Soyadı:" (28.11.2026)
    ("AİLE", r"(?:esinin|es)\s*adi(?:\s*soyadi)?(?![ \t]*soyad)", _KELIMELER),
    ("SİCİL", r"sicil\s*(?:no|numarasi)", r"[a-z/-]{0,5}\d[a-z0-9/-]{0,19}"),   # en az bir rakam
    # Değer tek parça ya da seri + numara, en az bir rakam (22.11.2026, Faz 3: "[a-z0-9 ]{3,20}" ardındaki "ile giriş
    # yaptı", "olan kişi" sözcüklerini de siliyordu)
    ("KİMLİK", r"(?:pasaport|cuzdan|kimlik\s*seri|surucu\s*belgesi|ehliyet)\s*(?:seri\s*)?(?:no|numarasi)",
     r"(?=[a-z]{0,3}\d)[a-z0-9]{3,15}(?:[ \t](?=[a-z]{0,3}\d)[a-z0-9]{2,12})?"),
    ("SAĞLIK", r"kan\s*gr(?:ubu|\.)?", r"(?:ab|a|b|0|o)\s*(?:(?:rh)\s*)?[+-]?(?:\s*\((?:pozitif|negatif)\))?"),   # m.6 sağlık
    ("TELEFON", r"(?:ev|cep|gsm|kisisel)\s*(?:tel(?:efon)?|no)", r"[0-9 ()+-]{7,20}"),
    ("ADRES", r"posta\s*kodu", r"\d{5}(?!\d)"),                          # 22.11.2026 bağımsız denetim
    ("PLAKA", r"plaka(?:si)?(?:\s*(?:no|numarasi))?", r"(?:0[1-9]|[1-7]\d|8[01])\s?[a-z]{1,3}\s?\d{2,4}"),
    ("HESAP", r"hesap\s*(?:no|numarasi)", r"[0-9 -]{6,26}"),
    # abonelik ve sözleşme bağı (elektrik, su, doğalgaz, sigorta, üyelik): kişiyi kayıtla eşleştirir (12.11.2026)
    ("ABONE", r"(?:abone|tesisat|musteri|police|sayac|uye|sigortali|ogrenci|okul|sozlesme\s*hesap|kart)\s*(?:no|numarasi|numara)",
     r"\d[0-9 -]{4,24}"),
    # e-Devlet belge doğrulama kodu ve barkod: üçüncü kişi bu kodla belgenin tamamını sorgulayabilir (12.11.2026)
    ("DOĞRULAMA", r"(?:belge\s*)?dogrulama\s*(?:kodu|no|numarasi)|barkod(?:\s*(?:no|numarasi))?|e-?devlet\s*(?:kodu|barkodu)",
     # kod tek parça ya da tire/boşlukla gruplu; sonraki grup rakam taşımalı ("… Kodu: X1Y2Z3 Belge Doğrulama Adresi:"
     # gibi ardından gelen etiket koda katılmasın, belge ölçümü 12.11.2026)
     r"[a-z0-9]{3,12}(?:[ -](?=[a-z]{0,3}\d)[a-z0-9]{2,12}){1,6}|(?=[a-z0-9]*\d)[a-z0-9]{6,40}"),
    # şasi ve motor numarası
    ("ARAÇ", r"(?:sasi|vin|motor)(?:\s*(?:no|numarasi))?", r"(?=[a-z0-9]*\d)[a-z0-9]{8,17}"),
    # IBAN etiketi + başında TR yazılmamış 24 hane ("IBAN: 33 0006 …", 09.11.2026)
    ("HESAP", r"iban(?:\s*(?:no|numarasi))?", r"\d{2}(?:[ \t.\-]?\d){22}(?!\d)"),
]
_DOLU = re.compile(r"[0-9A-Za-zÇĞİÖŞÜçğıöşüÂÊÎÔÛâêîôû]{2}")
_ETIKET_RX = [(t, re.compile(r"(?<![a-z])(?:" + e + r")[a-z]{0,3}[ \t]*(?:[:：.\-][ \t]*)?(" + d + r")")) for t, e, d in ETIKETLI_ALANLAR]
# Açık adres kalıbı (etiketsiz): "… Mah. … Sok. No: 12 Daire: 3"
RE_PLAKA_SONRA = re.compile(r"(?<![a-z0-9])((?:0[1-9]|[1-7]\d|8[01])[ \t]?[a-z]{1,3}[ \t]?\d{2,5})(?![a-z0-9])"
                            r"[ \t]*(?:no'?lu[ \t]*|numarali[ \t]*)?plaka")
RE_ADRES = re.compile(r"\b[a-z0-9.]{1,40}\s+(?:mah(?:\.|allesi)|cad(?:\.|desi\b|de\b)|sok(?:\.|ak\b|agi\b)|bulvari?\b|blv\.)"
                      r"[^\n]{0,80}?\bno\s*(?:[:.]\s*)?\d+(?P<kuyruk>[^\n]{0,25})")   # cadde, sokak, bulvar 09.11.2026
# Kapı numarası yazılmamış açık adres: mahalle + cadde/sokak aynı satırda ("… Mahallesi Lale Sokak Bina 4", 09.11.2026)
RE_ADRES_MAH = re.compile(r"\b[a-z0-9.]{1,40}[ \t]+mah(?:\.|allesi)[ \t]+[a-z0-9. ]{2,40}?[ \t](?:cad(?:\.|desi\b)|sok(?:\.|ak\b|agi\b)"
                          r"|sk\.|bulvari?\b)(?P<kuyruk>[^\n]{0,40})")
# TC algoritmasını geçmeyen kimlik numarası: etiket numaradan sonra da gelebilir (05.11.2026, ödeme açıklaması vakası)
# Organize sanayi bölgesi, sanayi sitesi, teknopark ve serbest bölge adresi işletmenindir, konut adresi değildir
# (14.11.2026 açık sınama seti). Yalnız etiketsiz adres örüntüsünde uygulanır; "Adres:" etiketli değer yine maskelenir.
# Adres kuyruğu ve site adı önü kırpılır (22.11.2026, Faz 3): "No:45/7 Tepebaşı'nda oturuyor" fiili, "Tebligat Kardelen
# Sitesi" etiketi de siliniyordu. Kuyrukta rakam taşıyan parça, daire/kat sözcüğü ve büyük harfle başlayan ilçe/il adı
# kalır; küçük harfle başlayan ilk sözcükte adres biter. Site adının önünde yalnız büyük harfle başlayan, etiket olmayan
# sözcükler alınır.
_ADRES_KUYRUK_SOZ = frozenset("daire d k kat blok no bina kapi ic apt numara".split())
_ADRES_ON_ETIKET = frozenset("""teslim teslimat yeri kargo musteri notu sevk atolye fatura alici gonderen posta montaj sube depo
                                dilekce sayin not evim isyeri isyerimiz yeni tebligat adres adresi adresimiz ikamet ikametgah basvurucu basvuran yazisma ev is konut
                                sakin sakini ve ile veya olan""".split())


def _adres_kirp(metin: str, m) -> tuple:
    """(başlangıç, bitiş): eşleşmenin kişisel adres olan kısmı."""
    bas, son = m.start(), m.end()
    g = m.re.groupindex
    if "on" in g and m.group("on"):
        kelimeler = list(re.finditer(r"\S+", metin[m.start("on"):m.end("on")]))
        yeni = m.end("on")
        for k in reversed(kelimeler):
            s = k.group(0)
            if not s[:1].isupper() or katla(s.strip(".,;:")) in _ADRES_ON_ETIKET:
                break
            yeni = m.start("on") + k.start()
        bas = yeni
    if "kuyruk" in g and m.group("kuyruk") is not None:
        kb = m.start("kuyruk")
        son = kb
        for k in re.finditer(r"\S+", metin[kb:m.end("kuyruk")]):
            s = k.group(0)
            sade = s.strip(".,;:()'’\"/-–")
            if (any(c.isdigit() for c in s) or not any(c.isalpha() for c in s) or sade[:1].isupper()
                    or katla(sade.rstrip(".")) in _ADRES_KUYRUK_SOZ):
                son = kb + k.end()
            else:
                break
        son = len(metin[:son].rstrip(" \t,;"))
    return bas, son


# Adresin bittiği yer (24.11.2026): "Adres: … Çankaya Ankara Tutar: 120 TL" satırının kalanı da siliniyordu. Değer, sonraki
# alan etiketinde, cümle sonunda ya da küçük harfle süren açıklamada biter; kalan kısımda adres sözcüğü varsa kesilmez.
_ADRES_SOZ = (r"(?:mah|mh|mahallesi|cad|cd|caddesi|cadde|sok|sk|sokak|sokagi|blv|bulvari|koyu|mezrasi|mevkii|kume[ \t]+evler\w*|sitesi"
              r"|site|apt|apartmani|blok|daire|konutlari|evleri|rezidans|plaza|han|parsel|kat|no|numara\w*)")
_ADRES_GUCLU = (r"(?:mah|mh|mahallesi|cad|cd|caddesi|cadde|sok|sk|sokak|sokagi|blv|bulvari|koyu|mezrasi|mevkii|sitesi|apartmani|konutlari|evleri"
                r"|rezidans|plaza)")
_ADRES_ISARET = re.compile(r"(?<![a-z0-9])" + _ADRES_SOZ + r"(?![a-z])")
_ADRES_KISALTMA = frozenset("mah mh cad cd sok sk no blv bul apt ap kat k d daire bl blok nu st bld yani karsisi prof dr doc av op uzm yrd ogr".split())
_ADRES_SONRAKI = re.compile(
    r"(?<![a-z0-9])(?:(?:abone|fatura|siparis|musteri|tesisat|sayac|takip|sozlesme|dosya|kayit|vergi|kimlik|sicil|evrak)\w{0,4}"
    r"[ \t]+(?:no|numara\w*|donemi|tarihi|kodu|dairesi)|(?:e-?posta|email|mail|telefon|tel|gsm|cep|faks|tutar|ucret|toplam|agirlik"
    r"|aciklama|not|plaka|iban|t\.?c\.?|vkn|alici|gonderen|adi?[ \t]*soyadi?|yetkili|siparis|tarih|kargo[ \t]+ucreti|odeme)"
    r"(?:si|i)?[ \t]*(?:no)?[ \t]*[:：.]|son[ \t]+odeme|(?:tutar|ucret|siparis|koli|agirlik|koli[ \t]+agirligi)[ \t]+\d"
    r"|fatura[ \t]+(?:no|donemi)|teslim[ \t]+\d|koli[ \t]+agir|mesai(?![a-z])|kargo[ \t]+ucreti|agirlik(?![a-z]))")
_ADRES_ETIKET = re.compile(r"(?<![a-z0-9])([a-z]+)[ \t]*[:：]")


def adres_bitis(metin: str, b: int, e: int) -> int:
    """Adres değerinin (b, e) gerçek bitişi; kesilmeyecekse e."""
    kat = katla_esit(metin[b:e])
    aday = [m.start() for m in _ADRES_SONRAKI.finditer(kat)]
    aday += [m.start() for m in _ADRES_ETIKET.finditer(kat) if not _ADRES_ISARET.fullmatch(m.group(1))
             and m.group(1) not in _ADRES_KISALTMA and m.group(1) not in ("il", "ilce", "kodu", "kapi", "bina", "ic", "semt")]
    # çizelge ayracı, JSON tırnağı, tarih ve iki sözcüklü etiket de adresi bitirir
    aday += [m.start() for m in re.finditer(r";(?=\S)|\"|(?<!\d)\d{1,2}[./]\d{1,2}[./]\d{4}(?!\d)"
                                            r"|[ \t][-–][ \t]+[a-z]+[ \t]+[a-z]+[ \t]*[:：]", kat) if m.start() > 8]
    for m in re.finditer(r"[.!?;,)][ \t]+", kat):
        sonraki = metin[b + m.end():b + m.end() + 1]
        on = re.search(r"([a-z0-9]+)$", kat[:m.start()])
        kalan = kat[m.end():]
        if _ADRES_ISARET.search(kalan[:80]) or re.match(r"\d", kalan):
            continue
        if m.group(0)[0] in ",)":
            if sonraki.islower():
                aday.append(m.start())
        elif m.group(0)[0] in ";!?" or (sonraki.isalpha() and on and on.group(1) not in _ADRES_KISALTMA
                                        and (len(on.group(1)) >= 3 or on.group(1).isdigit())):
            aday.append(m.start())
    for k in sorted(aday):
        if _ADRES_ISARET.search(kat[:k]) or re.search(r"\d|▪|\[adres", kat[:k]):
            return b + len(metin[b:b + k].rstrip(" \t,;.-|("))
    return e


def _adres_son(metin: str, m) -> tuple:
    b, e = _adres_kirp(metin, m)
    return b, adres_bitis(metin, b, e)


# Adres etiketi iki noktasız da olabilir: "Alıcı adresi Hasan Cad. 14/B Sivrihisar", "İşyeri Organize Sanayi … No:27"
_ADRES_YALIN_ETIKET = re.compile(
    r"(?<![a-z-])(?<!web )(?<!internet )(?<!posta )(?<!mail )(?<!ip )(?:adres(?:i|im|imiz|leri)?|is[ ]?yeri(?:m|miz)?|teslimat[ \t]+yeri)"
    r"[ \t]{0,4}[:：]?[ \t]{1,8}(?=[a-z0-9])")
# Etiketsiz açık adresin geniş yazımı: kısaltma (Cd., Sk., Mh.), köy, mezra, site, "12/4", "5. ev", "2 numara"
RE_ADRES_GENIS = re.compile(
    r"(?P<on>(?:[a-z0-9.'’]{1,40}[ \t]+){0,3}?)\b[a-z0-9.]{1,40}[ \t]+(?:mah|mh|mahallesi|cad|cd|caddesi|sok|sk|sokak|sokagi|blv|bulvari"
    r"|koyu|mezrasi|kume[ \t]+evler\w{0,3}|sitesi|konutlari|evleri|apartmani)(?:\.|(?![a-z]))"
    r"[^\n:;!?]{0,60}?(?<![a-z0-9])(?:no[ \t]*[:.]?[ \t]*\d+[a-z]?(?:/[a-z0-9]+)?|\d+[a-z]?/[a-z0-9]+(?![a-z0-9/])|\d+[ \t]+numara\w*"
    r"|\d+\.?[ \t]+ev(?![a-z])|[a-z]\d?[ \t]+blok(?![a-z])[ \t]*(?:no[ \t]*)?(?:\d+|zemin[ \t]+kat)?|blok[ \t]+[a-z]?\d+|daire[ \t:]*\d+)(?P<kuyruk>[^\n]{0,60})")
_ADRES_SONU = re.compile(r"(?<![ \t])[ \t]{1,4}adres(?:ine|inde|inden|li)(?![a-z])|['’](?:d[ae]|t[ae])[ \t]+(?:otur|ikamet|yasa)")
# Yapı işi adı ("… Mahallesi … Sokak Restorasyonu işi"): mahalle + sokak ama kişi adresi değil
_YAPIM_ISI = re.compile(r"[^\n.;]{0,50}?(?:restorasyon|rehabilitasyon|kanalizasyon|iyilestirme|yapim[ \t]+isi|yapimi|projesi|asfalt|altyapi"
                        r"|duzenleme|onarim|yenileme|kaldirim|parke)")


def genis_adres_araliklari(metin: str, kat: str) -> list:
    ar = []
    for m in _ADRES_YALIN_ETIKET.finditer(kat):
        b = m.end()
        e = metin.find("\n", b)
        e = min(e if e >= 0 else len(metin), b + 120)
        if not (metin[b:b + 1].isupper() or metin[b:b + 1].isdigit()):
            continue
        deger = kat[b:e]
        w = re.search(r"(?<![a-z0-9])(?:" + _ADRES_GUCLU + r"(?:\.|(?![a-z]))|(?:no|kat|daire|blok|parsel)[ \t]*[:.]?[ \t]*\d)", deger[:70])
        if not re.search(r"\d", deger) or not (w or re.match(r"[a-z]+[ \t]+\d+/\d+[ \t]", deger)):
            continue
        son = b                                  # ilk küçük harfli, adres sözcüğü olmayan sözcükte biter
        for t in re.finditer(r"[^ \t]+", metin[b:e]):
            k = katla(t.group(0)).strip(".,;:()'’\"")
            if t.group(0)[:1].islower() and not _ADRES_ISARET.fullmatch(k) and not re.search(r"\d", k) and k not in _ADRES_KISALTMA:
                break
            son = b + t.end()
        son = adres_bitis(metin, b, son)
        if re.search(r"\d", kat[b:son]):
            ar.append((b, son))
    for m in RE_ADRES_GENIS.finditer(kat):
        if isletme_adresi(kat, m):
            continue
        b, e = _adres_kirp(metin, m)
        ilk = re.match(r"[^ \t]", metin[b:e])
        if not ilk or not (ilk.group(0).isupper() or ilk.group(0).isdigit()) \
                or re.match(r"[ \t]*(?:maddesi|fikrasi|numarali[ \t]+(?:kanun|karar|parsel))", kat[e:]):
            continue
        ar.append((b, adres_bitis(metin, b, e)))
    for m in RE_ADRES_KOY.finditer(kat):
        if metin[m.start():m.start() + 1].isupper() and metin[m.start("il"):m.start("il") + 1].isupper():
            ar.append((m.start(), m.end()))
    for m in _ADRES_SONU.finditer(kat):
        sb = metin.rfind("\n", 0, m.start()) + 1
        b = None
        for t in reversed(list(re.finditer(r"[^ \t]+", metin[sb:m.start()]))):
            w = t.group(0).lstrip("(\"")
            k = katla(w).strip(".,;:()'’\"")
            if not (w[:1].isupper() or w[:1].isdigit() or _ADRES_ISARET.fullmatch(k) or k in _ADRES_KISALTMA) \
                    or k in _ADRES_ON_ETIKET or (w.endswith((".", ":", ";")) and k not in _ADRES_KISALTMA and not k.isdigit() and b is not None) \
                    or (w.endswith(",") and b is not None and not _ADRES_ISARET.search(kat[max(sb, sb + t.end() - 60):sb + t.end()])):
                break
            b = sb + t.start()
        if b is not None and m.start() - b >= 12 and _ADRES_ISARET.search(kat[b:m.start()]) and (
                not _ISLETME_BOLGESI.search(kat[b:m.start()]) or "otur" in m.group(0) or re.match(r"[ \t]+adres\w+[ \t]+(?:otur|ikamet)", kat[m.start():])):
            ar.append((b, m.start()))
    return ar


_ISLETME_BOLGESI = re.compile(r"organize\s+sanayi|\bosb\b|sanayi\s+sitesi|teknopark|teknokent|serbest\s+bolge"
                              r"|endustri\s+bolgesi|teknoloji\s+gelistirme\s+bolgesi")


def isletme_adresi(kat: str, m) -> bool:
    """Etiketsiz adres eşleşmesi (m, katlanmış metinde) bir işletme bölgesinde mi (öncesindeki 40 karakter dâhil)?"""
    return bool(_ISLETME_BOLGESI.search(kat[max(0, m.start() - 40):m.end()]))


RE_KIMLIK_NO = re.compile(r"(?<!\d)(\d{9,13})[ \t]+kimlik[ \t]+numarali"
                          r"|kimlik[ \t]*(?:no|numarasi)[ \t]*(?:[:：.][ \t]*)?(\d{9,13})(?!\d)")
# Kurum personelinin adı kalır, ama ad + disiplin/ceza/sağlık/sendika birleşimi kalamaz (ölçülülük, KVKK m.4/2-ç)
_HASSAS_BIRLESIM = re.compile(r"disiplin|sorusturma|ucret\s*kesme|ucretinden\s*kesil|para\s*ceza|yevmiye\s*kesme"
                              r"|savunma\s*istem|maas\s*haczi|icra\s*kesinti|nafaka|saglik\s*rapor|istirahat|sendika")


def hassas_birlesim(metin: str) -> bool:
    """Metin ad ile birlikte duramayacak disiplin, ceza, sağlık ya da sendika bilgisi taşıyor mu?"""
    return bool(_HASSAS_BIRLESIM.search(katla(metin or "")))


def vkn_gecerli(s: str) -> bool:
    """Vergi kimlik numarası denetim hanesi (Gelir İdaresi algoritması): sağdan i. hane için (h+i)%10, sıfır değilse
    ×2^i mod 9 (0 → 9); toplamın 10'a tümleyeni 10. haneye eşit olmalı."""
    if len(s) != 10 or not s.isdigit():
        return False
    t = 0
    for i, h in enumerate(reversed(s[:9]), 1):
        c = (int(h) + i) % 10
        if c:
            t += (c * 2 ** i) % 9 or 9
    return (10 - t % 10) % 10 == int(s[9])


def tc_gecerli(s: str) -> bool:
    if len(s) != 11 or s[0] == "0" or not s.isdigit():
        return False
    d = [int(c) for c in s]
    return d[9] == ((sum(d[0:9:2]) * 7) - sum(d[1:8:2])) % 10 and d[10] == sum(d[:10]) % 10


def iban_gecerli(s: str) -> bool:
    s = re.sub(r"\s", "", s).upper()
    return len(s) == 26 and s[2:].isdigit() and int(s[4:] + "2927" + s[2:4]) % 97 == 1


# ---- 16. tur (23.11.2026): kimlik doğrulama bilgisi, kart güvenlik kodu, etiketsiz sabit hat, yapılandırılmış alan.
# Şifre ve erişim anahtarı veri güvenliği yükümlülüğünün konusudur (KVKK m.12/1): belgeyle birlikte dışarı çıkamaz.
RE_ANAHTAR = re.compile(
    r"-----BEGIN (?:[A-Z]+ ){0,3}PRIVATE KEY-----[\s\S]{10,6000}?-----END (?:[A-Z]+ ){0,3}PRIVATE KEY-----"
    r"|(?<![A-Za-z0-9_-])(?:sk-(?:proj-|ant-|live-|test-)?[A-Za-z0-9_-]{20,}|[srp]k_(?:live|test)_[A-Za-z0-9]{16,}"
    r"|A[KS]IA[A-Z0-9]{16}|gh[pousr]_[A-Za-z0-9]{30,}|github_pat_[A-Za-z0-9_]{30,}|glpat-[A-Za-z0-9_-]{16,}"
    r"|xox[abprs]-[A-Za-z0-9-]{16,}|AIza[A-Za-z0-9_-]{30,}|hf_[A-Za-z0-9]{30,}"
    r"|eyJ[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{8,}\.[A-Za-z0-9_-]{5,}|\d{8,10}:AA[A-Za-z0-9_-]{30,40})(?![A-Za-z0-9_])")
RE_ANAHTAR_ETIKET = re.compile(
    r"(?i)(?<![A-Za-z])(?:api[_ -]?(?:key|anahtar[ıi])|(?:access|refresh|auth|secret)[_ -]?(?:key|token)|client[_ -]?secret"
    r"|bearer|erişim anahtarı)[\"']?[ \t]*(?:[:=][ \t]*)?[\"']?((?=[A-Za-z0-9_./+=-]*\d)[A-Za-z0-9_./+=-]{16,})")
RE_ANAHTAR_URL = re.compile(r"(?<![A-Za-z])[a-z][a-z0-9+]{2,15}://([^\s:/@\"']{1,60}:[^\s/@\"']{3,80})@")
# Değer en az bir rakam ya da ortada işaret taşır: "Şifre: Zorunlu", "şifre değişikliği" değer değildir
RE_SIFRE = re.compile(
    r"(?<![a-z])(?:sifre|parola|password|passwd|pwd|pin[ \t]*kodu)[a-z]{0,4}['\u2019]?[a-z]{0,3}[\"']?[ \t]*[:=：][ \t]*[\"']?"
    r"(?=[^\s\"',;]{0,40}[0-9!#$%&*@^+])([^\s\"',;]{4,64})")
RE_CVV = re.compile(r"(?<![a-z])(?:cvv|cvc|cvv2|cvc2|(?:kart[a-z]{0,3}[ \t]*)?guvenlik[ \t]*(?:kodu|numarasi)[a-z]{0,3})[\"']?"
                    r"[ \t]*(?:[:=][ \t]*)?[\"']?(\d{3,4})(?![\d.,/-]*\d)")
RE_SKT = re.compile(r"(?<![a-z])(?:skt|son[ \t]*kul(?:lanma|\.)?(?:[ \t]*tarihi)?|exp(?:iry|ires|\.)?(?:[ \t]*date)?|valid[ \t]*thru)"
                    r"[\"']?[ \t]*(?:[:=][ \t]*)?[\"']?((?:0[1-9]|1[0-2])[ \t]?/[ \t]?(?:20)?\d{2})(?![\d/])")
# Etiketsiz sabit hat ve kurumsal hat: başında 0, alan kodu 2-4 ile başlar ya da 850/444; gruplama telefon yazılışı olmalı
# etiketli kayıt numarası ("Dosya no 0312 215 10 00") telefon değildir
RE_KAYIT_NO_ONU = re.compile(r"(?:^|[^a-z])(?:dosya|evrak|belge|kayit|karar|seri|urun|stok|barkod|parsel|ihale|fatura|siparis|referans|takip)"
                             r"[ \t]*(?:no|nu|numarasi|kodu)?[ 	]*[.:]?[ 	]*$")
RE_SABIT_TEL = re.compile(r"(?<![\w.,/-])(?:\(0?[2-4]\d{2}\)|0[ \t]?\([2-4]\d{2}\)|0[ \t]?(?:[2-4]\d{2}|850))(?:[ \t]?[ \t.-])?"
                          r"(?<=[ \t.)-])\d{3}[ \t.-]\d{2}[ \t.-]?\d{2}(?![\w]|[.,/-]\d)")
# Alan kodu parantezde, numara bitişik: "(0212)3456789", "0(212)3456789" (27.11.2026 dış denetim)
RE_SABIT_TEL_PAR = re.compile(r"(?<![\w.,/-])0?\(0?[2-4]\d{2}\)[ \t]?\d{7}(?![\w]|[.,/-]\d)")
# Yalnız yılla doğum: "1985 doğumlu"; yer adı almaz ("1985 ve sonrası doğumlu" ilan cümlesi sayılmaz)
RE_DOGUM_YIL = re.compile(r"(?<![0-9./-])((?:19|20)\d{2})[ \t]*,?[ \t]+dogumlu")
# Blok adı yazılmamış kat ve daire: "Kat: 3 Daire: 12" konut adresinin parçasıdır
RE_ADRES_KAT = re.compile(r"(?<![a-z0-9])kat[ \t]*(?:[:.][ \t]*)?\d{1,2}[ \t,/-]*(?:daire|d\.)[ \t]*(?:[:.][ \t]*)?\d{1,3}(?![0-9])")
# Başında 0 olmayan cep numarası yalnız "numaramdan / hattım / cebinden" bağlamıyla (etiketsiz 10 hane tutar kalabilir)
RE_GSM_ARDI = re.compile(r"(?<![\d.,])(5\d{2}[ \t]?\d{3}[ \t]?\d{2}[ \t]?\d{2})(?=['\u2019]?[a-z]{0,4}[ \t]+(?:numarali[ \t]+(?:hat|telefon|cep)"
                         r"|numaram|numarasindan[ \t]+ara|hattim|hattin|cebim|telefonum))")
# Alan kodu parantezde, başında 0 yok: "(505) 638-79-30" (25.11.2026 açık küme ölçümü); parantez VKN ile karışmayı önler
RE_GSM_PARANTEZ = re.compile(r"(?<![\w.,])(\(5\d{2}\)[ \t]?\d{3}[ \t.\-]?\d{2}[ \t.\-]?\d{2})(?!\d)(?![.,]\d)")
RE_KONUM = re.compile(r"(?<![\d.,])((?:3[5-9]|4[0-2])\.\d{3,8}[ \t]*[,;/][ \t]*(?:2[5-9]|3\d|4[0-5])\.\d{3,8})(?![\d.])")
RE_VKN_YAPI = re.compile(r"(?<![a-z])(?:vkn|vergi[_ ]*(?:kimlik[_ ]*)?(?:no|numarasi))['\u2019]?[a-z]{0,3}[\"']?"
                         r"(?:[ \t]+(?:bilgisi|kaydi|degeri|numarasi|no|nosu))?[ \t]*(?:[:=][ \t]*)?[\"']?"
                         r"(\d{10})(?!\d)")
# Bitişik boşluk kümeleri uzun boşluk dizisinde katlanarak yavaşlıyordu (22.12.2026): her küme sabit bir parçayla denenir
RE_SGK = re.compile(r"(?<![a-z])sgk(?:[ \t]*sicil)?(?:[ \t]*(?:no|numarasi))?['\u2019]?[a-z]{0,3}[ \t]*(?:[:.=][ \t]*)?(\d{13})(?!\d)")
RE_PASAPORT_ETIKET = re.compile(r"(?<![a-z])(?:pasaport|passport)[a-z]{0,6}[ \t]*(?:no|numarasi)?[a-z]{0,4}[ \t]*(?:[:=][ \t]*)?"
                                r"([a-z]{1,2}[ \t]?\d{6,8}|\d{2}[ \t]\d{7})(?![a-z0-9])")
# Türkiye dışı telefon: uluslararası önekli, gruplu yazım ("+995 555 14 22 08"); +90 ayrı örüntüdedir (24.11.2026)
RE_YABANCI_TEL = re.compile(r"(?<![\w+])\+(?!90)[1-9]\d{0,2}[ \t.-]?\(?\d{1,4}\)?(?:[ \t.-]\d{2,4}){2,4}(?![\w]|[ \t.,/-]\d)"
                            r"(?![ \t]*(?:TL|₺|\$|€|USD|EUR|[Ee]uro|[Dd]olar|[Ll]ira))")
# Telefon etiketinin yanındaki uluslararası numara gruplamasına bakılmadan sayılır: "Tel: +4915112345678", "Cep: 0044 …"
RE_YABANCI_TEL_ETIKET = re.compile(r"(?<![a-z])(?:tel|telefon|gsm|cep|mobil|mobile|phone|irtibat|whatsapp|faks|fax)[a-z]{0,3}"
                                   r"(?:[ \t]{1,5}(?:no|numarasi|nosu|tel|telefonu))?[\s:.|]{1,8}"
                                   r"((?:\+|00)(?!90)[1-9](?:[ \t.\-/()]{0,3}\d){7,14})(?!\d)")
RE_SICIL_YALIN = re.compile(r"(?<!ticaret )(?<!sanayi )(?<!esnaf )(?<!gemi )(?<!tapu )(?<![a-z])sicil(?:[ \t]{0,40}[:=])?[ \t]{1,40}(\d{4,8})(?![\d.,/-]*\d)")
# İki nokta olmadan yazılan şifre: değer hem harf hem rakam taşır ("yeni şifresi Ab12cd34"); standart adları değer değildir
RE_SIFRE_YALIN = re.compile(r"(?<![a-z])(?:sifre|parola|password)(?:si|m|n|niz|miz)?[a-z]{0,2}[ \t]+(?!(?:aes|sha|md5|rsa|iso|wpa|ts)\W?\d)"
                            r"(?=[^\s\"',;]{0,40}[a-z])(?=[^\s\"',;]{0,40}\d)([^\s\"',;]{6,64})")
RE_DOGDU = re.compile(r"(?<![0-9])(\d{1,2}[./-]\d{1,2}[./-]\d{4}|\d{1,2}[ \t]+(?:ocak|subat|mart|nisan|mayis|haziran|temmuz"
                      r"|agustos|eylul|ekim|kasim|aralik)[ \t]+\d{4})(?:['\u2019][a-z]{1,4})?(?:[ \t]+tarihinde)?"
                      r"(?:[ \t]+[a-z]+['\u2019]?(?:da|de|ta|te))?[ \t]+dog(?:du|mus)")
RE_DOGUM_ALANI = re.compile(r"(?<![a-z])(?:dogum(?:[_ \t]*tarihi[a-z]{0,3})?|dob|birth[_ ]?date|date[_ ]of[_ ]birth)(?:[ \t]+(?:alani(?:na|nda)|olarak|kismina))?[\"']?[ \t]*(?:[:=][ \t]*)?[\"']?(" + _TARIH4 + r")(?!\d)")
# "ip" sözcüğünün yanındaki dört grup: bütçe koduna benzeyen adres de ("10.20.30.41") IP sayılır
RE_IP_ETIKET = re.compile(r"(?<![a-z])(?:ip|sunucu|modem|server|vpn)['\u2019]?[a-z]{0,4}[ \t]*(?:adresi?[a-z]{0,3}[ \t]*)?(?:[:=][ \t]*)?"
                          r"(\d{1,3}(?:\.\d{1,3}){3})(?![\d]|\.\d)")
RE_PLAKA_BITISIK = re.compile(r"(?<![\w-])(?<!\d[.,])(0[1-9]|[1-7]\d|8[01])([A-PR-VYZ]{1,3})(\d{2,5})(?![\w-]|[.,]\d)")


def _ek_bulgular(metin: str, kat: str) -> list:
    """16. tur örüntüleri: şifre, erişim anahtarı, kart güvenlik kodu, sabit hat, konum, yapılandırılmış alan değerleri."""
    b = [(m.start(), m.end(), "ANAHTAR", m.group(0)) for m in RE_ANAHTAR.finditer(metin)]
    for rx in (RE_ANAHTAR_ETIKET, RE_ANAHTAR_URL):
        b += [(m.start(1), m.end(1), "ANAHTAR", m.group(1)) for m in rx.finditer(metin)]
    b += [(m.start(), m.end(), "TELEFON", m.group(0)) for m in RE_YABANCI_TEL.finditer(metin)
          if 9 <= sum(c.isdigit() for c in m.group(0)) <= 15]
    b += [(m.start(1), m.end(1), "TELEFON", metin[m.start(1):m.end(1)]) for m in RE_YABANCI_TEL_ETIKET.finditer(kat)]
    b += [(m.start(1), m.end(1), "SİCİL", m.group(1)) for m in RE_SICIL_YALIN.finditer(kat)
          if not re.fullmatch(r"(?:19|20)\d{2}", m.group(1))]
    for rx, tur in ((RE_SIFRE, "ŞİFRE"), (RE_SIFRE_YALIN, "ŞİFRE"), (RE_CVV, "CVV"), (RE_SKT, "SKT"), (RE_GSM_ARDI, "GSM"), (RE_GSM_PARANTEZ, "GSM"), (RE_SGK, "SİCİL"),
                    (RE_PASAPORT_ETIKET, "KİMLİK"), (RE_DOGDU, "DOĞUM"), (RE_DOGUM_ALANI, "DOĞUM")):
        if rx is RE_DOGDU and "dogdu" not in kat and "dogmus" not in kat:
            continue
        for m in rx.finditer(kat):
            # son kullanma tarihi ürünlerde de yazılır (ilaç, gıda): yalnız kart bağlamında silinir
            if tur == "SKT" and not re.search(r"(?<![a-z])(?:kart|card|cvv|cvc|visa|troy|amex|master)|\d{4}[ \t-]?\d{4}[ \t-]?\d{4}",
                                              kat[max(0, m.start() - 120):m.end() + 60]):
                continue
            if tur == "CVV" and "guvenlik" in m.group(0) and not re.search(
                    r"(?<![a-z])(?:kart|card|visa|troy|amex|master)", kat[max(0, m.start() - 120):m.end() + 60]):
                continue
            d = metin[m.start(1):m.end(1)]
            son = m.end(1)
            if tur == "ŞİFRE":
                d = d.rstrip(".)]}")
                son = m.start(1) + len(d)
                if d.startswith(("[", "<", "{", "http")) or not re.search(r"\d|[!#$%&*@^+]", d):
                    continue
            b.append((m.start(1), son, tur, d))
    b += [(m.start(), m.end(), "TELEFON", m.group(0)) for m in RE_SABIT_TEL.finditer(metin)
          if not RE_KAYIT_NO_ONU.search(kat[max(0, m.start() - 30):m.start()])]
    b += [(m.start(1), m.end(1), "KONUM", m.group(1)) for m in RE_KONUM.finditer(metin)
          if re.search(r"(?<![a-z])(?:konumu|evimin|evinin|ikamet|anlik konum|kurye)", kat[max(0, m.start() - 60):m.end() + 40])]
    # "VKN bilgisi / kaydı / değeri" gevşek etikettir: denetim hanesi yine aranır (22.12.2026)
    b += [(m.start(1), m.end(1), "VKN", m.group(1)) for m in RE_VKN_YAPI.finditer(kat)
          if vkn_gecerli(m.group(1)) or not re.search(r"bilgisi|kaydi|degeri", m.group(0))]
    b += [(m.start(1), m.end(1), "IP", m.group(1)) for m in RE_IP_ETIKET.finditer(kat)
          if all(int(g) < 256 and (g == "0" or g[0] != "0") for g in m.group(1).split("."))]
    b += [(m.start(), m.end(), "PLAKA", m.group(0)) for m in RE_PLAKA_BITISIK.finditer(metin) if plaka_serbest_mi(m)
          and re.search(r"plaka|arac|tasit|otomobil|kamyon|minibus|otobus|surucu|sofor",
                        kat[max(0, m.start() - 60):m.end() + 40])]
    return b


_CERCEVE_ONEK = re.compile(r"(?<!\S)[\[|](?=[A-Za-zÇĞİÖŞÜçğıöşü][^\s\]]*(?:\s|$))")
_CERCEVE_AD = re.compile(r"(?<!\S)[İIl1|]([A-ZÇĞÖŞÜ][a-zçğıöşü]{2,})")


def ocr_cerceve_temizle(metin: str) -> str:
    """Taranmış tablodaki hücre çizgisi OCR'da sözcüğün başına "[", "|" ya da "İ" olarak yapışır ("İHüseyin KILIÇ",
    "[Ads Soyadı"); ad listede tanınmaz ve maskeden kaçar (27.11.2026 zor evrak denemesi). Yalnız OCR metninde: kapanmayan
    köşeli ayraç ve dik çizgi düşer; büyük harfli ada yapışan İ/I/l/1 kalıntısı, kalan sözcük bilinen bir ad ise düşer."""
    if not metin:
        return metin
    metin = _CERCEVE_ONEK.sub("", metin)
    sik, nadir, _ = _ad_listeleri()
    return _CERCEVE_AD.sub(lambda m: m.group(1) if katla(m.group(1)) in sik or katla(m.group(1)) in nadir
                           else m.group(0), metin)


def bulgular(metin: str, ocr: bool = False) -> list:
    """[(başlangıç, bitiş, tür, değer)] — silinecek değerler. ocr=True: algoritması tutmayan 11 hane, bozuk IBAN da."""
    b = []
    kat = katla_esit(metin)                                  # aynı uzunluk: konumlar asıl metne denk gelir
    for rx in (RE_IBAN, RE_IBAN_OCR) if ocr else (RE_IBAN,):
        for m in rx.finditer(metin):
            temiz = re.sub(r"\s", "", m.group(0)).upper().replace("O", "0")
            if temiz[4:9] != "00001":                        # TCMB: kamu kurumu hesabı, kişisel değil
                b.append((m.start(), m.end(), "IBAN", temiz))
    for m in RE_IBAN_SERBEST.finditer(metin):
        temiz = re.sub(r"\s", "", m.group(0)).upper()
        if iban_gecerli(temiz) and temiz[4:9] != "00001" and not any(x[0] <= m.start() < x[1] for x in b):
            b.append((m.start(), m.end(), "IBAN", temiz))
    bozuk = [(m.start(), m.end(), False) for m in RE_IBAN_OCR_GENIS.finditer(metin)] if ocr else []
    bozuk += [(m.start(1), m.end(1), True) for m in RE_IBAN_ETIKETLI.finditer(metin)]
    for bas, son, etiketli in bozuk:
        parca = metin[bas:son].rstrip(" \t.,;:|-/")
        son = bas + len(parca)
        temiz = _iban_ocr_aday(parca, etiketli)
        if temiz and temiz[4:9] != "00001" and not any(x[0] < son and bas < x[1] for x in b if x[2] == "IBAN"):
            b.append((bas, son, "IBAN", temiz))
    for m in RE_TC.finditer(metin):
        if ocr or tc_gecerli(m.group(0)):
            b.append((m.start(), m.end(), "TC", m.group(0)))
    for m in RE_TC_AYRIK.finditer(metin):
        sade = re.sub(r"\D", "", m.group(0))
        if sade != m.group(0) and tc_gecerli(sade):
            b.append((m.start(), m.end(), "TC", sade))
    for m in RE_TC_NOKTALI.finditer(metin):
        sade = re.sub(r"\D", "", m.group(0))
        if tc_gecerli(sade):
            b.append((m.start(), m.end(), "TC", sade))
    for m in RE_IBAN_YABANCI.finditer(metin):
        sade = re.sub(r"\s", "", m.group(0)).upper()
        if 15 <= len(sade) <= 34 and int("".join(str(int(c, 36)) for c in sade[4:] + sade[:4])) % 97 == 1:
            b.append((m.start(), m.end(), "IBAN", sade))
    # etiketli 11 hane doğrulama hanesi tutmasa da silinir (yazım hatalı gerçek numara olabilir); binlik ayraçlı yazım
    # ("12.345.678.901") Excel'den kopyalanan numaradır, hane denetimiyle tutardan ayrılır (12.11.2026 bağımsız denetim)
    b += [(m.start(1), m.end(1), "TC", m.group(1)) for m in RE_TC_ETIKETLI.finditer(kat)]
    for m in RE_TC_ETIKETLI_AYRIK.finditer(kat):
        gruplar = re.findall(r"\d+", m.group(1))
        if len(gruplar) > 1 and (len(gruplar[-1]) > 1 or len(gruplar) == 11):
            b.append((m.start(1), m.end(1), "TC", "".join(gruplar)))
    for m in RE_TC_ETIKETLI_SATIR.finditer(kat):   # etiketli, satır sonuyla bölünmüş: hane denetimi tutmalı
        sade = re.sub(r"\D", "", m.group(1))
        if "\n" in m.group(1) and tc_gecerli(sade):
            b.append((m.start(1), m.end(1), "TC", sade))
    for m in RE_TC_HARFLI.finditer(metin):                        # tek harfle bölünmüş 11 hane ("6260181596a4")
        sade = re.sub(r"\D", "", m.group(1))
        if len(sade) == 11 and len(m.group(1)) == 12 and tc_gecerli(sade):
            b.append((m.start(1), m.end(1), "TC", sade))
    b += [(a, z, "TC", sade) for a, z, sade in _binlik_tc_araliklari(kat)]
    if ocr:
        # OCR numaranın başını harfe çevirebilir; TC örüntüsü tutmaz (04.11.2026 görev emri vakası): etiket yanındaki değer silinir
        for m in RE_TC_OCR_ETIKET.finditer(kat):
            if sum(c.isdigit() for c in m.group(1)) >= 5:
                son = m.start(1) + len(m.group(1).rstrip(" \t),;:.]"))   # kapanan parantez metnindir
                b.append((m.start(1), son, "TC", metin[m.start(1):son]))
    if ocr:
        for m in RE_GSM_OCR_ETIKET.finditer(kat):
            if sum(c.isdigit() for c in m.group(1)) >= 7:
                b.append((m.start(1), m.end(1), "GSM", metin[m.start(1):m.end(1)].strip()))
    b += [(m.start(), m.end(), "GSM", m.group(0)) for m in RE_GSM.finditer(metin)]
    b += [(m.start(), m.end(), "GSM", m.group(0)) for m in RE_GSM_SERBEST.finditer(metin)]
    b += [(m.start(1), m.end(1), "GSM", m.group(1)) for m in RE_GSM_ETIKETLI.finditer(metin)]
    b += [(m.start(1), m.end(1), "TELEFON", m.group(1)) for m in RE_SABIT_TEL_ETIKETLI.finditer(kat)]
    b += [(m.start(), m.end(), "TELEFON", m.group(0)) for m in RE_SABIT_TEL_90.finditer(metin)]
    b += [(m.start(), m.end(), "TELEFON", m.group(0)) for m in RE_SABIT_TEL_PAR.finditer(metin)]
    b += [(m.start(1), m.end(1), "DOĞUM", metin[m.start(1):m.end(1)]) for m in RE_DOGUM_YIL.finditer(kat)]
    b += [(m.start(), m.end(), "ADRES", metin[m.start():m.end()]) for m in RE_ADRES_KAT.finditer(kat)]
    for m in RE_EPOSTA.finditer(metin):
        kadi, _, alan = m.group(0).partition("@")
        alan_k = alan.lower()
        if not any(alan_k == a or alan_k.endswith("." + a) for a in kurum_alanlari()) and not ("." not in kadi and katla(kadi) in ROL_ADRESLERI and KAMU_ALANI.search(alan_k)):
            b.append((m.start(), m.end(), "E-POSTA", m.group(0)))
    b += [(m.start(), m.end(), "E-POSTA", m.group(0)) for m in RE_EPOSTA_GIZLI.finditer(metin)]
    if ocr:
        for m in RE_EPOSTA_OCR_ETIKET.finditer(metin):
            d = m.group(1).lower()
            if re.search(r"[a-zçğıöşü]{3}", d) and "gov" not in d and not any(a in d for a in kurum_alanlari()):
                b.append((m.start(1), m.end(1), "E-POSTA", m.group(1)))
        b += [(m.start(), m.end(), "E-POSTA", m.group(0)) for m in RE_EPOSTA_OCR_SERVIS.finditer(metin)]
    b += [(s, e, "KART", metin[s:e]) for s, e in kart_araliklari(metin)]
    b += [(m.start(1), m.end(1), "DOĞUM", metin[m.start(1):m.end(1)]) for m in RE_DOGUMLU.finditer(kat)]
    b += [(m.start(g), m.end(g), "AİLE", m.group(g)) for m in RE_ANNE_BABA.finditer(metin) if _anne_baba_adli(m)
          for g in (1, 2)]
    b += [(m.start(g), m.end(g), "SİCİL", m.group(g)) for m in RE_UYAP_SICIL.finditer(kat) for g in (1, 2) if m.group(g)]
    # dolaylı tanımlayıcılar (12.11.2026 4. tur)
    b += [(m.start(), m.end(), "CİHAZ", m.group(0)) for m in RE_IMEI.finditer(metin) if imei_gecerli(m.group(0))]
    b += [(m.start(1), m.end(1), "CİHAZ", m.group(1)) for m in RE_IMEI_ETIKET.finditer(kat)]
    b += [(m.start(1), m.end(1), "ARAÇ", m.group(1)) for m in RE_VIN.finditer(metin)
          if sum(c.isalpha() for c in m.group(1)) >= 3]
    # madde numarası ("… sunulur. 34.3.12.15. (Ek madde …)"): cümle başında duran ve noktayla biten dizi adres değildir
    b += [(m.start(1), m.end(1), "IP", m.group(1)) for m in RE_IP.finditer(metin) if ip_mi(m.group(1))
          and not (metin[m.end(1):m.end(1) + 1] == "." and re.search(r"(?:^|[.;:)\n])[ \t]*$",
                                                                    metin[max(0, m.start(1) - 4):m.start(1)]))]
    b += [(m.start(1), m.end(1), "CİHAZ", m.group(1)) for m in RE_MAC.finditer(metin)]
    b += [(m.start(1), m.end(1), "CİHAZ", m.group(1)) for m in RE_MAC_NOKTALI.finditer(metin)
          if re.search(r"[A-Fa-f]", m.group(1)) or re.search(r"mac|cihaz|adaptor|ethernet|wi-?fi",
                                                              kat[max(0, m.start() - 60):m.end() + 20])]
    for m in RE_IPV6.finditer(metin):
        try:
            import ipaddress
            ipaddress.IPv6Address(m.group(1))
        except ValueError:
            continue
        gruplar = re.findall(r"[0-9A-Fa-f]{1,4}", m.group(1))
        if (len(gruplar) >= 4 and re.search(r"[A-Fa-f]|::", m.group(1))) or (
                "::" in m.group(1) and any(len(g) >= 3 for g in gruplar) and re.search(r"[A-Fa-f]", m.group(1))):
            b.append((m.start(1), m.end(1), "IP", m.group(1)))
    # tireli yazım dosya ve karar numarasıyla karışır ("06-TR-2026 sayılı"): yalnız araç bağlamında plakadır
    b += [(m.start(), m.end(), "PLAKA", m.group(0)) for m in RE_PLAKA_TIRE.finditer(metin) if plaka_serbest_mi(m)
          and re.search(r"plaka|arac|tasit|otomobil|kamyon|minibus|otobus|surucu|sofor",
                        kat[max(0, m.start() - 60):m.end() + 40])]
    b += [(m.start(1), m.end(1), "KİMLİK", m.group(1)) for m in RE_PASAPORT.finditer(metin)
          if re.search(r"pasaport|passport", kat[max(0, m.start() - 80):m.end() + 80])]
    b += [(m.start(), m.end(), "HESAP", m.group(0)) for m in RE_PROFIL.finditer(metin)]
    b += [(m.start(), m.end(), "HESAP", m.group(0)) for m in RE_SOSYAL.finditer(metin)]
    b += [(m.start(), m.end(), "PLAKA", m.group(0)) for m in RE_PLAKA_SERBEST.finditer(metin) if plaka_serbest_mi(m)]
    b += [(s, e, "ADRES", metin[s:e]) for m in RE_ADRES_BLOK.finditer(kat) for s, e in [_adres_son(metin, m)]]
    # açık etiketli on hane sağlama tutmasa da silinir (yanlış yazılmış ya da eksik okunmuş numara; 22.12.2026)
    b += [(m.start(1), m.end(1), "VKN", m.group(1)) for m in RE_VKN.finditer(kat)]
    b += [(m.start(1), m.end(1), "VKN", m.group(1)) for m in RE_VKN_EK.finditer(kat)
          if m.group(0).startswith(("vkn", "vergi k", "vergi n")) or vkn_gecerli(m.group(1))]
    for (tur, rx), (_, _, desen) in zip(_ETIKET_RX, ETIKETLI_ALANLAR):
        for m in rx.finditer(kat):
            deger = metin[m.start(1):m.end(1)]
            # boş form alanı ("Adresi : ……") değer değildir; sözcük değerli etiket ("doğum yeri", "anne adı") büyük harfle
            # başlamalı: "doğum yeri ve tarihini belirten" cümlesi değer sanılmasın (01.11.2026, Resmî Gazete metni)
            if not _DOLU.search(deger) or (desen == _KELIMELER and not deger.lstrip()[:1].isupper()):
                continue
            if tur == "ADRES" and desen == _SATIR:
                if re.match(r"[ \t]*[_.…]{4,}", deger):                # boş şablon alanı
                    continue
                son = adres_bitis(metin, m.start(1), m.end(1))
                maskeli = re.match(r"[ \t]*(?:▪|\[ADRES(?: silindi|#\d{1,6})\])(.*)", metin[m.start(1):son], re.S)
                if maskeli and not _ADRES_ISARET.search(katla_esit(maskeli.group(1))):
                    continue
                b.append((m.start(1), son, tur, metin[m.start(1):son].strip()))
                continue
            b.append((m.start(1), m.end(1), tur, deger.strip()))
    b += [(s, e, "ADRES", metin[s:e]) for m in RE_ADRES.finditer(kat) if not isletme_adresi(kat, m)
          for s, e in [_adres_son(metin, m)]]
    b += [(s, e, "ADRES", metin[s:e]) for m in RE_ADRES_MAH.finditer(kat) if not isletme_adresi(kat, m)
          for s, e in [_adres_son(metin, m)] if not _YAPIM_ISI.match(kat, m.start("kuyruk"))]
    b += [(s, e, "ADRES", metin[s:e]) for s, e in genis_adres_araliklari(metin, kat)]
    b += [(m.start(1), m.end(1), "PLAKA", metin[m.start(1):m.end(1)]) for m in RE_PLAKA_SONRA.finditer(kat)
          if all(c.isupper() for c in metin[m.start(1):m.end(1)] if c.isalpha())]
    for m in RE_KIMLIK_NO.finditer(kat):
        g = 1 if m.group(1) else 2
        if not tc_gecerli(m.group(g)):                       # geçerli TC yukarıda numaralı etiketle maskelendi
            b.append((m.start(g), m.end(g), "KİMLİK", m.group(g)))
    b += _ek_bulgular(metin, kat)
    b.sort(key=lambda x: (x[0], -x[1]))
    tek, son = [], -1
    for x in b:                                              # iç içe eşleşmede en geniş olan kalır
        if x[0] >= son:
            tek.append(x)
            son = x[1]
        elif x[1] > son:     # kısmen kesişen: ikincinin artan bölümü açık kalmasın ("@0532 111 22 33", 26.11.2026)
            a, _, tur, _ = tek[-1]
            tek[-1] = (a, x[1], tur, metin[a:x[1]])
            son = x[1]
    return tek


# ================================================================== 2) KİŞİ ADI (SARI belgede ve istenince her belgede)
# Gerekmedikçe kişi adı maskelenir (SARI belge). Sezgi: kurum personeli listesi + yaygın adlar +
# "Ad SOYAD" kalıbı. Kesin değildir; bu yüzden ad taşıyan özlük, bordro, izin belgelerinde varsayılan açıktır.
YAYGIN_ADLAR = set("""
nur ahmet mehmet mustafa ali umut huseyin hasan ibrahim ismail osman yusuf murat omer ramazan halil suleyman abdullah
mahmut recep salih fatih kadir emre hakan adem kemal yasar bayram serkan orhan erkan burak yilmaz cengiz zekeriya
melih metin sinan volkan tolga gokhan ozan onur tuncay levent serdar erdal ercan selami mevlana talha enes yunus
furkan cem can taner sedat sezgin ilhan ferhat kenan nihat necati abdurrahman abdulkadir muhammed muhammet emin
harun tayfun turgay vedat zafer nurettin hayrettin sefa safa eyup sait said ilyas hamza idris bekir sabri sukru
nevzat refik fatma ayse emine hatice zeynep elif meryem sultan hulya esra merve busra seda sibel songul sevgi
gulsen gul gulay nurcan nuray filiz derya aysel aynur hacer havva leyla melek ozlem pinar serap tuba tugba
yasemin zehra kubra rabia sumeyye betul hilal ebru gamze dilek nermin nazli neslihan
veli yakup ismet celal cemal cemil cihan deniz dogan engin erol ersin eren ertugrul fikret gurkan halit haydar ihsan
irfan kamil kerem koray lutfi mesut muhsin nail nuri rahmi ridvan ruhi sadik sahin saban selcuk semih sener serhat
sevket seyit suat tamer tarik tekin ugur umit yavuz yasin yildirim zeki ziya adnan aziz bahattin bilal bulent cahit
cuneyt davut dursun ekrem erdem erhan erkut ferit galip gokmen gultekin hakki hamdi hidayet huseyin ilker kaan kazim
mahir mazhar mikail muammer muzaffer naci necmettin nihat oktay okan ozgur rasim remzi resul rustem samet sedat
sezer sinan tahsin tolunay turan ufuk vahit yalcin yucel zulfu baris yigit
arzu asli aysegul ayten bahar belgin berna beyza canan cansu ceren cigdem damla didem duygu ece eda elvan esin
fadime feride figen fikriye funda gizem gonul gokce gulbahar gulcan guler gulsum hale handan hanife hayriye ilknur
ipek irem kadriye kezban lale latife mehtap melike melis meltem mine mukadder munevver nalan nazan nebahat nefise
nesrin nevin nigar nilgun nilufer nuran nurgul nurten oya perihan rahime reyhan rukiye sabiha sacide safiye saliha
sebahat selda selma semra senem sevda sevil sevim seyhan sirin suna sukran sule tulay turkan ulku umran vildan
yeliz yildiz zeliha zubeyde zumrut
""".split())
# Yer ve kurum sözcükleri: kişi adı sanılmaz ("Eskişehir VALİLİĞİ", "Proje ADI", "Ağrı DAĞI"). İller + belge
# dili. Ad ya da soyad da olan 17 il (Aydın, Sakarya, Tokat, Konya…) bilerek yok: listede olsa "Aydın YILMAZ" kaçar.
YER_KURUM = {katla(x) for x in """Adana Afyonkarahisar Afyon Ağrı Aksaray Amasya Ankara Antalya Ardahan Artvin
Balıkesir Bartın Bilecik Bingöl Bitlis Bolu Burdur Çanakkale Çankırı Diyarbakır
Edirne Elazığ Erzincan Erzurum Eskişehir Gaziantep Giresun Gümüşhane Hakkâri Hakkari Iğdır Isparta İstanbul
Kahramanmaraş Karabük Kars Kastamonu Kayseri Kırıkkale Kırklareli Kırşehir Kilis Kocaeli Kütahya Malatya
Manisa Mardin Muğla Muş Nevşehir Niğde Osmaniye Rize Samsun Siirt Sinop Sivas Şanlıurfa Urfa Şırnak
Tekirdağ Trabzon Tunceli Uşak Van Yalova Zonguldak Türkiye Türk Valilik Valiliği Belediye Belediyesi Kaymakamlık Kaymakamlığı Başkanlık
Başkanlığı Başkan Koordinatörlük Koordinatörlüğü Koordinatörü Müdürlük Müdürlüğü Müdürü Bakanlık Bakanlığı Bakan İdare
İdaresi Kurum Kurumu Kurulu Komisyon Komisyonu Birim Birimi Proje Projesi Projeleri Program Programı Sulama Sulaması
Hayvancılık Tarım Kalkınma Bölge Bölgesi Üniversite Üniversitesi Hastane Hastanesi Okul Okulu Mahalle Mahallesi Köy Köyü
İlçe İlçesi İl İli Cadde Caddesi Sokak Sokağı Bulvar Bulvarı Göl Gölü Dağ Dağı Ova Ovası Nehir Nehri Baraj Barajı
Gölet Göleti Merkez Merkezi Toplam Tutar Tutarı Birim Fiyat Fiyatı Tarih Tarihi İmza İmzası Adı Soyadı Unvan Unvanı
Konu Konusu Sayı Sayısı Ek Ekler Eki Rapor Raporu Form Formu Liste Listesi Belge Belgesi Tutanak Tutanağı Karar Kararı
Ocak Şubat Mart Nisan Mayıs Haziran Temmuz Ağustos Eylül Ekim Kasım Aralık Pazartesi Salı Çarşamba Perşembe Cuma
Cumartesi Pazar Sayın Saygılarımla Arz Rica""".split()}
# 81 il adı (ad ya da soyad olanlar dâhil): yalnız "Soyad, Ad" sırasında engel olarak kullanılır; "Konya, Karaman",
# "Adıyaman, Adnan Menderes" il ve kurum listesidir (22.11.2026, Faz 3 mevzuat ölçümü)
IL_ADLARI = {katla(x) for x in """Adana Adıyaman Afyonkarahisar Ağrı Aksaray Amasya Ankara Antalya Ardahan Artvin Aydın
Balıkesir Bartın Batman Bayburt Bilecik Bingöl Bitlis Bolu Burdur Bursa Çanakkale Çankırı Çorum Denizli Diyarbakır Düzce
Edirne Elazığ Erzincan Erzurum Eskişehir Gaziantep Giresun Gümüşhane Hakkâri Hakkari Hatay Iğdır Isparta İstanbul İzmir
Kahramanmaraş Karabük Karaman Kars Kastamonu Kayseri Kırıkkale Kırklareli Kırşehir Kilis Kocaeli Konya Kütahya Malatya
Manisa Mardin Mersin Muğla Muş Nevşehir Niğde Ordu Osmaniye Rize Sakarya Samsun Siirt Sinop Sivas Şanlıurfa Şırnak
Tekirdağ Tokat Trabzon Tunceli Uşak Van Yalova Yozgat Zonguldak""".split()}
# Numarasız köy adresi: "Karaağıl Köyü Muhtarlık binası yanı Seyitgazi Eskişehir"
RE_ADRES_KOY = re.compile(r"(?<![a-z0-9])[a-z]+[ \t]+(?:koyu|mezrasi),?[ \t]+(?:[a-z]+,?[ \t]+){0,3}?(?:mahalle(?:si)?|mezrasi|mevkii|karsisi|yani"
                          r"|ustu|alti|arkasi|koyu),?[ \t]+(?:[a-z]+,?[ \t]+){0,3}?(?:[a-z]+/)?(?P<il>" + "|".join(sorted(IL_ADLARI)) + r")(?![a-z])")
# Kullanıcının elle ekleyeceği, her belgede daima maskelenecek terimler (satır başına bir terim; # ile başlayan yorum).
# Uygulama veri klasöründe durur, temiz belge klasörüne girmez.
OZEL_TERIMLER = AYAR_KLASORU / "ozel-terimler.txt"


class AyarHatasi(Exception):
    """Ayar ya da özel terim dosyası var ama okunamıyor: belge işlenmez (fail-closed)."""


def _ayar_metni(veri: bytes) -> str:
    """BOM'lu UTF-8/16, UTF-8, olmazsa Windows Türkçe (cp1254): Not Defteri'nde ANSI kaydedilen liste de okunur."""
    for bom, kod in ((b"\xef\xbb\xbf", "utf-8-sig"), (b"\xff\xfe", "utf-16"), (b"\xfe\xff", "utf-16")):
        if veri.startswith(bom):
            return veri.decode(kod, errors="replace")
    try:
        return veri.decode("utf-8")
    except UnicodeDecodeError:
        return veri.decode("cp1254", errors="replace")


def ozel_terimler() -> list:
    """Özel terim listesi. Dosya yoksa boş liste; var ama okunamıyorsa (klasör, erişim yok) AyarHatasi: kullanıcının
    maskelenmesini istediği terimler sessizce düşmesin (22.11.2026 bağımsız denetim: okuma hatası boş liste sayılıyor,
    ANSI kaydedilen dosya UnicodeDecodeError ile programı düşürüyordu)."""
    if not OZEL_TERIMLER.exists():
        return []
    try:
        satirlar = _ayar_metni(OZEL_TERIMLER.read_bytes()).splitlines()
    except OSError as e:
        raise AyarHatasi(f"özel terim dosyası okunamadı ({e.__class__.__name__}): {OZEL_TERIMLER}") from None
    return [s.strip() for s in satirlar if s.strip() and not s.lstrip().startswith("#")]


def ayar_sorunu() -> str | None:
    """Ayar dosyası var ama okunamıyor ya da JSON değilse sebep; yoksa None. Bozuk ayar sessizce boş sayılırsa kurum
    e-posta alanı, temiz klasör gibi ayarlar varsayılana döner ve kullanıcı bunu bilmez. Eksik ad listesi de bildirilir."""
    if sorun := liste_sorunu():
        return sorun
    if not AYAR_DOSYASI.exists():
        return None
    try:
        d = json.loads(_ayar_metni(AYAR_DOSYASI.read_bytes()))
    except OSError as e:
        return f"ayar dosyası okunamadı ({e.__class__.__name__}): {AYAR_DOSYASI}"
    except ValueError:
        return f"ayar dosyası bozuk (JSON değil): {AYAR_DOSYASI}"
    if not isinstance(d, dict):
        return f"ayar dosyası beklenen biçimde değil: {AYAR_DOSYASI}"
    if not isinstance(d.get("kurum_eposta_alanlari"), (list, str, type(None))):
        return f"ayar dosyasında \"kurum_eposta_alanlari\" liste olmalı: {AYAR_DOSYASI}"
    return None


def ayar_yaz(degisen: dict) -> None:
    """Ayar ekranının kaydettiği alanlar (boş değer alanı kaldırır, ekranda olmayan alan korunur). Dosya önce yanına
    yazılır, sonra yerine konur: yarım dosya kalmaz. Bozuk ayar dosyasının üstüne yazılmaz (kullanıcı görmeden kaybolmasın)."""
    if sorun := ayar_sorunu():
        raise AyarHatasi(sorun)
    d = {**ayarlar(), **degisen}
    d = {k: v for k, v in d.items() if v not in (None, "", [])}
    AYAR_KLASORU.mkdir(parents=True, exist_ok=True)
    gecici = AYAR_DOSYASI.with_suffix(".yeni")
    try:
        gecici.write_text(json.dumps(d, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        os.replace(gecici, AYAR_DOSYASI)
    except OSError as e:
        raise AyarHatasi(f"ayar dosyası yazılamadı ({e.__class__.__name__}): {AYAR_DOSYASI}") from None
    for f in (ayarlar, _personel, _master, _kurum_kisileri, _unvan_sayilari):
        f.cache_clear()
    _MEVZUAT_ONB.clear()


# Dosya numarası (ayar, varsayılan kapalı): "2024/123 Esas", "Esas No: 2024/123", "2024/5 E., 2025/9 K.", "Soruşturma No:
# 2024/1234", "İcra Dairesinin 2023/456 sayılı dosyası". "2026/7 sayılı Genelge" dosya numarası değildir.
_DN = r"(?:19|20)\d{2}[ \t]{0,3}/[ \t]{0,3}\d{1,7}(?:-\d{1,4})?"
_DOSYA_ADI = (r"esas|karar|sorusturma|iddianame|degisik[ \t]*is|talimat|istinabe|icra|takip|dava|dosya|uzlastirma"
              r"|arabuluculuk|hazirlik|temyiz|istinaf|tereke")
_DOSYA_RX = (
    # boşluk sayısı sınırlıdır: ardışık sınırsız boşluk grupları uzun boşlukta dakikalar sürüyordu (26.11.2026)
    re.compile(r"(?<![a-z])(?:" + _DOSYA_ADI + r")[a-z]{0,4}(?:[ \t]{1,3}(?:" + _DOSYA_ADI + r")[a-z]{0,4})?"
               r"[ \t]{0,3}(?:n[ou]|numara[a-z]{0,3}|sayi[a-z]{0,3})?[ \t]{0,3}[.:：]{0,2}[ \t]{0,3}(" + _DN + r")(?!\d)"),
    re.compile(r"(?<!\d)(" + _DN + r")[ \t]{0,3}(?:(?:sayili|numarali|no'?lu)[ \t]{0,3})?(?:" + _DOSYA_ADI
               + r")[a-z]{0,4}(?![a-z])(?![ \t]{1,3}(?:sayili[ \t]{1,3}(?:cumhurbaskan|bakanlar kurulu)|donemi))"),
    re.compile(r"(?<!\d)(" + _DN + r")[ \t]{0,3}(?:e|k|d\.[ \t]{0,3}is|sor|tal)(?:\.|(?=[ \t]{0,3}(?:[,;)\n\d]|$)"
               r"|[ \t]{1,3}(?:sayili|numarali|ve|ile)))"),
    re.compile(r"(?<![a-z])(?:e|k|d\.[ \t]{0,3}is|sor)[ \t]{0,3}(?:[:：.]|n[ou][.:：]?)[ \t]{0,3}(" + _DN + r")(?!\d)"),
)


def dosya_no_araliklari(metin: str) -> list:
    kat = katla_esit(metin)
    return sorted({(m.start(1), m.end(1)) for rx in _DOSYA_RX for m in rx.finditer(kat)})


# Adın hemen önündeki (ya da ardından parantezdeki) rol sözcüğü etikete taşınır: [DAVACI#1], [TANIK#2]. Rol sözcüğü
# metinde zaten açık yazılıdır; etiket yeni bilgi eklemez. Genel anlamlı sözcük ("katılan", "alıcı") yalnız iki
# noktayla roldür.
_ROL_SOZ = {"DAVACI": "davaci", "DAVALI": "davali", "SANIK": "sanik", "MÜŞTEKİ": "musteki|sikayetci",
            "MAĞDUR": "magdure?", "ŞÜPHELİ": "supheli", "TANIK": "tanik|tanigi", "BİLİRKİŞİ": "bilirkisi",
            "AVUKAT": "avukat|avukati|av[.]", "HÂKİM": "hakim|hakimi", "SAVCI": "savci|savcisi", "KÂTİP": "katip|katibi",
            "ALACAKLI": "alacakli", "BORÇLU": "borclu", "MÜVEKKİL": "muvekkil(?:im|imiz|i)?", "KİRACI": "kiraci|kiracisi",
            "VASİ": "vasi|vasisi", "KEFİL": "kefil|kefili", "MİRASÇI": "mirasci|mirascisi", "MURİS": "muris"}
_ROL_IKI_NOKTA = {"KATILAN": "katilan|mudahil", "BAŞVURAN": "basvuran|basvurucu", "ALICI": "alici", "SATICI": "satici",
                  "VEKİL": "vekil|vekili|mudafi|mudafii"}
ROLLER = (*_ROL_SOZ, *_ROL_IKI_NOKTA)
_ROL_ARA = r"(?:(?:sayin|sn|av|avukat|dr|prof|doc|bay|bayan)\.?[ \t]+)*"
_ROL_SOL = [(ad, re.compile(r"(?<![a-z])(?:" + rx + r")(l[ae]r)?" + iki + r"[ \t]*" + _ROL_ARA + "$"))
            for sozluk, iki in ((_ROL_SOZ, r"[ \t]*[:：-]?"), (_ROL_IKI_NOKTA, r"(?:[ \t]*[:：])"))
            for ad, rx in sozluk.items()]
# "vekil" tek başına makam da olabilir ("başkan vekili"): önünde taraf sözcüğü ya da ardından "Av." ister
_ROL_VEKIL = re.compile(r"(?<![a-z])(?:davaci|davali|sanik|musteki|magdur|supheli|katilan|mudahil|alacakli|borclu"
                        r"|muvekkil)[a-z]{0,6}[ \t]+(?:vekil|mudafi)[a-z]{0,4}[ \t]*[:：]?[ \t]*" + _ROL_ARA + r"$"
                        r"|(?<![a-z])(?:vekil|mudafi)[a-z]{0,4}[ \t]*[:：]?[ \t]*(?:av\.|avukat)[ \t]*$")
_ROL_SAG = re.compile(r"[ \t]*\(([a-z]{4,12})\)")


def kisi_rolu(metin: str, b: int, e: int) -> tuple:
    """(rol adı ya da None, çoğul mu): metin[b:e] kişisinin yanındaki rol sözcüğü."""
    sol = katla_esit(metin[max(0, b - 60):b])
    if _ROL_VEKIL.search(sol):
        return "VEKİL", False
    for ad, rx in _ROL_SOL:
        m = rx.search(sol)
        if m:
            return ad, bool(m.group(1))
    m = _ROL_SAG.match(katla_esit(metin[e:e + 20]))
    if m:
        for ad, rx in (*_ROL_SOZ.items(), *_ROL_IKI_NOKTA.items()):
            if re.fullmatch(rx, m.group(1)):
                return ad, False
    return None, False


def ozel_terim_araliklari(metin: str, terimler=None) -> list:
    """Özel terimlerin metindeki yerleri (büyük/küçük harf ve Türkçe karakter farkına bakılmaz)."""
    kat = katla_esit(metin)
    ar = []
    for t in (ozel_terimler() if terimler is None else terimler):
        kt = katla(t)
        if len(kt) < 2:
            continue
        rx = re.compile(r"(?<![a-z0-9])" + re.sub(r"\\\s+|\\ ", r"\\s+", re.escape(kt)) + r"(?![a-z0-9])")
        ar += [(m.start(), m.end()) for m in rx.finditer(kat)]
    return ar
KISALTMALAR = {katla(x) for x in """TBMM SBB OVP KEP TÜİK SGK KDV MYS EKAP IKN ÖEB BY KHK CBK TİS İSG HBY
KYP SEGE HİTAP DETSİS KAGM STB EBYS BDDK SPK EPDK RTÜK YÖK ÖSYM GİB TCMB KGM DDY TRT RTÜK UYAP MERNİS MEBBİS HSYS TAKBİS POLNET ÇSGB TKDK BTK AYM HSK KİK DSİ MEB KTB DHMİ İŞKUR MGM TÜBİTAK KOSGEB HTOB VBY PDF XML KBS
TMY ABS VKN TC IBAN GSM PTT TSE AFAD TL OLUR EK RAPOR FORMU LİSTESİ YAZI TUTANAĞI BELGESİ MADDE SAYI KONU İLGİ
GİZLİ ÖZEL TOPLAM LTD ŞTİ AŞ A.Ş""".split()}
HITAP = {"bey", "hanim", "hoca", "hocam", "baskan", "baskanim", "mudur", "muduru"}
_SOZCUK = re.compile(r"[A-Za-zÇĞİÖŞÜçğıöşüÂÊÎÔÛâêîôû]+")


@lru_cache(maxsize=1)
def _personel() -> tuple:
    """Ayardaki personel listesinden [(ad soyad, unvan)], yalnız bellekte; liste yoksa ya da okunamazsa boş."""
    yol = _ayar_yolu("personel_listesi")
    if yol is None or not yol.is_file():
        return ()
    out = []
    try:
        if yol.suffix.lower() in (".xlsx", ".xlsm"):
            import openpyxl
            wb = openpyxl.load_workbook(yol, read_only=True, data_only=True)
            satirlar = wb.worksheets[0].iter_rows(values_only=True)
            h = [katla(str(x or "")).strip() for x in next(satirlar)]
            i = h.index("adi soyadi")
            # unvan: fiilî görev önce, yoksa kadro unvanı ya da "Unvan" sütunu
            ui = [h.index(u) for u in ("fiili gorev/unvan", "kadro unvani", "unvan", "unvani") if u in h]
            for r in satirlar:
                u = next((str(r[j]).strip() for j in ui if r[j] not in (None, "")), "")
                if r[i]:
                    out.append((str(r[i]).strip(), u))
            wb.close()
        else:
            for satir in yol.read_text(encoding="utf-8-sig").splitlines():
                p = [x.strip() for x in re.split(r"[;\t]", satir)]
                if p[0] and not p[0].startswith("#") and katla(p[0]) != "adi soyadi":
                    out.append((p[0], p[1] if len(p) > 1 else ""))
    except Exception:
        return ()
    return tuple(out)


VERI = Path(__file__).resolve().parent / "veri"
# Aynı zamanda sıradan sözcük olan soyadlar: ancak listede bir ad ile birlikte kişi sinyali sayılır ("Ayşe Yıldırım" evet,
# "Kuzey KAYA" tek başına hayır)
SOZCUK_SOYAD = frozenset("""kaya demir celik yildiz yildirim sahin dogan aslan arslan kara kurt aydin koc kocak tas
toprak bulut gunes yaman sari ak bas tek bal ates kus inan akin sen er tan ucar yigit erdem ozer uysal tekin cevik dag
kalkan kilic kaplan altin gumus tuncer kuzey guney dogu bati deniz ozan can umut bahar""".split())
# Kişi adı taşıyan yer ve kurum adları: ardından bu sözcük geliyorsa ad değil yer/kurumdur ("Kazım Karabekir Paşa
# Caddesi", "Mehmet Akif Ersoy Üniversitesi"); tarihî adlar da kişi sayılmaz
KURUM_SONEKI = frozenset("""pasa universitesi universite fakultesi enstitusu enstitu lisesi okulu ilkokulu ortaokulu
koleji anaokulu camii cami kopru koprusu parki stadyumu stadi salonu hastanesi havalimani havaalani limani
bulvari caddesi cad sokagi sokak sok mahallesi mah koyu ilcesi kasabasi meydani merkezi kutuphanesi vakfi dernegi
kislasi baraji tuneli yolu kitabevi yayinlari yayinevi yayin yayincilik matbaasi
ciftligi ciftlik tesisi tesisleri isletmesi kooperatifi fabrikasi atolyesi serasi mandirasi
divan divani divanda divana divaninda krallik kralligi
turbe turbesi kumbet kumbeti medrese medresesi hamami kervansarayi kervansaray cesmesi konagi kalesi zaviyesi
kulliyesi tekkesi mescidi kilisesi manastiri koyunde koyune koyunden koyumuzde mahallesinde mahallesine""".split())
# küçük harfli "Murat Paşa" yalnız kişiyi bekleyen etiket ya da hitaptan sonra soyaddır ("Enver Paşa" unvan kalır)
_PASA_KISI_ONU = re.compile(r"(?:sayin|sn\.|bay|bayan|basvuru[ \t]+sahibi|basvurucu|basvuran|dilekci|adi[ \t]+soyadi|ad[ \t]+soyad"
                            r"|isim|imza|ilgili[ \t]+kisi)[ \t]*[:：]?[ \t]*$")
_SOYAD_SONEKI = frozenset("kopru cami pasa".split())   # soyad da olabilen yalın kurum sonekleri
_YALIN_CINS = frozenset("universite enstitu ciftlik yayin turbe kumbet medrese kervansaray divan krallik".split())
# "Yüce Divan", "Haşimi Krallığı" (17.11.2026). Türbe, kümbet, han ve köy çekimi (22.11.2026, Faz 3): "Emir Saltuk
# Kümbeti", "Abdurrahman Gazi Türbesi", "Hacı Bekir Hanı", "Mahmut Gazi köyünde" kişi sanılıyordu.
# Ad ile yer soneki arasında durabilen unvan: "Kadir Bey Mahallesi", "Lala Paşa Hanı"
_YER_UNVANI = frozenset("bey hanim pasa gazi efendi aga hoca sultan hatun dede baba seyh sah".split())
TARIHI_ADLAR = ("mustafa kemal", "ataturk", "yunus emre", "mehmet akif", "fatih sultan", "kazim karabekir",
                "alparslan", "mevlana celaleddin", "haci bektas", "nene hatun", "ahmed-i hani", "ahmedi hani")
# Tarihî adın kendi tamamlayıcısı ("Mehmet Akif Ersoy", "Mustafa Kemal Paşa", "Fatih Sultan Mehmet"): bunlarla biten öbek
# tarihî kişi ya da onun adını taşıyan kurumdur
_TARIHI_KUYRUK = frozenset("ersoy ataturk pasa han mehmet emre veli hatun karabekir celaleddin rumi hani".split())
_TARIHI_UNVAN = frozenset("gazi hazreti hz sultan seyyid sehit sah".split())


def tarihi_adli_kisi(kb: str) -> bool:
    """Tarihî ad taşıyan öbek yaşayan bir kişinin adı mı: tarihî addan sonra soyad listesinde olan, tarihî kişinin kendi
    tamamlayıcısı olmayan bir sözcük gelir ("Mehmet Akif KARADAĞ", "Yunus Emre Tekin"). Önceki kural tarihî ad geçen her
    öbeği yer ya da kurum adı sayıyordu; imza bloğundaki şube müdürünün adı bu yüzden açık kaldı (30.11.2026 gerçek
    form ölçümü)."""
    # Tek sözcüklü tarihî ad yaygın ad ve soyaddır da ("Serkan ALPARSLAN", "Alparslan Yılmaz"): öbekte tarihî adın dışında
    # ad ya da soyad listesinden bir sözcük varsa kişidir (30.11.2026 çakışma taraması: "Adı Soyadı: Serkan ALPARSLAN" açık
    # kalıyordu). Tarihî kişinin unvanı ve tamamlayıcısı ("Gazi", "Paşa", "Atatürk") sayılmaz; sözlük sözcüğü kurum adının
    # devamıdır ("Alparslan Türkeş Bilim ve Teknoloji Üniversitesi", mevzuat kıyası).
    sik, nadir, soy = _ad_listeleri()
    sozler = _SOZCUK.findall(kb)
    kapsanan = set()
    for t in TARIHI_ADLAR:
        tw = t.split()
        for i in range(len(sozler) - len(tw) + 1):
            if sozler[i:i + len(tw)] == tw:
                kapsanan.update(range(i, i + len(tw)))
    if not kapsanan:
        return False
    kalan = [w for i, w in enumerate(sozler) if i not in kapsanan]
    return bool(kalan) and not any(w in _TARIHI_KUYRUK or w in _TARIHI_UNVAN or w in KURUM_SONEKI or w in YER_KURUM
                                   or (sozluk_sozcugu(w) and w not in sik) for w in kalan) \
        and any(w in sik or w in nadir or w in soy for w in kalan)


_LISTELER = ("adlar.txt", "adlar-nadir.txt", "soyadlar.txt", "sozcuk-adlar.txt", "sozcuk-soyadlar.txt", "yabanci-adlar.txt",
             "sozcukler.txt", "genel-sozcukler.txt")


def _liste_oku(ad: str) -> list:
    """veri/ klasöründeki sözcük listesi. Eksik, boş ya da bozuk liste AyarHatasi verir: boş sayılınca program adları
    tanımadan "temiz" çıktı üretiyordu (22.12.2026)."""
    try:
        out = [x.strip() for x in (VERI / ad).read_text(encoding="utf-8").splitlines() if x.strip() and not x.startswith("#")]
    except (OSError, ValueError) as e:
        raise AyarHatasi(f"program dosyası okunamadı ({e.__class__.__name__}): {VERI / ad}; programı yeniden kurun") from None
    if not out:
        raise AyarHatasi(f"program dosyası boş: {VERI / ad}; programı yeniden kurun")
    return out


def liste_sorunu() -> str | None:
    """Ad ve sözcük listelerinden biri eksik ya da boşsa sebep; yoksa None (belge açılmadan, hızlı denetim)."""
    for ad in _LISTELER:
        try:
            if (VERI / ad).stat().st_size:
                continue
        except OSError:
            pass
        return f"program dosyası eksik ya da boş: {VERI / ad}; programı yeniden kurun"
    return None


@lru_cache(maxsize=1)
def _ad_listeleri():
    """(sık adlar, nadir adlar, soyadlar) — veri/ klasöründeki harmanlanmış ad dizgisi listeleri (Wikidata CC0 ve açık ad listeleri)."""
    return tuple(frozenset(_liste_oku(a)) for a in ("adlar.txt", "adlar-nadir.txt", "soyadlar.txt"))


@lru_cache(maxsize=1)
def _sozcuk_adlari():
    """(sözcük adlar, sözcük soyadlar, yabancı adlar): tek başına ad sayılmayan dizgiler. "Suzan Küçük", "Eylül Demirtaş":
    öteki sözcük kesin adsa (soyadsa) kişi sayılır (24.11.2026)."""
    return tuple(frozenset(_liste_oku(a)) for a in ("sozcuk-adlar.txt", "sozcuk-soyadlar.txt", "yabanci-adlar.txt"))


@lru_cache(maxsize=1)
def _sozcukler():
    """Sıradan sözcükler: mevzuat arşivinde küçük harfle geçenler (veri/sozcukler.txt) + Zemberek genel sözlüğü
    (veri/genel-sozcukler.txt, ad ve soyadlar çıkarılmış)."""
    return frozenset(_liste_oku("sozcukler.txt") + _liste_oku("genel-sozcukler.txt"))


@lru_cache(maxsize=1)
def _cok_yaygin_adlar(n=100):
    """En sık n ad (adlar.txt sıklık sırasıyla yazılmıştır): "Ali", "Metin", "Deniz" sözlükte de olsa ad sayılır."""
    return frozenset(_liste_oku("adlar.txt")[:n])


_KURUM_KOKU = re.compile(r"(?:bakanlig|baskanlig|mudurlug|valilig|kaymakamlig|belediye|universite|fakulte|enstitu"
                        r"|koordinatorlug|amirlig|sekreterlig|mustesarlig|kurumu|kurulu|idaresi|odasi|birligi|sirketi)")


# Türkçe çekim ve iyelik ekleri (katlanmış): sözlükte yalnız kök varsa da sıradan sözcük sayılır ("Teorisi" → teori,
# "Bilimlerin" → bilim; 01.11.2026 ders sunumu sınaması). En uzun ek önce denenir, iki kat ek soyulur.
_EKLER = sorted("""lerinin larinin lerinde larinda lerinden larindan lerden lardan lerin larin leri lari ler lar sinin
sunun nin nun in un si su i u de da te ta den dan ten tan nde nda nden ndan ye ya e a yle yla le la ki ndaki ndeki
daki deki""".split(), key=len, reverse=True)


@lru_cache(maxsize=1 << 17)        # aynı sözcük belgede yüzlerce kez sorulur (30 sayfalık metinde 62 bin çağrı)
def sozluk_sozcugu(k: str) -> bool:
    """Katlanmış sözcük ya da eki soyulmuş kökü mevzuat sözlüğünde var mı?"""
    soz = _sozcukler()
    adaylar = [k]
    for _ in range(2):
        yeni = []
        for a in adaylar:
            if a in soz:
                return True
            yeni += [a[:-len(e)] for e in _EKLER if a.endswith(e) and len(a) - len(e) >= 3]
        adaylar = yeni
    return any(a in soz for a in adaylar)


_IYELIK = ("lari", "leri", "si", "su", "i", "u")      # üçüncü kişi iyelik eki (katlanmış): belirtisiz ad tamlaması


# İki harfli soyadlar listede yoktur (sözcük ekleriyle karışır): yalnız ad listesindeki ilk sözcükten sonra, büyük harfle
# başlayarak yazılmışsa kişi sayılır ("Bayram Öz", "Tayfun Er", 23.11.2026)
KISA_SOYAD = frozenset("er oz ok ay ak".split())


def _kisa_soyad_mi(k, t2) -> bool:
    ks = katla(t2)
    return (ks in KISA_SOYAD and t2[:1].isupper() and (not t2.isupper() or ks in ("er", "oz"))
            and (k not in _GUNLUK_SOZCUK or ks in ("er", "oz")))


def _sozluk_obegi(k, ks, soyadlar):
    """İki sözcük kişi adı değil, sıradan bir öbek mi? (01.11.2026, indirilen resmî boş formlardan: "Medeni Durumu",
    "Hava Durumu", "Adalet Bakanı", "Seviye Tespit", "sona ermiş", "İŞİN KISA TANIMI")
    - ikinci sözcük sözlükte ve soyad listesinde yoksa öbektir;
    - ikisi de sözlükteyse ve ilk sözcük en yaygın 100 addan ya da elle yazılmış yaygın adlardan değilse öbektir."""
    if _KURUM_KOKU.match(ks):                                         # "Adalet Bakanlığından", "Fahri Başkanlığı"
        return True
    if ks not in soyadlar and siradan_sozcuk(k) and any(
            ks.endswith(e) and ks[:-len(e)] in _GUNLUK_SOZCUK for e in _IYELIK):
        return True                                                   # ad tamlaması: "Barış Pınarı", "Deniz Kartalı"
    ikinci_ad = ks in _ad_listeleri()[0] or ks in YAYGIN_ADLAR        # "MEHMET ALİ KAYA"
    if (sozluk_sozcugu(ks) or len(ks) < 3) and ks not in soyadlar and not ikinci_ad:     # "BİLGİ VE"
        return True
    return (sozluk_sozcugu(k) and sozluk_sozcugu(ks) and k not in _cok_yaygin_adlar()
            and k not in YAYGIN_ADLAR and k not in _AD_BASKIN)                       # Deniz Yıldız, Can Demir


@lru_cache(maxsize=1)
def _master():
    """(adlar, soyadlar) — ayardaki personel listesinden; liste yoksa boş (yaygın ad listesi yine çalışır)."""
    adlar, soyadlar = set(), set()
    for ad_soyad, _ in _personel():
        for t in _SOZCUK.findall(ad_soyad):
            if len(t) >= 2:
                (soyadlar if t.isupper() else adlar).add(katla(t))
    return frozenset(adlar), frozenset(soyadlar)


@lru_cache(maxsize=1)
def _kurum_kisileri():
    """Personel listesindeki her kişi için (bütün sözcükler, soyadlar, adlar), katlanmış; liste yoksa boş.
    Soyad BÜYÜK harfle yazılır ("Ayşe Nur YILMAZ")."""
    kisiler = []
    for ad_soyad, _ in _personel():
        ts = [t for t in _SOZCUK.findall(ad_soyad) if len(t) >= 2]
        soy = frozenset(katla(t) for t in ts if t.isupper())
        ad = frozenset(katla(t) for t in ts if not t.isupper())
        if soy and ad:
            kisiler.append((soy | ad, soy, ad))
    return tuple(kisiler)


@lru_cache(maxsize=4)
def _tam_adlar(kisiler: tuple) -> dict:
    """Personel listesindeki tam adlar: {ilk sözcük: [katlanmış sözcük demeti]}."""
    out = {}
    for ad_soyad, _ in kisiler:
        d = tuple(katla(m.group(0)) for m in _SOZCUK.finditer(ad_soyad))
        if len(d) >= 2:
            out.setdefault(d[0], []).append(d)
    return out


# Kurum dışı kişiyi gösteren bağlam (adaş, 12.11.2026): ad kurum personeliyle aynı olsa da hemen önünde dış rol ("köy
# muhtarı", "şikâyetçi", "yüklenici firma yetkilisi", "… Ltd. Şti. adına") ya da ardında "isimli vatandaş" varsa kurum
# kişisi sayılmaz, ad maskelenir. Yanlış eşleşmenin bedeli bir personel adının fazladan maskelenmesidir.
_DIS_ROL = re.compile(
    r"(?<![a-z])(?:(?:alt[ \t]+)?yuklenici(?:si|miz)?|muteahhit(?:i)?|taseron(?:u)?|istekli(?:si)?|tedarikci(?:si)?"
    r"|satici(?:si)?|esnaf(?:i)?|muhtar(?:i)?|vatandas(?:i|imiz)?|ciftci(?:si|miz)?|uretici(?:si|miz)?|yetistirici(?:si)?"
    r"|koylu(?:su)?|(?:basvuru|dilekce|hak|arazi|arsa|mulk|tasinmaz|isyeri|firma|sirket|isletme|ev|dukkan)[ \t]+sahibi"
    r"|basvurucu|basvuran|malik(?:i)?|kiraci(?:si)?|abone(?:si)?|musteri(?:si)?|mukellef(?:i)?|borclu(?:su)?"
    r"|alacakli(?:si)?|kefil(?:i)?|sikayetci|sikayet[ \t]+eden|sikayet[ \t]+edilen|ihbarci|ihbar[ \t]+eden|davaci|davali"
    r"|musteki|supheli|sanik|tanik|magdur|mirasci(?:si)?|hasta(?:si|miz)?|ogrenci(?:si|miz)?|veli(?:si)?|kursiyer"
    r"|yararlanici(?:si)?"
    r"|(?:firma|sirket|yuklenici|muteahhit|kooperatif|isletme|otel|banka|sti\.?|a\.s\.?|ltd\.?)[a-z.]{0,8}[ \t]+"
    r"(?:[a-z.]+[ \t]+){0,2}(?:yetkilisi|temsilcisi|sahibi|ortagi|muduru|calisani|iscisi|personeli|vekili|avukati"
    r"|sorumlusu|adina))[ \t]*(?:[:,(][ \t]*)?$")
_DIS_ARDI = re.compile(r"[ \t]*(?:isimli|adli|adindaki)[ \t]+(?:vatandas|sahis|kisi|ciftci|uretici|esnaf|yuklenici"
                       r"|basvuru|ogrenci|hasta|muhtar|sikayetci|musteri|abone|kiraci)")


def kurum_kisisi_mi(metin: str, b: int, e: int) -> bool:
    """metin[b:e] kurum personelinin adı mı? Soyadı master'daki kişiyle tutmalı; tek başına ad ancak hitapla
    ("Ahmet Bey") kurum sayılır. Master'da olmayan (vatandaş, yüklenici çalışanı, ayrılmış personel) sayılmaz.
    Bağlam kurum dışı kişiyi gösteriyorsa (adaş) ad listede olsa da kurum kişisi sayılmaz."""
    ts = {katla(t) for t in _SOZCUK.findall(metin[b:e])}
    if not ts:
        return False
    if _DIS_ROL.search(katla_esit(metin[max(0, b - 80):b])) or _DIS_ARDI.match(katla_esit(metin[e:e + 40])):
        return False
    sonraki = _SOZCUK.search(metin, e)
    hitap = bool(sonraki) and metin[e:sonraki.start()].strip(" \t") == "" and katla(sonraki.group(0)) in HITAP
    # Soyad tek başına yetmez: aynı soyadı taşıyan kurum dışı kişi ("Sayın YILMAZ") kurum personeli sanılıp açık
    # kalıyordu (12.11.2026 bağımsız denetim). Ad + soyad birlikte tutmalı.
    return any(ts <= kel and ((ts & soy and ts & ad) or (ts <= ad and hitap)) for kel, soy, ad in _kurum_kisileri())


# Etiketli ad: "Ödeyen: …", "Davacı: …" gibi alanın değeri adın listede olup olmamasına bakılmadan kişi sayılır
# (01.11.2026 ölçümü: nadir adlar bu alanlarda kaçıyordu). Değer kurum/şirket/yer sözcüğü taşıyorsa kişi sayılmaz.
_AD_ETIKETI = re.compile(
    r"(?<![a-z])(?:adi\s*soyadi|ad\s*(?:[-/]\s*)?soyad|adi\s*ve\s*soyadi|soyadi\s*adi|isim\s*soyisim|ad\s*soyad"
    r"|(?:kizlik|onceki)\s*soyadi|yakini(?:n\s*adi(?:\s*soyadi)?)?|odeyen|alici|gonderen|davaci|davali|sikayetci|sikayet\s*edilen|musteki|supheli|tanik|vekil(?:i)?|mirasci"
    r"|teslim\s*(?:alan|eden)|tebellug\s*eden|basvuru\s*sahibi|basvuran|dilekce\s*sahibi|hak\s*sahibi|yararlanici"
    r"|hesap\s*sahibi|kiraci|kiralayan|malik|veli(?:si)?|yetkili|temsilcisi?|katilimci|ogrenci|hasta|personel"
    # "Veli Adı:", "Öğrencinin Adı Soyadı:", "Hasta Adı:" (12.11.2026 5. tur: rol + adı etiketi tanınmıyordu)
    r"|(?:veli(?:si)?(?:nin)?|ogrenci(?:nin)?|hasta(?:nin)?|personel(?:in)?|kisi(?:nin)?|yetkili(?:nin)?|musteri(?:nin)?"
    r"|katilimci(?:nin)?|calisan(?:in)?|uye(?:nin)?|basvuran(?:in)?|sofor(?:un)?|surucu(?:nun)?|isci(?:nin)?"
    r"|memur(?:un)?|kiraci(?:nin)?|cocu(?:k|gun)(?:un)?|kardes(?:inin)?|sahibi(?:nin)?|abone(?:nin)?|sigortali(?:nin)?"
    r"|refakatci(?:nin)?|misafir(?:in)?|ziyaretci(?:nin)?)\s+adi(?:\s*(?:ve\s*)?soyadi)?"
    r"|(?m:^)[ \t]*(?:adi|ismi)|soyadi|soyad|soyisim)"     # "adı" yalnız satır başında (09.11.2026); soyadı her yerde
    r"[ \t]*[:：][ \t]*")          # değer etiketle aynı satırda: boş alanın altındaki etiket değer sayılmaz
_KISI_DEGIL = re.compile(r"(?<![a-z])(?:ltd|sti|a\.?s|anonim|limited|sirketi|ticaret|insaat|kooperatif|dernegi|vakfi"
                         r"|birligi|odasi|idaresi|baskanligi|mudurlugu|valiligi|belediyesi|bakanligi|koordinatorlugu"
                         r"|universitesi|kurumu|holding|grubu)(?![a-z])")
_AD_DEGERI = re.compile(r"[A-Za-zÇĞİÖŞÜçğıöşüÂÊÎÔÛâêîôû]{2,}(?:[ \t]+[A-Za-zÇĞİÖŞÜçğıöşüÂÊÎÔÛâêîôû.]{2,}){0,3}")


# Ayrı hücrede yazılan ad alanları ("Adı" | "Soyadı" | "Surname"): tek başına cümle içinde etiket sayılmaz ("Proje
# Adı:"), yalnız hücrenin ya da paragrafın tamamı bu sözcükse etikettir; değer "Adı Soyadı:" etiketiyle maskelenir
AD_ALANLARI = frozenset({"adi", "ad", "soyadi", "soyad", "isim", "soyisim", "ismi", "surname", "name", "given name",
                         "given names", "first name", "last name", "family name"})


def _etiket_temizle(s: str) -> str:
    k = re.sub(r"\([^)]*\)", " ", katla(s or ""))                # "Doğum Tarihi (Date of Birth)"
    return re.sub(r"\s+", " ", k).strip().rstrip(":：*").strip()


def etiket_kanonik(s: str) -> str:
    """Değeri maskelemek için etiketin önüne konacak biçim: ad alanı "Adı Soyadı", diğerleri parantezsiz asıl etiket."""
    if _etiket_temizle(s) in AD_ALANLARI:
        return "Adı Soyadı"
    return re.sub(r"\s+", " ", re.sub(r"\([^)]*\)", " ", s or "")).strip().rstrip(":：*").strip()


@lru_cache(maxsize=8192)
def etiket_mi(s: str) -> bool:
    """Metnin tamamı bir alan etiketi mi ("Doğum Tarihi", "Anne Adı:", "Adı Soyadı", "Soyadı")? Tablo hücresinin ya da
    kısa paragrafın sağındaki/altındaki değer bu etiketle birlikte maskelenir."""
    k = _etiket_temizle(s)
    if not k or len(k) > 40:
        return False
    if k in AD_ALANLARI:
        return True
    deneme = k + ": "
    # "Kurum Yetkilisinin Adı Soyadı", "Başvuru Sahibi Ad Soyad": başında en çok üç niteleyici sözcük olan ad etiketi
    if re.fullmatch(r"(?:[a-z.]+ ){0,3}(?:adi\s*(?:ve\s*)?soyadi|ad\s*(?:[-/]\s*)?soyad|soyadi\s*adi|isim\s*soyisim): ", deneme):
        return True
    return bool(_AD_ETIKETI.fullmatch(deneme)) or any(
        re.fullmatch(r"(?:" + e + r")[a-z]{0,3}[ \t]*(?:[:：][ \t]*)?", deneme)      # "Ev Telefonu", "Adresi"
        for _, e, _ in ETIKETLI_ALANLAR)



# Tablo hücresindeki telefon etiketi ("Mobil Telefon", "GSM", "Telefon No"): değer yan hücrededir ve başında 0 olmayabilir
# (28.11.2026 EBYS form sınaması: "Mobil Telefon | : | 5xx xxx xxxx" maskelenmeden geçti)
_TEL_ETIKETI = re.compile(r"(?:(?:cep|mobil|gsm|is|ev|irtibat|iletisim)[ 	]+)?(?:tel|telefon|telefonu|gsm|cep|mobil)"
                          r"(?:[ 	]*(?:no|nosu|numarasi|numara|tel|telefonu|telefon))?[ 	]*[.:：]?[ 	]*")


def telefon_etiketi_mi(s: str) -> bool:
    k = _etiket_temizle(s)
    return bool(k) and len(k) <= 30 and bool(_TEL_ETIKETI.fullmatch(k))

def etiketli_ad_araliklari(metin: str) -> list:
    """Ad etiketinden sonraki 1-4 sözcük (satır sonuna, |, ·, rakam ya da noktalamaya kadar)."""
    kat = katla_esit(metin)
    ar = []
    for m in _AD_ETIKETI.finditer(kat):
        d = _AD_DEGERI.match(metin, m.end())
        if not d:
            continue
        kd = katla(d.group(0))
        ilk = kd.split()[0]
        sik, nadir, _ = _ad_listeleri()
        if not (d.group(0)[:1].isupper() or ilk in sik or ilk in nadir or ilk in YAYGIN_ADLAR):
            continue                                          # "Hasta: yok" gibi sıradan sözcük ad sayılmaz
        if _KISI_DEGIL.search(kd) or all(t in YER_KURUM or t in KISALTMALAR for t in kd.split()):
            continue
        bas, son = d.start(), d.end()
        if metin[d.end():d.end() + 40].split("\n")[0].lstrip(" \t.…_").startswith((":", "：")):
            # "ADI: BERFİN SOYADI: AK": değerin son sözcüğü sonraki etiketse yalnız o çıkar (27.11.2026 kör küme)
            sz = list(re.finditer(r"\S+", d.group(0)))
            sik_, nadir_, soy_ = _ad_listeleri()
            kalan = [katla(x.group(0)) for x in sz[:-1]]
            if len(sz) >= 2 and katla(sz[-1].group(0)) in ("soyadi", "soyad", "soyisim", "adi"):
                son = bas + sz[-2].end()
            elif len(sz) >= 2 and all(x.group(0)[:1].isupper() for x in sz[:-1]) \
                    and (kalan[0] in sik_ | nadir_ | YAYGIN_ADLAR or kalan[-1] in soy_):
                # "Soyad: Bilgin Sınıf: 5-C": son sözcük sonraki alanın etiketidir; kalan ad ya da soyadsa alınır
                son = bas + sz[-2].end()
            else:
                continue                                      # "Adı Soyadı : Görevi ve Unvanı :" değer değil sonraki etiket
        if d.group(0)[:1].isupper():
            # büyük harfle başlayan değer küçük harfli sözcükte biter: "personel: Sistem analizi çalışmasında …" cümledir
            ilk_kucuk = next((t for t in re.finditer(r"\S+", d.group(0)) if t.start() and t.group(0)[:1].islower()), None)
            if ilk_kucuk:
                son = bas + ilk_kucuk.start()
                parca = katla(metin[bas:son]).split()
                if len(parca) == 1 and sozluk_sozcugu(parca[0]) and parca[0] not in sik | nadir | YAYGIN_ADLAR:
                    continue                                  # tek sıradan sözcük ("Sistem") ad değildir
        son = bas + len(metin[bas:son].rstrip())
        tek = katla(metin[bas:son]).split()
        if len(tek) == 1 and sozluk_sozcugu(tek[0]) and tek[0] not in sik | nadir | YAYGIN_ADLAR \
                and tek[0] not in _ad_listeleri()[2]:
            continue                      # "Ortağın Adı Soyadı" ⏎ "Nominal": tek sıradan sözcük ad değildir (14.11.2026)
        # değer tek sözcükse ve soyadı alt satıra kaymışsa ("Adı Soyadı: Ahmet" ⏎ "KORKMAZ"), alt satırdaki tek sözcük
        # de alınır (12.11.2026 kırmızı takım 3. tur); etiket, yer, kurum ya da sıradan sözcük alınmaz
        alt = _ALT_SATIR_SOYAD.match(metin, son)
        if alt and len(katla(metin[bas:son]).split()) == 1 and not etiket_mi(alt.group(1)):
            ka = katla(alt.group(1))
            if ka not in YER_KURUM and ka not in KISALTMALAR and ka not in KURUM_SONEKI and (
                    ka in _ad_listeleri()[2] or (alt.group(1).isupper() and not sozluk_sozcugu(ka))):
                son = alt.end(1)
        if son > bas:
            ar.append((bas, son))
    return ar


# Veri dökümü, form satırı ve JSON alanı: "Ad: Tuba, Soyad: Kocaman", {"ad":"Volkan"}, AD:Serkan;SOYAD:Uçar, &ad=caner
_SOYAD_ANAHTARI = r"(?:soy_?adi?|soyisim|surname|last_?name|family_?name|last(?=[\"']))"
_AD_ANAHTARI = (r"(?:(?:musteri|personel|calisan|ogrenci|hasta|kisi|uye|abone|yetkili|kullanici)_?)?(?:(?:ad|isim)[_ ]?(?:soyadi?|soyisim)"
                r"|adi_?soyadi|full_?name|first_?name|ad|adi|isim|ismi)")
_YAPI_AD = re.compile(r"(?P<t>[\"'])(?P<k1>" + _SOYAD_ANAHTARI + "|" + _AD_ANAHTARI + r")(?P=t)[ \t]*:[ \t]*[\"'](?P<v1>[^\"'\n]{2,60})[\"']"
                      r"|(?:(?<=[;&?|,{/])|(?m:^)|(?<=[.;:|,/][ \t]))[ \t]*(?P<k2>" + _SOYAD_ANAHTARI + "|" + _AD_ANAHTARI
                      + r")(?:=|[ \t]*[:：][ \t]*)(?P<v2>[a-z]{2,20}(?:[ \t]+[a-z]{2,20}){0,2})"
                      # XML alanı: <ad>Lusine</ad><soyad>Sarkisyan</soyad> (30.11.2026 kör küme)
                      r"|<(?P<k3>" + _SOYAD_ANAHTARI + "|" + _AD_ANAHTARI + r")>[ \t]*(?P<v3>[^<>\n\d]{2,60}?)[ \t]*</(?P=k3)>")
_AD_SOYAD_YALIN = re.compile(r"(?<![a-z])(?:ad[ \t]+soyad|adi[ \t]+soyadi|isim[ \t]+soyisim)[ \t]+([a-z]{2,15}(?:[ \t]+[a-z]{2,15}){1,2})")


_SOYAD_AD_CIFTI = re.compile(r"(?<![a-z])soyadi?(?:[ \t]{0,4}[:：]()|(?=[^\n,;]{3,30}[,;]))[ \t]{1,8}([a-z]{2,20})[ \t]{0,4}[,;/|]?[ \t]{1,12}adi?[ \t]{0,4}[:：]?[ \t]{1,8}"
                             r"([a-z]{2,20}[ \t]{1,3}[a-z]{2,20}(?=[ \t]{0,4}(?:[,;.\n|]|$|[ \t][a-z.]+[ \t]{0,3}[:：]))|[a-z]{2,20}(?![a-z]))")


def yapili_ad_araliklari(metin: str) -> list:
    """Veri alanı biçimindeki ad ve soyadlar. Soyad anahtarının değeri her zaman kişidir; "ad" anahtarı proje, ürün, dosya
    adı da olabilir: değerin ilk sözcüğü ad listesinde ya da 120 karakter içinde bir soyad anahtarı olmalıdır."""
    kat = katla_esit(metin)
    sik, nadir, soyadlar = _ad_listeleri()
    ar = []
    soyad_yerleri = [m.start() for m in re.finditer(r"(?<![a-z])" + _SOYAD_ANAHTARI + r"(?:[\"']?[ \t]*[:=：]|>)", kat)]
    for m in _YAPI_AD.finditer(kat):
        g, kg = next((v, k) for v, k in (("v1", "k1"), ("v2", "k2"), ("v3", "k3")) if m.group(v))
        b, e = m.start(g), m.end(g)
        if g == "v2" and metin[e:e + 4].lstrip(" \t").startswith((":", "：")) and len(kat[b:e].split()) >= 2:
            # "Ad: Umut Soyad: Bilgin Sınıf: 5-C": değerin son sözcüğü sonraki alanın etiketidir (30.11.2026 kör küme)
            e = b + list(re.finditer(r"\S+", kat[b:e]))[-2].end()
        sozler = kat[b:e].split()
        if not sozler or any(c.isdigit() for c in kat[b:e]) or _KISI_DEGIL.search(kat[b:e]):
            continue
        soyad_mi = bool(re.fullmatch(_SOYAD_ANAHTARI, m.group(kg)))
        yakin = any(abs(y - m.start()) <= 120 for y in soyad_yerleri)
        if g == "v2":
            if etiket_mi(metin[b:e]) or all(t in YER_KURUM for t in sozler):
                continue
            # değer büyük harfle başladıysa küçük harfli sözcükte biter
            parca = list(re.finditer(r"\S+", metin[b:e]))
            if parca[0].group(0)[:1].isupper():
                kes = next((p for p in parca[1:] if not p.group(0)[:1].isupper()), None)
            else:                      # küçük harfli yazım: liste dışı sözcükte biter
                kes = next((p for p in parca[1:] if katla(p.group(0)) not in soyadlar and katla(p.group(0)) not in sik), None)
            if kes:
                e = b + kes.start()
                e = b + len(metin[b:e].rstrip())
                sozler = kat[b:e].split()
            if len(sozler) == 1 and not metin[b:b + 1].isupper() and sozler[0] not in sik and sozler[0] not in soyadlar:
                continue
            if metin[e:e + 4].lstrip(" \t").startswith((":", "：", "=")):
                continue               # "Ad: Soyad: Unvan:" boş form
        if not (soyad_mi and (sozler[0] in soyadlar or not sozluk_sozcugu(sozler[0]) or len(soyad_yerleri) > 0
                                                  and metin[b:b + 1].isupper() and g == "v1")
                or not soyad_mi and (sozler[0] in sik or sozler[0] in nadir or sozler[0] in YAYGIN_ADLAR
                                     or (yakin and metin[b:b + 1].isupper() and not sozluk_sozcugu(sozler[0])))):
            continue
        if not soyad_mi and not yakin and siradan_sozcuk(sozler[0]) and g == "v2" and not any(t in soyadlar for t in sozler[1:]):
            continue                   # "Ad: Bilgi ve Belge Yönetimi"
        if not soyad_mi and len(sozler) > 1 and not yakin and not any(t in soyadlar for t in sozler[1:]):
            continue                   # "ad": "Deniz Suyu Arıtma"
        ar.append((b, e))
    for m in _SOYAD_AD_CIFTI.finditer(kat):
        for g in (2, 3):
            if not etiket_mi(m.group(g)) and metin[m.start(g):m.start(g) + 1].isupper():
                ar.append((m.start(g), m.end(g)))
    for m in _AD_SOYAD_YALIN.finditer(kat):
        t = m.group(1).split()
        if (t[0] in sik or t[0] in YAYGIN_ADLAR) and t[1] in soyadlar and not siradan_sozcuk(t[0]):
            son = m.start(1) + len(re.match(r"\S+[ \t]+\S+", m.group(1)).group(0))
            ar.append((m.start(1), son))
    return ar


# Tek başına ön ad (23.11.2026): ad listesindeki sözcük, kişi olduğunu gösteren bağlamla
_TEK_SONRA = re.compile(r"[ \t]+(?:abi|agabey|abla|teyze|amca|dayi|hala|yenge|enis?te|kardes(?:im|imiz)?|hocam|bey|hanim)(?:['\u2019][a-z]{1,5}|[ae]|[iu]n|[dt][ae]n|l[ae])?(?![a-z])"
                        r"|[ \t]+(?:aradi|aramis|arayacak|yazdi|yazmis|sordu|soyledi|dedi|devral\w*|anlatti)(?![a-z])"
                        r"|[ \t]+(?:ile|la|le)[ \t]+(?:konus|gorus|bulus|yazis)\w*|[ \t]+(?:isimli|adli)[ \t]+(?:kisi|sahis|musteri|personel|calisan|ogrenci|vatandas)")
_TEK_ONCE = re.compile(r"(?:^|[^a-z])(?:ben|adim|ismim|arkadasim|arkadasimiz|kardesim|oglum|kizim|esim)[ \t]+$")
_TEK_EK = re.compile(r"['\u2019](?:[yn]?[ae]|[ns]?[iu]n|[yn]?[iu]|d[ae]n|t[ae]n|yl[ae]|l[ae])(?![a-z])")
_TEK_FIIL = re.compile(r"[ \t]+(?:soyle\w*|sor\w*|yaz\w*|ilet\w*|bildir\w*|ver\w*|gonder\w*|danis\w*|ara\w*|numarasi\w*|telefonu\w*|hesab\w*"
                       r"|hazirladi\w*|yazdig\w*|gonderdi\w*|yeni[ \t]+numara\w*|ortak[ \t]+hesab\w*|esi|annesi|babasi|oglu|kizi|maasi\w*|dilekcesi\w*)(?![a-z])")
_TEK_IKILI = re.compile(r"[ \t]+(?:ile|ve)[ \t]+([a-z]{3,12})(?![a-z])")


def tek_ad_araliklari(metin: str) -> list:
    """Yalnız yazılmış ön ad: "Ahmet'e söyle", "Kerem ile konuştum", "ben Özlem", "Mustafa abi". Kesme işaretli ek tek
    başına yetmez ("Fatih'in fethi"); ardından kişiye yönelen eylem ya da kişiye ait nesne gelmelidir."""
    sik, _, _ = _ad_listeleri()
    ar = []
    kat = None
    for m in _SOZCUK.finditer(metin):
        w = m.group(0)
        if len(w) < 3 or not w[:1].isupper() or w.isupper():
            continue
        k = katla(w)
        if not (k in sik or k in YAYGIN_ADLAR) and k.endswith(("in", "un")) and len(k) >= 6 and not sozluk_sozcugu(k):
            # kesme işareti unutulmuş iyelik: "Ahmetin hesabına"
            if k[:-2] in YAYGIN_ADLAR and re.match(r"[ \t]+(?:hesab|numara|telefon|dilekce|maas)", katla_esit(metin[m.end():m.end() + 12])):
                ar.append((m.start(), m.end()))
            continue
        if not (k in sik or k in YAYGIN_ADLAR) or _tek_disi(k):
            continue
        once = metin[max(0, m.start() - 30):m.start()]
        # büyük harfli sözcüğün devamı ("Hacı Ahmet'e", "Yunus Emre'nin") özel ad öbeğidir; cümle başı sözcüğü değil
        o = re.search(r"([^\W\d_]+)[ \t]+$", once)
        ob = bool(o and o.group(1)[:1].isupper() and katla(o.group(1)) not in ("sevgili", "merhaba", "selam", "sayin") and not sozluk_sozcugu(katla(o.group(1))))
        if ob:
            continue
        kat = kat if kat is not None else katla_esit(metin)
        arka = kat[m.end():m.end() + 60]
        # sıradan sözcük olan ad ("Barış", "Umut") cümle başında yazımıyla ayırt edilemez
        siradan = siradan_sozcuk(k)
        on = _TEK_ONCE.search(kat[max(0, m.start() - 30):m.start()])
        ek = _TEK_EK.match(arka)
        if on and not re.match(r"[ \t]+[^\W\d_]", metin[m.end():m.end() + 3]) or on and not siradan:
            ar.append((m.start(), m.end()))
            continue
        if ek:
            if _TEK_FIIL.match(arka[ek.end():]):
                ar.append((m.start(), m.end()))
            continue
        if _TEK_SONRA.match(arka) and (not siradan or cumle_ici(metin, m) or re.match(r"[ \t]+(?:abi|abla|teyze|amca|bey|hanim|ile)", arka)):
            ar.append((m.start(), m.end()))
            continue
        i = _TEK_IKILI.match(arka)
        if i and i.group(1) in sik and not siradan and not siradan_sozcuk(i.group(1)) and not _tek_disi(i.group(1)) \
                and metin[m.end() + i.start(1):m.end() + i.start(1) + 1].isupper() \
                and (e2 := _TEK_EK.match(arka[i.end():])) and _TEK_FIIL.match(arka[i.end() + e2.end():]):
            ar += [(m.start(), m.end()), (m.end() + i.start(1), m.end() + i.end(1))]
    return ar


# ---- 24.11.2026 (0.23.0): yalnız ön ad, sohbet satırı, yapıştırılmış çizelge, kullanıcı adı ve yabancı ad
_HARF = "A-Za-zÇĞİÖŞÜçğıöşüÂÊÎÔÛâêîôû"
_MARKA = frozenset("""ralph lauren|louis vuitton|der spiegel|tommy hilfiger|calvin klein|hugo boss|jack daniels|johnnie walker
harley davidson|alfa romeo|aston martin|rolls royce|land rover|giorgio armani|michael kors|paul smith|jimmy choo|pierre cardin
yves rocher|christian dior|estee lauder|mary kay|james bond|harry potter|mickey mouse|johns hopkins|max planck|robert bosch
philip morris|procter gamble|ernst young|goldman sachs|morgan stanley|john deere|massey ferguson""".replace("\n", "|").split("|"))
# Anma adı taşıyan kurum ("Barış Manço Kültür Merkezi", "Aziz Sancar Bilim Ödülü")
_ANMA_KURUMU = re.compile(r"[ \t]+(?:(?:kultur|bilim|sanat|spor|anadolu|fen|kongre|gosteri|sergi|egitim|devlet|genclik|ve|meslek|mesleki|teknik"
                          r"|imam|hatip|saglik|edebiyat|siir|oyku|roman)[ \t]+){1,4}(?:merkezi|odulu|odulleri|vakfi|lisesi|okulu|ortaokulu"
                          r"|ilkokulu|salonu|kompleksi|yarismasi|turnuvasi|kupasi|parki|muzesi|kutuphanesi|fakultesi|hastanesi)(?![a-z]{4})")
# Anma adı taşıyan üniversite ile ad sanılan ülke ve kavram öbekleri (25.11.2026 mevzuat ölçümü). Yalnız ardından gelen
# sözcükle ya da öbeğin tamamıyla eşleşir: "Ayşe Yılmaz Güzel Sanatlar Fakültesi" kişidir, "Mimar Sinan Güzel" değildir.
_UNIVERSITE_SONU = re.compile(r"\s+universitesin[a-z]|[ 	]+univer(?:si)?-|[ 	]+ve[ 	]+teknoloji[ 	]+univer|[ 	]+uluslararasi[ 	]+turk")
_ULKE_SONU = re.compile(r"\s+(?:cumhuriyeti|emirlikleri)")
_ULKE_OBEGI = re.compile(r"(?:.*[ 	])?(?:iran|pakistan|afganistan|moritanya|suriye|misir|yemen|libya|kuzey kibris|beyaz)"
                         r"[ \t]+(?:islam|arap|turk|rusya)|(?:birlesik )?arap emirlikleri")
_KAVRAM_OBEGI = re.compile(r"(?:mimar sinan|refik saydam|sabiha gokcen|arap emirlikleri|zafer bayrami\w*|deniz zaferi\w*|surekli isci\w*"
                           r"|gecici isci\w*|ipek boceg\w*|kutlu pamuk|arap harfli|eser uzman\w*|eser kutuphane\w*|adalet uzman(?:lig\w*| yardimci\w*|i|lari)"
                           r"|secim uzmanlig\w*|kuvvet kom\w*|ana nace|hafiza kart\w*|hale gelen|faiz gid\w*|toplam personel|bilgi bankas\w*"
                           r"|kadin girisimci\w*|diploma no|islam bilim|istiklal bilim|turkes bilim|sivas bilim|turkiye bilimsel)")
_YER_YONU = frozenset("guney kuzey dogu bati orta devlet saray yeni eski mimar".split())
# etkinlik adı: "Bahar Şenliği", "Avrupa Şampiyonası", "Kitap Fuarı" kişi değildir
_ETKINLIK = re.compile(r"(?:senli[gk]|festival|sampiyona|fuar|kupa|turnuva|yarisma|olimpiyat|maraton)")
# ad aralığının ardında 1-2 sözcük içinde gelen kurum, birim ya da belge adı sözcüğü ("… Özgeçmiş Formu",
# "… Ağır Ceza Mahkemesi", "… Yoğun Bakım Ünitesinde", "… Yönetim Kurulu")
_KURUM_ARDI = re.compile(r"(?:form|mahkeme|servis|unite|kurul|bakanlig|hastane|klinig|poliklinig|birim|sube|ofis"
                         r"|merkez|mudurlug|baskanlig|senli[gk]|festival|sampiyona|fuar|kupa|komisyon|dernek)")
# kurum adının başında gelen ve soyad listesinde de bulunan sözcük ("Ağır Ceza", "Kültür ve Turizm", "Çocuk Servisi")
_KURUM_BASI = frozenset("agir asliye sulh icra idare vergi ceza aile tuketici acil yogun cocuk kultur turizm avrupa dunya"
                        " turkiye yonetim denetim devlet genel dernek konut onam teminat ozgecmis basvuru".split())
_ANMA_SONU = re.compile(r"[ \t]+(?:tiyatrosu|odulu|odulleri|merkezi|kupasi|turnuvasi|dergisi)(?![a-z]{4})")
# Yalnız yazıldığında kişi sayılmayan, ad listesinde bulunan sözcükler
_YALIN_DISI = frozenset("""yonet adalet afet iklim sadakat danis nadir nazik sahra israil bay aka der ata enez afsin basat bahriye inonu
bayar celebi alaaddin richard christy ayet hilal kadir kerim munzur kervan yunus selcuk fatih resit haci seyit sehit gazi
misra lale ilke hazar asya avrupa afrika sedir meltem zirve akdeniz ege toros karun yakut elmas firuze ruzgar ajan alis ada tebriz ernst young istiklal cazibe guzel asim kutlu tibet
yemen efendi maya bilgi muradiye billur kadim fazli oguz beril zumrut yesim ida jan sudan""".split())
_YALIN_ON = re.compile(r"(?:^|[^a-z])(?:saygilar(?:imla|imizla|la)?|sevgiler(?:le|imle)?|selamlar(?:imla)?|tesekkurler|tesekkur[ \t]+ederim"
                       r"|iyi[ \t]+(?:calismalar|gunler|aksamlar)(?:[ \t]+dilerim)?|kolay[ \t]+gelsin|merhaba(?:lar)?|selam|sevgili|gunaydin|sn\.?)"
                       r"[ \t]*[,.!]?[ \t]*\n{0,2}[ \t]*$")
_YALIN_ETIKET = re.compile(r"(?:^|[^a-z])(?:hazirlayan|kontrol[ \t]+eden|onaylayan|notu[ \t]+giren|giren|yazan|usta|teslim[ \t]+edilecek[ \t]+kisi|kisi"
                           r"|sorumlu(?:su)?|gorevli(?:si)?|ilgili(?:si)?|nobetci|isim|teknisyen|kurye|sofor|bildiren|arayan)[ \t]*[:：]?[ \t]*$")


def yalin_ad_araliklari(metin: str, kapali) -> list:
    """Tek başına yazılmış kesin ön ad ("Dilan yarın gelecek", "Bekir ile Rojda", "Saygılar, Zeynep"). Sıradan sözcük olan
    ad ("Deniz", "Umut") yalnız imza, hitap ya da kişi etiketi bağlamında; nadir ad yalnız bağlamda ya da bir adla yan yana."""
    sik, nadir, soyadlar = _ad_listeleri()
    s = list(_SOZCUK.finditer(metin))
    kat = katla_esit(metin)
    kapali_ks = sorted(kapali)
    import bisect
    baslar = [b for b, _ in kapali_ks]
    bul, aday, ortulu = {}, {}, set()
    for i, m in enumerate(s):
        w = m.group(0)
        if len(w) < 3 or w.isupper():
            continue
        k = katla(w)
        if not (k in sik or k in nadir or k in YAYGIN_ADLAR):
            continue
        j = bisect.bisect_right(baslar, m.start())
        if any(e > m.start() for _, e in kapali_ks[max(0, j - 4):j]):
            # başka kuralla zaten tanınan ad yan yana ad zincirinin dayanağıdır ("Hevîn, Zozan ve Kawa")
            if w[:1].isupper():
                bul[i] = m
                ortulu.add(i)
            continue
        sonra = s[i + 1] if i + 1 < len(s) and metin[m.end():s[i + 1].start()].strip(" \t") == "" else None
        ks = katla(sonra.group(0)) if sonra else ""
        arka = kat[m.end():m.end() + 12]
        if w[:1].islower():                                     # "deniz bey", "sibel'in telefonu"
            if ks in ("bey", "hanim", "abi", "abla") and len(k) >= 4 and k not in YER_KURUM \
                    and not (_tek_disi(k) and k not in _GUNLUK_SOZCUK):
                bul[i] = m
            elif k in sik and not siradan_sozcuk(k) and not _tek_disi(k) and _TEK_EK.match(arka) and arka[:1] in "'’":
                bul[i] = m
            continue
        once = s[i - 1] if i and metin[s[i - 1].end():m.start()].strip(" \t") == "" else None
        ko = katla(once.group(0)) if once else ""
        onu = kat[max(0, m.start() - 45):m.start()]
        yalniz = re.match(r"[ \t]*(?:$|[\n.,;!)])", metin[m.end():m.end() + 4])
        if yalniz and k not in _YALIN_DISI and (_YALIN_ON.search(onu) or onu.rstrip().endswith((":", "：")) and _YALIN_ETIKET.search(onu)) \
                and k not in YER_KURUM and k not in KISALTMALAR and k not in HITAP and (k in sik or k in YAYGIN_ADLAR or not sozluk_sozcugu(k)):
            bul[i] = m
            continue
        if _tek_disi(k) or k in _YALIN_DISI \
                or (once and once.group(0)[:1].isupper() and (ko in sik or ko in soyadlar or not sozluk_sozcugu(ko))):
            continue
        if sonra and (sonra.group(0)[:1].isupper() or _YER_ARDI.match(ks) or ks in KURUM_SONEKI) or arka[:1] in ("-", "/", "\xad"):
            continue
        ek = _TEK_EK.match(arka)                                # "Emre'nin Divanı": ardından büyük harf gelen eser, yer
        if ek and metin[m.end() + ek.end():m.end() + ek.end() + 2].strip()[:1].isupper():
            continue
        aday[i] = m
        if k in sik and not siradan_sozcuk(k):
            bul[i] = m
    for _ in (0, 1):                                            # yan yana ad: "Bekir ile Rojda", "Hevîn, Zozan ve Kawa"
        for i, m in list(bul.items()):
            for j in (i + 1, i - 1):
                if j in aday and j not in bul:
                    a, b = (m, aday[j]) if j > i else (aday[j], m)
                    if re.fullmatch(r"[ \t]*(?:,|&)[ \t]*", metin[a.end():b.start()]):
                        bul[j] = aday[j]
            for j, orta in ((i + 2, i + 1), (i - 2, i - 1)):
                if j in aday and j not in bul and katla(s[orta].group(0)) in ("ve", "ile"):
                    bul[j] = aday[j]
    return [(m.start(), m.end()) for i, m in bul.items() if i not in ortulu]


_SOHBET = re.compile(r"(?m)^[ \t]*(?:\[[^\]\n]{0,25}\d{1,2}[:.]\d{2}[^\]\n]{0,16}\]|\d{1,2}[./]\d{1,2}[./]\d{2,4},?[ \t]+\d{1,2}[:.]\d{2}(?:[:.]\d{2})?)"
                     r"[ \t]{0,4}[-–]?[ \t]{0,4}((?:[" + _HARF + r"]{2,15}[ \t]{1,3}){0,2}[" + _HARF + r"]{2,15})[ \t]{0,3}:(?=[ \t])")


def sohbet_ad_araliklari(metin: str) -> list:
    """Sohbet dökümü satırı: "[18:22] Cemile: …", "12.03.2025 21:07 - Yıldız: …". Günlük kaydı sözcüğü (ERROR, sistem) değil."""
    sik, nadir, soyadlar = _ad_listeleri()
    ar = []
    for m in _SOHBET.finditer(metin):
        sz = [katla(x) for x in m.group(1).split()]
        if (sz[0] in sik or sz[0] in nadir or sz[0] in YAYGIN_ADLAR or sz[0] in _sozcuk_adlari()[2]) \
                and not (len(sz) == 1 and m.group(1).isupper() and sozluk_sozcugu(sz[0])) and sz[0] not in ("not", "konu", "bot", "sistem"):
            ar.append((m.start(1), m.end(1)))
    return ar


_SUTUN_AD = re.compile(r"(?:(?:musteri|personel|calisan|ogrenci|hasta|kisi|uye|yetkili|alici|veli|adi)[_ ]?)?(?:ad[iı]?|isim|ismi|soyad[iı]?|soyisim"
                       r"|ad[iı]?[_ -]?(?:ve[_ ])?soyad[iı]?|isim[_ -]?soyisim|name|surname|first_?name|last_?name|full_?name)")


def sutunlu_ad_araliklari(metin: str) -> list:
    """Düz metne yapıştırılmış çizelge: başlık satırında ad ya da soyad sütunu ("ad,soyad,tel"), altında aynı ayraçla aynı
    sayıda alan. Ürün çizelgesi ("ad,fiyat,stok") karışmasın: soyad sütunu yoksa hücre bilinen adla başlamalıdır."""
    sik, nadir, soyadlar = _ad_listeleri()
    satirlar, yer, ar, basla = metin.split("\n"), 0, [], []
    for x in satirlar:
        basla.append(yer)
        yer += len(x) + 1
    i = 0
    while i < len(satirlar) - 1:
        sat = satirlar[i].strip("\r")
        ayrac = next((a for a in (";", "\t", "|", ",") if a in sat), None) if len(sat) <= 200 else None
        bas = [katla(h).strip(" \"'") for h in sat.split(ayrac)] if ayrac else []
        kol = [j for j, h in enumerate(bas) if _SUTUN_AD.fullmatch(h)]
        if not kol or any(len(h) > 30 for h in bas):
            i += 1
            continue
        soyad_var = any("soy" in bas[j] or "surname" in bas[j] or "last" in bas[j] or "full" in bas[j] for j in kol)
        j = i + 1
        while j < len(satirlar) and len(satirlar[j].strip("\r").split(ayrac)) == len(bas):
            x = basla[j]
            for n, h in enumerate(satirlar[j].strip("\r").split(ayrac)):
                ic = h.strip(" \"'")
                sz = katla(ic).split()
                if n in kol and sz and len(sz) <= 4 and not any(c.isdigit() for c in ic) and (
                        soyad_var or sz[0] in sik or sz[0] in nadir) and not _KISI_DEGIL.search(" ".join(sz)):
                    b = x + h.find(ic)
                    ar.append((b, b + len(ic)))
                x += len(h) + 1
            j += 1
        i = j
    return ar


_KULLANICI_ADI = re.compile(r"(?<![a-z0-9@._/-])([a-z]{3,15})[._]((?:[a-z]{2,15}[._])?)([a-z]{2,18})(?![a-z0-9_@/-]|\.[a-z0-9])")
_IKILI_YABANCI = re.compile(r"(?:[ \t]+(?:bin|ibn|el|al|van|von|de|der|den|da|di|le|la)(?=[ \t-]))?[ \t-]+(?:(?:el|al|Al|El)-)?"
                            r"([^\W\d_a-zçğıöşü][^\W\d_]{1,14}(?:-[^\W\d_a-zçğıöşü][^\W\d_]+)?)")
_YABANCI_HARF = re.compile(r"[åøłćčđžšśńñãõæœőűțșăęąéèëáàóòőýÿźżňřťďÅØŁČĐŽŠŚÑÆŒÉÈÁÓÝŹŻŘ]")
_VIETNAM = frozenset("nguyen tran pham hoang phan truong dao".split())
_YABANCI_TESIS = frozenset("restaurant hotel cafe bar university universite museum airport street bank paris france".split())


@lru_cache(maxsize=4096)
def _duz_harf(w: str) -> str:
    return katla("".join(c for c in unicodedata.normalize("NFD", w.translate(str.maketrans("øØłŁđĐ", "oOlLdD")))
                         if not unicodedata.combining(c)) if _YABANCI_HARF.search(w) else w)


_YABANCI_YER = frozenset("tebriz tahran bagdat halep sam beyrut kiev kyiv odessa tiflis batum bakuden baku taskent bisket almati moskova".split())
_YABANCI_UNVAN = re.compile(r"(?:^|[^\w])(?:Frau|Herr|Mr\.?|Mrs\.?|Ms\.?|Miss|Monsieur|Madame|Señora?)[ \t]+$")


def yabanci_ad_araliklari(metin: str) -> list:
    """Yabancı ad: yaygın yabancı ön ad ya da yabancı unvanın ardından büyük harfle başlayan, sözlükte olmayan sözcük
    ("Oleksandr Kovalenko", "Mohammed bin Rashid", "Frau Annelise Vogelsang"). Kullanıcı adı ("ayse.karaca") da buradadır."""
    sik, nadir, soyadlar = _ad_listeleri()
    _a, s_soyad, yab = _sozcuk_adlari()
    ar = []
    for m in re.finditer(r"[^\W\d_]{3,20}", metin):
        w = m.group(0)
        if not w[:1].isupper() or w.isupper():
            continue
        k = _duz_harf(w)
        if k not in yab and "ê" not in w and "î" not in w and "û" not in w and _YABANCI_HARF.search(w):
            x = _IKILI_YABANCI.match(metin, m.end())            # "Åsa Bergström": Türkçede olmayan harf taşıyan ad soyad
            kd = katla(x.group(1)) if x else ""
            if x and not sozluk_sozcugu(kd) and kd not in YER_KURUM and kd not in KURUM_SONEKI and kd not in _YABANCI_TESIS:
                ar.append((m.start(), x.end()))
            continue
        if re.search("ê|[îû](?=.)", w) and (x := re.match(r"[ \t]+([A-ZÇĞİÖŞÜ][" + _HARF + r"]{1,20})", metin[m.end():m.end() + 24])):
            kd = katla(x.group(1))                               # Kürtçe yazım: "Şêrîn Aydın", "Evîn Çiya"
            if (kd in soyadlar or kd in sik or kd in nadir or k in sik or k in nadir) and ("ê" in w or not sozluk_sozcugu(k) or not sozluk_sozcugu(kd)) \
                    and kd not in KURUM_SONEKI and not _KURUM_KOKU.match(kd) \
                    and (kd not in YER_KURUM or kd in soyadlar):
                ar.append((m.start(), m.end() + x.end()))
                continue
        unvan = _YABANCI_UNVAN.search(metin[max(0, m.start() - 12):m.start()])
        if not (unvan or k in yab):
            continue
        e, n = m.end(), 0
        while n < 4 and (x := _IKILI_YABANCI.match(metin, e)):
            kd = katla(x.group(1))
            if (kd in YER_KURUM and not (n == 0 and k in _VIETNAM)) or kd in KURUM_SONEKI or kd in KISALTMALAR \
                    or _KURUM_KOKU.match(kd) or (sozluk_sozcugu(kd) and kd not in soyadlar and k not in _VIETNAM) or kd in _YABANCI_YER:
                break
            e, n = x.end(), n + 1
        if (n or unvan) and katla(metin[m.start():e]) not in _MARKA:
            ar.append((m.start(), e))
    kat = katla_esit(metin)
    for m in _KULLANICI_ADI.finditer(kat):
        a, c = m.group(1), m.group(3)
        if (a in sik or a in nadir) and (c in soyadlar or c in s_soyad) and not (siradan_sozcuk(a) and sozluk_sozcugu(c)) \
                and metin[m.start():m.end()].islower():
            ar.append((m.start(), m.end()))
    return ar


_TIRE = re.compile(r"-[A-ZÇĞİÖŞÜÂÊÎÔÛ][a-zçğıöşüâêîôû]{2,}")


def tire_uzat(metin: str, ar) -> list:
    """Tireli soyad ("Schneider-Böhm", "Yılmaz-Demir") maskede yarım kalmasın."""
    return [(b, t.end() if (t := _TIRE.match(metin, e)) and not sozluk_sozcugu(katla(t.group(0)[1:]))
             and katla(t.group(0)[1:]) not in YER_KURUM else e) for b, e in ar]


_ALT_SATIR_SOYAD = re.compile(r"[ \t]*\r?\n[ \t]*([A-ZÇĞİÖŞÜÂÊÎÔÛ][A-Za-zÇĞİÖŞÜçğıöşüÂÊÎÔÛâêîôû'’]{2,})[ \t]*(?=\r?\n|$)")


# Baş harf ve soyad: "A. KORKMAZ", "A. Korkmaz", "M.A. YILDIZ" (12.11.2026 kırmızı takım 3. tur). Büyük harfli soyad sözlük
# dışında ya da soyad listesinde olmalı; büyük-küçük yazılmışsa soyad listesinde ve sıradan sözcük değil olmalı.
# Bölüm başlığı ("A. GENEL HÜKÜMLER", "B. Amaç") sözlük sözcüğü olduğu için tutmaz.
_BAS_HARF_AD = re.compile(r"(?<![A-Za-zÇĞİÖŞÜçğıöşü.])((?:[A-ZÇĞİÖŞÜ]\.[ \t]?){1,2})([A-ZÇĞİÖŞÜ][A-ZÇĞİÖŞÜ]{2,}"
                          r"|[A-ZÇĞİÖŞÜ][a-zçğıöşü]{2,})(?![A-Za-zÇĞİÖŞÜçğıöşü]|\.[A-Za-zÇĞİÖŞÜçğıöşü])")   # "imza N. Erdem."


_BIRLESIK = {}


def _birlesik():
    """(adlar, soyadlar, adlar ve nadir adlar) birleşik kümeleri; her çağrıda yeniden birleştirmek 38.900 soyadlı
    listede taramayı 4,7 kat yavaşlatıyordu (17.11.2026 mevzuat kıyası). Anahtar kaynak kümelerin kimliğidir:
    personel listesi ya da ad listesi yeniden okunursa birleşim de yenilenir."""
    m_ad, m_soyad = _master()
    sik, nadir, soyad_listesi = _ad_listeleri()
    anahtar = (id(m_ad), id(m_soyad), id(sik), id(nadir), id(soyad_listesi))
    if anahtar not in _BIRLESIK:
        _BIRLESIK.clear()
        adlar = YAYGIN_ADLAR | m_ad | sik
        _BIRLESIK[anahtar] = (adlar, m_soyad | soyad_listesi, adlar | nadir, (m_ad, m_soyad, sik, nadir, soyad_listesi))
    return _BIRLESIK[anahtar][:3]


def bas_harf_ad_araliklari(metin: str) -> list:
    soyadlar = _birlesik()[1]
    ar = []
    for m in _BAS_HARF_AD.finditer(metin):
        t = m.group(2)
        k = katla(t)
        if k in YER_KURUM or k in KISALTMALAR or k in KURUM_SONEKI or _KURUM_KOKU.match(k) \
                or any(x in k for x in TARIHI_ADLAR):
            continue
        if katla(m.group(1)).replace(" ", "") in ("t.c.", "tc."):
            continue
        # sözlük sözcüğü olan soyad ("ORAN", "GELİR", "MİLLİ") yalnız tek başınaysa: "A. GELİR VERGİSİ", "B. ORAN VE …"
        # bölüm başlığıdır (mevzuat ölçümü 12.11.2026); ardından büyük harfli sözcük gelir ya da nokta bitişiktir
        ardi = metin[m.end():m.end() + 30].split("\n")[0].strip()
        ardi_s = ardi.split()[0] if ardi.split() else ""
        if sozluk_sozcugu(k) and (not m.group(1).endswith(" ") or (ardi_s[:1].isalpha() and ardi_s.isupper())):
            continue
        # "A. VASITASIZ VERGİLER", "B. ORAN VE …": ardından soyad olmayan büyük harfli sözlük sözcüğü gelen başlık
        ka = katla(re.sub(r"[^\wÇĞİÖŞÜçğıöşü]", "", ardi_s))
        if t.isupper() and ardi_s.isupper() and ka and sozluk_sozcugu(ka) and ka not in soyadlar:
            continue
        if (t.isupper() and (k in soyadlar or not sozluk_sozcugu(k)) and len(t) >= 4) \
                or (not t.isupper() and k in soyadlar and not sozluk_sozcugu(k)):
            ar.append((m.start(), m.end()))
        # 22.11.2026 (Faz 3): sıradan sözcük olan soyad ("A. Kaya", "M. A. Demir") ardından küçük harfli sözcük ya da
        # noktalama geliyorsa addır; "A. Kaya Tuzu", "B. Demir Çelik" başlığı ardındaki büyük harfle elenir
        # 30.11.2026 kör küme: sözlükte de olan soyad ("M. Duran", "Y. Karasu") aynı koşulla: satır başında değil,
        # ardından küçük harfli sözcük ya da noktalama gelir; soldaki ise küçük harfli sözcük ya da ":" "," olmalı
        # ("teknisyeni M. Duran", "lehdar: Y. Karasu"; "I. Dünya Savaşı", "· B. Amaç" elenir)
        elif (not t.isupper() and (k in SOZCUK_SOYAD or (k in soyadlar and re.search(
                r"(?:[a-zçğıöşü]|[:,])[ \t]*$", metin[max(0, m.start() - 3):m.start()]))) and m.group(1).endswith(" ")
              and metin[:m.start()].rsplit("\n", 1)[-1].strip() != ""
              and (not ardi_s or ardi_s[:1].islower() or not ardi_s[:1].isalnum())):
            ar.append((m.start(), m.end()))
    return ar + _ek_ad_araliklari(metin)


# 30.11.2026 kör küme (kor8): kısaltılmış soyad ("Murat Ö.", "Seher B."), virgülle ters yazım ("ÇAKMAK, Ferdi"),
# Gürcü soyadı ("Nodar Abashidze") ve akrabalık hitabı ("Gülsüm Nine", "Emine Anne")
_AD_BAS_HARF = re.compile(r"(?<![\w.])([A-ZÇĞİÖŞÜ][a-zçğıöşü]{2,})[ \t]+[A-ZÇĞİÖŞÜ]\.(?![\wÇĞİÖŞÜçğıöşü.])")
_TERS_VIRGUL = re.compile(r"(?<![\w])([A-ZÇĞİÖŞÜ]{2,}),[ \t]*([A-ZÇĞİÖŞÜ][a-zçğıöşü]{2,20})(?![\w])")
_GURCU = re.compile(r"(?<![\w])([A-ZÇĞİÖŞÜ][a-zçğıöşü]{2,})[ \t]+([A-Z][a-z]{2,}(?:dze|shvili|swili))(?![\w])")
_AKRABA_HITABI = re.compile(r"(?<![\w])([A-ZÇĞİÖŞÜ][a-zçğıöşü]{2,})[ \t]+(?:[Nn]ine|[Tt]eyze|[Hh]ala|[Aa]bla|[Aa]mca|[Dd]ay[ıi]"
                     r"|[Yy]enge|[Ee]ni[şs]te|[Dd]ede|[Aa]nne|[Aa]bi|[Aa][ğg]abey)(?![a-zçğıöşü])")


def _ek_ad_araliklari(metin: str) -> list:
    adlar, soyadlar, adlar_nadir = _birlesik()
    ar = []
    for m in _AD_BAS_HARF.finditer(metin):
        if katla(m.group(1)) in adlar_nadir and katla(m.group(1)) not in YER_KURUM:
            ar.append((m.start(), m.end()))
    for m in _TERS_VIRGUL.finditer(metin):
        s, a = katla(m.group(1)), katla(m.group(2))
        # "Ali KAYA, Veli DEMİR" listesinde büyük harfli sözcük öndeki adın soyadıdır, ters yazım değildir (mevzuat kıyası)
        onceki = re.search(r"([A-Za-zÇĞİÖŞÜçğıöşü]+)[ \t]+$", metin[max(0, m.start() - 25):m.start()])
        sonraki = re.match(r"[ \t]+([A-ZÇĞİÖŞÜ][A-Za-zÇĞİÖŞÜçğıöşü]+)", metin[m.end():m.end() + 25])
        if (onceki and katla(onceki.group(1)) in adlar_nadir) or (sonraki and katla(sonraki.group(1)) in soyadlar):
            continue
        if s in soyadlar and s not in YER_KURUM and a not in YER_KURUM and s not in KISALTMALAR \
                and (a in adlar_nadir or not sozluk_sozcugu(a)):
            ar.append((m.start(), m.end()))
    for m in _GURCU.finditer(metin):
        ar.append((m.start(), m.end()))
    for m in _AKRABA_HITABI.finditer(metin):
        if katla(m.group(1)) in adlar_nadir and katla(m.group(1)) not in YER_KURUM:
            ar.append((m.start(1), m.end(1)))
    return ar


# Hitap ya da kişi rolü sözcüğünden sonra büyük harfle başlayan 2-3 sözcük ("Sayın Zerdeşt Ronahi", "Başvurucu Agop
# Papazyan"): ad listede olmasa da kişi sayılır. En az bir sözcük ad/soyad listesinde ya da sözlükte olmamalı; "Sayın Vali
# Yardımcısı" gibi sözlük öbeği, kurum ve yer adı girmez (09.11.2026 kırmızı takım)
_ROL_DAR = (r"sayin|sn\.|bay|bayan|dr\.|av\.|prof\.|doc\.|basvurucu|basvuran|sikayetci"
            r"|dilekce\s+sahibi|vatandas(?:imiz)?|ogrenci(?:miz)?|isci|danisman|katilimci|muhtar|ciftci"
            r"|uretici|yararlanici|hak\s+sahibi|kiraci|tanik|musteki|supheli|davaci|davali|mirasci")
_ROL_ONU = re.compile(r"(?<![a-z])(?:" + _ROL_DAR + r")[ \t]+")
# Geniş rol listesi (12.11.2026): belge sonu, şema kutusu ve görev dağılımındaki sözcükler ("Sorumlu: Zerdeşt Ronahi",
# "Hazırlayan Rojda Berzani", "Aracın şoförü …", "yüklenici adına …"); iki nokta da olabilir. Bu sözcükler mevzuat ve
# yönerge metninde çok geçer ("görevli emir verinceye", "Personel Zati Demirbaş Tabanca Satışı"), o yüzden yalnız ad
# listelerinde OLMAYAN adı yakalar: listedeki ad zaten genel ad tanımadan geçer, burada aranan sözlük dışı addır.
_ROL_GENIS = re.compile(
    r"(?<![a-z])(?:(?:sorumlu(?:su)?|hazirlayan|duzenleyen|onaylayan|kontrol\s+eden|inceleyen|imzalayan"
    r"|teslim\s+(?:eden|alan)|raportor(?:u)?|yetkili(?:si)?|temsilci(?:si)?|yurutucu(?:su)?"
    r"|koordinator(?:u)?|sofor(?:u)?|surucu(?:su)?|gorevli(?:si)?|personel(?:i)?|uzman(?:i)?"
    r"|muhendis(?:i)?|mimar(?:i)?|tekniker(?:i)?|teknisyen(?:i)?|memur(?:u)?|sekreter(?:i)?|mudur(?:u)?"
    r"|baskan(?:i)?|yardimcisi|uye(?:si)?|ogretmen(?:i)?|doktor(?:u)?|hekim(?:i)?|hemsire(?:si)?|hasta(?:si)?"
    r"|veli(?:si)?|yuklenici(?:si)?|muteahhit(?:i)?|taseron(?:u)?|esnaf(?:i)?|malik(?:i)?|sahibi|ortagi|avukat(?:i)?"
    r"|vekil(?:i)?|sanik|magdur|ihbarci|kursiyer|stajyer|abone(?:si)?|musteri(?:si)?|mukellef(?:i)?|borclu(?:su)?"
    r"|alacakli(?:si)?|kefil(?:i)?|ogrencisi|iscisi|danismani|muhtari|kiracisi|mirascisi"
    r"|esi|oglu|kizi|kardesi|annesi|babasi|yakini|adina)(?:[ \t]*[:：][ \t]*|[ \t]+)"
    r"|(?:" + _ROL_DAR + r")[ \t]*[:：][ \t]*)")
_BUYUK_SOZ = r"[A-ZÇĞİÖŞÜÂÊÎÔÛ][A-Za-zÇĞİÖŞÜçğıöşüÂÊÎÔÛâêîôû]+"
_ROL_ADI = re.compile(_BUYUK_SOZ + r"(?:[ \t]+" + _BUYUK_SOZ + r"){1,2}")


# Soyad listesinde de bulunan işlev sözcükleri ("İçin", "Doğru", "Bütün" soyadı vardır): geniş rol bağlamında sözlük dışı
# tek sözcüğün yanında durmaları öbeği ad yapmaz ("ÖĞRETMEN ONLARIN İYİLİKLERİ İÇİN", 12.11.2026 mevzuat ölçümü)
_ISLEV_SOZCUGU = frozenset("icin cok bir once dogru butun tum var ile gibi kadar gore daha her bu".split())


def satir_basi_ad_mi(deger: str, bilinen: bool = True) -> bool:
    """Bağlamı kişiyi gösteren (hitap, rol, ad sütunu) 2-3 büyük harfli sözcük kişi adı mı? Kurum, şirket ve yer adı
    değildir; en az bir sözcük ad/soyad listesinde ya da sözlük dışında olmalıdır ("Vali Yardımcısı" değil).
    bilinen=False (geniş rol bağlamı): listedeki ad tek başına yetmez; en az bir sözcük sözlük dışında olmalıdır."""
    sik, nadir, soyadlar = _ad_listeleri()
    sozler = [katla(x).strip("'’") for x in deger.split()]
    if len(sozler) < 2 or _KISI_DEGIL.search(" ".join(sozler)):
        return False
    if any(t in KURUM_SONEKI or _KURUM_KOKU.match(t) for t in sozler) or sozler[-1] in YER_KURUM | KISALTMALAR:
        return False
    if bilinen and any(t in sik or t in nadir or t in YAYGIN_ADLAR for t in sozler[:-1]):   # ilk sözcük(ler) bilinen ad
        return True
    disi = [t for t in sozler if 3 <= len(t) <= 11 and t not in KISALTMALAR and not sozluk_sozcugu(t)]
    if not bilinen:
        # yer adı taşıyan öbek ("Eskişehir Organize Sanayi") kişi değildir. Sözlük dışı tek sözcük, yanında ad ya da soyad
        # listesinden BAŞKA bir sözcük varsa addır ("Rojda Yılmaz"); "Kayak Merkezinde" gibi öbek ad değildir
        if any(t in YER_KURUM for t in sozler):
            return False
        return len(disi) >= 2 or (len(disi) == 1 and any(
            (t in sik or t in nadir or t in soyadlar) and t not in _ISLEV_SOZCUGU for t in sozler if t != disi[0]))
    # listede olmayan ad: en az iki sözcük sözlük dışında ve 3-11 harf ("Zerdeşt Ronahi"). Mevzuat ölçümü: tek sözlük dışı
    # sözcük ("Hizmetleri Uzmanlığına", "İşçi Alınmasında Uygulanacak Usul") ekli sözcüktür, ad değildir
    return len(disi) >= 2


# Ardından büyük harfli sözcük geliyorsa kişi adı beklenen hitap ve taraf rolleri ("işçi", "üretici", "öğrenci" değil)
_HITAP_ROL = re.compile(r"(?:sayin|sn\.|bay|bayan|dr\.|av\.|prof\.|doc\.|basvurucu|basvuran|sikayetci|musteki|supheli"
                        r"|davaci|davali|tanik|mirasci)\s")


def _hepsi_listede(deger: str) -> bool:
    """Bütün sözcükler ad ya da soyad listesinde mi ("Barış Çelik", "Güneş Kaya")? İkisi de sözlükte bulunan ad, ilk
    sözcük ad listesinde yoksa öbek sayılıyordu; hitap ya da taraf rolünden sonra bu kadarı yeter."""
    sik, nadir, soyadlar = _ad_listeleri()
    sozler = [katla(x).strip("'’") for x in deger.split()]
    if len(sozler) < 2 or _KISI_DEGIL.search(" ".join(sozler)):
        return False
    if any(t in KURUM_SONEKI or _KURUM_KOKU.match(t) or t in YER_KURUM or t in KISALTMALAR or t in HITAP
           or t in _ISLEV_SOZCUGU for t in sozler):
        return False
    return all(len(t) >= 3 and (t in soyadlar or t in sik or t in nadir or t in YAYGIN_ADLAR) for t in sozler)


def rol_sonrasi_ad_araliklari(metin: str) -> list:
    ar = []
    sik, nadir, soyad = _ad_listeleri()
    kat = katla_esit(metin)
    for m in _ROL_GENIS.finditer(kat):
        d = _ROL_ADI.match(metin, m.end())
        if not d:
            continue
        # Rol sözcüğünden sonra unvan sürüyorsa ("Sorumlu Şef Zerdeşt Ronahi") baştaki unvan sözcüğü ada katılmaz
        b = d.start()
        sozler = list(re.finditer(_BUYUK_SOZ, d.group(0)))
        while len(sozler) >= 3:
            t = katla(sozler[0].group(0))
            if t in sik or t in nadir or t in soyad or t in YAYGIN_ADLAR or not sozluk_sozcugu(t):
                break
            sozler = sozler[1:]
            b = d.start() + sozler[0].start()
        if satir_basi_ad_mi(metin[b:d.end()], bilinen=False):
            ar.append((b, d.end()))
    for m in _ROL_ONU.finditer(kat):
        d = _ROL_ADI.match(metin, m.end())
        if d and (satir_basi_ad_mi(d.group(0)) or (_HITAP_ROL.match(m.group(0)) and _hepsi_listede(d.group(0)))):
            ar.append((d.start(), d.end()))
            continue
        # küçük harfle yazılmış ad ("başvuran zerdeşt ronahi", 12.11.2026 4. tur): rol sözcüğünden sonra iki küçük harfli
        # sözcüğün ikisi de sözlük, yer ve kurum dışındaysa ya da ad/soyad listesindeyse kişi sayılır
        k = _KUCUK_IKI.match(metin, m.end())
        if k:
            sik, nadir, soyad = _ad_listeleri()
            a, b = katla(k.group(1)), katla(k.group(2))
            if all(x not in YER_KURUM and x not in KISALTMALAR and x not in KURUM_SONEKI for x in (a, b)) \
                    and (a in sik or a in nadir or not sozluk_sozcugu(a)) \
                    and (b in soyad or not sozluk_sozcugu(b)) and not (sozluk_sozcugu(a) and sozluk_sozcugu(b)):
                ar.append((k.start(), k.end()))
    return ar


_KUCUK_IKI = re.compile(r"([a-zçğıöşüâêîôû]{3,12})[ \t]+([a-zçğıöşüâêîôû]{3,14})(?![a-zçğıöşüâêîôû])")


# Güçlü kişi bağlamı (27.11.2026, açık sınama kümelerinde kaçan adlar): ardından neredeyse her zaman gerçek kişi gelen rol
# sözcükleri ("kişi", "aday", "sigortalı", "müvekkil", "Hakim", "Kefil", "Kimden:") ve adı doğrulayan ardıl ("… için
# TCKN", "… (T.C. Kimlik", "… adına kayıtlı"). Listede olmayan ad da alınır; değer sözlük sözcüklerinden oluşuyorsa
# ("Hasta Hakları Yönetmeliği", "Aday Öğretmen Yetiştirme") ya da kurum, yer adı taşıyorsa alınmaz. Unvan kısaltması
# ("Öğr.", "Prof. Dr.", "Arş. Gör.") ada katılmaz.
_GUCLU_ROL = re.compile(
    r"(?<![a-z])(?:ilgili[ \t]+kisi|kisi|aday|calisan|sigortali|muvekkil(?:imiz)?|hasta|vekil(?:i)?|personel|musteri"
    r"|(?:hesap|police|kart|ruhsat|arac)[ \t]+sahibi|hakim|katip|ihtar[ \t]+eden|ihtar[ \t]+edilen|karsi[ \t]+taraf"
    r"|vekalet[ \t]+veren|refakatci(?:si)?|kefil|kimden|kime|davaci|davali|tanik|bilirkisi|arabulucu|isci|ogrenci"
    r"|alici|gonderen|basvuran|basvurucu|mirasci|borclu|alacakli|veli(?:si)?|sanik|supheli|musteki|magdur"
    r"|(?:musterek[ \t]+)?cocugu)(?:[ \t]*[:：][ \t]*|[ \t]+)"
    # tutanak başlığındaki kurul rolü yalnız iki nokta ile ("Başkan: …", "Üye: …"); satır başında "SAYIN" ve alt satırdaki ad
    r"|(?m:^)[ \t]*(?:baskan|uye|raportor|zabit[ \t]+katibi|sekreter)[ \t]*[:：][ \t]*"
    r"|(?m:^)[ \t]*sayin[ \t]*\n[ \t]*")
_UNVAN_ONEKI = re.compile(r"(?:(?:Öğr|Ogr|Ögr|Prof|Doç|Doc|Dr|Av|Uz|Uzm|Arş|Ars|Gör|Gor|Okt|Çev|Cev|Op|Yrd|Müh|Muh|Mim"
                          r"|Öğrt|Ins|İnş)\.[ \t]*|(?:Bay|Bayan|Sayın|Sn\.)[ \t]+)+")
_GUCLU_SOZ = r"[A-ZÇĞİÖŞÜÂÊÎÔÛ][A-Za-zÇĞİÖŞÜçğıöşüÂÊÎÔÛâêîôû]+"
_GUCLU_DEGER = re.compile(_GUCLU_SOZ + r"(?:[ \t]{1,2}" + _GUCLU_SOZ + r"){0,3}")
# (?<![ \t]): eşleşme adın hemen ardından başlar; boşluk dizisinin ortasından denenmez (karesel geri izleme)
_AD_ONAYI = re.compile(
    r"(?<![ \t])(?:(?:['’][a-zçğıöşü]{1,5})?(?:[ \t]+i[cç]in[ \t]+|[ \t]*(?:,[ \t]*|\([ \t]*)?)(?:T\.[ \t]?C\.|TCKN|TC[ \t]+Kimlik|T\.C\.[ \t]*Kimlik)"
    r"|(?:['’][a-zçğıöşü]{1,5})?[ \t]+adına[ \t]+kayıtlı"
    r"|['’][a-zçğıöşü]{1,5}[ \t]+\d{1,2}[./]\d{1,2}[./]\d{4}[ \t]+tarihinde[ \t]+doğ"
    r"|[ \t]+ile[ \t]+görüş(?:tüm|tük|üldü)|[ \t]+ve[ \t]+ben[ \t]"
    r"|[ \t]+kartı[ \t]+\d)")
_ONAY_ONCESI = re.compile(r"(?:" + _GUCLU_SOZ + r"[ \t]+){0,3}" + _GUCLU_SOZ + r"$")
# Değeri yalnız kişi adı olan form alanı (iki nokta ile): sözlük sözcüğünden oluşan ad da alınır
_YALNIZ_AD_ALANI = re.compile(r"(?:hakim|katip|refakatci(?:si)?|kefil|ihtar[ \t]+eden|ihtar[ \t]+edilen"
                              r"|vekalet[ \t]+veren|bilirkisi|arabulucu)[ \t]*[:：]")
_SELAM = re.compile(r"(?<![a-z])(?:merhaba|sevgili|selam|degerli)(?:[ \t]*,)?[ \t]+(?:ben[ \t]+)?")
_ONAY_ROL_DISI = frozenset("talep kayit guncelleme not konu ozet sayin bay bayan ic metni dun bugun yarin gecen sevgili merhaba".split())
_AKADEMIK_UNVAN = re.compile(r"(?<![A-Za-zÇĞİÖŞÜçğıöşü])(?:(?:Prof\.|Doç\.|Dr\.|Uzm\.|Av\.|Op\.|Yrd\.[ \t]*Doç\.)[ \t]*)*"
                             r"(?:Prof\.|Doç\.|Dr\.|Uzm\.[ \t]*Dr\.|Av\.|Op\.[ \t]*Dr\.|Öğr\.[ \t]*(?:Üyesi|Gör\.)|Arş\.[ \t]*Gör\.)"
                             r"(?:[ \t]*Dr\.)?[ \t]+")
_AKRABA = ("abi", "abla", "amca", "teyze", "yenge", "hoca", "hanim", "bey", "usta", "dayi", "hala", "eniste", "agabey",
           "kardes", "dede", "nine", "anne", "baba")
# akrabalık sözünün hâl ekleri ("abiye", "hanıma", "hocaya", "teyzeyle"); "beyanı", "beyaz" gibi sözcük girmez
_AKRABA_EKI = frozenset("e a ye ya i yi u yu nin nun in un nden ndan den dan le la yle yla ler lar cim cigim ciyim".split())
_KUCUK_HITAPLI = re.compile(r"(?<![A-Za-zÇĞİÖŞÜçğıöşüâêîôû'’])([a-zçğıöşüâêîôû]{3,12})(?=[ \t]+([a-zçğıöşü]{3,10})(?![a-zçğıöşü]))")
_KUCUK_KESMELI = re.compile(r"(?<![A-Za-zÇĞİÖŞÜçğıöşüâêîôû'’])([a-zçğıöşüâêîôû]{3,12})['’][a-zçğıöşü]{1,5}(?![a-zçğıöşü])")
_BUYUK_KESMELI = re.compile(r"(?<![A-Za-zÇĞİÖŞÜçğıöşüâêîôû'’])([A-ZÇĞİÖŞÜ][a-zçğıöşüâêîôû]{2,11})['’][a-zçğıöşü]{1,5}(?![a-zçğıöşü])")
_KESMELI_DISI = frozenset("gunes ay dunya yildiz deniz kurban ramazan bayram cuma pazar zafer cumhuriyet hilal san"
                          .split()) | frozenset(HITAP) | frozenset(IL_ADLARI)
# katlanmış sözcük sonunda kurum ve işlem adına özgü çekim: -lığı/-lığına, -lıkça, -masında, -leri/-lerine, -süne
# küçük harfli kesmeli sözcükte yalnız hitap, il adı ve eski yazım dışlanır ("deniz'e haber ver" ad sayılır)
_KESMELI_KUCUK_DISI = frozenset(["san"]) | frozenset(HITAP) | frozenset(IL_ADLARI)
# akrabalık sözünden önce gelen belirteç ad değildir ("aynı anne", "başka abi")
_BELIRTEC = frozenset("ayni baska diger her hic yeni eski genc yasli buyuk kucuk ilk son iyi kotu oz cok tum bazi".split())
_EKLI_KURUM = re.compile(r"(?:l[iu]g[iu](?:n[ae])?|l[iu]kc[ae]|m[ae]s[iu]nd[ae]|l[ae]ri(?:n[ae])?|s[iu]n[ae])$")
# zaman damgasız sohbet satırı "Ad: …", büyük harfli ad + hitap, "ad ile/ve ad"
_AYRIK_EK = re.compile(r"(?<![\wÇĞİÖŞÜçğıöşü'’])([a-zçğıöşü]{3,12})[ \t]+(ya|ye|yı|yi|yu|yü|a|e|ı|i|u|ü|nin|nın|nun|nün)"
                       r"(?=[ \t]+[a-zçğıöşü])")
_ERMENI_AD = re.compile(r"(?<![\wÇĞİÖŞÜçğıöşü])([A-ZÇĞİÖŞÜ][a-zçğıöşü]{2,12})[ \t]+([A-ZÇĞİÖŞÜ][a-zçğıöşü]{1,11}[bcçdfgğhjklmnprsştvz]yan)"
                        r"(?![a-zçğıöşü])")
_KONUSMACI = re.compile(r"(?m)^[ \t]*([A-ZÇĞİÖŞÜ][a-zçğıöşü]{2,14})[ \t]*:[ \t]+\S")
_ETIKET_SOZCUGU = frozenset("konu tarih saat adres tel telefon sayi ek ilgi kimden kime yer durum aciklama sonuc karar"
                            " ozet gerekce gonderen alici imza onay not soru cevap yanit".split())
_BUYUK_HITAPLI = re.compile(r"(?<![\wÇĞİÖŞÜçğıöşü'’])([A-ZÇĞİÖŞÜ][a-zçğıöşü]{2,14})[ \t]+([a-zçğıöşü]{3,12})(?![\wçğıöşü])")
_AD_ILE_AD = re.compile(r"(?<![\wÇĞİÖŞÜçğıöşü])([A-Za-zÇĞİÖŞÜçğıöşü]{3,14})[ \t]+(ile|ve|İLE|VE|Ile|Ve)[ \t]+"
                        r"([A-Za-zÇĞİÖŞÜçğıöşü]{3,14})(?![\wÇĞİÖŞÜçğıöşü])")
# kurum adının başındaki sıfat: rol sözcüğünden sonra gelirse ad değil kurum adıdır ("Personel Genel Müdürü")
_KURUM_SIFATI = frozenset("genel adli birinci ikinci ucuncu kamu merkez merkezi il ilce bolge ulusal ozel devlet yuksek"
                          " daire mali idari hukuk insan ust alt sosyal milli toplam".split())
_SOYAD_BUYUK_AD = re.compile(r"(?<![A-Za-zÇĞİÖŞÜçğıöşü])([A-ZÇĞİÖŞÜ]{2,15})[ 	]([A-ZÇĞİÖŞÜ][a-zçğıöşü]{1,14})(?![A-Za-zÇĞİÖŞÜçğıöşü])")
_SOYAD_VIRGUL_AD = re.compile(r"(?<![A-Za-zÇĞİÖŞÜçğıöşü])([A-ZÇĞİÖŞÜ]{2,15}),[ \t]*([A-ZÇĞİÖŞÜ]{2,15})"
                              r"(?=[ \t]*(?:$|\n|[-;|\t]|\r))", re.M)
_IMZA_ONU = re.compile(r"(?im)^[ \t]*(?:saygilarimla|saygilarimizla|sevgilerimle|sevgiler|iyi[ \t]+calismalar)[ \t]*[,.]?[ \t]*\n[ \t]*")
_KATILIMCI = re.compile(r"(?im)(?<![a-z])(?:katilimcilar|katilanlar|hazir[ \t]+bulunanlar|toplantiya[ \t]+katilanlar)[ \t]*[:：][ \t]*")
_SOHBET_DISI = frozenset("not konu bot sistem hata uyari bilgi error warning info debug admin yonetici grup".split())


def _guclu_deger(metin: str, b: int, e: int, serbest: bool = False):
    """metin[b:e] güçlü bağlamdan sonra kişi adı olabilir mi? Uygunsa (b, e) aralığını, değilse None verir.
    Sondaki hitap ("Hanım", "Bey") ada katılmaz. serbest: değeri yalnız ad olan form alanında ("Hakim :", "Kefil:")
    sözlük sözcüklerinden oluşan iki üç sözcüklük ad da alınır ("Besin ŞAMA")."""
    sik, nadir, soyadlar = _ad_listeleri()
    sozler = list(re.finditer(_GUCLU_SOZ, metin[b:e]))
    sonraki = _SOZCUK.search(metin, e)
    hitapli = bool(sonraki) and metin[e:sonraki.start()].strip(" \t") == "" and katla(sonraki.group(0)) in HITAP
    while sozler and katla(sozler[-1].group(0)) in HITAP:
        sozler = sozler[:-1]
        hitapli = True
    if not sozler:
        return None
    e = b + sozler[-1].end()
    kat = [katla(x.group(0)).strip("'’") for x in sozler]
    if _KISI_DEGIL.search(" ".join(kat)) or any(t in KURUM_SONEKI or _KURUM_KOKU.match(t) or t in KISALTMALAR
                                                 or t in _ISLEV_SOZCUGU for t in kat):
        return None
    if kat[-1] in YER_KURUM and kat[-1] not in soyadlar:
        return None
    adsi = [t in sik or t in nadir or t in soyadlar or t in YAYGIN_ADLAR or (len(t) >= 3 and not sozluk_sozcugu(t))
            for t in kat]
    if len(kat) == 1:
        t = kat[0]
        if sozler[0].group(0).isupper() and len(t) <= 4:
            return None
        if hitapli and len(t) >= 3 and t not in YER_KURUM:           # "Merhaba Lavin Hanım"
            return b, e
        if t in sik or t in nadir or t in YAYGIN_ADLAR or (3 <= len(t) <= 14 and not sozluk_sozcugu(t) and t not in YER_KURUM):
            return b, e
        return None
    if serbest and len(kat) <= 3 and not any(t in YER_KURUM for t in kat):
        return b, e
    # en az biri ad gibi, son sözcük sözlük sözcüğüyse soyad listesinde olmalı ("Aday Öğretmen Yetiştirme" değil)
    if not any(adsi) or (not adsi[-1]):
        return None
    if all(t in YER_KURUM for t in kat):
        return None
    return b, e


def guclu_baglam_ad_araliklari(metin: str) -> list:
    kat = katla_esit(metin)
    ar = []
    for m in list(_GUCLU_ROL.finditer(kat)) + [(x, True) for x in _SELAM.finditer(kat)]:
        m, selam = (m if isinstance(m, tuple) else (m, False))
        j = m.end()
        u = _UNVAN_ONEKI.match(metin, j)
        if u:
            j = u.end()
        d = _GUCLU_DEGER.match(metin, j)
        if not d:
            continue
        b, e = d.start(), d.end()
        # ilk sözcük ad listesinde olmalı: selamda ("Değerli Kağıtlar Kanunu", "Merhaba, Microsoft Outlook hesabınız"),
        # iki noktasız rolde ("Personel Uzmanlığına", "İşçi Alınmasında", "çocuğu Türktür") ve tek sözcüklü değerde
        # ("Aday: Başkanlıkça"). Ardından hitap gelen ya da değeri satır sonu/noktalamayla biten selam istisnadır.
        iki_nokta = ":" in kat[m.start():m.end()] or "：" in kat[m.start():m.end()]
        ilk = katla(d.group(0).split()[0])
        ad_listede = ilk in YAYGIN_ADLAR or ilk in _ad_listeleri()[0] or ilk in _ad_listeleri()[1]
        ardi = re.match(r"[ \t]+(\S+)", metin[e:e + 30])
        hitapli = bool(ardi and katla(ardi.group(1)).rstrip(",.;!") in HITAP) or bool(u)
        # iki noktasız rolde tek sözlük sözcüğü ad sayılmaz ("Kamu Personel Bilgi Sistemi")
        if not selam and not iki_nokta and not u and len(d.group(0).split()) == 1 and sozluk_sozcugu(ilk):
            continue
        # iki noktasız rolde ilk sözcük listede olmayan sözlük sözcüğü ya da rol kökü ise kurum adıdır
        # ("Personel Genel Müdürü", "vekili Adlî Tıp Kurulu", "Çalışan Personelin Kılık ve Kıyafetine")
        # "İzmir Katip Çelebi Üniversitesi": kâtip yalnız iki nokta ile rol; değerin ardındaki kurum eki ad değildir
        sonraki = re.match(r"\s+(\S+)", metin[e:e + 40])
        if not selam and not iki_nokta and (kat[m.start():m.end()].strip().startswith("katip") or (
                sonraki and katla(sonraki.group(1)).rstrip(",.;") in KURUM_SONEKI)):
            continue
        if not selam and not iki_nokta and not u and (
                (ilk in _KURUM_SIFATI and not ad_listede)
                or ilk.startswith(("personel", "isci", "calisan", "memur", "ogrenci", "hasta", "musteri"))):
            continue
        ekli_kurum = any(_EKLI_KURUM.search(katla(x)) for x in d.group(0).split())
        if not ad_listede and not hitapli:
            if selam and metin[e:e + 1] not in ("", ",", ".", ";", "!", "\n"):
                continue
            if not selam and len(d.group(0).split()) == 1 and (not iki_nokta or ekli_kurum):
                continue
        # kurum adına özgü çekimli sözcük ("Personel Statüsüne Geçirilmeleri", "Hizmetleri Uzmanlığına") ad değildir
        if not selam and not u and ekli_kurum:
            continue
        # "Hasta: Lavin Karadereli   Protokol: …": değerin ardındaki etiket sözcüğü ada katılmaz
        if metin[e:e + 3].lstrip(" \t").startswith((":", "：")):
            son = list(re.finditer(_GUCLU_SOZ, metin[b:e]))
            if len(son) < 2:
                continue
            e = b + son[-2].end()
        r = _guclu_deger(metin, b, e, serbest=bool(_YALNIZ_AD_ALANI.fullmatch(kat[m.start():m.end()].rstrip(" \t"))))
        if r:
            ar.append(r)
    for m in _IMZA_ONU.finditer(kat):
        d = re.compile(_GUCLU_SOZ + r"(?:[ \t]{1,2}" + _GUCLU_SOZ + r"){1,3}[ \t]*(?=\n|$)").match(metin, m.end())
        if d:
            r = _guclu_deger(metin, d.start(), d.end())
            if r:
                ar.append(r)
    for m in _KATILIMCI.finditer(kat):
        satir_sonu = metin.find("\n", m.end())
        satir_sonu = len(metin) if satir_sonu < 0 else satir_sonu
        for p in re.finditer(r"[^,;\n]+", metin[m.end():satir_sonu]):
            b = m.end() + p.start() + (len(p.group(0)) - len(p.group(0).lstrip()))
            d = _GUCLU_DEGER.fullmatch(metin, b, m.end() + p.start() + len(p.group(0).rstrip()))
            if d:
                r = _guclu_deger(metin, d.start(), d.end())
                if r:
                    ar.append(r)
    for m in _AD_ONAYI.finditer(metin):
        o = _ONAY_ONCESI.search(metin, max(0, m.start() - 80), m.start())
        if not o:
            continue
        b = o.start()
        sozler = list(re.finditer(_GUCLU_SOZ, o.group(0)))
        # baştaki rol, unvan ya da sıradan sözcük ada katılmaz ("Müvekkil Nasiba Türk", "Talep Ahmet Kaya")
        while len(sozler) > 1:
            t = katla(sozler[0].group(0))
            if not (t in _ONAY_ROL_DISI or _GUCLU_ROL.fullmatch(t + " ")):
                break
            sozler = sozler[1:]
        b = o.start() + sozler[0].start()
        u = _UNVAN_ONEKI.match(metin, b)
        if u and u.end() < o.end():
            b = u.end()
        r = _guclu_deger(metin, b, o.end())
        if r:
            ar.append(r)
    sik, nadir, soyadlar = _ad_listeleri()
    # akademik ve meslek unvanından sonra gelen ad ("Dr. Öğr. Üyesi Gonca Tekin", "Av. Nurhayet Demir")
    for m in _AKADEMIK_UNVAN.finditer(metin):
        d = _GUCLU_DEGER.match(metin, m.end())
        if d:
            r = _guclu_deger(metin, d.start(), d.end(), serbest=True)
            if r:
                ar.append(r)
    # küçük harfli ad + akrabalık ya da hitap sözü ("ali abi", "nurcan hanıma", "kevork usta"); ad ad listesinde olmalı
    for m in _KUCUK_HITAPLI.finditer(metin):
        k = katla(m.group(1))
        if (k in sik or k in YAYGIN_ADLAR) and k not in YER_KURUM and k not in _ISLEV_SOZCUGU \
                and k not in _BELIRTEC \
                and any(katla(m.group(2)) in (x, x + "m") or (katla(m.group(2)).startswith(x)
                        and katla(m.group(2))[len(x):] in _AKRABA_EKI) for x in _AKRABA):
            ar.append((m.start(1), m.end(1)))
    # kesme işaretli küçük harfli ad ("umut'u ararım", "deniz'e haber ver"): özel ad olduğu kesmeden belli
    for m in _KUCUK_KESMELI.finditer(metin):
        k = katla(m.group(1))
        if (k in sik or k in nadir or k in YAYGIN_ADLAR) and k not in YER_KURUM and k not in _KESMELI_KUCUK_DISI \
                and k not in _AD_DISI_ANLAM and k not in _IL_SOYAD:
            ar.append((m.start(1), m.end(1)))
    # kesme işaretli büyük harfli tek ad ("Barış'a ulaşamadım", "Ümit'le konuştum"): ad listesinde olmalı; tarihî ad,
    # yer ve gök cismi ("Atatürk'ün", "Güneş'in") girmez
    for m in _BUYUK_KESMELI.finditer(metin):
        k = katla(m.group(1))
        if (k in sik or k in nadir or k in YAYGIN_ADLAR) and k not in YER_KURUM and k not in _KESMELI_DISI \
                and k not in _AD_DISI_ANLAM and k not in _IL_SOYAD and not any(t in k for t in TARIHI_ADLAR):
            ar.append((m.start(1), m.end(1)))
    # büyük harfli soyad, ad listesi ("YILMAZ, KEMAL", "DEMİR, AYŞE - ÖZTÜRK, ...")
    for m in _SOYAD_VIRGUL_AD.finditer(metin):
        a, b = katla(m.group(1)), katla(m.group(2))
        if a in soyadlar and (b in sik or b in nadir or b in YAYGIN_ADLAR) and a not in KISALTMALAR \
                and a not in YER_KURUM and b not in YER_KURUM:
            ar.append((m.start(1), m.end(2)))
    # resmî listede "SOYAD Ad" ("DEMİR Hülya", "ÇELİK Fatma"): büyük harfli soyad + listede olan ad; ardından kurum eki gelmez
    for m in _SOYAD_BUYUK_AD.finditer(metin):
        a, b = katla(m.group(1)), katla(m.group(2))
        if a in soyadlar and (b in sik or b in nadir or b in YAYGIN_ADLAR) and a not in KISALTMALAR \
                and a not in YER_KURUM and b not in YER_KURUM and b not in _ISLEV_SOZCUGU and a != b \
                and b not in IL_ADLARI:
            ardi = re.match(r"[ \t]+(\S+)", metin[m.end():m.end() + 40])
            if ardi and (katla(ardi.group(1)) in KURUM_SONEKI or _KURUM_KOKU.match(katla(ardi.group(1)))):
                continue
            ar.append((m.start(1), m.end(2)))
    for m in _SOHBET.finditer(metin):
        sz = [katla(x) for x in m.group(1).split()]
        if len(sz) in (2, 3) and m.group(1)[:1].isupper():
            r = _guclu_deger(metin, m.start(1), m.end(1))
            if r:
                ar.append(r)
            continue
        if len(sz) == 1 and m.group(1)[:1].isupper() and not m.group(1).isupper() and 3 <= len(sz[0]) <= 15 \
                and not sozluk_sozcugu(sz[0]) and sz[0] not in _SOHBET_DISI and sz[0] not in YER_KURUM:
            ar.append((m.start(1), m.end(1)))
    # zaman damgasız sohbet ("Cem: gelirim", "Nazlı: aşı randevusu"): metinde en az iki "Ad:" satırı varsa
    # listede olan konuşmacı adı alınır; etiket sözcükleri (Konu:, Not:, Adres:) girmez
    konusmaci = list(_KONUSMACI.finditer(metin))
    kadlar = Counter(katla(m.group(1)) for m in konusmaci)
    listede = sum(1 for k in kadlar if k in sik or k in nadir or k in YAYGIN_ADLAR)
    # tanım listesi ("Atık: …", "Gün: …") değil sohbet: en az biri tekrar eder, yarısı ad listesinde
    if len(kadlar) >= 2 and max(kadlar.values()) >= 2 and listede * 2 >= len(kadlar):
        for m in konusmaci:
            k = katla(m.group(1))
            if (k in sik or k in nadir or k in YAYGIN_ADLAR) and k not in _SOHBET_DISI and k not in _ETIKET_SOZCUGU \
                    and k not in YER_KURUM and k not in IL_ADLARI:
                ar.append((m.start(1), m.end(1)))
    # büyük harfli ad + hitap/akrabalık ("Gül abla", "Kılıç usta", "Toprak bey"); ardından yer sözcüğü gelmez
    for m in _BUYUK_HITAPLI.finditer(metin):
        k, h = katla(m.group(1)), katla(m.group(2))
        if not ((k in sik or k in nadir or k in YAYGIN_ADLAR or k in soyadlar) and k not in YER_KURUM
                and k not in IL_ADLARI and k not in _KESMELI_DISI and k not in _ISLEV_SOZCUGU):
            continue
        if not any(h in (x, x + "m") or (h.startswith(x) and h[len(x):] in _AKRABA_EKI) for x in _AKRABA):
            continue
        ardi = re.match(r"[ \t]+(\S+)", metin[m.end():m.end() + 30])
        if ardi and (katla(ardi.group(1)) in YER_KURUM or katla(ardi.group(1)) in KURUM_SONEKI
                     or _KURUM_KOKU.match(katla(ardi.group(1))) or re.match(r"(?:cadde|sokak|sk|cd|mahalle|bulvar)",
                                                                           katla(ardi.group(1)))):
            continue
        ar.append((m.start(1), m.end(1)))
    # "ile"/"ve" ile bağlı iki ad ("mehmet ile aysegul", "SERDAR VE NAZAN"): ikisi de sık ad, sözlük sözcüğü değil
    for m in _AD_ILE_AD.finditer(metin):
        ks = [katla(m.group(1)), katla(m.group(3))]
        aday = all((k in sik or k in YAYGIN_ADLAR) and k not in YER_KURUM and k not in IL_ADLARI
                   and k not in _ISLEV_SOZCUGU and k not in _AD_DISI_ANLAM and k not in _BELIRTEC for k in ks)
        gundelik = any(k in _KESMELI_DISI for k in ks)          # "Güneş ve Ay", "Deniz ile Umut"
        kesin = aday and not gundelik and not any(sozluk_sozcugu(k) for k in ks)
        if aday and not kesin:
            # biri sözlük sözcüğü olan çift ("mehmet ile selin", "Deniz ile Umut … hazırladı"): biri kesin ad ya da
            # ikisi de büyük harfle yazılıp cümlede kişi yüklemi geliyor olmalı; ardından büyük harfli sözcük gelmez
            # ("Deniz ile Umut Vakfı")
            ardi_b = re.match(r"[ \t]+(\S)", metin[m.end():m.end() + 4])
            buyuk = all(x[:1].isupper() and not x.isupper() for x in (m.group(1), m.group(3)))
            kesin = not (ardi_b and ardi_b.group(1).isupper()) and (
                (not gundelik and any(not sozluk_sozcugu(k) for k in ks)
                 and (buyuk or (m.group(1).islower() and any(k in YAYGIN_ADLAR or k in _cok_yaygin_adlar() for k in ks))))
                or (buyuk and _kucuk_ad_baglami(metin, m.end())))
        if kesin:
            # ardından küçük harfli çoğul ad ya da "gibi" gelen çift cins addır ("Dicle ve Fırat nehirleri", "kartal ve çakır gibi")
            ardi = re.match(r"[ \t]+(\S+)", metin[m.end():m.end() + 30])
            if ardi and ardi.group(1)[:1].islower() and (re.search(r"l[ae]r[iı]\W*$", ardi.group(1))
                                                        or katla(ardi.group(1)).rstrip(",.;") == "gibi"):
                continue
            ar.append((m.start(1), m.end(1)))
            ar.append((m.start(3), m.end(3)))
    # sohbette ayrık yazılmış hâl eki ("nazli ya sor", "savas a mesaj at", "ayse ye ver"): küçük harfli ad, ad listesinde
    for m in _AYRIK_EK.finditer(metin):
        k, ek = katla(m.group(1)), katla(m.group(2))
        if not ((k in sik or k in YAYGIN_ADLAR) and k not in YER_KURUM and k not in IL_ADLARI and k not in _ISLEV_SOZCUGU
                and k not in _BELIRTEC and k not in HITAP and k not in _AD_DISI_ANLAM and len(k) >= 4):
            continue
        if ek == "ya" and re.match(r"[ \t]+da\b", metin[m.end():m.end() + 5]):
            continue
        if sozluk_sozcugu(k) and k not in YAYGIN_ADLAR and k not in _cok_yaygin_adlar():
            continue
        unlu = k[-1] in "aeiou"
        if (ek[:1] == "y" or ek in ("nin", "nun")) != unlu:      # "nazli ya", "savas a": ünlü uyumuna göre ek
            continue
        ar.append((m.start(1), m.end(1)))
    # Ermenice soyadı (-yan, -ian): önünde büyük harfli ad ("Ani Hakobyan", "Marine Sahakyan")
    for m in _ERMENI_AD.finditer(metin):
        k = katla(m.group(1))
        if (k in sik or k in nadir or k in YAYGIN_ADLAR or not sozluk_sozcugu(k)) and k not in YER_KURUM \
                and not sozluk_sozcugu(katla(m.group(2))):
            ar.append((m.start(1), m.end(2)))
    return ar


# Ticaret unvanı sözcükleri (denetim ayarı, firma_haric): adın hemen ardından en çok iki sözcük sonra gelirse
_FIRMA_SOZCUGU = re.compile(r"[ \t]*(?:[a-z0-9.&-]+[ \t]+){0,2}(?:insaat|ltd|limited|sti|sirketi|a\.?s\b|anonim|tic\b|tic\."
                            r"|ticaret|san\b|san\.|sanayi|gida|tasimacilik|nakliyat|turizm|otomotiv|elektrik|muhendislik"
                            r"|mimarlik|danismanlik|matbaa|kirtasiye|temizlik|guvenlik|yapi|enerji|petrol|akaryakit|kollektif"
                            r"|komandit|ve\s+ortaklari|ortakligi|isletmesi|ticarethanesi)")


# Tüzel kişi hukuki biçimi: anonim, limited şirket ve kooperatif unvanı kişisel veri değildir (6698 m.3/1-d gerçek kişi
# verisini korur). Şahıs firması, kollektif ve komandit şirket unvanındaki ad ortağın adıdır, maskelenmeye devam eder.
# Adın ardından aynı satırda en çok 6 sözcük sonra gelmelidir ("… Madencilik San. ve Tic. A.Ş.").
# Ad ile hukuki biçim arasındaki sözcükler unvan sözcüğüdür: büyük harfle ya da rakamla başlar veya 've', '&' olur.
# Küçük harfli fiil ("katıldı ve ABC A.Ş.") ya da cümle sonu ("katıldı.") unvanı keser. Ada boşluksuz bitişen büyük
# harfli kısaltma ("…YILMAZ.YAT.SAN VE TİC. A.Ş.", 17.11.2026) unvan sözcüğüdür.
_TUZEL_SOZCUK = re.compile(r"[ \t]*(?:ve|VE|&|\.?[A-ZÇĞİÖŞÜ0-9][^\s!?:;,]*)(?=[ \t])")
_TUZEL_BICIM = re.compile(r"[ \t]*(?:anonim[ \t]+sirket|limited[ \t]+sirket|ltd\b|kooperatif)")
_TUZEL_AS = re.compile(r"[ \t]*A\.?[ \t]?Ş\.?(?![A-Za-zÇĞİÖŞÜçğıöşü])")


_BITISIK_AD = re.compile(r"([A-ZÇĞİÖŞÜ][a-zçğıöşü]{2,})([A-ZÇĞİÖŞÜ][A-ZÇĞİÖŞÜ]{2,}|[A-ZÇĞİÖŞÜ][a-zçğıöşü]{2,})$")


# Özel ada kesme işareti konmadan eklenen hâl ve çoğul ekleri (katlanmış): "Ronahinin", "Berzaniye", "Kayalar"
AD_EKI = frozenset("nin nun in un ye ya e a yi yu i u den dan ten tan de da te ta le la yle yla ler lar lerin larin "
                   "lere lara gil giller".split())
_AD_ONU = frozenset("dr prof doc av uzm sn sayin bay bayan op yrd ogr gor muh mim".split())


def _ek_uyumlu(t: str, ek: str) -> bool:
    """Ek, adın son ünlüsüyle ünlü uyumuna giriyor mu (katlanmış yazım)? "İskender" adından "İskenderun" çıkmaz: ekin
    ünlüsü e ya da i olmalıdır. Katlama ı-i, o-ö, u-ü ayrımını sildiği için yalnız kesin uyumsuzluk elenir: a'dan sonra
    e ve u, e'den sonra a ve u, i'den sonra u, o ya da u'dan sonra i. İnce l ya da t ile biten ad ("Kemal'e",
    "Şefkat'e") a'dan sonra e de alır (389 metinlik ölçüm, 12.11.2026)."""
    son = next((c for c in reversed(t) if c in "aeiou"), "")
    ilk = next((c for c in ek if c in "aeiou"), "")
    if not son or not ilk or ek.startswith("gil"):
        return True
    if son == "a":
        return ilk in "ai" or (ilk == "e" and t.endswith(("al", "at")))
    if son == "e":
        return ilk in "ei"
    return ilk != ("u" if son == "i" else "i")


def ad_ekli(k: str, t: str) -> bool:
    """k sözcüğü t adının kendisi ya da hâl eki almış biçimi mi (ikisi de katlanmış)."""
    return k == t or (k.startswith(t) and k[len(t):] in AD_EKI and _ek_uyumlu(t, k[len(t):]))


def yayilim_demeti(deger: str):
    """Belge içi ad yayılımı (12.11.2026): kişi adı olarak maskelenen değerden, belgenin öteki yerlerinde aranacak sözcük
    demeti (katlanmış) ya da None. "Adı Soyadı: Rojda Berzani" satırında tanınan ad, alt paragrafta bağlamsız geçtiğinde
    ("Rojda Berzani'nin başvurusu …") açık kalıyordu. Demet 2-4 sözcüktür; hitap ve kısaltma ("Dr.", "Bey") demete
    girmez. Yer ya da kurum sözcüğü taşıyan değer ve tümü sıradan sözcük olan değer ("Müdür Yardımcısı") yayılmaz."""
    sik, nadir, soyadlar = _ad_listeleri()
    sozler = [k for k in (katla(x) for x in _SOZCUK.findall(deger or ""))
              if k not in KISALTMALAR and k not in HITAP and k not in _AD_ONU]
    if not 2 <= len(sozler) <= 4 or any(len(t) < 2 for t in sozler):
        return None
    if any(t in YER_KURUM or t in KURUM_SONEKI or _KURUM_KOKU.match(t) for t in sozler):
        return None
    listede = [t in sik or t in nadir or t in soyadlar or t in YAYGIN_ADLAR for t in sozler]
    # Kişi etiketinin değeri her zaman kişi değildir ("Personel: İş Önlüğü", "Başvuru sahibi: Durak Ulaşım Filo
    # Hizmetleri Limited Şirketi"). Böyle bir değer o satırda maskelenir ama belgeye yayılmaz: listede olmayan iki
    # harfli sözcük ya da listede olmayan iki sıradan sözcük taşıyan değer kişi adı sayılmaz (389 metinlik ölçüm)
    if any(len(t) < 3 and not l for t, l in zip(sozler, listede)) \
            or sum(1 for t, l in zip(sozler, listede) if not l and sozluk_sozcugu(t)) >= 2:
        return None
    if not any(l or not sozluk_sozcugu(t) for t, l in zip(sozler, listede)):
        return None
    return tuple(sozler)


def yayilim_tek(demet, guvenli: bool = True):
    """Demetin tek başına da aranacak sözcüğü (soyad: "Berzani ek süre istemiştir") ya da None. Son sözcük alınır; en az
    dört harfli olmalı, sıradan sözcük ("Kaya", "Demir"), sık ad, yer ve kurum sözcüğü olmamalıdır.
    guvenli=False (ad yalnız genel kuralla, bağlamsız tanındı): sözcük soyad listesinde değilse tek başına yayılmaz.
    Genel kuralın yanlış alarmı ("Beyaz Rusya Cumhuriyeti", "Zafer Bayramıdır", satır sonunda bölünmüş "Celal Bayar
    Üniver-", "… Bankasına") belgeye tek sözcükle onlarca kez yayılıyordu (12.11.2026 mevzuat ölçümü). Sözlük dışı
    olmak soyad olmanın güvenilir işareti değildir: ekli sözcüklerin çoğu sözlükte çözülemez."""
    sik, _, soyadlar = _ad_listeleri()
    t = demet[-1]
    if len(t) < 4 or siradan_sozcuk(t) or _tek_disi(t):
        return None
    return t if guvenli or t in soyadlar else None


_KESME_IMI = "'’ʼ`´"
# Ad ya da soyad da olan il ve eski il adları: YER_KURUM'da bilerek yoktur ("Aydın YILMAZ" tanınsın diye). Soyad olarak
# tek başına yayılmaz: "Mehmet Aydın başvurdu" cümlesinden sonra "Aydın ilinde", "Aydın'da" maskeleniyordu.
_IL_SOYAD = frozenset(katla(x) for x in """Adıyaman Aydın Batman Bayburt Bursa Çorum Denizli Düzce Hatay İzmir Karaman
Konya Mersin Ordu Sakarya Tokat Yozgat Maraş Antep İzmit Adapazarı İçel""".split())
# Ad listesinde de bulunan ama tek başına yazıldığında çoğu kez kişi olmayan sözcükler (ay, bayram, din, nehir, bölge,
# ilçe): tek başına yayılmaz ve yalın ad notuna girmez. "Sayın Ramazan Kaya" yazılan belgede "Ramazan ayında" silinmesin.
_AD_DISI_ANLAM = frozenset("""ramazan kurban zafer bayram recep saban muharrem safer sevval mevlut mevlit kadir berat
mirac regaip nevruz islam arap dicle firat aras meric tuna seyhan ceyhan asya ege toros kafkas ural altay anadolu trakya
fethiye selcuk beyazit fatih sultan mevlana cumhur medine suriye tugay server imdat sehriye ihsaniye""".split())
# Tek başına aranan soyadın ardından gelirse sözcük yer adıdır ("Çınar ilçesinde", "Yıldız köyü")
_YER_ARDI = re.compile(r"(?:il(?:i|in|inde|inden|ine|imiz\w*)?|ilce\w*|koy(?:u|un)\w*|belde\w*|kasaba\w*|mahalle\w*)$")


def yayilim_kesmeli(demet, guvenli: bool = True):
    """yayilim_tek'in sıradan sözcük olduğu için vermediği soyad ("Kaya", "Demir", "Yıldız", "Can") ya da None. Böyle
    bir soyad her yerde aranmaz; yalnız özel ad olduğunu yazımın gösterdiği yerde aranır (ozel_ad_yazimi). En yaygın
    soyadların çoğu sözlük sözcüğüdür. Ay, gün, yer ve kurum sözcüğü ("29 Ekim'de", "Ankara'da") alınmaz.
    guvenli=False (ad bağlamsız tanındı): sözcük soyad listesinde olmalıdır ("Beyaz Rusya … Rusya'nın" yayılmaz)."""
    _, _, soyadlar = _ad_listeleri()
    t = demet[-1]
    if _tek_disi(t):
        return None
    return t if guvenli or t in soyadlar else None


# Mevzuat sözlüğünde bulunmayan, ad ya da soyad olarak da kullanılan gündelik sözcükler (katlanmış). Tek başına
# yazıldığında kişi mi sözcük mü olduğu yazımdan anlaşılır; sözlük yalnız mevzuat dağarcığını taşıdığı için elle tutulur.
_GUNLUK_SOZCUK = frozenset("""umut gul bahar pinar irmak cinar ozan sevgi sevinc mutlu ulku gonul erdem bilge ozlem
hasret umit kader nazli narin han efe sahin sedef mercan sumbul nergis menekse yasemin funda cigdem seher safak devrim
evren ufuk kudret ihsan hikmet ilham hurriyet nimet pembe satilmis guler ugur engin duygu cihan mert nil oya cem baris
savas gunes aslan arslan kurt kartal kaplan bozkurt ay su ak al at er turk ok yay tatli tuzlu karanlik kizil boz mor
aba abi adak adsiz akin alay ant asa asci asik atak atlas atmaca avci ayva azgin bacak badem bakkal balci balkan
bardak barut batak bay bayir bereket bilek bocek bodur bogaz bol bolluk boluk boncuk borazan boyaci bugday bulanik
burc buruk buyruk caba cadir cag cakal cakmak cambaz camur canak capa cardak catal cavdar cavga cekic cekirge celtik
cengel cerrah cesme cikmaz cil cilek cilgin ciliz cim cirkin civi coban col colak comert comlek corak corbaci cubuk
cuce cukur curuk daban dalga dalgic dalgin dalyan damar dayi dev diken dinc dindar dirlik dost doygun durgun dut
duvarci egri ekinci ekmekci elma emektar erik eskici evcil fedakar fil firinci gedik gemici gergin gevrek geyik gezgin
gok gorgu gozcu gur gures guney guz hamarat hanci hardal helvaci horoz hos hosgor hur hurma igde ilik inat incir iri
izci kabak kafa kafadar kahveci kalay kalayci kale kambur kamci kamis kanca kandil kansiz kantar kapan karga karpuz kas
kasap kasik kasirga kavak kaval kayak kayik kayis kaymak kaynar kaz kazak kazik kebabci kece kel kelebek kelle kement
kendir kervan kesik keskin kestane keten kil kilinc kir kirac kiral kirik kiris kizilay koc koca komurcu konak kor koru
kose kovan koz kugu kulac kulah kulak kumral kundak kunduz kurak kurnaz kus kusku kutsal kuyumcu kuzey kuzgun kuzu
leylek limon macar madenci makas manav mandal mantar mat mese mizrak molla moral mumcu nalbant nar naz nisanci nohut
nur oba ogul ogut okcu okur okutucu oluk orak ordek ormanci ors oymak oksuz pak palamut pancar parilti parlak pekmez
peltek percin pir piskin porsuk poyraz saatci sabuncu sacak sagir saka sakal sakar sakiz sal salkim saman sancak sanci
sandal sansar sapan sarac sarp saskin savasci saygin saz secgin sefil semerci semiz sepetci seyis seyrek simdi simsek
simsir sipahi sisman sivaci sivri sobaci sogut solak solgun susam susuz sutcu suvari tabak tabur tac tahtaci talan
tasci tat tatar tavsan tay taze tekir terzi tetik tiftik tig tilki tiras tirpan titiz tohumcu tok toka tokmak topac
topal topcu topuz tore toy tufekci tug turna turp tutkun tutuk tutuncu tuzcu ucuk uyanik uygur uysal uzum vatan vurgun
yagci yagiz yahsi yaldiz yamac yamak yaman yanar yapici yaren yatagan yatkin yavan yavru yazgi yegen yel yelken yigin
yigit yilan yirtici yokus yoldas yorgun yoruk yuce yumak yumusak yurek yurttas zambak zehir zengin zeybek zorba zurnaci
demirci bakirci degirmenci berber bahcivan ciftci""".split())
# Sözlükte (çoğu ek soyma yüzünden) bulunsa da cümle başında bile kişi adı olan sözcükler: "Ali raporu hazırladı".
# "Adil", "Fikri", "Hayati", "Nazım", "Atıf", "Ergin" gibi mevzuat dilinde sıfat ya da terim olanlar bilerek yoktur.
_AD_BASKIN = frozenset("""ali abdi adile akile alime aliye amine arda asiye asiya aslihan atife atike atiye atila atilla
aydan banu bedi bedia bessi bora cansu cavidan cavide caziye celile cemile cengiz durdane duriye dursiye duruye edip
emine emre emriye eren ergun fahriye fazile ferda feride feriha fikriye fisun fulya hadiye halide hamide hamiye harun
hasine hatime horiye hulusi julide kamile kaniye kebire lamia leyla macide mahide mahmure maide makbule maksude mecbure
mediha mekiye mekkiye melda memnune merdan meskure mete mihri mihriye mine mumine mumun mumune munise musa mustan nadire
nahide namiye naside nazile nazime nefise nefiye nevin nisa omruye orkun rafiye raside raziye refia refiye resit
resmiye ruhiye ruziye rustu sabiye sacide sadi sadiye safiya safiye sahide sahinde sahsene sahsine sahure saliye samil
sara sare sariye satia satiye sayime sebile sefiye sehime sekine selda selin semine semiye semse semsi sena seniye
sertan sevde sevkiye seyda seyide sidki sinasi sitki suheda suheyla taha talia taliha taliye tansu tayfun tenzile
teslime tulin tulun vahide vasfiye veliye yasin yekta zatiye zekai zekeriya zekeriye zerin zuhtu""".split())
_OLCU_BIRIMI = frozenset("""adet kg gr gram ton litre lt metre mt cm mm paket kutu koli takim cift top rulo torba cuval
sise kalem parca""".split())
_BAGLAC = frozenset(("ve", "ile", "veya", "ya", "da", "de"))
# Yer adı kuran sıfatlar: cümle başında bunlardan sonra gelen büyük harfli sözcük yer adının parçasıdır ("Eski Kale")
_YER_SIFATI = frozenset("""yeni eski buyuk kucuk yukari asagi orta dogu bati kuzey guney ic dis ulu koca kara ak kizil
sari yesil boz gok alt ust on arka""".split())


def siradan_sozcuk(t: str) -> bool:
    """Katlanmış sözcük, tek başına yazıldığında kişi adı sayılamayacak kadar sıradan mı ("Kaya", "Deniz", "Umut",
    "Kurt")? Böyle bir ad ya da soyad belgeye düz yayılmaz; yalnız özel ad yazımıyla geçtiği yerde aranır."""
    return t not in _AD_BASKIN and (t in _GUNLUK_SOZCUK or sozluk_sozcugu(t))


def _alt_satir_ozel(metin: str, j: int, devam) -> bool:
    """Satırın son sözcüğünden sonraki satır büyük harfle ya da maske etiketiyle mi başlıyor? Satır sonuna bölünmüş özel
    ad öbeğinin ("Adalet ⏎ Bakanlığı", "Toplu ⏎ Sözleşme") ilk sözcüğü cümle içi yazım sayılmaz; satır sonu boşluk
    gibi okunur. devam: metin tek satırsa alt satırın metni (satır satır maskeleme, çıkış denetimi); bilinmiyorsa None."""
    while j < len(metin) and metin[j] in " \t|":          # OCR satır sonuna dik çizgi koyabilir ("Toplu| ⏎ Sözleşme")
        j += 1
    if j < len(metin) and metin[j] not in "\r\n":
        return False
    k = metin.find("\n", j)
    alt = (metin[k + 1:k + 200].split("\n", 1)[0] if k >= 0 else (devam or "")).lstrip(" \t\r")
    return alt[:1].isupper() or alt[:1] in ("[", "▪")


def cumle_ici(metin: str, m, devam=None) -> bool:
    """Sözcük (m: eşleşme) cümle içinde büyük harfle mi başlıyor? Cins ad cümle içinde küçük harfle yazılır; "toplantıda
    Kaya söz aldı" yazımındaki "Kaya" özel addır. Ölçü: aynı satırda, yalnız boşlukla ayrılmış önceki sözcük küçük
    harfle başlar; ardından büyük harfli sözcük gelmez ("Deniz Kuvvetleri"). Başlık düzeni ("Savaş ve Barış"), ölçü
    biriminden sonraki kalem adı ("2 adet Çelik dolap"), cümle ve satır başı sayılmaz."""
    soz = m.group(0)
    if len(soz) < 3 or not soz[:1].isupper() or soz.isupper():
        return False
    sb = metin.rfind("\n", 0, m.start()) + 1
    once = list(_SOZCUK.finditer(metin, sb, m.start()))
    if not once:
        return False
    ara = metin[once[-1].end():m.start()]
    onceki = once[-1].group(0)
    ko = katla(onceki)
    if not ara or ara.strip(" \t") or ko in _OLCU_BIRIMI:
        return False
    j = m.end()
    while j < len(metin) and metin[j] in " \t":
        j += 1
    if _alt_satir_ozel(metin, j, devam):
        return False
    sonraki = metin[j:j + 1] if j > m.end() else ""
    # "X ve Y" düzeninde büyük harfli iki sözcük kurum ya da eser adıdır ("Adalet ve Kalkınma", "Savaş ve Barış")
    b = _SOZCUK.match(metin, j) if sonraki else None
    if b and katla(b.group(0)) in _BAGLAC:
        c = _SOZCUK.search(metin, b.end())
        if c and metin[b.end():c.start()].strip(" \t") == "" and c.group(0)[:1].isupper():
            return False
    if not onceki[:1].islower():
        # Cümlenin ikinci sözcüğü ("Toplantıda Kaya söz aldı"): önceki sözcük cümleyi açan sıradan sözcüktür, ardından
        # küçük harfli sözcük gelir. Başlık düzeni ("Yıllık Çelik Üretimi"), ad ya da yer adı öbeği ("Eski Kale",
        # "Kara Deniz", "Fatma Kaya") sayılmaz
        sik, nadir, soyadlar = _ad_listeleri()
        ayrac = metin[once[-2].end() if len(once) > 1 else sb:once[-1].start()]
        return bool((len(once) == 1 or any(c in ".!?:;" for c in ayrac)) and not onceki.isupper()
                    and sonraki.islower() and sozluk_sozcugu(ko) and ko not in _YER_SIFATI and ko not in sik
                    and ko not in nadir and ko not in soyadlar and ko not in YAYGIN_ADLAR and ko not in HITAP)
    if ko in _BAGLAC and len(once) > 1 and once[-2].group(0)[:1].isupper() \
            and metin[once[-2].end():once[-1].start()].strip(" \t") == "":
        return False
    return not sonraki.isupper()


_KISI_YUKLEMI = re.compile(
    r"\b(?:soz (?:aldi|alarak|verdi)|belirtt|ifade ett|beyan ett|itiraz ett|talep ett|teklif ett|tesekkur ett|"
    r"katild|katilacak|katilmad|imzalad|imzalayacak|imzasiyla|acikladi|dedi\b|soyledi|sundu|sunacak|bildirdi|aktardi|"
    r"vurguladi|hatirlatti|onerdi|sordu|yanitladi|cevapladi|degerlendirdi|konustu|hazirladi|hazirlayacak|"
    r"gorevlendiril|atand|savunma(?:si|sini)|dilekce(?:si|sini)|izinli|raporlu|toplantiya katil)")


def _kucuk_ad_baglami(metin: str, j: int) -> bool:
    """Küçük harfli iki sözcükten sonra kişi bağlamı var mı: "ile", "bey", "hanım" ya da cümlede kişi yüklemi."""
    son = len(metin)
    for c in ".!?;\n":
        k = metin.find(c, j)
        if 0 <= k < son:
            son = k
    arka = katla(metin[j:son])
    return bool(re.match(r"\s*(?:ile|bey|hanim)\b", arka) or _KISI_YUKLEMI.search(arka[:80])
                or re.search(r"\b(?:gorus|konus|bulus|aradi|aramis|geldi|gitti)", arka[:60]))


def cumle_basi_kisi(metin: str, m) -> bool:
    """Sözcük (m) cümlenin ilk sözcüğü ve aynı cümlede kişi yüklemi var mı ("Kaya söz aldı.")? Yalnız belgede tam adı
    geçen kişinin gündelik sözcük olan adı için kullanılır; cins ad kullanımında ("Kaya düşmesi riski", "Deniz kıyısında
    yürüyüş yapıldı") kişi yüklemi bulunmaz. Ardından büyük harfli sözcük gelirse ("Deniz Kuvvetleri") öbektir."""
    soz = m.group(0)
    if len(soz) < 3 or not soz[:1].isupper() or soz.isupper():
        return False
    sb = metin.rfind("\n", 0, m.start()) + 1
    once = metin[sb:m.start()].rstrip(" \t")
    if once and once[-1] not in ".!?:;":
        return False
    j = m.end()
    if metin[j:j + 1] in _KESME_IMI:
        return False                                  # kesme işaretli yazımı öteki kural tutar
    son = len(metin)
    for c in ".!?;\n":
        k = metin.find(c, j)
        if 0 <= k < son:
            son = k
    cumle = metin[j:son]
    ilk = _SOZCUK.search(cumle)
    if not ilk or not ilk.group(0)[:1].islower() or cumle[:ilk.start()].strip(" \t"):
        return False
    return bool(_KISI_YUKLEMI.search(katla(cumle)))


def _tek_disi(t: str) -> bool:
    return len(t) < 3 or t in YER_KURUM or t in KISALTMALAR or t in KURUM_SONEKI or t in HITAP or t in _IL_SOYAD \
        or t in _AD_DISI_ANLAM or bool(_KURUM_KOKU.match(t))


def yayilim_ilk(demet, guvenli: bool = True) -> list:
    """Demetin tek başına da aranacak ön adları: [(sözcük, yalnız özel ad yazımıyla mı)]. "Adı Soyadı: Rojda Berzani"
    yazılan belgede "Rojda toplantıya katıldı" açık kalıyordu. Son sözcük dışındakiler alınır ("Fatma Zehra Yılmaz" →
    Fatma, Zehra). Sözlükte de bulunan ad ("Deniz", "Barış") yalnız kesme işaretli yazımda aranır.
    guvenli=False (ad bağlamsız tanındı): ilk sözcük yaygın ad, son sözcük ad ya da soyad listesinde olmalıdır; genel
    kuralın yanlış alarmı ("Ramazan Bayramı", "Celal Bayar Üniver-") ön adıyla belgeye yayılmasın."""
    sik, nadir, soyadlar = _ad_listeleri()
    if not guvenli and not ((demet[0] in sik or demet[0] in YAYGIN_ADLAR)
                            and (demet[-1] in soyadlar or demet[-1] in sik or demet[-1] in nadir)):
        return []
    return [(t, siradan_sozcuk(t)) for t in demet[:-1]
            if not _tek_disi(t) and (guvenli or t in sik or t in nadir or t in YAYGIN_ADLAR)]


def yayilim_yalin(deger: str):
    """Tek sözcüklü kişi adı değerinden ("Ahmet Bey" → "Ahmet", "Adı: Ayşe", "Soyadı: Kaya") tek başına aranacak
    (sözcük, yalnız özel ad yazımıyla mı) ya da None. Tek sözcük genel kuralla ad sayılmaz; değer bağlamla tanınmıştır."""
    sik, nadir, soyadlar = _ad_listeleri()
    sozler = [k for k in (katla(x) for x in _SOZCUK.findall(deger or ""))
              if k not in KISALTMALAR and k not in HITAP and k not in _AD_ONU]
    if len(sozler) != 1 or _tek_disi(sozler[0]):
        return None
    t = sozler[0]
    sozluk = siradan_sozcuk(t)
    if sozluk and not (t in sik or t in nadir or t in soyadlar or t in YAYGIN_ADLAR):
        return None
    return t, sozluk


def yalin_adlar(metin: str, kapali) -> set:
    """Maskelenmeyen, tek başına yazılmış yaygın ön adlar (katlanmış küme): "Ayşe raporu hazırlayacak, Mehmet ihaleyi
    takip edecek". Belgede tam adı, unvanı ya da hitabı geçmeyen kişinin ön adı maskelenmez; program bunu durdurmayan
    notla bildirir. kapali: maskelenecek aralıklar. Özel adın parçası ("Yunus Emre Enstitüsü"), yer adı ("Çınar
    ilçesinde") ve ad dışı anlamı baskın sözcük ("Ramazan", "Dicle") sayılmaz."""
    sik, _, _ = _ad_listeleri()
    s = list(_SOZCUK.finditer(metin))
    son = set()
    for i, m in enumerate(s):
        w = m.group(0)
        if len(w) < 3 or not w[:1].isupper() or w.isupper():
            continue
        k = katla(w)
        if not (k in sik or k in YAYGIN_ADLAR) or _tek_disi(k) or any(b <= m.start() < e for b, e in kapali):
            continue
        if siradan_sozcuk(k) and not cumle_ici(metin, m):          # "Umut verici", "Deniz kıyısında"
            continue
        once = s[i - 1].group(0) if i and metin[s[i - 1].end():m.start()].strip(" \t") == "" else ""
        sonra = s[i + 1].group(0) if i + 1 < len(s) and metin[m.end():s[i + 1].start()].strip(" \t") == "" else ""
        ko, ks = katla(once), katla(sonra)
        if once[:1].isupper() and (ko in sik or not sozluk_sozcugu(ko)):        # özel adın parçası
            continue
        if sonra and (sonra[:1].isupper() or _YER_ARDI.match(ks) or ks in KURUM_SONEKI):
            continue
        son.add(k)
    return son


def ozel_ad_yazimi(metin: str, m, buyuk: bool) -> bool:
    """Sözcük (m: eşleşme) özel ad olduğunu yazımıyla gösteriyor mu?
    buyuk=False: kesme işaretiyle ek almış ("Kaya'nın itirazı"; cins ada kesme işareti konmaz).
    buyuk=True: küçük harf de taşıyan satırda tümü büyük harfle yazılmış ve büyük harfli komşusu yok ("KAYA savunmasını
    vermiştir"; resmî yazıda soyad büyük harfle yazılır). Başlık satırı ve "DEMİR ÇELİK" gibi öbek sayılmaz."""
    b, e = m.start(), m.end()
    if not buyuk:
        return metin[e:e + 1] != "" and metin[e:e + 1] in _KESME_IMI and metin[e + 1:e + 2].isalpha()
    soz = m.group(0)
    if len(soz) < 3 or not soz.isupper():
        return False
    sb, se = metin.rfind("\n", 0, b) + 1, metin.find("\n", e)
    satir_once, satir_sonra = metin[sb:b], metin[e:se if se >= 0 else len(metin)]
    if not any(c.islower() for c in satir_once + satir_sonra):
        return False
    once, sonra = _SOZCUK.findall(satir_once)[-1:], _SOZCUK.findall(satir_sonra)[:1]
    return not any(len(k) >= 2 and k.isupper() for k in once + sonra)


def _tek_uyar(k: str, t: str, metin: str, m, devam=None) -> bool:
    """Katlanmış k sözcüğü, tek başına aranan t soyadıyla eşleşiyor mu? Sonu ' olan kayıt yalnız kesme işaretli, sonu ^
    olan kayıt yalnız büyük harfli yazımda eşleşir (sıradan sözcük olan soyad); öteki kayıt hâl ekiyle de eşleşir."""
    if t[-1] == "'":
        return k == t[:-1] and (ozel_ad_yazimi(metin, m, False) or cumle_ici(metin, m, devam)
                                or cumle_basi_kisi(metin, m))
    if t[-1] == "^":
        return k == t[:-1] and ozel_ad_yazimi(metin, m, True)
    return k == t or (len(t) >= 4 and ad_ekli(k, t) and not sozluk_sozcugu(k))


_CEKIM_EKI = ("larindan", "lerinden", "larinda", "lerinde", "larina", "lerine", "larini", "lerini", "larinin",
              "lerinin", "lardan", "lerden", "larda", "lerde", "lara", "lere", "lari", "leri", "lar", "ler", "sindan",
              "sinden", "sinda", "sinde", "sinin", "sunun", "sunda", "sundan", "indan", "inden", "undan", "inda", "inde",
              "unda", "inin", "unun", "ndan", "nden", "nda", "nde", "daki", "deki", "taki", "teki")


def _cekimli(k: str) -> bool:
    """Katlanmış sözcük çokluk, iyelik ya da hâl eki almış bir sözlük sözcüğü mü ("Regülasyonlarından", "Kolunda")?
    Böyle bir sözcük "Ad SOYAD" kalıbının adı olamaz ("Regülasyonlarından ECE", "Kolunda BAYINDIR"); yalın sözlük
    sözcüğü ("Toprak ŞAHİN") ad olabilir (389 metinlik ölçüm, 12.11.2026)."""
    return any(k.endswith(e) and len(k) - len(e) >= 3 and sozluk_sozcugu(k[:-len(e)]) for e in _CEKIM_EKI)


_KURTCE = str.maketrans("wxq", "vhk")


def _kurtce(k: str, liste) -> str:
    """Kürtçe yazımlı ad (w, x, q): Türkçe yazımı ad listesindeyse o hâl döner, değilse olduğu gibi (22.11.2026, Faz 3).
    Türkçede bu üç harf yoktur; Türkçe sözcük etkilenmez."""
    if k in liste or not ("w" in k or "x" in k or "q" in k):
        return k
    v = k.translate(_KURTCE)
    return v if v in liste else k


# İmza bloğu (30.11.2026, taranmış izlem formu): "Denetimci  Denetimci  Kurum Yetkilisi" gibi yalnız rol etiketinden oluşan
# satırın altındaki satırlar ad ve unvan taşır. El yazısı adın OCR'ı bozulur ("Hüsevin Karadumn"); ad listesine
# dayanan tanıma bu yüzden kaçırır. Blokta unvan ve kurum sözcüğü dışındaki büyük harfle başlayan her öbek kişi sayılır.
_IMZA_GUCLU = frozenset("""denetimci denetci denetmen yetkili yetkilisi imza imzasi hazirlayan duzenleyen onaylayan inceleyen
    muhakkik soyadi soyad tasdik""".split())
_IMZA_ZAYIF = frozenset("""kurum kurulus kurumu adi ad adina ve unvan unvani gorevi gorev tarih kontrol teslim eden alan uye uyesi
    baskan baskani komisyon sorumlu sorumlusu ziyaret edilen birim birimi muayene kabul mudur muduru mudurlugu sef sefi
    sube heyet personel personeli kase kasesi kage muhur muhuru isim ticaret firma istekli yuklenici teklif veren""".split())
_IMZA_KORU = _IMZA_GUCLU | _IMZA_ZAYIF | frozenset("""uzman uzmani yardimcisi koordinator koordinatoru memur memuru
    muhendis muhendisi mimar tekniker teknisyen sekreter sekreteri hemsire hekim doktor dr uzm av muh prof doc il ilce
    saglik egitim milli mudurlugu baskanligi valiligi belediye belediyesi daire dairesi genel bolge bolgesi idare
    idaresi mali hizmetler insan kaynaklari isleri hizmetleri halk tarim orman cevre sehircilik aile sosyal muhur kase""".split())


_HITAP = frozenset("hanim bey bay bayan efendi".split())


def _bir_harf_farkli(a: str, b: str) -> bool:
    """İki sözcük arasında tek harf değişimi, eksiği ya da fazlası var mı (OCR: "Yekkilisi" ↔ "yetkilisi")?"""
    if a == b or abs(len(a) - len(b)) > 1:
        return False
    if len(a) == len(b):
        return sum(x != y for x, y in zip(a, b)) == 1
    kisa, uzun = (a, b) if len(a) < len(b) else (b, a)
    return any(uzun[:i] + uzun[i + 1:] == kisa for i in range(len(uzun)))


def _imza_etiketi(k: str) -> str | None:
    """Katlanmış sözcük imza etiketi mi: "g" güçlü, "z" zayıf. OCR bozulmasına karşı 6+ harfli sözcükte tek harf
    farkı hoş görülür; kısa sözcükte görülmez ("adı" ↔ "ali" karışmasın)."""
    if k in _IMZA_GUCLU:
        return "g"
    if k in _IMZA_ZAYIF:
        return "z"
    if len(k) >= 6:
        if any(_bir_harf_farkli(k, e) for e in _IMZA_GUCLU if len(e) >= 6):
            return "g"
        if any(_bir_harf_farkli(k, e) for e in _IMZA_ZAYIF if len(e) >= 6):
            return "z"
    return None


def imza_basligi_mi(satir: str) -> bool:
    """Satır yalnız imza rol etiketlerinden mi oluşuyor ("Denetimci Denetimci Kurum Yetkilisi", "Adı Soyadı / İmza")?"""
    ks = [_imza_etiketi(katla(t)) for t in _SOZCUK.findall(satir)]
    return 0 < len(ks) <= 12 and all(ks) and "g" in ks and not re.search(r"\d{3,}", satir)


# OCR'lı form satırında yan yana ad alanları ("Adı Soyadı AD SOYAD Adı Soyadı AD SOYAD"): iki nokta okunmamış, etiket ya da
# ad bozuk okunmuş olabilir; değer ad listesine bakılmadan etiketten sonraki sözcüklerden alınır (21.12.2026)
# "Ad – Soyad / Unvan (Kaşe)" tek etikettir: ardındaki unvan ve kaşe sözcüğü atlanır (23.12.2026)
_OCR_AD_ETIKETI = re.compile(r"(?<![a-z0-9])ad[i1l]?[ \t]*(?:ve[ \t]*|[-–—/][ \t]*)?soyad[i1l]?(?![a-z0-9])"
                             r"(?:[ \t]*/[ \t]*(?:ticaret[ \t]+)?unvan[i1l]?(?![a-z0-9]))?(?:[ \t]*\([ \t]*ka[sg]e[^)\n]{0,12}\))?[^\w\n]{0,8}")
_OCR_ALAN_SONU = frozenset("adi adl ad1 ad soyadi soyad1 soyadl soyad unvani unvan gorevi gorev imza imzasi tarih tarihi birimi birim tc "
                           "kimlik sicil no telefon tel adresi adres kurumu kurum firma eposta baba ana anne dogum".split())


def ocr_ad_etiketi_araliklari(metin: str, firma_haric: bool = False) -> list:
    """OCR satırında ad etiketinin ardındaki en çok 4 sözcük (sonraki etikete, sıradan sözcüğe ya da küçük harfe kadar)."""
    sik, nadir, soyad = _ad_listeleri()
    kat, ar = katla_esit(metin), []
    for m in _OCR_AD_ETIKETI.finditer(kat):
        satir_sonu = metin.find("\n", m.end())
        sinir = len(metin) if satir_sonu < 0 else satir_sonu
        obek = []
        for w in re.finditer(r"\S+", metin[m.end():sinir]):
            ham = w.group(0).strip(".,;:&()[]/|-")
            k = katla(ham)
            if len(obek) == 4 or not ham[:1].isupper() or "[" in w.group(0) or k in _OCR_ALAN_SONU or k in _IMZA_KORU:
                break
            soyad_mi = bool(obek) and k in soyad and katla(obek[-1][2]) in sik | nadir     # "Deniz TAŞ": taş aynı zamanda sözcük
            if not soyad_mi and (k in YER_KURUM or k in KURUM_SONEKI or k in KISALTMALAR
                                 or (sozluk_sozcugu(k) and k not in sik and k not in nadir and k not in soyad)):
                break
            obek.append((m.end() + w.start(), m.end() + w.end(), ham))
        if any(sum(c.isalpha() for c in h) >= 3 for _, _, h in obek) \
                and not (firma_haric and _FIRMA_SOZCUGU.match(katla_esit(metin[obek[-1][1]:obek[-1][1] + 60]))):
            ar.append((obek[0][0], obek[-1][1]))
    return ar


# Kaşe satırında vergi dairesi, telefon ve sicil bilgisi: adres buraya kadar uzanır, daire adı kişi sayılmaz
_KASE_ALANI = re.compile(r"(?<![a-z0-9])(?:v\.[ \t]?d\b|vd\.|vergi|vkn|v\.?[ \t]?no|tel\b|telefon|gsm|cep\b|faks|tic\.?[ \t]*sic|mersis|e-?posta|e-?mail|www)")
_KASE_UNVANI = re.compile(r"(?<![a-z])(?:insaat|ltd|sti|sirketi|a\.?s|tic|ticaret|san|sanayi|gida|nakliyat|turizm|otomotiv|elektrik|elektronik"
                          r"|muhendislik|mimarlik|matbaa|kirtasiye|enerji|petrol|hirdavat|market)\.?[ \t]*$")
_VERGI_DAIRESI = re.compile(r"[ \t]*(?:v\.[ \t]?d\b|vd\.|vergi[ \t]+d)")
_KASE_ADRES = re.compile(r"(?<![a-z0-9])(?:" + _ADRES_GUCLU + r"|ishani|is[ \t]+hani|is[ \t]+merkezi)(?![a-z0-9])")


def imza_blogu_araliklari(metin: str, satir_sayisi: int = 3, firma_haric: bool = False, adres: list | None = None) -> list:
    """İmza başlık satırının altındaki en çok satir_sayisi satırda kişi adı sayılan öbeklerin (başlangıç, bitiş)
    aralıkları. Öbek: boşlukla ayrılmış, büyük harfle başlayan, unvan/kurum/yer sözcüğü olmayan sözcükler; içinde en az bir
    3+ harfli sözcük bulunmalı (tek harf baş harf ya da OCR kırıntısıdır). Sözlük sözcüğü yalnız ad ya da soyad
    listesindeyse girer ("Kaya"); "Müdürü", "Sağlık" kalır. Kurum personeli istisnası ayrıca uygulanır.
    Kaşe başlığının altında blok 5 satırdır (unvan, ad, adres, vergi dairesi, telefon). adres: liste verilirse bloktaki adres
    satırları eklenir ve o satırda ad aranmaz.
    firma_haric: kaşe başlığı altında ticaret unvanıyla BİTEN satır atlanır; "Mhmt Yıldrm Elektrik Teknisyeni" atlanmaz (23.12.2026)."""
    sik, nadir, soyad = _ad_listeleri()
    satirlar, bas = [], 0
    for satir in metin.split("\n"):
        satirlar.append((bas, satir))
        bas += len(satir) + 1
    ar, i = [], 0
    while i < len(satirlar):
        if not imza_basligi_mi(satirlar[i][1]):
            i += 1
            continue
        j = i + 1
        kase = bool(re.search(r"(?<![a-z])(?:ka[sg]e|muhur|ticaret)", katla(satirlar[i][1])))
        boy = max(satir_sayisi, 5) if kase else satir_sayisi
        while j < len(satirlar) and j <= i + boy:
            bas, satir = satirlar[j]
            if not satir.strip():
                if j == i + 1:
                    i += 1          # başlıkla blok arasındaki boş satır sayılmaz
                    j += 1
                    continue
                break
            if imza_basligi_mi(satir) or len(_SOZCUK.findall(satir)) > 12:
                break
            kat = katla_esit(satir)
            alan = _KASE_ALANI.search(kat)
            if adres is not None and (a := _KASE_ADRES.search(kat)) and not (alan and alan.start() < a.start()):
                uc = len(satir[:alan.start() if alan else len(satir)].rstrip(" \t,;-|/"))
                adres.append((bas + len(satir) - len(satir.lstrip()), bas + uc))
                j += 1
                continue
            if firma_haric and kase and _KASE_UNVANI.search(kat):
                j += 1
                continue
            ms = list(re.finditer(r"\S+", satir))
            ws = [m.group(0).strip(".,;:&()[]/|-") for m in ms]
            buyuk = [bool(w) and w[:1].isupper() and w.isalpha() and katla(w) not in _IMZA_KORU
                     and katla(w) not in YER_KURUM and katla(w) not in IL_ADLARI and katla(w) not in KURUM_SONEKI
                     and katla(w) not in KISALTMALAR and katla(w) not in _HITAP for w in ws]
            ad_gibi = [b and (len(w) <= 2 or not sozluk_sozcugu(katla(w)) or katla(w) in sik or katla(w) in nadir
                              or katla(w) in soyad) for b, w in zip(buyuk, ws)]
            # iki ad parçası arasındaki büyük harfli kısa sözlük sözcüğü de bozuk okunmuş addır ("Serap Kur B Hüsevn")
            for x in range(1, len(ws) - 1):
                if buyuk[x] and not ad_gibi[x] and len(ws[x]) <= 5 and ad_gibi[x - 1] and ad_gibi[x + 1]:
                    ad_gibi[x] = True
            # ilk addan hemen sonra gelen büyük harfli sözlük sözcüğü soyaddır ("Serap Kuvvetli"); hitap sayılmaz
            for x in range(1, len(ws)):
                if buyuk[x] and not ad_gibi[x] and katla(ws[x - 1]) in sik | nadir and ad_gibi[x - 1]:
                    ad_gibi[x] = True
            obek = []
            for m, w, a in list(zip(ms, ws, ad_gibi)) + [(None, "", False)]:
                if a:
                    obek.append((m, w))
                    continue
                if obek and any(len(w2) >= 3 for _, w2 in obek) \
                        and not _VERGI_DAIRESI.match(kat, obek[-1][0].end()):     # "Örnkent V.D. 1234567890"
                    ar.append((bas + obek[0][0].start(), bas + obek[-1][0].end()))
                obek = []
            j += 1
        i = j
    return ar


# Malzeme adı (23.12.2026): "23 AWG 100 Saf Bakır Şielded" kaleminde "Bakır" ad listesinde de bulunur; yanındaki tanınmayan
# sözcükle birlikte kişi sayılıyor, belgenin öteki kalemlerine de yayılıyordu. Yalnız hemen önünde malzeme niteliği varsa.
_MALZEME = frozenset("bakir celik demir altin gumus kursun pirinc cinko kalay bronz".split())
_MALZEME_ONU = re.compile(r"(?:(?<![a-z])(?:saf|som|elektrolitik|oksijensiz|kalayli|paslanmaz|galvanizli|orgulu|awg)|%[ \t]?\d{1,3}"
                          r"|(?<![a-z])awg[ \t]+%?\d{1,3}[ \t]+[a-z]{2,4}|\d[ \t]?mm2?)[ \t]+$")


def malzeme_kirp(metin: str, b: int, e: int) -> tuple | None:
    """Aralık malzeme adıyla başlıyorsa o sözcük atılır; geriye en az iki sözcük kalmıyorsa aralık kişi değildir (None)."""
    sz = list(_SOZCUK.finditer(metin, b, e))
    if not sz or katla(sz[0].group(0)) not in _MALZEME or not _MALZEME_ONU.search(katla_esit(metin[max(0, b - 30):b])):
        return b, e
    return (sz[1].start(), e) if len(sz) >= 3 else None


def ad_araliklari(metin: str, kurum_haric: bool = False, firma_haric: bool = False, acik: list | None = None,
                  yayilan=None, baglamli: list | None = None, devam=None) -> list:
    """Kişi adı sanılan ardışık sözcük öbeklerinin (başlangıç, bitiş) aralıkları. kurum_haric: kurum personelinin
    adı aralığa girmez (kurum içindeki ad soyad durur, kişisel verileri maskelenir).
    acik: liste verilirse açık bırakılan kurum personeli adlarının aralıkları eklenir (adaş notu için).
    yayilan: (ilk sözcük → ad demetleri, ilk dört harf → tek başına aranan soyadlar); aynı belgede kişi adı olarak
    maskelenmiş adlar bağlam aranmadan işaretlenir ve kurum personeli istisnasına girmez (belgede dış kişi olarak
    geçmiş ad). Son sözcük kesme işaretsiz hâl ekiyle de eşleşir ("Zerdeşt Ronahinin").
    baglamli: liste verilirse etiket, rol ya da hitap bağlamıyla tanınan adların aralıkları eklenir.
    devam: metin tek satırsa alt satırın metni (satır sonuna bölünmüş özel ad öbeği için); bilinmiyorsa None."""
    m_ad, m_soyad = _master()
    sik, nadir, soyad_listesi = _ad_listeleri()
    adlar, soyadlar, adlar_nadir = _birlesik()
    s = list(_SOZCUK.finditer(metin))
    isaret = [False] * len(s)
    for i, m in enumerate(s):
        t, k = m.group(0), _kurtce(katla(m.group(0)), adlar_nadir)
        if k in KISALTMALAR or len(t) < 2:
            continue
        sonraki = s[i + 1].group(0) if i + 1 < len(s) else ""
        bitisik = i + 1 < len(s) and metin[m.end():s[i + 1].start()].strip(" \t") == ""
        ks = katla(sonraki)
        # "Soyad, Ad" sırası ("Yılmaz, Ahmet", 22.11.2026 Faz 3): soyad listede, ad sık ad listesinde; ikisi de büyük harfle
        # başlar, sıradan sözcük, yer ve kurum adı değildir
        buyuk_soyad = t.isupper() and len(t) >= 3 and not sonraki.isupper() and sonraki[:1].isupper() \
            and (not siradan_sozcuk(ks) or metin[s[i + 1].end():s[i + 1].end() + 1] == ";")
        if (t[:1].isupper() and (not t.isupper() or buyuk_soyad) and sonraki[:1].isupper() and ks in adlar
                and (k in soyadlar or buyuk_soyad and k in _sozcuk_adlari()[1])
                and re.fullmatch(r"[ \t]*,[ \t]*", metin[m.end():s[i + 1].start()])
                and (buyuk_soyad or not sozluk_sozcugu(k) and not sozluk_sozcugu(ks)) and k not in YER_KURUM and ks not in YER_KURUM
                and k not in KISALTMALAR and k not in KURUM_SONEKI and ks not in KISALTMALAR and k not in IL_ADLARI and ks not in IL_ADLARI
                and not re.search(r",[ \t]*$", metin[max(0, m.start() - 4):m.start()])
                and not re.match(r"[ \t]*(?:,|ve\b|veya\b)", metin[s[i + 1].end():s[i + 1].end() + 6])
                and not (i + 2 < len(s) and metin[s[i + 1].end():s[i + 2].start()].strip(" \t") == ""
                         and s[i + 2].group(0)[:1].isupper() and katla(s[i + 2].group(0)) not in adlar)):
            isaret[i] = isaret[i + 1] = True
        if k in m_soyad and t.isupper() and len(t) >= 3 and k not in _sozcukler():   # "Kuzey KAYA" tek başına değil
            isaret[i] = True
        # bitişik okunmuş ad soyad ("RecepDOĞANAY", "AyşeYıldırım"): OCR iki sözcük arasındaki boşluğu yutabilir. Ad
        # listede, soyad listede olmalı; yer/kurum sözcüğü ("ProjeADI", "EskişehirVALİLİĞİ") sayılmaz (08.11.2026)
        b = _BITISIK_AD.match(t)
        if b and katla(b.group(1)) in adlar_nadir and katla(b.group(2)) in soyadlar \
                and katla(b.group(1)) not in YER_KURUM and katla(b.group(2)) not in YER_KURUM \
                and katla(b.group(2)) not in KURUM_SONEKI and (katla(b.group(1)) in YAYGIN_ADLAR or not sozluk_sozcugu(katla(b.group(1)))):
            isaret[i] = True
        obek = _sozluk_obegi(k, ks, soyadlar)
        if k in adlar and k not in YER_KURUM and t[:1].isupper() and sonraki and bitisik:
            if ks in HITAP:
                isaret[i] = True
            elif sonraki[:1].isupper() and ks not in KISALTMALAR and ks not in YER_KURUM and not obek:
                isaret[i] = isaret[i + 1] = True
        if ((k in adlar or k in sik) and k not in YER_KURUM and t[:1].isupper() and bitisik and _kisa_soyad_mi(k, sonraki)
                and not (i + 2 < len(s) and s[i + 2].group(0)[:1].isupper()
                         and metin[s[i + 1].end():s[i + 2].start()].strip(" 	") == "")):
            isaret[i] = isaret[i + 1] = True
        # "Ad SOYAD" kalıbı: ad listede olmalı ya da SOYAD kurum personelinde geçmeli; yer/kurum sözcüğü ad sayılmaz
        # ("Eskişehir VALİLİĞİ", "Proje ADI" bu yüzden kalır)
        if (t[:1].isupper() and not t.isupper() and bitisik and sonraki.isupper() and len(sonraki) >= 3
                and ks not in KISALTMALAR and ks not in YER_KURUM and k not in YER_KURUM
                and not obek and (k in adlar or k in nadir
                                  or (ks in soyadlar and ks not in SOZCUK_SOYAD and not _cekimli(k)))):
            isaret[i] = isaret[i + 1] = True
        # Listede olmayan ad ("Zerdeşt RONAHİ", "John SMITH", "Agop PAPAZYAN"): "Ad SOYAD" kalıbında iki sözcük de
        # sözlükte yoksa kişi sayılır. Sözlük sözcüğü ("Proje ADI"), yer ve kurum adı ("Eskişehir VALİLİĞİ") girmez
        # (09.11.2026 kırmızı takım)
        # Kısaltma ("Karakaya HES", "Danıştay İDDK", "Citibus CNG") soyad sayılmaz: SOYAD en az 4 harf ve ya 5+ harf ya
        # da 2 ünlü taşır; ekli sözlük sözcüğü ("Bakanlığımızda ÇED") 11 harften uzun ilk sözcükle elenir (mevzuat ölçümü)
        if (t[:1].isupper() and not t.isupper() and bitisik and sonraki.isupper() and 3 <= len(t) <= 11
                and (len(sonraki) >= 5 or (len(sonraki) == 4 and sum(c in "aeiou" for c in ks) >= 2))
                and k not in YER_KURUM and ks not in YER_KURUM and ks not in KISALTMALAR and ks not in KURUM_SONEKI
                and not _KURUM_KOKU.match(ks) and not sozluk_sozcugu(k) and not sozluk_sozcugu(ks)):
            isaret[i] = isaret[i + 1] = True
        # Sözcük soyad ve sözcük ad (24.11.2026): "Suzan Küçük", "Eylül Demirtaş"; öteki sözcük kesin ad olmalı, öbek iki
        # sözcükle bitmeli, yazım aynı düzende olmalı
        if t[:1].isupper() and bitisik and sonraki[:1].isupper() and len(ks) >= 2 and ks not in KISALTMALAR \
                and (ks not in YER_KURUM or ks == "turk") and k not in YER_KURUM and not _KURUM_KOKU.match(ks):
            once_b = i and metin[s[i - 1].end():m.start()].strip(" \t") == "" and s[i - 1].group(0)[:1].isupper() \
                and not sozluk_sozcugu(katla(s[i - 1].group(0)))
            sonra_b = i + 2 < len(s) and metin[s[i + 1].end():s[i + 2].start()].strip(" \t") == "" \
                and (s[i + 2].group(0)[:1].isupper() or katla(s[i + 2].group(0)) in KURUM_SONEKI)
            s_ad, s_soyad, _y = _sozcuk_adlari()
            tam = katla(metin[s[i + 1].end():s[i + 1].end() + 14].lstrip())
            if k == "saray" and ks == "kosk" or ks == "guzel" and re.match(r"sanat|ve[ 	]", tam):      # "Saray Köşk ve Kasır"
                continue
            if not once_b and not sonra_b and t.isupper() <= sonraki.isupper() \
                    and not (t.isupper() and not any(c.islower() for c in metin[max(0, m.start() - 60):s[i + 1].end() + 60])):
                if (k in adlar and not siradan_sozcuk(k) or k in nadir and not sozluk_sozcugu(k)) and ks in s_soyad:
                    isaret[i] = isaret[i + 1] = True
                elif k in s_ad and k not in _YER_YONU and ks in soyadlar and not sozluk_sozcugu(ks) and ks not in IL_ADLARI and k not in IL_ADLARI:
                    isaret[i] = isaret[i + 1] = True
        # nadir ad ("Dilşat", "Berfin") yalnız ardından listede bir soyad gelirse kişi sayılır
        if (k in nadir and k not in YER_KURUM and t[:1].isupper() and bitisik and sonraki[:1].isupper()
                and ks in soyadlar and not obek):
            isaret[i] = isaret[i + 1] = True
        # küçük harfle yazılmış ad ("ayşe yıldırım"): ad ve soyad ikisi de listede olmalı (tek sinyal yetmez)
        if (t.islower() and bitisik and sonraki.islower() and (k in adlar or k in nadir) and ks in soyadlar
                and k not in YER_KURUM and ks not in YER_KURUM and not obek and not sozluk_sozcugu(k)
                and not (sozluk_sozcugu(ks) and ks not in SOZCUK_SOYAD)):     # "sadık bir"
            isaret[i] = isaret[i + 1] = True
        # küçük harfli ad, soyad listede yok ("dün ayten bozkurtlu ile görüştüm", 14.11.2026 açık sınama seti): ad listede
        # ve sözlük dışı, soyad sözlük dışı olmalı; ardından "ile/bey/hanım" ya da aynı cümlede kişi yüklemi gelmeli
        elif (t.islower() and bitisik and sonraki.islower() and len(ks) >= 4 and k in adlar and k not in YER_KURUM
              and ks not in YER_KURUM and ks not in KURUM_SONEKI and not obek and not sozluk_sozcugu(k)
              and not sozluk_sozcugu(ks) and _kucuk_ad_baglami(metin, s[i + 1].end())):
            isaret[i] = isaret[i + 1] = True
    for i in range(1, len(s)):        # zincir: Ahmet Cengiz KARAOĞLU
        t = s[i].group(0)
        # büyük-küçük yazılmış soyad da zincire girer ("Fatma Zehra Nur Yılmaz", 12.11.2026): soyad listesinde olmalı,
        # sıradan sözcük, yer ve kurum adı olmamalı
        if isaret[i - 1] and not isaret[i] and t[:1].isupper() and not t.isupper() and len(t) >= 3 \
                and katla(t) in soyadlar and not sozluk_sozcugu(katla(t)) and katla(t) not in YER_KURUM \
                and katla(t) not in KURUM_SONEKI and metin[s[i - 1].end():s[i].start()].strip(" \t") == "":
            isaret[i] = True
            continue
        if isaret[i - 1] and not isaret[i] and t.isupper() and len(t) >= 3 and katla(t) not in KISALTMALAR \
                and katla(t) not in YER_KURUM and (katla(t) not in _sozcukler() or katla(t) in soyadlar) \
                and metin[s[i - 1].end():s[i].start()].strip(" \t") == "":
            isaret[i] = True
    # listedeki tam ad: soyadı ya da adı sıradan bir sözcük olsa da kişidir (23.12.2026); soyadı büyük harfle yazılı olmalı
    tam_adlar = _tam_adlar(_personel())
    for i, m in enumerate(s if tam_adlar else ()):
        for demet in tam_adlar.get(katla(m.group(0)), ()):
            par = s[i:i + len(demet)]
            if len(par) == len(demet) and par[-1].group(0).isupper() and all(
                    p.group(0)[:1].isupper() and katla(p.group(0)) == d for p, d in zip(par, demet)) and all(
                    metin[a.end():b.start()].strip(" \t") == "" for a, b in zip(par, par[1:])):
                isaret[i:i + len(demet)] = [True] * len(demet)
    zorunlu = []               # belge içi yayılımla işaretlenen sözcüklerin başlangıçları
    if yayilan and (yayilan[0] or yayilan[1]):
        cok, tek = yayilan
        kat = [katla(m.group(0)) for m in s]
        for i, k in enumerate(kat):
            for demet in cok.get(k, ()):
                n = len(demet)
                if i + n > len(kat) or tuple(kat[i:i + n - 1]) != demet[:-1] or not ad_ekli(kat[i + n - 1], demet[-1]) \
                        or any(metin[s[i + j].end():s[i + j + 1].start()].strip(" \t") != "" for j in range(n - 1)):
                    continue
                # sıradan sözcük taşıyan ad ("Deniz Yıldız", "Rojda Demir") küçük harfli sözcük taşıyan öbekte aranmaz
                # ("deniz yıldızı"; OCR yanlışıyla tanınan "Eylem Plam" adından sonra "Eylem plam hazırlık"); tümü
                # sözlük dışı olan ad ("zerdeşt ronahi") küçük harfle de aranır
                if any(not s[i + j].group(0)[:1].isupper() for j in range(n)) and any(sozluk_sozcugu(t) for t in demet):
                    continue
                for j in range(n):
                    isaret[i + j] = True
                    zorunlu.append(s[i + j].start())
            if s[i].group(0)[:1].isupper() and any(_tek_uyar(k, t, metin, s[i], devam) for t in tek.get(k[:4], ())):
                bitisik = i + 1 < len(kat) and metin[s[i].end():s[i + 1].start()].strip(" \t") == ""
                # ardından yer ya da kurum sözcüğü gelen sözcük kişi değildir ("Fatih Projesi", "Çınar ilçesinde")
                if bitisik and (_YER_ARDI.match(kat[i + 1]) or (s[i + 1].group(0)[:1].isupper() and (
                        kat[i + 1] in YER_KURUM or kat[i + 1] in KURUM_SONEKI))):
                    continue
                isaret[i] = True
                # komşusu da ad olan sözcük çok sözcüklü bir adın parçasıdır; kurum personeli istisnasını o ad belirler
                # (dış kişi "Selim Berzani" geçen belgede kurum personeli "Selim KARAOĞLU" açık kalır)
                if not ((bitisik and isaret[i + 1]) or (
                        i and isaret[i - 1] and metin[s[i - 1].end():s[i].start()].strip(" \t") == "")):
                    zorunlu.append(s[i].start())
    ar = []
    for m, e in zip(s, isaret):
        if not e:
            continue
        if ar and metin[ar[-1][1]:m.start()].strip(" \t") == "":
            ar[-1][1] = m.end()
        else:
            ar.append([m.start(), m.end()])
    # etiketli adlar ve hitap/rol sözcüğünden sonra gelen adlar eklenir; örtüşen aralıklar birleştirilir
    baglam = etiketli_ad_araliklari(metin) + rol_sonrasi_ad_araliklari(metin) + yapili_ad_araliklari(metin) \
        + sutunlu_ad_araliklari(metin) + sohbet_ad_araliklari(metin) + guclu_baglam_ad_araliklari(metin)
    for b, e in baglam + bas_harf_ad_araliklari(metin) + tek_ad_araliklari(metin) + yabanci_ad_araliklari(metin):
        ar.append([b, e])
    ar = [[b, e] for b, e in tire_uzat(metin, ar)]
    ar += [list(x) for x in yalin_ad_araliklari(metin, ar)]
    ar.sort()
    birlesik = []
    for b, e in ar:
        if birlesik and b <= birlesik[-1][1]:
            birlesik[-1][1] = max(birlesik[-1][1], e)
        else:
            birlesik.append([b, e])
    # kurum adının başını yutan aralık kırpılır: "Prof. Dr. Ali Demir Özgeçmiş Formu" → "Ali Demir"; kırpılan sözcük ad
    # listesinde olmamalı, soyad listesindeyse kurum adı başı sözcüğü olmalı ("Ayşe Kaya Devlet Hastanesi"nde Kaya kalır)
    sik_, nadir_, soy_ = _ad_listeleri()
    for ab in birlesik:
        # sonraki etiketin başı ada katılmaz: "Baba Adı: ALİ  Ana Adı: AYŞE", "Davacı: Rojda Berzani Davalı: …" (28.11.2026)
        sz = list(_SOZCUK.finditer(metin, ab[0], ab[1]))
        if len(sz) >= 2:
            son_k, sonra = katla(sz[-1].group(0)), metin[ab[1]:ab[1] + 25]
            if ((son_k in _ETIKET_BASI or son_k in _ALAN_SOZU) and re.match(r"[ \t]*[:：]", sonra)) or (
                    son_k in _AILE_ETIKETI and re.match(r"[ \t]+ad[ıi](?:[ \t]+soyad[ıi])?[ \t]*[:：]", sonra, re.I)):
                ab[1] = sz[-2].end()
            # aralık etiketin "Adı" sözcüğünü de yutmuşsa: "Zehra Kaya  Baba Adı Soyadı: Ali Kaya"
            elif len(sz) >= 3 and son_k == "adi" and katla(sz[-2].group(0)) in _AILE_ETIKETI and re.match(
                    r"(?:[ \t]+soyad[ıi])?[ \t]*[:：]", sonra, re.I):
                ab[1] = sz[-3].end()
        while True:
            sz = list(_SOZCUK.finditer(metin, ab[0], ab[1]))
            if len(sz) < 2:
                break
            son_k = katla(sz[-1].group(0))
            ardi = re.match(r"(?:[ \t]+(?:ve[ \t]+)?[A-ZÇĞİÖŞÜ]\S*){0,1}[ \t]+(\S+)", metin[ab[1]:ab[1] + 60])
            ilk = re.match(r"[ \t]+(\S+)", metin[ab[1]:ab[1] + 40])
            # üç sözcüklü aralıkta kişi adlı kurum da kırpılır: "Nihat İNANÇ Muş Alparslan Üniversitesi"
            # yalnız unvanlı aralıkta: unvansız "Recep Tayyip Erdoğan Üniversitesi" bütünüyle kurum adıdır
            kurum_basi = (son_k in _KURUM_BASI and ilk and _KURUM_ARDI.match(katla(ilk.group(1)))) or (
                len(sz) >= 3 and ilk and katla(ilk.group(1)) in KURUM_SONEKI   # "Dünya Şampiyonası"
                and re.search(r"(?:Prof|Doç|Dr|Av|Uzm|Öğr|Sayın|Sn)\.?[ \t]*$", metin[max(0, ab[0] - 30):ab[0]]))
            if not kurum_basi and (son_k in sik_ or son_k in nadir_ or son_k in YAYGIN_ADLAR
                                   or (son_k in soy_ and son_k not in _KURUM_BASI)):
                break
            if _KURUM_ARDI.match(son_k):
                pass
            elif son_k in _KURUM_BASI:
                if not any(x and _KURUM_ARDI.match(katla(x.group(1))) for x in (ilk, ardi)):
                    break
            elif son_k in soy_ and len(sz) >= 3 and kurum_basi:
                pass                             # kişi adlı kurum: "… Muş Alparslan Üniversitesi"
            elif son_k in soy_ or not (ilk and _KURUM_ARDI.match(katla(ilk.group(1)))):
                break
            ab[1] = sz[-2].end()
    def yer_kurum_adi(b, e):
        kb = katla(metin[b:e])
        if any(t in kb for t in TARIHI_ADLAR) and not tarihi_adli_kisi(kb):
            return True
        if kb.split() and _ETKINLIK.match(kb.split()[-1]):
            return True
        if len(kb.split()) > 1 and re.search(r"m[ae]y[ae]n$", kb.split()[-1]) and kb.split()[-1] not in soy_:
            return True                          # olumsuz ortaç: "İade Hakkı Doğurmayan İşlemler"
        ardi_e = re.match(r"[ \t]+(\S+)", metin[e:e + 30])      # "Bahar Şenliği", "Avrupa Kupası"
        if ardi_e and ardi_e.group(1)[:1].isupper() and _ETKINLIK.match(katla(ardi_e.group(1))):
            return True
        kt = " ".join(kb.split())
        ardi = katla_esit(metin[e:e + 40])
        if _KAVRAM_OBEGI.fullmatch(kt) or (_ULKE_SONU.match(ardi) and _ULKE_OBEGI.fullmatch(kt)):
            return True
        if _UNIVERSITE_SONU.match(ardi) and not any(cb < e and ce > b for cb, ce in baglam):
            return True
        if kb in _MARKA or _ANMA_KURUMU.match(katla_esit(metin[e:e + 60])) or _ANMA_SONU.match(katla_esit(metin[e:e + 30])):
            return True
        sonraki = _SOZCUK.search(metin, e)
        son = katla(metin[b:e].split()[-1]) if metin[b:e].split() else ""
        if sonraki and metin[e:sonraki.start()].strip() == "" and katla(sonraki.group(0)) in _YER_UNVANI:
            ardi = _SOZCUK.search(metin, sonraki.end())       # "Kadir Bey Mahallesi": unvandan sonra yer soneki
            if ardi and metin[sonraki.end():ardi.start()].strip() == "" and katla(ardi.group(0)) in KURUM_SONEKI:
                return True
        # yalın cins ad küçük harfle kurum adı değildir: "Ayşe Demir üniversite öğrencisidir", "Ali Kaya çiftlik sahibidir"
        if sonraki and sonraki.group(0)[:1].islower() and katla(sonraki.group(0)) in _YALIN_CINS and son not in KURUM_SONEKI:
            return False
        # soyadı kurum sonekinin yalın biçimi olan kişi: "Zeynep Köprü", "Ayten CAMİ" (kurum adı iyelikli yazılır: "Köprüsü",
        # "Camii"). "Paşa" unvandır ("Enver Paşa"); yalnız "Murat PAŞA" yazımında kişi sayılır. Tümü büyük harfli başlıkta
        # ("KAZIM PAŞA …") unvan kalır: başvuru başlığında yanlış maskeleniyordu
        sozler = metin[b:e].split()
        if son in _SOYAD_SONEKI and son in soy_ and len(sozler) >= 2 \
                and all(katla(w) in sik_ or katla(w) in nadir_ for w in sozler[:-1]) \
                and (son != "pasa" or (sozler[-1].isupper() and not sozler[0].isupper())
                     or any(cb < e and ce > b for cb, ce in baglam) or _PASA_KISI_ONU.search(katla(metin[max(0, b - 40):b]))) \
                and not (sonraki and metin[e:sonraki.start()].strip() == "" and katla(sonraki.group(0)) in KURUM_SONEKI):
            return False
        return son in KURUM_SONEKI or bool(sonraki and metin[e:sonraki.start()].strip() == ""     # logo: alt satır
                                            and katla(sonraki.group(0)) in KURUM_SONEKI)

    def firma_adi(e):
        # ardından 1-3 sözcük içinde ticaret unvanı sözcüğü gelen ad ("Ahmet Yılmaz İnşaat Ltd. Şti."): firma adıdır
        return bool(_FIRMA_SOZCUGU.match(katla_esit(metin[e:e + 60])))

    def tuzel_kisi_unvani(e):
        satir = metin[e:e + 100].split("\n", 1)[0]
        katli, k = katla_esit(satir), 0
        for _ in range(7):                       # adın ardından en çok 6 unvan sözcüğü
            if _TUZEL_BICIM.match(katli, k) or _TUZEL_AS.match(satir, k):
                return True
            m = _TUZEL_SOZCUK.match(satir, k)
            sozcuk = m.group(0).strip() if m else ""
            if not m or (sozcuk.endswith(".") and len(sozcuk) > 5 and not sozcuk.isupper()):
                return False                     # "Katıldı." gibi cümle sonu keser; "San.", "Tic." kısaltması geçer
            k = m.end()
        return False

    # etiket ya da rol bağlamıyla tanınan ad ("Yetkili: Ahmet Yılmaz") ve belgenin başka yerinde kişi olarak geçen ad
    # ("Toplantıya Ahmet Yılmaz katıldı. … Ahmet Yılmaz Enerji A.Ş.") tüzel kişi unvanından sayılmaz
    tuzel = {(b, e) for b, e in birlesik if tuzel_kisi_unvani(e) and not any(b <= z < e for z in zorunlu)
             and not any(cb < e and ce > b for cb, ce in baglam)}
    kisi_olarak = {katla(metin[b:e]) for b, e in birlesik if (b, e) not in tuzel}
    son = []
    for b, e in birlesik:
        if (kirpik := malzeme_kirp(metin, b, e)) is None:
            continue
        b, e = kirpik
        if yer_kurum_adi(b, e) or (firma_haric and firma_adi(e)):
            continue
        if (b, e) in tuzel and katla(metin[b:e]) not in kisi_olarak:
            continue
        if kurum_haric and kurum_kisisi_mi(metin, b, e) and not any(b <= z < e for z in zorunlu):
            if acik is not None:
                acik.append((b, e))
            continue
        son.append((b, e))
        if baglamli is not None and any(cb < e and ce > b for cb, ce in baglam):
            baglamli.append((b, e))
    return son


# --- Dolaylı tanımlayıcı: unvan (KVKK Kurumu Anonimleştirme Rehberi, k-anonimlik düşüncesi). Küçük kurumda unvanların
# çoğunu bir iki kişi taşır. Adı maskeli belgede tek kişilik unvan kişiyi gösterir: SARI belgede silinir, 2 kişilik
# unvan uyarı olarak bildirilir. Unvan sayımı ayardaki personel listesinin unvan sütunundan (_personel).
@lru_cache(maxsize=1)
def _unvan_sayilari() -> dict:
    sayim = {}
    for _, unvan in _personel():
        u = katla(unvan).strip()
        if len(u) >= 4:
            sayim[u] = sayim.get(u, 0) + 1
    return sayim


def _unvan_rx(u: str):
    return re.compile(r"(?<![a-z])" + re.sub(r"\\\s+|\\ ", r"\\s+", re.escape(u)) + r"(?![a-z])")


def _unvan_eslesmeleri(metin: str) -> list:
    """[(başlangıç, bitiş, unvan, kişi sayısı)]; uzun unvan önce gelir, içine düşen kısa unvan sayılmaz
    ("Başkan Yardımcısı" geçen yerde ayrıca "Başkan" bulunmaz)."""
    kat = katla_esit(metin)
    adaylar = sorted(((m.start(), m.end(), u, n) for u, n in _unvan_sayilari().items() for m in _unvan_rx(u).finditer(kat)),
                     key=lambda x: (x[1] - x[0], x[0]), reverse=True)
    secilen = []
    for b, e, u, n in adaylar:
        if not any(b < e2 and e > b2 for b2, e2, _, _ in secilen):
            secilen.append((b, e, u, n))
    return sorted(secilen)


def nadir_unvanlar(metin: str, esik: int = 2) -> list:
    """Metinde geçen ve kurumda en çok `esik` kişinin taşıdığı unvanlar: [(unvan, kişi sayısı)]."""
    return sorted({(u, n) for _, _, u, n in _unvan_eslesmeleri(metin) if n <= esik})


def unvan_araliklari(metin: str, esik: int = 1) -> list:
    """Tek kişilik (esik=1) unvanların metindeki yerleri; SARI belgede silinir."""
    return [(b, e) for b, e, _, n in _unvan_eslesmeleri(metin) if n <= esik]


# ================================================================== 3) BELGE SINIFI
# KIRMIZI: belge HİÇ gönderilmez (temiz kopya üretilmez). İki düzey:
#   "belge" düzeyi  — belgenin bütünü gizlidir; içeriği ayıklamak yetmez (gizlilik derecesi, disiplin, ceza, mal bildirimi)
#   "içerik" düzeyi — m.6 özel nitelikli veri; Excel'de ilgili sütun silinebilir, diğer türlerde belge durur
# Her kural: (kategori, düzey, dayanak, örüntü, büyük-harf-duyarlı mı)
# Örüntüler katlanmış (ASCII, küçük harf) metinde aranır; büyük-harf-duyarlı olanlar asıl metinde.
_HARF = r"A-Za-zÇĞİÖŞÜçğıöşü"
_DAMGA_ONU = r"(?:T\.?[ \t]?C\.?[ \t]+)?(?:\d{1,3}[ \t]?/[ \t]?\d{1,3}[ \t]+)?"
_DAMGA_SONU = (r"(?:(?:(?:SAYFA|Sayfa|KOPYA|Kopya|NÜSHA|Nüsha)(?:[ \t]+(?:NO|No))?[ \t:]{0,4})?\d{1,3}[ \t]?/[ \t]?\d{1,3}"
               r"|\d{1,2}[./-]\d{1,2}[./-]\d{4})")


def _aralikli(soz: str) -> str:
    """Damga sözcüğü, harfleri arasında en çok üç boşlukla; İ/I ve Ö/O ayrılmaz (OCR)."""
    return r"[ \t]{0,3}".join({"İ": "[İI]", "Ö": "[ÖO]", "Ş": "[ŞS]"}.get(h, h) for h in soz)


KIRMIZI_KURALLAR = [
    # --- Gizlilik dereceli evrak. Gizlilik Dereceli Belgelerde Uygulanacak Usul ve Esaslar Hakkında Yönetmelik
    #     (CB Kararı 25/4/2022-5529, RG 26/4/2022-31821) m.4/1: üç derece (Çok Gizli, Gizli, Hizmete Özel); m.8/1 damga
    #     her sayfanın üst ve alt kenar boşluğunun ortasında, tamamı büyük harfle, kırmızı renkli. 657 m.31, TCK m.258; 2019/12 sayılı
    #     Cumhurbaşkanlığı Genelgesi (RG 6/7/2019-30823) bent 3 (bulut), 4, 5 ve 9. Metinler 12.11.2026'da resmî
    #     kaynaktan okunarak teyit edildi; m.22/4-5 yalnız EBYS sunucularını düzenlediği için dayanaktan çıkarıldı.
    ("gizlilik dereceli evrak", "belge", "Gizlilik Dereceli Belgeler Yön. m.4/1, m.8/1; 657 m.31; TCK m.258; CB 2019/12 b.3, b.9",
     # Damga biçimi (m.8/1): büyük harf ve satırda TEK BAŞINA ("GİZLİ", "ÇOK GİZLİ", "- GİZLİ -"). Cümle veya başlık
     # içindeki kelime ("GİZLİ BİLGİLERİN KORUNMASI", "bilgiler gizli tutulur") damga sayılmaz.
     # Harfleri aralıklı yazılan ("G İ Z L İ"), "T.C." ile başlayan, sayfa numarası ya da tarihle biten damga: 22.12.2026
     r"(?m)^[^" + _HARF + r"0-9\n]*" + _DAMGA_ONU + r"(?:Ç[ \t]{0,3}O[ \t]{0,3}K[ \t]+)?" + _aralikli("GİZLİ") + r"(?:[^" + _HARF
     + r"0-9\n]*" + _DAMGA_SONU + r")?[^" + _HARF + r"0-9\n]*$", True),
    ("gizlilik dereceli evrak", "belge", "Gizlilik Dereceli Belgeler Yön. m.4/1-c, m.8/1; RYUEHY m.26/4-5",
     r"(?m)^[^" + _HARF + r"0-9\n]*" + _DAMGA_ONU + r"(?:" + _aralikli("HİZMETE") + r"|" + _aralikli("KİŞİYE") + r")[ \t]+"
     + _aralikli("ÖZEL") + r"(?:[^" + _HARF + r"0-9\n]*" + _DAMGA_SONU + r")?[^" + _HARF + r"0-9\n]*$", True),
    # Hizmete Özel ve Kişiye Özel damga biçiminde aranır (22.11.2026, Faz 3): tamamı büyük harf ("HİZMETE ÖZEL", OCR'da
    # İ/I ve Ö/O karışabilir) ya da satırda tek başına ("- Hizmete Özel -"). Cümle içindeki "hizmete özel araç tahsisi",
    # "kişiye özel eğitim modülü" damga değildir; belgeyi durdurmaz, dikkat notu olur (UYARI_KURALLARI).
    ("gizlilik dereceli evrak", "belge", "Gizlilik Dereceli Belgeler Yön. m.4/1-c, m.8/1",
     r"H[İI]ZMETE[ \t]+[ÖO]ZEL(?![a-zçğıöşü])", True),
    ("gizlilik dereceli evrak", "belge", "Gizlilik Dereceli Belgeler Yön. m.4/1-c, m.8/1",
     r"(?m)^[^a-z0-9\n]*hizmete[ \t]+ozel[^a-z0-9\n]*$|hizmete\s+ozel(?:dir|\s+(?:gizlilik|derece|olarak\s+(?:isaret|siniflan"
     r"|belirlen|gonder|teslim))|\s+(?:yazi|belge|evrak)(?:dir|\s+olup))", False),
    # Eski "ÖZEL" derecesi kaldırıldı; bu damgalı belge Hizmete Özel işlem görür (aynı Yön. geçici m.1).
    # Yalnız tek başına satır olarak, büyük harfle (Özel Kalem, özel hesap gibi metin içi kullanım elenir).
    ("gizlilik dereceli evrak", "belge", "Gizlilik Dereceli Belgeler Yön. geçici m.1 (eski ÖZEL)",
     r"(?m)^[ \t]*Ö[ \t]{0,3}Z[ \t]{0,3}E[ \t]{0,3}L[ \t]*$", True),
    # KİŞİYE ÖZEL bir derece değil teslim usulüdür; belge üzerinde yalnız ilgilisinin tasarrufu vardır (ihtiyatla KIRMIZI)
    ("gizlilik dereceli evrak", "belge", "RYUEHY m.26/4-5", r"K[İI]Ş[İI]YE[ \t]+[ÖO]ZEL(?![a-zçğıöşü])", True),
    ("gizlilik dereceli evrak", "belge", "RYUEHY m.26/4-5",
     r"(?m)^[^a-z0-9\n]*kisiye[ \t]+ozel[^a-z0-9\n]*$|kisiye\s+ozel(?:dir|\s+(?:olarak\s+(?:isaret|gonder|teslim)|kayd[iı]yla"
     r"|ibaresi|zarf))", False),
    ("gizlilik dereceli evrak", "belge", "Gizlilik Dereceli Belgeler Yön. m.4/1",
     r"gizlilik\s+derecesi\s*(?:[:\-]\s*)?(?:cok\s+gizli|gizli|ozel|hizmete\s+ozel)|cikis\s+kontrol\s+no|gizli\s+belge\s+senedi",
     False),
    # --- Disiplin ve soruşturma. Hizmete Özel kapsamı: "ilgili personele zarar verebilecek özlük ve disiplin işlemlerine
    #     ilişkin bilgi içeren belgeler" (Gizlilik Dereceli Belgeler Yön. m.5/3-ç), soruşturmaya zarar verebilecek belgeler
    #     (m.5/3-d). Bu bentler Hizmete Özel derecesinin kullanıldığı belge türlerini sayar; dereceyi birim veya alt birim
    #     yöneticisi verir, damgasız belge kendiliğinden gizlilik dereceli olmaz. Program bu türleri damga beklemeden
    #     ihtiyaten durdurur. Muhakkik raporu gizli yazıyla sunulur (Disiplin Yön. m.29/3).
    ("disiplin/soruşturma", "belge", "Gizlilik Dereceli Belgeler Yön. m.5/3-ç, m.5/3-d (Hizmete Özel derecesi verilebilecek belgeler; ihtiyaten "
     "durdurulur); 657 m.31; TCK m.258; Disiplin Yön. m.29/3",
     r"sorustur|\bmuhakkik|4483\s+sayili|on\s+inceleme\s+izni|ifade\s+tutanag|ifadesine\s+basvur|tanik\s+(?:ifadesi|beyani)"
     r"|savunma(?:sinin|nin|ya)?\s+(?:istem|istenmesi|davet)|savunma\s+yazisi|disiplin\s+(?:kurulu|amiri|cezasi|cezasina"
     r"|sorustur|islem|dosyasi|suc)|yuksek\s+disiplin|dizi\s+pusulasi", False),
    ("disiplin/soruşturma", "belge", "657 m.125 (memur disiplin cezaları); işçide toplu iş sözleşmesi disiplin hükümleri",
     r"uyarma\s+cezasi|kinama\s+cezasi|ayliktan\s+kesme|kademe\s+ilerlemesinin\s+durdurulmasi"
     r"|devlet\s+memurlugundan\s+cikarma|memurluktan\s+cikarma|ihtar\s+cezasi|yevmiye\s+kesme", False),
    # İhbarcı ve şikâyetçinin kimliği gizli tutulur (4483 m.4/4; hüküm memur suçu ihbarını alan başsavcı ve
    # izin merciine yöneliktir, ihtiyatla her ihbar dilekçesine uygulanır)
    ("disiplin/soruşturma", "belge", "4483 m.4/4 (başsavcılar ve yetkili merciler ihbarcı veya şikâyetçinin kimlik bilgilerini gizli tutar; "
     "ihtiyaten her ihbar dilekçesine uygulanır)",
     r"ihbarci|muhbir|ihbar\s+dilekce|sikayetcinin\s+kimli", False),
    # --- Ceza mahkûmiyeti ve güvenlik tedbiri (KVKK m.6/1). "Güvenlik tedbiri" yalnız kişi hakkında hükmedilmişse:
    #     "bilgi güvenliği tedbirleri alınır" cümlesi bu değildir (12.11.2026 mevzuat uyum matrisi).
    ("ceza/güvenlik tedbiri", "belge", "KVKK m.6/1",
     r"adli\s+sicil|sabika|mahkumiyet|hukumlu|tutuklu|iddianame|ceza\s+davasi|arsiv\s+arastirmasi"
     r"|denetimli\s+serbestlik|guvenlik\s+tedbiri(?:ne|nin)?\s+(?:hukmedil|hukmolun|karar\s+veril)"
     r"|hakkinda\s+(?:[a-z]+\s+){0,3}guvenlik\s+tedbiri"
     # 22.11.2026 bağımsız denetim: kişi hakkında bitmiş olay bildiren biçim (kanunun "hapis cezası ile cezalandırılır"
     # kuralı değil)
     r"|hapis\s+cezasi(?:na)?\s+(?:carptiril|mahkum\s+(?:edil|ol))(?:mis|di)|hapis\s+cezasi\s+al(?:mis|di)"
     r"|\bmahkum\s+(?:edil|ol)(?:mis|mus|di|du)(?!gu|gi|ki|ku)|\btutuklan(?:mis|di)(?![gk])"   # 03.12.2026: kişi hakkında bildirim
     r"|cezaevin(?:de|den)\s+(?:bulunmakta|kal(?:mis|di)|yat(?:mis|ti)|tahliye|cik(?:mis|ti)|hukumlu|tutuklu)", False),
    # --- Mal bildirimi: içeriği hakkında hiçbir şekilde açıklama yapılamaz (3628 m.9; Mal Bildirimi Hakkında Yön. m.15)
    ("mal bildirimi", "belge", "3628 m.9; Mal Bildirimi Hakkında Yön. m.15", r"mal\s+bildirim", False),
    # --- Kimlik belgesinin kendisi (kimlik kartı, nüfus cüzdanı, pasaport, sürücü belgesi): belgede kişisel veriden
    #     başka bir şey yoktur, maskelemekle kullanılacak bir şey kalmaz (KVKK m.3/1-d, m.4/2-ç ölçülülük). CB 2019/12 b.1
    #     "nüfus kayıt bilgileri"nin depolanmasını düzenler; tek bir kimlik kartına uygulanması lafzın genişletilmesi
    #     olacağından dayanak gösterilmez (12.11.2026 teyit). Belge türü + kimlik alanı birlikte aranır (\A çapası: tek
    #     konumdan denenir, uzun metinde yavaşlamaz).
    ("kimlik belgesi", "belge", "KVKK m.3/1-d, m.4/2-ç",
     r"(?s)\A(?=.*(?:kimlik\s*kart|identity\s*card|nufus\s*cuzdan|pasaport|passport|surucu\s*belges|driving\s*licen))"
     r"(?=.*(?:soyad|surname|dogum\s*tarih|date\s*of\s*birth|given\s*name|seri\s*no|document\s*no|gecerlilik"
     r"|valid\s*until|uyrug|nationality|baba\s*adi|ana\s*adi|anne\s*adi))", False),
    # --- Nüfus kayıt bilgisi yurt içinde depolanır (CB 2019/12 Genelge bent 1); kayıt örneği din hanesi de taşıyabilir
    ("nüfus kaydı", "belge", "CB 2019/12 b.1; KVKK m.6/1",
     r"nufus\s+kayit\s+ornegi|vukuatli\s+nufus|nufus\s+aile\s+kayit|aile\s+nufus\s+kayit", False),
    # --- Sağlık (KVKK m.6/1 "sağlığı"; sağlık kayıt bilgisinde CB 2019/12 b.1): rapor, teşhis, engellilik, istirahat, kan grubu.
    #     Rapor/istirahat/engellilik/kan grubu için Kurul kararı okunmadı; "sağlığı" lafzının genişliğine ihtiyatla dayanılır.
    #     12.11.2026: yalın "istirahat" ve "reçete" sağlık bağlamına bağlandı ("personel istirahat odası", "yem reçetesi",
    #     "beton reçetesi" sağlık verisi değildir); hayvan ve bitki bağlamı aşağıda _KIRMIZI_BAGLAM ile ayrılır.
    ("sağlık verisi", "içerik", "KVKK m.6/1, m.6/3; sağlık kayıt bilgisinde CB 2019/12 b.1",
     r"saglik\s+(?:kurulu\s+)?raporu|saglik\s+kurulu|heyet\s+raporu|\bteshis(?:i)?\s*[:(]|teshisi\s+(?:kon|ile)|teshis\s+edil|\btani\s*[:(]|\bicd[- ]?10"
     r"|istirahat\s+(?:rapor|suresi|izni|kagidi|veril)|(?:gun|hafta|ay)(?:luk)?\s+istirahat|istirahatli"
     r"|is\s+goremezlik\s+(?:rapor|belge|odene)"
     r"|epikriz|e-?recete|recete(?:si)?\s+(?:no|numarasi|bedeli|katilim)|(?:ilac|doktor|hekim|tabip|hasta)[a-z ]{0,20}recete"
     r"|receteli\s+ilac|recete\s+(?:edil|yaz)"
     r"|(?:hasta|doktor|hekim|engelli)\s+raporu\s*[:(]|engelli\s+raporu\s+(?:bulun|var\b|mevcut|ibraz)"
     r"|(?:yuzde|%)\s*\d{1,3}\s*(?:oraninda\s+)?engelli\s+raporu|recete\s+duzenlen"
     r"|hastalik\s+izni|raporlu\s+izin|tibbi\s+(?:rapor|kayit|tedavi)|tedavi\s+gor"
     r"|engel(?:lilik)?\s+(?:orani|derecesi|durumu)|ozur\s+(?:orani|durumu)|engelli\s+saglik|hastane\s+kayd"
     r"|hamilelik|gebelik|dogum\s+izni\s+raporu|psikiyatri|kronik\s+hastalik|ilac\s+kullan|kan\s+grubu"
     # 22.11.2026 bağımsız denetim: "diyabet hastasıdır", "ameliyat olmuştur", "raporludur", "hamiledir", "görme
     # engellidir", "yüzde 60 engellidir". Yalnız kişi hakkında bildirim kipi; "engelli olup olmadığı" sorusu ve
     # "görme engelli öğrencilere yönelik" proje anlatımı sayılmaz.
     r"|[a-z]+\s+hastasi(?:dir|\s+olup(?!\s+olma)|\s+oldugundan)|ameliyat\s+(?:ol(?:mus|du)|edil(?:mis|di))"
     r"|raporlu(?:dur|\s+olarak\s+izin|\s+oldugundan)|(?:hamile|gebe)(?:dir|\s+olup(?!\s+olma)|\s+oldugundan|\s+kal(?:mis|di))"
     r"|engelli(?:dir|\s+olup(?!\s+olma)|\s+oldugundan)"
     r"|(?:yuzde|%)\s*\d{1,3}\s*(?:oraninda\s+)?engel(?:li(?:dir|\s+olup(?!\s+olma)|\s+oldugundan)|i\s+bulunmakta)"
     # 25.11.2026 uyum denetimi: "20 haftalık hamile", "hamile olduğunu bildirmiştir"
     r"|(?<=haftalik )(?:hamile|gebe)\b|(?:hamile|gebe)\s+oldugunu\s+(?:bildir|beyan|belirt|soyle)"
     r"|\btanisi\s+kon(?:ul)?(?:mus|du)|\bhiv\s+(?:testi\s+)?pozitif(?!\s+(?:birey|kisi|hasta|vaka))"
     r"|\b(?:kanser|seker|diyabet|kalp|tansiyon|bobrek|epilepsi|astim|sizofreni|hepatit|verem)\s+hastasi"
     r"(?:(?=[ \t]*(?:[.,;\r\n]|$))|\s+olan(?!\s+(?:birey|kisi|vatandas|hasta|cocu|ogrenci)))"
     r"|(?:alkol|madde|uyusturucu|kumar)\s+bagimlisi(?:dir|\s+oldug)"
     r"|engelli\s+kadrosu(?:nda|ndan|na)\s+(?:calis|gorev\s+yap|atan|istihdam\s+edil)", False),
    # --- Sendika üyeliği (KVKK m.6/1; hukuka aykırı verme TCK m.136/1). TCK m.135/2 kaydetme suçunun ağırlaşmış
    #     hâlidir, vermeyi düzenlemez; dayanak gösterilmez (12.11.2026 bağımsız atıf denetimi)
    ("sendika üyeliği", "içerik", "KVKK m.6/1, m.6/3; TCK m.136/1",
     r"sendika(?:ya|nin|sina)?\s+(?:uye|aidat|kesinti|uyeligi|uyelik)|sendika\s+uyelik|uyelikten\s+cekilme"
     # 22.11.2026 bağımsız denetim: "… Sendikası üyesidir", "sendikalıdır", "Memur-Sen üyesidir"
     r"|sendikasi(?:nin|na)?\s+uye|sendikali(?:dir|\s+(?:personel|isci|calisan|uye|oldugu))"
     r"|(?:memur|kamu|egitim|saglik|turk|hak|tum\s*bel|buro\s*memur|enerji|tarim|yol|haber|birlesik\s*kamu|ozbuy)"
     r"[- ]?(?:sen|is)\s+uye(?:si(?:dir|\s+olup|\s+oldugu)|dir)"
     r"|\b[a-z]{3,}-(?:sen|is)\s+uyesi(?:dir|\s+olup|\s+oldugu)"     # 25.11.2026: listede olmayan sendika
     r"|\bsendika(?:si)?[ \t]*[:：][ \t]*[a-z]+(?:[ ][a-z]+)?[- ](?:sen|is)\b|sendikaya\s+uyedir", False),
    # --- Diğer özel nitelikli (KVKK m.6/1 tam liste): ırk, etnik köken, siyasi düşünce, felsefi inanç, din, mezhep
    #     veya diğer inançlar, kılık ve kıyafet, dernek/vakıf üyeliği, cinsel hayat, biyometrik ve genetik veri.
    #     12.11.2026 mevzuat uyum matrisi: "mezheb" kökü "mezhep" yazımını kaçırıyordu; din, mezhep ve inanç form alanı
    #     ("Dini: …"), parti üyeliği, cinsel yaşam ve yönelim eklendi (6698 "cinsel hayat" der; TCK m.135/2
    #     aynı kavramı "cinsel yaşam" diye anar, sözcük oradan alındı).
    ("diğer özel nitelikli veri", "içerik", "KVKK m.6/1, m.6/3; genetik ve biyometrik veride CB 2019/12 b.1",
     r"dini\s+inanc|mezhe[bp]|felsefi\s+inanc|\birki?\b(?!\s+(?:ayrim|ayirim|esitlig|gozet))|etnik\s+koken"
     r"|siyasi\s+(?:dusunce|gorus)"
     r"|parti\s+uyeli(?:gi|k)|partiye\s+uye|siyasi\s+parti[a-z]*\s+uye|parti\s+uyesi(?:dir|\s+ol)"
     r"|(?<![a-z])(?:dini|mezhebi|inanci)[ \t]*[:：](?=[ \t]*[a-z])|(?m:^)[ \t]*din[ \t]*[:：](?=[ \t]*[a-z])"
     r"|dernek\s+uyeli|vakif\s+uyeli|kilik\s*(?:ve\s*)?kiyafet|cinsel\s+(?:hayat|yasam|yonelim|tercih|kimlig)"
     r"|biyometrik|parmak\s+izi|yuz\s+tanima|retina|genetik\s+veri|\bdna\b"
     # 22.11.2026 bağımsız denetim: kişi hakkında din, köken ve kıyafet bildirimi
     r"|inancina\s+mensup|(?:alevi|sunni|h[i]?ristiyan|yahudi|musevi|ezidi|yezidi|nusayri|caferi|ateist|deist|agnostik)"
     r"(?:[dt]ir|\s+oldugu(?:ndan|nu)|\s+inancin)"
     r"|(?:kurt|arap|ermeni|rum|laz|cerkez|gurcu|zaza|suryani|roman|turkmen|azeri|abaza|bosnak)\s+kokenli"
     r"(?:dir|\s+olup|\s+oldugundan|\s+(?:personel|vatandas|kisi|aile))"
     r"|(?:basortulu|tesetturlu)(?:dur|\s+oldugundan|\s+olarak\s+(?:calis|gorev))"
     # 25.11.2026 uyum denetimi: kişi hakkında bildirim kipi; kuruluş adının yalın geçmesi sayılmaz
     r"|(?:partisi|partisinin|dernegi|derneginin|vakfi|vakfinin)\s+uyesi(?:dir|\s+olup|\s+oldugu(?:nu|ndan))"
     r"|\bmusluman(?:dir|\s+oldugu(?:nu|ndan)?)|kokenli\s+oldugunu|(?:diger\s+)?inanclari[ \t]*[:：](?=[ \t]*[a-z])"
     r"|(?<![a-z])(?:chp|mhp|akp|ak\s+parti|iyi\s+parti|dem\s+parti|hdp|tip|saadet\s+partisi)(?:nin|li)?\s+uyesi(?:dir|\s+olup|\s+oldugu)"
     r"|(?:dernege|vakfa|partiye)\s+uyedir|\b(?:escinsel|biseksuel|transseksuel|lezbiyen)(?:dir|\s+oldug)"
     r"|(?:basortulu|tesetturlu)\s+(?:personel|calisan|memur|ogretmen|ogrenci)"
     r"|avuc\s+ici\s+(?:damar|izi|tara)|(?:el|parmak)\s+damar\s+izi|iris\s+tara"
     r"|genetik\s+(?:test|tarama|analiz|inceleme)[a-z]*\s+sonuc|genetik\s+hastali", False),
]
# Aynı sözcük insana ait olmadığında özel nitelikli veri değildir: hayvan ırkı, sürüde gebelik, zirai ilaç kullanımı,
# hayvan sağlık raporu, bitki DNA analizi, biyometrik fotoğraf (istenen belge), teknik heyet raporu. Tetikleyen ifade
# bu bağlamdaysa o eşleşme sayılmaz, metindeki öteki eşleşmelere bakılır (12.11.2026: 15 uydurma tarım, hayvancılık ve
# yapı cümlesinin 12'si KIRMIZI çıkıyordu). (tetikleyen ifade, sayılmayan bağlam, önceki karakter, sonraki karakter)
_INSAN_DISI = (r"hayvan|veteriner|\bsigir|\binek|\bduve|buzagi|\bdana\b|\bkoyun|\bkeci|\bkuzu|\boglak|\bmanda\b|kanatli"
               r"|\btavuk|\bari\b|aricilik|\bkovan|\bkoloni|damizlik|\bsuru(?:de|ye|nun|ler|su|deki)?\b|\bahir|\bagil"
               r"|\bbesi\b|\byem\b|\brasyon|zirai|\bbitki|\bfidan|\btohum|\bbugday|\barpa\b|\bzararli|yabanci\s+ot"
               r"|buyukbas|kucukbas|irk\s+islah|\btarla|\bhasat|\bsera\b|\bmelez|yerli\s+irk|kultur\s+irk"
               r"|(?:et|sut)\s+irk|simental|holstein|montofon|morkaraman|akkaraman|\bivesi|\bzavot|\bjersey|\bangus"
               # 22.11.2026 (Faz 3): "toprakta DNA analizi", "mikrobiyal DNA"
               r"|\btoprak|mikrobiy|mikroorganizma|\bbakteri|\bmantar\b|\bfung")
_KIRMIZI_BAGLAM = [(re.compile(t), re.compile(b), once, sonra) for t, b, once, sonra in [
    (r"^irki?$|^dna$|^gebelik$|^kronik\s+hastalik$|^ilac\s+kullan$|^genetik|^tedavi\s+gor$|^teshis|^saglik\s+raporu$"
     r"|\shastasi|^(?:hamile|gebe)|^ameliyat",
     _INSAN_DISI, 90, 90),
    # Üye olan ya da mahkûm edilen kişi değil kuruluşsa özel nitelikli veri değildir (25.11.2026)
    (r"uyedir$|uyesidir$|^mahkum\s", r"\bkurum|belediye|\bidare|\bfirma|\bsirket|bakanlig|universite|isletme|baskanlig"
                                     r"|tazminat|gider|\bodeme", 60, 0),
    (r"^biyometrik$", r"^biyometrik\s+(?:foto|resim|vesikalik)", 0, 25),
    # Cihazın kendisi kişi verisi değildir: "parmak izi okuyuculu kapı", "yüz tanıma sistemi alımı" (22.11.2026, Faz 3).
    # "parmak izi kayıtları", "parmak izi verisi" yine sayılır.
    (r"^(?:parmak\s+izi|yuz\s+tanima|biyometrik)$",
     r"^(?:parmak\s+izi|yuz\s+tanima|biyometrik)[a-z]*\s+(?:okuyucu|okuma\s+(?:cihaz|unite)|tarayici|cihaz|kilit|terminal"
     r"|kapi|turnike|sensor|modul|ozellikli|destekli|sistemi\s+(?:alim|kurul|tak|temin|montaj))", 0, 40),
    (r"^heyet\s+raporu$", r"(?:teknik|muayene|kabul|bilirkisi|degerlendirme|inceleme|kesif|hakem|ekspertiz|denetim)"
                         r"(?:\s+(?:ve\s+)?[a-z]+)?\s+heyet", 45, 0),
]]


# İhale ve mevzuat istisnası kural ve koşul cümlesi içindir ("adli sicil belgesi istenir", "sağlık raporu sunulur").
# Aynı belgede bir KİŞİ hakkında tespit bildiren ifade ("hakkında disiplin soruşturması açılmış", "engel oranı yüzde
# 45", "sendika üyeliği bulunmakta", "adli sicil kaydında mahkûmiyet") istisnayı düşürür: üç ihale sözcüğü taşıyan
# inceleme notu özel nitelikli içerikle birlikte geçiyordu (12.11.2026 bağımsız denetim).
#
# Tespit ile kural cümlesi ayrımı (mevzuat metinleri bu ifadelerle KIRMIZI oluyordu):
# kanun "disiplin cezası almış olanlar", "hakkında soruşturma açılan", "hüküm giymiş olmamak", "mahkûmiyeti bulunanlar",
# "engel oranı yüzde 40 ve üzeri olan" diye ŞART koyar; tespit ise bitmiş bir olayı bildirir ("açılmıştır", "verilmiştir",
# "bulunmaktadır", "yüzde 45 olarak belirlenmiştir"). Ortaç ("-an"), mastar ("-ması"), koşul ("-mışsa", "ise") ve
# "olan / olmak / olmamak / bulunan" ile süren biçimler kural cümlesidir, sayılmaz.
_KOSUL = r"(?!s[ae]\b)(?!(?:[^a-z0-9]|\d){0,12}(?:ol(?:an|ma)|ise\b|bulun(?:an|ma)|sayil))"
_GECMIS = r"(?:mis" + _KOSUL + r"|di(?![gk]))"          # "açılmış(tır)", "açıldı"; "açıldığı", "açıldıktan" değil
_OLUMSUZ_SART = r"(?![^.;\n]{0,90}(?:bulunmama|bulunmayan|olmama|olmayan|yer\s+almama))"
_KISI_TESPITI = re.compile(
    r"hakkinda\s+(?:[a-z]+\s+){0,3}sorusturma(?:si)?\s+(?:acil" + _GECMIS
    + r"|acilmasina\s+(?:karar\s+veril" + _GECMIS + r"|olur\s+veril" + _GECMIS + r"))"
    r"|savunmasi\s+isten" + _GECMIS
    + r"|disiplin\s+cezasi\s+(?:(?:veril|al)" + _GECMIS + r"|ile\s+cezalandiril" + _GECMIS + r")"
    r"|engel\s+orani\s+(?:yuzde|%)\s*\d+(?![^.;\n]{0,30}(?:uzeri|ustu|alti|arasi|fazla|\baz\b|asagi|yukari|kadar"
    r"|olan(?:lar|\s+engelli)|[-–]\s*\d|\bila\b))"
    r"|epikriz(?:\s+raporu)?(?:nda|unda|inde|na\s+gore|e\s+gore)"
    r"|teshisi\s+konul" + _GECMIS + r"|tedavi\s+gormekte(?!\s+ol(?:an|ma))|istirahat\s+raporu\s+veril" + _GECMIS
    + r"|uyeligi\s+bulunmakta(?!\s+olan)|aidat\s+kesintisi\s+yapilmakta(?!\s+olan)"
    r"|sendikasina\s+uyedir|sendika\s+uyesidir"
    r"|(?:adli\s+sicil|sabika)\s+kaydinda" + _OLUMSUZ_SART
    + r"|mahkumiyet(?:i|leri)?\s+(?:bulunmakta(?!\s+olan)|bulundugu\s+(?:gorul|tespit|anlasil|belirlen)|gorulmus"
    r"|vardir|mevcuttur)"
    r"|hukum\s+giy" + _GECMIS)


def _baglam_disi(kat: str, m) -> bool:
    """Eşleşme, insana ait olmayan bir bağlamda mı (hayvan ırkı, yem reçetesi …)?"""
    ifade = m.group(0)
    for tetik, baglam, once, sonra in _KIRMIZI_BAGLAM:
        if tetik.search(ifade) and baglam.search(kat[max(0, m.start() - once):m.end() + sonra]):
            return True
    return False


# MATBU SÖZLEŞME VE ŞARTNAME HÜKMÜ (hizmet ve yemek sözleşmeleri KIRMIZI kalıyordu):
# tip sözleşmenin "Yüklenicinin ölümü, iflası, ağır hastalığı, tutukluluğu veya mahkûmiyeti" hükmü ile idari şartnamenin
# istekli yasakları bir KİŞİ hakkında bilgi taşımaz, kural koyar. Bu kalıptaki "tutuklu/mahkûmiyet" eşleşmesi sayılmaz,
# belgenin öteki eşleşmelerine bakılır; kişi adları ve numaralar yine maskelenir. Bitmiş olay bildiren cümle ("mahkûmiyeti
# bulunmaktadır", "tutuklanmıştır") kalıbın içinde de olsa sayılır.
_MATBU_CEZA = re.compile(r"(?:yuklenici|istekli|alt\s+yuklenici|ortak)[a-z]*\b[^.;\n]{0,110}"
                         r"(?:tutuklulu|mahkumiyet|ozgurlugu\s+kisitlayici|hukum\s+giy)")
_OLAY_BILDIRIMI = re.compile(r"bulunmakta(?:dir)?\b(?!\s+olan)|vardir|mevcuttur|tutuklan(?:mis|di)|mahkum\s+(?:edil|ol)(?:mus|mis|du|di)"
                             r"|tespit\s+edil|anlasil(?:mis|di)")
# İŞ SAĞLIĞI VE GÜVENLİĞİ GÖREV TANIMI (03.12.2026, OSGB teklif formu ve teknik şartnamesi KIRMIZI kalıyordu): işyeri
# hekiminin ve yüklenicinin yükümlülüğünü sayan "çalışanların sağlık raporları", "tıbbi kayıtlar", "tedavi görmek üzere
# sevk", "kan grubu kartı" cümleleri kimsenin sağlık verisini taşımaz (6331 sayılı Kanun m.15 sağlık gözetimini görev
# olarak düzenler). En az üç İSG işareti taşıyan metinde, genel özneli (çalışanlar, işyeri hekimi, yüklenici) cümledeki
# genel sağlık terimi sayılmaz. Ad, etiket ya da kişi hakkında bildirim kipi taşıyan cümle (ad + tanı/rapor) KIRMIZI kalır.
_ISG_ISARETLERI = [re.compile(x) for x in (
    r"isyeri\s+hekim", r"is\s+guvenligi\s+uzman", r"\bosgb\b|ortak\s+saglik\s+ve\s+guvenlik\s+birim", r"\b6331\b",
    r"risk\s+degerlendirme", r"saglik\s+gozetim", r"is\s+sagligi\s+ve\s+guvenligi", r"diger\s+saglik\s+personel")]
_GENEL_SAGLIK_TERIMI = re.compile(
    r"^(?:saglik\s+(?:kurulu\s+)?raporu|saglik\s+kurulu|heyet\s+raporu|tibbi\s+(?:rapor|kayit|tedavi)|tedavi\s+gor"
    r"|ilac\s+kullan|kronik\s+hastalik|engel(?:lilik)?\s+(?:orani|derecesi|durumu)|ozur\s+(?:orani|durumu)"
    r"|is\s+goremezlik|hastalik\s+izni|raporlu\s+izin|kan\s+grubu|hamilelik|gebelik|psikiyatri|epikriz"
    r"|istirahat\s+(?:rapor|suresi|izni)|hastane\s+kayd)")
_GENEL_OZNE = re.compile(r"calisan(?:lar|larin|lara|lari|in|a)?\b|isci(?:ler|lerin|lere)\b|personel(?:in|e|i)?\b"
                         r"|isyeri\s+hekim|is\s+guvenligi\s+uzman|yuklenici|\bidare|\bosgb\b|saglik\s+personel")
_KISI_ISARETI = re.compile(r"adi\s+soyadi|ad\s+soyad|\bisimli|\badli\s+(?!sicil|tip)|t\.?\s?c\.?\s+kimlik|\bsicil\s+no"
                           r"|\[kisi|hastasi(?:dir|\s+olup)")


def _cumle(kat: str, m) -> str:
    """Eşleşmenin cümlesi (nokta ya da satır sonuna kadar; noktalı virgül cümleyi bölmez)."""
    b = max(kat.rfind(".", 0, m.start()), kat.rfind("\n", 0, m.start())) + 1
    e = min([x for x in (kat.find(".", m.end()), kat.find("\n", m.end())) if x >= 0] or [len(kat)])
    return kat[b:e + 1]


def _matbu_hukum(kat: str, m, kategori: str, isg: bool) -> bool:
    """Eşleşme, kişiye ait bilgi değil matbu sözleşme/şartname hükmü ya da İSG görev tanımı mı?"""
    if kategori == "ceza/güvenlik tedbiri":
        pencere = kat[max(0, m.start() - 130):m.end() + 40]
        return bool(_MATBU_CEZA.search(pencere)) and not _OLAY_BILDIRIMI.search(_cumle(kat, m))
    if kategori == "sağlık verisi" and isg and _GENEL_SAGLIK_TERIMI.match(m.group(0)):
        c = _cumle(kat, m)
        return bool(_GENEL_OZNE.search(c)) and not _KISI_ISARETI.search(c.strip())
    return False
# SARI: genel kişisel veri (KVKK m.3/1-d). Ölçülülük gereği maskelenir (m.4/2-ç); yurt dışına aktarım m.9'daki şartlara
# bağlıdır, hukuka aykırı verme TCK m.136/1'dir; m.137/1-a yalnız kamu görevlisinin görevinin verdiği yetkiyi kötüye
# kullanması hâlinde uygulanır. Maskeli çıktı anonim sayılmaz: anonim hâle getirme, verinin "başka verilerle
# eşleştirilerek dahi" kişiyle ilişkilendirilemeyecek hâle getirilmesidir (m.3/1-b); birim + unvan + tarih birleşimi
# kişiyi gösterebilir.
SARI_DAYANAK = ("KVKK m.3/1-d, m.4/2-ç, m.9; TCK m.136/1 (kamu görevlisi görevinin verdiği yetkiyi kötüye "
                "kullanırsa m.137/1-a)")
SARI_KURALLAR = [   # maskelenerek geçer; kişi adları da varsayılan olarak maskelenir
    ("bordro/maaş", r"bordro|maas\s+(?:bilgi|tutar|listesi)|net\s+odenen|brut\s+(?:maas|ucret)|ucret\s+pusula"
                    r"|icra\s+kesinti|nafaka|ele\s+gecen"),
    ("özlük", r"ozluk|sicil\s+(?:dosya|no)|kadro\s+derece|terfi|kademe\s+ilerleme|hitap|hizmet\s+cetveli"),
    ("yolluk/harcırah", r"yollu(?:k|gu)\s+bildirim|harcirah\s+(?:cetvel|bildirim|beyan|formu)|yolluk\s+(?:cetvel|beyan)"),
    ("izin", r"yillik\s+izin|izin\s+(?:formu|onayi|belgesi|talebi)|mazeret\s+izni"),
    ("kimlik belgesi", r"nufus\s+cuzdani|kimlik\s+karti|pasaport|surucu\s+belgesi|ehliyet|ikametgah"),
    ("kişi listesi", r"ad[ıi]?\s+soyad[ıi]|adi\s+soyadi|personel\s+listesi|katilimci\s+listesi|imza\s+listesi"),
]
# Kişiye yapılan ücret ödemesinin belgesi (23.12.2026): tek satırlık taranmış tazminat listesinde "bordro" ya da "adı
# soyadı" sözcüğü geçmediği için belge YEŞİL sayılıyor, personel adı aylık tutarların yanında açık kalıyordu.
_UCRET_KALEMI = (r"(?:maas|ucret|ikramiye|huzur\s+hakki|ek\s+odeme|ek\s+ders|fazla\s+(?:mesai|calisma)|(?:kidem|ihbar|proje|arazi|makam"
                 r"|temsil|gorev|ozel\s+hizmet|is\s+guclugu|yabanci\s+dil|denetim)\s+tazminat)[a-z]{0,9}")
# başlık satırı: "BÜYÜK PROJE TAZMİNATI ÖDEME LİSTESİ", "Fazla Mesai Ücreti Çizelgesi"
_UCRET_BASLIGI = re.compile(rf"(?m)^[^\n.;]{{0,60}}(?<![a-z]){_UCRET_KALEMI}[^\n.;:]{{0,40}}(?<![a-z])(?:liste|cetvel|cizelge|bordro|pusula"
                            r"|icmal|tahakkuk)[a-z]{0,6}[^\n.;:]{0,25}$")
# sütun başlığı: kişi sütunu ile ücret sütunu aynı satırda ("Unvanı … Brüt Ücret … Net Ödenen")
_UCRET_SUTUNU = re.compile(rf"(?m)^(?=[^\n]*(?:ad[ıi]?\s*soyad|unvan|personel))(?=[^\n]*(?<![a-z]){_UCRET_KALEMI})[^\n.;]{{8,160}}$")
# ödeme cümlesi: "proje tazminatının ödenmesi", "fazla mesai ücreti ödemesi", "maaş ödemesi"
_UCRET_ODEMESI = re.compile(rf"(?<![a-z]){_UCRET_KALEMI}\s+(?:[a-z0-9/.-]+\s+){{0,5}}ode(?:me|ne|nm|mes)[a-z]*")
_UCRET_DISI = re.compile(r"asgari\s+ucret|ucretsiz|ucret\s+tarife|(?:hizmet|danismanlik|abonelik|kullanim|lisans|kargo|noter|katilim|egitim"
                         r"|bakim|muayene|sigorta|vekalet|avukatlik|park|otopark|gecis|kopru|otoyol|giris|bilet|uyelik|islem|servis)\s+ucret[a-z]*|yuklenici")
_TUTARLI = re.compile(r"(?<![\d.,])\d{1,3}(?:\.\d{3})*,\d{2}(?!\d)")
UCRET_TUTAR_UZAKLIGI = 1500   # karakter: listenin ilk tutarı başlıktan en çok bu kadar sonra gelir
UCRET_YAZI_SINIRI = 6000      # karakter: ödeme cümlesi yalnız kısa yazıda sinyaldir; sözleşme ve şartname kural olarak anar


def ucret_belgesi(metin: str) -> bool:
    """Metin kişiye yapılan ücret, tazminat ya da fazla mesai ödemesinin belgesi mi (bordro, ödeme listesi, talimat, talep
    yazısı)? Böyle belgede personelin adı da maskelenir. Sözleşme, şartname ve firma ücreti ("hizmet ücreti") sayılmaz."""
    kat = katla(metin or "")
    duz = _UCRET_DISI.sub(" ", kat)
    # tutar başlığın yakınında aranır: uzun rehber ve kanunda geçen "personelin ücreti" satırı liste başlığı değildir
    if any(_TUTARLI.search(duz, max(0, m.start() - 300), m.end() + UCRET_TUTAR_UZAKLIGI)
           for rx in (_UCRET_BASLIGI, _UCRET_SUTUNU) for m in rx.finditer(duz)):
        return True
    return len(kat) <= UCRET_YAZI_SINIRI and bool(_UCRET_ODEMESI.search(duz))


_KIRMIZI_RX = [(k, d, dy, re.compile(o), bh) for k, d, dy, o, bh in KIRMIZI_KURALLAR]
_SARI_RX = [(k, re.compile(o)) for k, o in SARI_KURALLAR]

# Maske türü → (ne olduğu, dayanak). Tarama raporunda kullanıcıya gösterilir. Her atıf 12.11.2026'da maddenin kendi
# metninden okunarak yazıldı (6698 m.3/1-b, m.3/1-d, m.4/2-ç, m.6/1, m.6/3; TCK m.136/1). Tanım gereği genel kişisel
# veri "kimliği belirli veya belirlenebilir gerçek kişiye ilişkin her türlü bilgi"dir (m.3/1-d); cihaz, abone ve plaka
# numarası kişiyi dolaylı olarak belirler.
_KV = "KVKK m.3/1-d"
MASKE_DAYANAK = {
    "TC": ("T.C. kimlik numarası", _KV), "KİŞİ": ("kişi adı", _KV), "GSM": ("cep telefonu", _KV),
    "TELEFON": ("telefon", _KV), "E-POSTA": ("e-posta adresi", _KV), "ADRES": ("açık adres", _KV),
    "IBAN": ("banka hesabı (IBAN)", _KV), "HESAP": ("hesap numarası", _KV), "KART": ("ödeme kartı numarası", _KV),
    "DOĞUM": ("doğum tarihi ve yeri", _KV), "AİLE": ("anne, baba, eş adı", _KV), "SİCİL": ("sicil numarası", _KV),
    "KİMLİK": ("kimlik, pasaport, sürücü belgesi numarası", _KV), "PLAKA": ("araç plakası", _KV + " (belirlenebilir kişi)"),
    "ARAÇ": ("şasi ve motor numarası", _KV + " (belirlenebilir kişi)"),
    "CİHAZ": ("cihaz kimliği (IMEI, MAC)", _KV + " (belirlenebilir kişi)"), "IP": ("IP adresi", _KV + " (belirlenebilir kişi)"),
    "ABONE": ("abone, müşteri, poliçe numarası", _KV + " (belirlenebilir kişi)"),
    "DOĞRULAMA": ("belge doğrulama kodu", _KV + " (kodla belgenin aslı sorgulanabilir)"),
    "SOSYAL": ("sosyal medya hesabı", _KV), "VKN": ("vergi kimlik numarası (gerçek kişi olabilir)", _KV),
    "DOSYA": ("dosya numarası", _KV + " (belirlenebilir kişi; kullanıcı ayarı)"),
    "UNVAN": ("tek kişiyi gösteren unvan", _KV), "TERİM": ("sizin eklediğiniz özel terim", "kullanıcı tercihi"),
    "SAĞLIK": ("sağlık verisi", "KVKK m.6/1, m.6/3"),
    "ŞİFRE": ("şifre, parola", "KVKK m.12/1-b (hukuka aykırı erişimin önlenmesi)"),
    "ANAHTAR": ("erişim anahtarı, belirteç", "KVKK m.12/1-b (hukuka aykırı erişimin önlenmesi)"),
    "CVV": ("kart güvenlik kodu", _KV), "SKT": ("kart son kullanma tarihi", _KV),
    "KONUM": ("konum koordinatı", _KV),
    "silinen sütun": ("başlığı kişisel veri gösteren sütun", "KVKK m.4/2-ç (ölçülülük); özel nitelikli sütunda m.6/1"),
    "silinen hücre": ("başlığı kişisel veri gösteren sütunun hücresi", "KVKK m.4/2-ç (ölçülülük); özel nitelikli sütunda m.6/1"),
    "bölünmüş numara": ("hanesi ayrı hücrelere yazılmış numara (kutulu form)", _KV),
    "silinen satır": ("sütunlarına oturtulamayan tablo satırı (kişisel veri sütunu taşıyan PDF tablosu)",
                      "KVKK m.4/2-ç (ölçülülük)"),
}
# Maskelenmiş çıktının hukuki niteliği ve programın dayandığı Kurum tavsiyesi (rapor altlığı)
CIKTI_NOTU = ("Maskeli çıktı anonim sayılmaz: anonim hâle getirme, verinin \"başka verilerle eşleştirilerek dahi hiçbir "
              "surette\" kişiyle ilişkilendirilemeyecek hâle getirilmesidir (KVKK m.3/1-b). Maskeli çıktı bu ölçüyü "
              "karşılamayabilir, kişisel veri olarak kalabilir (m.3/1-d): birim, unvan ve tarih birleşimi kişiyi "
              "gösterebilir, aynı numarayı taşıyan etiket ([KİŞİ#1]) belge içinde aynı kişiyi izletir. Yurt dışındaki bir yapay "
              "zekâ aracına vermek KVKK m.9'daki aktarım şartlarına tabidir; program bu şartları sağlamaz. Yüklemeden önce "
              "çıktıyı okuyun.")
REHBER_NOTU = ("Kişisel Verileri Koruma Kurumunun bireylere yönelik tavsiyesi (Üretken Yapay Zekâ ve Kişisel Verilerin "
               "Korunması Rehberi, Yayın No: 113, Kasım 2025, s.57): ad-soyad, adres, telefon numarası ve kimlik "
               "bilgileri gibi kişisel verilerin paylaşımından kaçınılmalı, üçüncü kişilere ait kişisel verilerin "
               "paylaşılmamasına özen gösterilmelidir.")

# UYARI: belgeyi durdurmaz, kullanıcıya gösterilir. Kişisel veri olmasa da başka bir gizlilik rejimine girebilecek içerik.
# Her dayanağın lafzı 12.11.2026'da okundu: 4734 m.9 "Yaklaşık maliyet … isteklilere veya ihale süreci ile resmî ilişkisi
# olmayan diğer kişilere açıklanmaz"; m.61 görevliler tekliflerin teknik ve malî yönlerine ilişkin gizli kalması gereken
# bilgi ve belgeleri ve işin yaklaşık maliyetini ifşa edemez; TCK m.239/1 ticari sır, bankacılık sırrı, müşteri sırrı, m.239/3 Türkiye'de oturmayan yabancıya açıklamada
# ceza üçte bir artar; Kurum rehberi s.58 sağlık, finans ve hukuki süreç bilgisinin paylaşılmamasını tavsiye eder.
UYARI_KURALLARI = [
    ("gizlilik ifadesi", "Gizlilik Dereceli Belgeler Yön. m.8/1 (damga büyük harfle, sayfa kenarında); damga biçiminde olmadığı "
     "için belge durdurulmadı, belge gizlilik dereceliyse yüklemeyin",
     r"hizmete\s+ozel|kisiye\s+ozel|\bgizli\s+(?:tutul|kalmas|bilgi|yazi)"),
    ("ihale: yaklaşık maliyet", "4734 m.9, m.61 (yaklaşık maliyet ihale süreciyle resmî ilişkisi olmayana açıklanmaz)",
     r"yaklasik\s+maliyet\s+(?:hesap\s+)?cetvel|yaklasik\s+maliyet(?:i)?\s*[:=]|yaklasik\s+maliyet\s+tutar"),
    ("ihale: teklif içeriği", "4734 m.61 (görevliler, tekliflerin teknik ve malî yönlerine ilişkin gizli kalması gereken bilgi ve belgeleri "
     "ifşa edemez)",
     r"birim\s+fiyat\s+teklif\s+(?:cetvel|mektub)|teklif\s+mektubu|teklif\s+edilen\s+(?:bedel|fiyat)"),
    ("ticari sır", "TCK m.239/1, m.239/3 (ticari sır, bankacılık sırrı, müşteri sırrı)",
     r"ticari\s+sir|gizlilik\s+sozlesmesi|musteri\s+sirri|bankacilik\s+sirri"),
    ("hukuki süreç", "Kurum rehberi s.58 (hukuki süreçlere ilişkin bilgilerin paylaşılmasından kaçınılmalı; bireylere yönelik tavsiye)",
     r"dava\s+dilekce|esas\s+no\s*[:.]\s*\d|icra\s+(?:dosya|takip)\s*(?:no|numarasi)|icra\s+mudurlugu(?:nun|nden)?\s+\d"
     r"|haciz\s+(?:ihbarname|yazisi|muzekkere)|ihtarname|mahkemesi(?:nin|nce)?\s+\d{4}/\d+"),
    ("finansal bilgi", "Kurum rehberi s.58 (finansal bilgilerin paylaşılmasından kaçınılmalı; bireylere yönelik tavsiye)",
     r"hesap\s+(?:ozeti|ekstresi)|kredi\s+(?:notu|skoru)|findeks|gelir\s+beyannamesi"),
]
_UYARI_RX = [(k, d, re.compile(o)) for k, d, o in UYARI_KURALLARI]


def uyarilar(metin: str) -> list:
    """[(konu, dayanak, bulunan ifade)]: belgeyi durdurmayan, kullanıcıya gösterilen dikkat notları. Mevzuat metninde
    (kuralı anlatan yönetmelik) uyarı verilmez."""
    if mevzuat_metni_mi(metin):
        return []
    kat = katla(metin)
    notlar = [(k, d, m.group(0)[:40]) for k, d, rx in _UYARI_RX if (m := rx.search(kat))]
    notlar += hukuk_notlari(metin)
    # Binlik ayraçlı 11 haneli sayı T.C. numarası hane denetimini tutuyor ama çevresi tutar gösterdiği için bırakıldı:
    # rastgele tutarların yaklaşık yüzde biri bu denetimi tutar, gerçek numara da olabilir; karar kullanıcıya bildirilir
    atlanan = []
    _binlik_tc_araliklari(katla_esit(metin), atlanan)
    if atlanan:
        notlar.append((f"binlik ayraçlı {len(atlanan)} sayı tutar sayılıp bırakıldı",
                       "sayı T.C. kimlik numarası hane denetimini de tutuyor; kimlik numarasıysa elle silin", ""))
    return notlar


# OCR'ın doğru yönde okuyup okumadığını anlamak için sık sözcükler (katlanmış). Ters ya da yan fotoğraf Tesseract'a
# sözcüğe benzeyen harf dizileri ("jepsag sweuues") ürettirir; bunlar bu listede geçmez. Belge dili + kimlik kartı İngilizcesi.
SIK_SOZCUKLER = frozenset("""
ve ile bir bu da de icin olan olarak gibi daha en cok her ya veya ama ancak kadar sonra once uzere dair ait
olup olan oldugu olmasi edilen edilmesi yapilan yapilmasi ilgili ilgi gore hakkinda tarafindan arasinda
ise ki mi ne nin nun in un dan den tan ten ya yi yu
tarih tarihi tarihli sayi sayili konu ek ekler sayfa madde fikra bent kanun yonetmelik yonerge genelge karar
olur imza imzasi muhur adi ad soyadi soyad unvan unvani gorev gorevi birim birimi kurum kurulus idare idaresi
baskan baskani baskanlik baskanligi mudur mudurlugu mudurluk koordinator koordinatorlugu genel bolge bakanlik
bakanligi valilik valiligi belediye belediyesi il ilce mahalle mahallesi mah cadde caddesi cad sokak sokagi sok
no numara numarasi daire kat apt blok bulvar bulvari koy koyu merkez
tc kimlik kart karti kimlik dogum yeri tarihi baba anne ana cinsiyet uyrugu uyruk seri gecerlilik nufus cuzdani
turkiye cumhuriyeti cumhuriyet republic turkey identity card surname name names given date birth document valid
until nationality gender sex serial mother father place of the and no
tutar tutari toplam tl lira kurus odeme odenen odeyen tahsilat makbuz makbuzu fatura faturasi bedel bedeli kdv
iban hesap banka sube aciklama miktar birim fiyat net brut maas ucret kesinti
proje projesi projeler sulama hayvancilik tarim kalkinma destek destegi program programi faaliyet rapor raporu
yil yili ay gun saat yer toplanti toplantisi katilim davet bilgi bilgilendirme talep dilekce basvuru basvurusu
sozlesme sartname ihale alim teklif yuklenici firma sirketi ltd sti as
saglik kurulu tani teshis tedavi hastane doktor hekim istirahat
ogrenci okul egitim ders sinif ogretmen
""".split())


def ocr_dil_puani(metin: str) -> int:
    """Metindeki sık Türkçe (ve kimlik kartı İngilizcesi) sözcük sayısı; doğru yönde okunmuş metin yüksek puan alır."""
    return sum(1 for t in re.findall(r"[A-Za-zÇĞİÖŞÜçğıöşü]{2,}", metin) if katla(t) in SIK_SOZCUKLER)


def ocr_puani(metin: str) -> int:
    """OCR metninde en az 3 harf/rakamlık sözcüklerdeki karakter sayısı (aynı sayfanın okumaları arasında seçim için)."""
    return sum(len(s) for s in re.findall(r"\S+", metin) if len(re.sub(r"[^0-9A-Za-zÇĞİÖŞÜçğıöşü]", "", s)) >= 3)


YON_GUVEN = 75      # Tesseract sözcük güveni: doğru yönde 78-96, ters okumada 17-33 (09.11.2026, 25 gerçek sayfa)
YON_SOZLUK = 0.5    # sözlükte bulunan sözcük oranı: doğru yönde 0,67-0,97, ters okumada 0-0,18 (aynı ölçüm)


def ocr_sozluk_orani(metin: str) -> float:
    """En az 3 harfli sözcüklerden sık sözcük listesinde ya da sözlükte (eki soyularak) bulunanların oranı."""
    harfli = [katla(h) for h in re.findall(r"[A-Za-zÇĞİÖŞÜçğıöşü]{3,}", metin)]
    return sum(1 for k in harfli if k in SIK_SOZCUKLER or sozluk_sozcugu(k)) / len(harfli) if harfli else 0.0


def ocr_yon_supheli(metin: str) -> bool:
    """Metin "güvenilir" geçse de ters taranmış olabilir mi? Ters okumada birkaç sözcük rastlantıyla tutar, kişisel veri
    tanınmaz (05.11.2026 servis raporu: yoğunluk 0,04; doğru yönde okunan 13 taranmış ekte en düşük 0,17). Eşik 0,10.
    Tablo ve liste sayfası doğru yönde okununca da sık sözcük azdır (09.11.2026: bütçe tablosu 0,06, 341 sözcük); Tesseract
    güveni YON_GUVEN ve sözlük oranı YON_SOZLUK üstündeyse şüpheli sayılmaz. Güven bilgisi olmayan metinde eski ölçü."""
    harfli = len(re.findall(r"[A-Za-zÇĞİÖŞÜçğıöşü]{2,}", metin))
    if harfli < 20 or ocr_dil_puani(metin) / harfli >= 0.10:
        return False
    g = getattr(metin, "guven", None)
    return not (g is not None and g >= YON_GUVEN and ocr_sozluk_orani(metin) >= YON_SOZLUK)


# --- Taranmış metinde okunaksız rakam ve tarih (23.12.2026). Elle doldurulmuş teklif formunun matbu yazısı düzgün okunur, el
# yazısı fiyat "7 SO A 2 SO" olur; sayfa bütün olarak güvenilir sayıldığı için uyarı çıkmıyordu. Değer tahmin edilmez ve
# silinmez, yanına işaret konur.
OKUNAKSIZ_RAKAM, OKUNAKSIZ_TARIH = "[rakam okunaksız]", "[tarih okunaksız]"
# düzgün görünen ama yanlış okunan rakam: belge de yanlış olabilir, bu yüzden "okunaksız" denmez
CARPIM_TUTMUYOR = "[miktar x fiyat tutmuyor]"
_BIRIM = r"(?:metre|mt|m2|m3|m|adet|ade|ad|kg|gr|lt|litre|paket|pk|kutu|takim|tk|rulo|top|set|ton|saat|gun|ay|kisi|cift)"
_MIKTAR = re.compile(r"(?<![a-z0-9])(?:\d[\d.,]*[ \t|]*" + _BIRIM + r"|" + _BIRIM + r"[ \t|]+\d[\d.,]*)(?![a-z0-9])\.?")
_TUTAR = re.compile(r"[₺]?(?:(?!0)\d{1,3}(?:\.\d{3})+|\d+)(?:,\d{1,4}|\.\d{1,2})?(?:tl|₺)?")
_PARA_SOZU = frozenset("tl ₺ try kdv haric dahil + - – — = : x * / | yok".split())
# "6.247,50" ikiye bölünmüş okunmuş: "6.24 7,50"
_BOLUNMUS_TUTAR = re.compile(r"\.\d{1,2}[ \t]+\d{1,2},\d{2}(?!\d)")
_FIYAT_BASLIGI = re.compile(r"birim[ \t]*fiyat|tutar|toplam")
_TOPLAM_SATIRI = re.compile(r"[ \t|]*(?:genel[ \t]+|ara[ \t]+)?top[li1]am(?:[ \t]+(?:tutar|bedel|fiyat)[a-z]*)?(?![a-z])[ \t:|]*")
_BITISIK_TARIH = re.compile(r"(?<![\d.,/-])(\d{3,4})\.(20[2-4]\d)(?![\d.,/-])")
# eğik çizgi 7 okunmuş: "1371272026" (yazar kasa fişi). Vergi numarası da 10 hanelidir; vergi satırında aranmaz
_YEDILI_TARIH = re.compile(r"(?<![\d.,/-])(?!\d{1,2}[./]\d{2}[./])(?:0[1-9]|[12]\d|3[01])[7/.](?:0[1-9]|1[0-2])[7/.]20[2-4]\d(?![\d.,/-])")
_BOZUK_YIL = re.compile(r"(?<![\d.,/-])(?:\d202\d|[013-9]02\d)(?![\d.,/-])")


def _bitisik_gun_ay(h: str) -> bool:
    """"712" → 7.12 olabilir mi? Gün ve ay arasındaki nokta düşmüş hâli: en az bir geçerli bölünüş bulunmalı."""
    return any(1 <= int(h[:i]) <= 31 and 1 <= int(h[i:]) <= 12 and len(h[i:]) <= 2 for i in (1, 2) if i < len(h))


def _okunaksiz_tutar(kuyruk: str, beklenen: int) -> bool:
    """Fiyat hücrelerinin metni okunaksız mı: beklenen sayıda düzgün tutar yok ve harf, simge karışık parça ya da dağılmış
    tek haneler var. Boş hücre (doldurulmamış form) okunaksız değildir."""
    ps = [p.strip("()[]") for p in re.split(r"[ \t|]+", kuyruk) if p.strip("()[]")]
    ks = [katla(p) for p in ps]
    temiz = [k for k in ks if _TUTAR.fullmatch(k)]
    bozuk = [p for p, k in zip(ps, ks) if k not in _PARA_SOZU and not _TUTAR.fullmatch(k)
             and (re.search(r"\d", p) or not p.isalpha() or (len(p) <= 4 and p.isupper()))]
    tek_hane = sum(len(k) == 1 for k in temiz)
    return (len(temiz) - tek_hane < beklenen) and (bool(bozuk) or tek_hane >= 2)


def _sayi_okumalari(k: str) -> set[float]:
    """"1.440" bin dört yüz kırk da bir virgül kırk dört de olabilir: yazımın verebileceği bütün değerler."""
    k = re.sub(r"tl|₺", "", k).strip(".,")
    if not re.fullmatch(r"\d+(?:[.,]\d+)*", k):
        return set()
    if "," in k:
        return {float(k.replace(".", "").replace(",", "."))} if k.count(",") == 1 else set()
    d = {float(k.replace(".", ""))} if re.fullmatch(r"\d+|\d{1,3}(?:\.\d{3})+", k) else set()
    return d | ({float(k)} if k.count(".") == 1 else set())


def _carpim_tutmuyor(miktar: str, kuyruk: str) -> bool:
    """Satırda miktardan sonra yalnız birim fiyat ve tutar varken çarpım tutmuyor mu? KDV'nin tutara eklenmiş hâli kabul edilir."""
    ps = [k for p in re.split(r"[ \t|]+", kuyruk) if (k := katla(p.strip("()[]"))) and k not in _PARA_SOZU]
    if len(ps) != 2 or not all(_TUTAR.fullmatch(p) for p in ps):
        return False
    m, b, t = (_sayi_okumalari(x) for x in (re.search(r"\d[\d.,]*", miktar).group(0), *ps))
    return bool(m and b and t) and not any(
        abs(x * y * kdv - z) <= 0.006 * x * kdv + 0.02 for x in m for y in b for z in t for kdv in (1, 1.01, 1.1, 1.2))


def okunaksiz_isaretle(metin: str) -> str:
    """OCR metninde okunaksız fiyat satırının sonuna ve belirsiz tarihin yanına işaret koyar; metnin kendisini değiştirmez.
    Fiyat yalnız fiyat başlığı taşıyan tablonun kalem ve toplam satırlarında aranır. İki kez çağrılırsa işaret yinelenmez."""
    cikti, beklenen, kalan = [], 0, 0
    for satir in metin.split("\n"):
        kat = katla_esit(satir)
        if OKUNAKSIZ_RAKAM in satir or OKUNAKSIZ_TARIH in satir or CARPIM_TUTMUYOR in satir:
            cikti.append(satir)
            continue
        toplam = _TOPLAM_SATIRI.match(kat)
        if _FIYAT_BASLIGI.search(kat) and not re.search(r"\d", kat) and not (toplam and kalan and "fiyat" not in kat):
            fiyat = bool(re.search(r"fiyat", kat))
            if not toplam or fiyat:
                beklenen, kalan = (2 if fiyat and re.search(r"tutar|toplam", kat) else 1), 60
        elif kalan:
            kalan -= 1
            kuyruk, n, miktar = None, beklenen, ""
            if toplam:
                kuyruk, n = kat[toplam.end():], 1
            elif re.match(r"[ \t|]*\d{1,3}[ \t.)|-]", kat) and (ms := list(_MIKTAR.finditer(kat))):
                kuyruk, miktar = kat[ms[-1].end():], ms[-1].group(0)
            if kuyruk is not None and (_okunaksiz_tutar(satir[len(satir) - len(kuyruk):], n)
                                       or toplam and _BOLUNMUS_TUTAR.search(kuyruk)):
                satir = satir.rstrip() + " " + OKUNAKSIZ_RAKAM
            elif miktar and n == 2 and _carpim_tutmuyor(miktar, kuyruk):
                satir = satir.rstrip() + " " + CARPIM_TUTMUYOR
        yeni = _BITISIK_TARIH.sub(lambda m: m.group(0) + (" " + OKUNAKSIZ_TARIH if _bitisik_gun_ay(m.group(1)) else ""), satir)
        if yeni == satir and not re.search(r"vergi|vkn|v\.?[ \t]?d\b|tckn|iban|(?<![a-z])no(?![a-z])", kat):
            yeni = _YEDILI_TARIH.sub(lambda m: m.group(0) + " " + OKUNAKSIZ_TARIH, satir)
        if yeni == satir and _BOZUK_YIL.search(kat) and not re.search(r"\d[./]\d{1,2}[./]\d", kat) and (
                "tarih" in kat or len(kat.split()) <= 4 and not re.search(r"toplam|tutar|tl\b|₺|(?<![a-z])no|sayi|kod|\[", kat)):
            yeni = satir.rstrip() + " " + OKUNAKSIZ_TARIH
        cikti.append(yeni)
    return "\n".join(cikti)


def okunaksiz_ozeti(metin: str) -> str:
    """İşaretlenmiş metnin uyarı cümlesi; işaret yoksa boş."""
    r, t, c = metin.count(OKUNAKSIZ_RAKAM), metin.count(OKUNAKSIZ_TARIH), metin.count(CARPIM_TUTMUYOR)
    o = " ve ".join(([f"{r} satırda rakam"] if r else []) + ([f"{t} yerde tarih"] if t else [])) + (" okunaksız" if r or t else "")
    return ", ".join(([o] if o else []) + ([f"{c} satırda miktar ile birim fiyatın çarpımı tutarı vermiyor"] if c else []))


def ocr_guvenilir(metin: str) -> bool:
    """OCR metni güvenilir mi? Fotoğraf bulanık, eğik, parlak ya da el yazısıysa Tesseract tek harf ve rakam
    kırıntıları üretir; o metin "temiz" sayılamaz, içindeki kişisel veri tanınmamış olabilir (fail-closed).
    Ölçü: (1) boşluk dışı karakterlerin en az %60'ı en az 3 harf/rakamlık sözcüklerde olmalı; (2) metin bir dile
    benzemeli: en az 2 sık sözcük ya da harfli sözcüklerin en az %30'u sık sözcük (ters/yan okumanın harf dizileri elenir)."""
    sozcukler = re.findall(r"\S+", metin)
    toplam = sum(len(s) for s in sozcukler)
    if toplam == 0:
        return False
    iyi = sum(len(s) for s in sozcukler if len(re.sub(r"[^0-9A-Za-zÇĞİÖŞÜçğıöşü]", "", s)) >= 3)
    harfli = len(re.findall(r"[A-Za-zÇĞİÖŞÜçğıöşü]{2,}", metin))
    dil = ocr_dil_puani(metin)
    return iyi / toplam >= 0.6 and (dil >= 2 or (harfli > 0 and dil / harfli >= 0.3))


_KIMLIK_TURU = re.compile(r"kimlik\s*kart|identity\s*card|nufus\s*cuzdan|pasaport|passport|surucu\s*belges|driving\s*licen")
_KART_INGILIZCE = ("surname", "given name", "date of birth", "nationality", "valid until", "document no",
                   "identity card", "republic of turkey", "date of expiry", "place of birth")
# Makine okunur bölge (ICAO 9303 TD1/TD3): "<" dolgulu 25-44 karakterlik satır; kimlik kartı ve pasaportun arka yüzü
_MRZ = re.compile(r"(?m)^[ \t]*(?=[A-Z0-9< ]*<<)[A-Z0-9<][A-Z0-9< ]{23,46}[A-Z0-9<][ \t]*$|I[<K]TUR|P<TUR")


def kimlik_belgesi_mi(metin: str) -> str:
    """Metin bir kimlik belgesinin kendisi mi (kart, cüzdan, pasaport, ehliyet görüntüsü)? Bulunan işaretin adı ya da "".
    Kartın OCR'ı kısa ve eksiktir (alan adları okunmayabilir); bu yüzden birden çok yol denenir."""
    kat = katla(metin)
    if _MRZ.search(metin):
        return "makine okunur bölge"
    if sum(1 for e in _KART_INGILIZCE if e in kat) >= 2 and len(kat) < KART_UZUNLUK:   # İngilizce başvuru formu değil
        return "kart alan adları"
    if _KIMLIK_TURU.search(kat) and len(kat) < 1500 and not _MALI_FORM.search(kat) and not _SORGU_CIKTISI.search(kat) \
            and any(
            tc_gecerli(re.sub(r"\D", "", m.group(0))) for r in (RE_TC, RE_TC_AYRIK) for m in r.finditer(metin)):
        return "belge türü + kimlik numarası"
    return ""


# Mevzuat metni: "MADDE 1 –" biçimli en az 5 madde başlığı. Yönetmelik disiplin kurulu, adli sicil, sağlık raporu,
# mal bildirimi sözcüklerini kural olarak anar; kimsenin verisini taşımaz (01.11.2026: Resmî Gazete derlemesi KIRMIZI
# sayılmıştı). Gizlilik damgası mevzuat metninde de KIRMIZI'dır; kişisel veri yine maskelenir.
_MADDE_BASLIGI = re.compile(r"(?m)^[ \t]*(?:GEÇİCİ[ \t]+|EK[ \t]+)?MADDE[ \t]+\d+[ \t]*[–-]")
# Kimlik kartı metni kısadır; uzun belgede "pasaport" ile "soyadı" geçmesi kimlik belgesi demek değildir (başvuru formu)
KART_UZUNLUK = 3000
# Mali form başlığı (ödeme belgesi eki geçici görev yolluğu bildirimi KIRMIZI sayılmıştı): yolluk bildirimi, harcırah,
# gündelik, bilet, fatura formu kimlik alanı ("T.C. Kimlik No", "Pasaport No", "Adı Soyadı") taşır ama kimlik belgesinin
# kendisi değildir; SARI sınıfta maskelenir. Kartın kendi işaretleri (makine okunur bölge, İngilizce kart alanları) yine
# KIRMIZI'dır; aynı PDF'e eklenmiş kartın ön yüzü bu yolla tanınmayabilir (bilinen sınır).
_MALI_FORM = re.compile(r"yolluk(?:u)?\s+bildirim|yollugu\s+bildirim|harcirah|\bgundeli[kg]|gorev\s+emri|ucret\s+bordro"
                        r"|e-?\s?arsiv\s+fatura|e-?\s?fatura|\bfatura\s+(?:no|tarihi)|e-?\s?bilet|\bbilet\s+(?:no|ucreti)"
                        r"|odeme\s+emri|hakedis|tahakkuk")
# Yasaklılık sorgu çıktısı (ödeme belgesi eki: her doğrudan temin ödemesinde KIRMIZI kalıyordu): ihalelere katılmaktan
# yasaklılık sorgusunun sonucu "pasaport" alan adı ile sorgulanan kişinin TC numarasını taşır, kimlik belgesi değildir;
# TC maskelenir, belge SARI geçer. Kartın kendi işaretleri (makine okunur bölge, İngilizce kart alanları) KIRMIZI kalır.
_SORGU_CIKTISI = re.compile(r"(?s)\A(?=.*yasaklilik)(?=.*sorgula)|yasakli\s+kay(?:it|di)")


_MEVZUAT_ONB: dict = {}


def mevzuat_metni_mi(metin: str) -> bool:
    """Madde başlıklı ve kişisel veri taşımayan metin. Mevzuatın kendisi kimsenin verisini taşımaz; içinde TC, telefon,
    doğum tarihi ya da etiketli ad bulunan belge (doldurulmuş yönetmelik eki, dosyaya konmuş yönetmelik) istisna dışıdır."""
    if len(_MADDE_BASLIGI.findall(metin)) < 5:
        return False
    anahtar = (metin, id(ayarlar()))
    if anahtar in _MEVZUAT_ONB:
        return _MEVZUAT_ONB[anahtar]
    sonuc = not (etiketli_ad_araliklari(metin) or any(
        b[2] in ("TC", "IBAN", "GSM", "E-POSTA", "DOĞUM", "AİLE", "SAĞLIK", "KİMLİK", "ADRES") for b in bulgular(metin)))
    if len(_MEVZUAT_ONB) >= 4:
        _MEVZUAT_ONB.clear()
    _MEVZUAT_ONB[anahtar] = sonuc
    return sonuc


# İhale ve sözleşme dokümanı (01.11.2026: ihale dosyası da tutar ve koşul denetimi için işlenebilmeli):
# şartname "adli sicil belgesi istenir", "sağlık raporu", "soruşturma" sözcüklerini koşul olarak anar.
_IHALE_ISARETLERI = [r"\bistekli", r"\bihale\b|\bihalen|\bihaleye|\bihalesi", r"\byuklenici", r"\bsartname",
                     r"\bsozlesme", r"\bteklif", r"yaklasik\s+maliyet", r"(?:gecici|kesin)\s+teminat",
                     r"ihale\s+komisyonu", r"\bikn\b|ihale\s+kayit\s+numarasi", r"\b4734\b", r"\b4735\b"]
_IHALE_RX = [re.compile(x) for x in _IHALE_ISARETLERI]


def ihale_metni_mi(metin: str) -> bool:
    """En az 3 ayrı ihale işareti taşıyan ve kişisel veri taşımayan metin. Kurumun adresi ve IBAN'ı ihale ilanında
    olağandır, ilandaki irtibat e-postası da öyle (ikisi yine maskelenir), sayılmaz; TC, telefon, doğum tarihi, aile,
    sağlık, kimlik verisi ya da etiketli ad varsa (doldurulmuş teklif mektubu, personel listesi eki) istisna dışıdır.
    Boş form başlığı ("DOĞUM YERİ- İL") rakam taşımadığı için doğum tarihi sayılmaz."""
    kat = katla(metin)
    if sum(1 for rx in _IHALE_RX if rx.search(kat)) < 3:
        return False
    return not (etiketli_ad_araliklari(metin) or any(
        b[2] in ("TC", "GSM", "AİLE", "SAĞLIK", "KİMLİK")
        or (b[2] == "DOĞUM" and re.search(r"\d", metin[b[0]:b[1]])) for b in bulgular(metin)))


# Aydınlatma metni, kişisel verilerin korunması politikası ve rehberi (14.11.2026, internetten toplanan belgeler):
# özel nitelikli veri kategorilerini ("sağlık verisi", "ceza mahkûmiyeti", "sendika üyeliği") işlenen veri türü olarak
# sayar, kimsenin verisini taşımaz. Ölçüsü ihale metniyle aynıdır: TC, telefon, doğum tarihi, aile, sağlık, kimlik verisi
# ya da etiketli ad taşıyan belge (imzalanmış açık rıza, doldurulmuş başvuru formu) istisna dışıdır.
_BILGILENDIRME_ISARETLERI = [r"aydinlatma\s+(?:metni|yukumlulu)", r"veri\s+sorumlusu", r"kisisel\s+verilerin\s+korunmasi",
                             r"\b6698\b", r"ilgili\s+kisi", r"hukuki\s+sebep", r"isleme\s+amac",
                             r"(?:yurt\s*disina|ucuncu\s+kisilere)\s+aktar"]
_BILGILENDIRME_RX = [re.compile(x) for x in _BILGILENDIRME_ISARETLERI]


def bilgilendirme_metni_mi(metin: str) -> bool:
    """En az 4 ayrı kişisel veri bilgilendirme işareti taşıyan ve kişisel veri taşımayan metin."""
    kat = katla(metin)
    if sum(1 for rx in _BILGILENDIRME_RX if rx.search(kat)) < 4:
        return False
    return not (etiketli_ad_araliklari(metin) or any(
        b[2] in ("TC", "GSM", "AİLE", "SAĞLIK", "KİMLİK")
        or (b[2] == "DOĞUM" and re.search(r"\d", metin[b[0]:b[1]])) for b in bulgular(metin)))


# HUKUK BELGESİ AYARI ("hukuk_belgesi": true, varsayılan kapalı). 29.11.2026, kamuya açık 72 avukat belgesi sınaması:
# dilekçe, ihtarname, vekaletname şablonları ile yayımlanmış mahkeme kararlarının 34'ü KIRMIZI oldu; sebeplerin çoğu
# usul sözcüğüydü ("soruşturma", "disiplin kurulu", "tanık beyanı", "iddianame", "nüfus kayıt örneği ekte"). Ayar açıkken:
#   - disiplin/soruşturma kuralları belgeyi durdurmaz. Dayanakları kamu kurumunun kendi evrakına ilişkindir (Gizlilik
#     Dereceli Belgeler Yön. m.5/3-ç, m.5/3-d; 4483 m.4/4); avukatın dilekçesinde aynı sözcük usul terimidir.
#   - ceza/güvenlik tedbiri yalnız KİŞİ hakkında bitmiş olay bildiren biçimde durdurur (mahkûm edilmiş, hapis cezası
#     almış, tutuklanmış, cezaevinde bulunmakta, adli sicil kaydında …). "iddianame", "ceza davası", yalın "tutuklu"
#     usul terimi sayılır. Ceza mahkûmiyeti m.6/1 özel nitelikli veridir; bildirim kipi durdurmaya devam eder.
#   - nüfus kaydı kuralı yalnız kaydın kendisinde (cilt, hane, aile sıra, birey sıra alanı) durdurur; "nüfus kayıt
#     örneği ekte sunulmuştur" cümlesi durdurmaz.
#   - kimlik belgesi kuralı dilekçe, vekaletname ve ihtarname metninde aranmaz (alan adları formun kendisidir);
#     makine okunur bölge ve İngilizce kart alanları yine aranır.
#   - sağlık, sendika, din, ırk ve öteki m.6 kategorileri, gizlilik damgası ve mal bildirimi DEĞİŞMEZ, durdurur.
# Durdurmayan eşleşme dikkat notu olur (uyarilar). Maskeli metin anonim değildir (m.3/1-b).
_HUKUK_SERBEST = {"disiplin/soruşturma"}
_HUKUK_CEZA = re.compile(
    r"hapis\s+cezasi(?:na)?\s+(?:carptiril|mahkum\s+(?:edil|ol))(?:mis|di)|hapis\s+cezasi\s+al(?:mis|di)"
    r"|\bmahkum\s+(?:edil|ol)(?:mis|mus|di|du)(?!gu|gi|ki|ku)|hukum\s+giy" + _GECMIS
    + r"|cezaevin(?:de|den)\s+(?:bulunmakta|kal(?:mis|di)|yat(?:mis|ti)|tahliye|cik(?:mis|ti)|hukumlu|tutuklu)"
    r"|tutuklan(?:mis|di)(?![gk])|tutuklu\s+(?:bulunmakta|olarak\s+(?:bulun|kal))|hukumlu\s+(?:bulunmakta|olarak\s+bulun)"
    r"|(?:adli\s+sicil|sabika)\s+kaydinda" + _OLUMSUZ_SART
    + r"|mahkumiyet(?:i|leri)?\s+(?:bulunmakta(?!\s+olan)|vardir|mevcuttur)"
    r"|guvenlik\s+tedbiri(?:ne|nin)?\s+(?:hukmedil|hukmolun|karar\s+veril)|hakkinda\s+(?:[a-z]+\s+){0,3}guvenlik\s+tedbiri")
_HUKUK_NUFUS = re.compile(r"cilt\s*(?:no|numarasi)|hane\s*(?:no|numarasi)|aile\s+sira\s*(?:no|numarasi)|birey\s+sira")
_HUKUK_METNI = re.compile(r"vekaletname|azilname|\bvekil|dilekce|mahkemesi|noterlig|ihtarname|\bsayin\b|\bbaro(?:su|ya|ny)")


def hukuk_ayari() -> bool:
    return ayarlar().get("hukuk_belgesi") is True


def _hukuk_gevser(kategori: str, kat: str) -> bool | None:
    """Hukuk ayarında bu kategori aranmaz mı? True: aranmaz. False/None: aranır (ceza ayrı örüntüyle)."""
    if kategori in _HUKUK_SERBEST:
        return True
    if kategori == "nüfus kaydı":
        return not _HUKUK_NUFUS.search(kat)
    if kategori == "kimlik belgesi":
        return bool(_HUKUK_METNI.search(kat))
    return None


def hukuk_notlari(metin: str) -> list:
    """Hukuk ayarı açıkken olağan ayarda durduracak ama bu ayarda durdurmayan eşleşmeler: [(konu, açıklama, ifade)]."""
    if not hukuk_ayari():
        return []
    olagan = {k for k, _, _ in kirmizi_sebepleri(metin, hukuk=False)}
    simdi = {k for k, _, _ in kirmizi_sebepleri(metin, hukuk=True)}
    return [(f"hukuk ayarı: {k}", "Olağan ayarda bu belge durdurulurdu. Hukuk belgesi ayarı açık olduğu için usul terimi "
             "sayıldı, kişi adları ve numaralar maskelendi. Maskeli metin anonim değildir; belgede bir kişinin ceza, disiplin "
             "ya da aile kaydına ilişkin bilgi varsa yüklemeden önce okuyun", "")
            for k in sorted(olagan - simdi)]


# Muaf metinde (mevzuat, ihale, aydınlatma) kategori sözcüğü kural olarak anılır; aynı cümlede bir kişinin adı da
# geçiyorsa artık o kişiye ait bilgidir (22.12.2026: madde başlıklı metnin içindeki "… diyabet hastasıdır" cümlesi
# belgeyi durdurmuyordu). Belge türü kuralları (kimlik belgesi, nüfus kaydı) alan adına bakar, cümlede aranmaz.
_CUMLEDE_ARANMAZ = {"gizlilik dereceli evrak", "kimlik belgesi", "nüfus kaydı"}
_CUMLE_SONU = re.compile(r"\n[ \t]*\r?\n|[!?](?=\s)|(?<![\s.][a-z])(?<![\s.][a-z]{2})(?<![\s.][a-z]{3})\.(?=\s|$)|;(?=\s*\n)")
_SATIR_BOL = re.compile(r"(?<=[a-zçğıöşüA-ZÇĞİÖŞÜ])[-\u00ad\u2010]\r?\n[ \t]*(?=[a-zçğıöşüA-ZÇĞİÖŞÜ])")


def _tam_cumle(kat: str, b: int, e: int) -> tuple:
    """[b, e) eşleşmesinin cümlesi: satır sonu cümleyi yalnız kısa ya da noktalamayla biten satırda böler (PDF metninde
    cümle satırlara yayılır). "Av.", "Dr.", "T.C." noktası cümle sonu değildir."""
    bas = max([m.end() for m in _CUMLE_SONU.finditer(kat, max(0, b - 600), b)] or [max(0, b - 600)])
    m = _CUMLE_SONU.search(kat, e, min(len(kat), e + 600))
    son = m.start() if m else min(len(kat), e + 600)

    def boler(n):                    # n: satır sonunun yeri
        sol = kat[kat.rfind("\n", 0, n) + 1:n].rstrip()
        return len(sol) < 45 or sol.endswith((":", ";", ",", "."))
    n = kat.rfind("\n", bas, b)
    while n >= 0:
        if boler(n):
            bas = n + 1
            break
        n = kat.rfind("\n", bas, n)
    n = kat.find("\n", e, son)
    while n >= 0:
        if boler(n):
            son = n
            break
        n = kat.find("\n", n + 1, son)
    return bas, son


def _cumlede_kisi(metin: str, kat: str, m, onbellek: dict) -> bool:
    """Eşleşmenin cümlesinde tanınan bir ad soyad var mı? Kurum ve mevzuat adı sayılmaz (ad_araliklari ayırır)."""
    a = _tam_cumle(kat, m.start(), m.end())
    if a not in onbellek:
        c = metin[a[0]:a[1]]
        sik, nadir, _ = _ad_listeleri()
        # ad, kategori sözcüğünün kendisi olmamalı; en az iki sözcük ve ilk sözcüklerinden biri ad listesinde
        onbellek[a] = [(a[0] + x, a[0] + y) for x, y in ad_araliklari(c) if len(t := katla(c[x:y]).split()) >= 2
                       and any(w in sik or w in nadir or w in YAYGIN_ADLAR for w in t[:-1])
                       # "Sürekli İşçi Alım Yön.": yönetmelik kısaltması ("Alım" sözcüğü "Alim" adıyla karışır)
                       and not re.fullmatch(r"(?:Alım|ALIM)\s+(?:Yön|YÖN)", c[x:y])]
    return any(y <= m.start() or x >= m.end() for x, y in onbellek[a])


def kirmizi_sebepleri(metin: str, duzey: str | None = None, hukuk: bool | None = None) -> list:
    """[(kategori, dayanak, bulunan ifade)] — ifade bir anahtar sözcüktür, kişisel veri değildir. Mevzuat ve ihale
    metninde yalnız gizlilik damgası KIRMIZI sayar; öteki kategoriler orada kural/koşul olarak anılır. hukuk: hukuk
    belgesi ayarı (None: ayar dosyasından)."""
    asil, metin = metin, _SATIR_BOL.sub("", metin)         # satır sonunda tireyle bölünmüş sözcük: "SORUŞ-⏎TURMA" (22.12.2026)
    kat = katla(metin)
    hukuk = hukuk_ayari() if hukuk is None else hukuk
    cumleler: dict = {}
    mevzuat = mevzuat_metni_mi(metin) or ihale_metni_mi(metin) or bilgilendirme_metni_mi(metin)
    isg = sum(1 for rx in _ISG_ISARETLERI if rx.search(kat)) >= 3
    out = []
    for kategori, d, dayanak, rx, buyuk in _KIRMIZI_RX:
        if duzey and d != duzey:
            continue
        if mevzuat and kategori in _CUMLEDE_ARANMAZ and kategori != "gizlilik dereceli evrak":
            continue
        if kategori == "kimlik belgesi" and (len(kat) >= KART_UZUNLUK or _MALI_FORM.search(kat)
                                           or _SORGU_CIKTISI.search(kat)):
            continue
        if hukuk:
            if _hukuk_gevser(kategori, kat):
                continue
            if kategori == "ceza/güvenlik tedbiri":
                rx = _HUKUK_CEZA
        if buyuk:
            m = rx.search(asil if kategori == "gizlilik dereceli evrak" else metin)     # damga kendi satırında aranır
            if m and mevzuat and kategori != "gizlilik dereceli evrak":
                m = next((x for x in rx.finditer(metin) if _cumlede_kisi(metin, kat, x, cumleler)), None)
        else:       # insana ait olmayan bağlamdaki eşleşme (hayvan ırkı, yem reçetesi) atlanır, sonrakine bakılır
            m = next((x for x in rx.finditer(kat) if not _baglam_disi(kat, x)
                      and not _matbu_hukum(kat, x, kategori, isg)
                      and (not mevzuat or kategori == "gizlilik dereceli evrak"
                           or _cumlede_kisi(metin, kat, x, cumleler))), None)
        if m:
            out.append((kategori, dayanak, katla(m.group(0))[:40]))
    if mevzuat and duzey in (None, "belge") and (m := _KISI_TESPITI.search(kat)):
        out.append(("kişiye ilişkin özel nitelikli tespit", "KVKK m.6/1", m.group(0)[:40]))
    if duzey in (None, "belge") and not mevzuat and not any(o[0] == "kimlik belgesi" for o in out) \
            and (isaret := kimlik_belgesi_mi(metin)):
        out.append(("kimlik belgesi", "KVKK m.3/1-d, m.4/2-ç", isaret))
    return out


def siniflandir(metin: str, dosya_adi: str = "") -> dict:
    """{"sinif": "KIRMIZI"|"SARI"|"YEŞİL", "sebepler": [...]} — dosya adı da taranır (örn. "...-sorusturma.pdf")."""
    hepsi = metin + "\n" + dosya_adi.replace("_", " ").replace("-", " ")
    kirmizi = kirmizi_sebepleri(hepsi)
    if kirmizi:
        return {"sinif": "KIRMIZI", "sebepler": kirmizi}
    if mevzuat_metni_mi(metin):            # yönetmelik "sicil no", "izin belgesi" sözcüklerini kural olarak anar
        return {"sinif": "YEŞİL", "sebepler": [("mevzuat metni", "KVKK m.4/2-ç", "madde başlıkları")]}
    kat = katla(hepsi)
    sari = [(k, SARI_DAYANAK, katla(m.group(0))[:40]) for k, rx in _SARI_RX if (m := rx.search(kat))]
    if not any(k == "bordro/maaş" for k, _, _ in sari) and ucret_belgesi(metin):
        sari.append(("bordro/maaş", SARI_DAYANAK, "ücret ya da tazminat ödemesi"))
    return {"sinif": "SARI" if sari else "YEŞİL", "sebepler": sari}


# ================================================================== 4) EXCEL SÜTUN KARARI
# Başlığa göre sütunun kaderi: "sil" (değerler tamamen silinir), "kisi" (ad → [KİŞİ#n]), None (değer maskelenir, kalır).
# m.6 sütunu silinince geri kalan tablo kullanılabilir (KVKK m.4/2-ç ölçülülük: amaca yetecek kadar veri).
SUTUN_KURALLARI = [   # katlanmış başlıkta aranır; sıra önemlidir (ilk eşleşen uygulanır)
    # 12.11.2026: "engel" yalın kökü "Karşılaşılan Engeller" sütununu, "dernek" ve "vakıf" kökü "Dernek Adı" sütununu
    # siliyordu. Özel nitelikli olan engellilik durumu ve dernek/vakıf ÜYELİĞİDİR (KVKK m.6/1); kuruluş adı değildir.
    ("sil", "sağlık (KVKK m.6)", r"saglik|raporlu|rapor\s+(?:gun|suresi|izni)|istirahat|engelli|^engel$"
                                 r"|engel\s+(?:durum|oran|derece|grub|tur)|ozur|hastalik|teshis"
                                 r"|\btani\b|kan\s+gr|\bilac|tedavi|hamile|\bgebe"),
    ("sil", "sendika (KVKK m.6)", r"sendika"),
    ("sil", "özel nitelikli (KVKK m.6)", r"\bdin\b|^dini$|dini\s+inanc|mezhe[bp]|\binanc|\birki?\b|etnik|siyasi|parti\s+uye"
                                         r"|^(?:dernek|vakif)(?:\s*[/,-]\s*(?:dernek|vakif|sendika))?$"
                                         r"|(?:dernek|vakif)[a-z]*\s+uye|uye(?:si)?\s+oldugu|biyometrik|parmak|genetik|cinsel"),
    ("sil", "ceza/disiplin", r"adli\s+sicil|sabika|disiplin|sorustur"),
    ("sil", "kimlik numarası", r"\bt\.?\s*c\.?\b|kimlik\s+n[ou]|tckn|pasaport|ehliyet|cuzdan|vergi\s+(?:kimlik\s+)?n[ou]|\bvkn\b"),
    ("sil", "iletişim", r"telefon|\btel\b|gsm|\bcep\b|\bmobil\b|e-?\s*posta|\bmail|adres|ikamet|iletisim\b"
                        r"|irtibat\s+(?:tel|no|bilgi)"),
    ("sil", "banka", r"iban|hesap\s+n[ou]|banka"),
    # yalın "Sicil" / "Personel No" başlığı: etiketli alan kuralı "no" sözcüğünü ister (14.11.2026 açık sınama seti, bordro)
    ("sil", "sicil numarası", r"^sicil(?:\s*(?:no|numarasi|kodu))?$|^(?:personel|calisan|isci)\s*(?:no|numarasi|sicili?)$"),
    ("sil", "aile ve doğum", r"dogum|\banne|\bbaba|es\s+adi|esinin|cocuk|medeni|nufus\s+(?:cuzdani|kayit|bilgi)"
                             r"|\bd\.\s*tarihi|\bdog\.\s*tar|\bd\.\s?t\.?\s*$|nufusa\s+kayitli"),      # "D. Tarihi", "Doğ. Tar." (12.11.2026)
    # tek başına "Adı" / "Soyadı" / "Personel" sütunu da ad sütunudur (09.11.2026 kırmızı takım: ayrı sütunda nadir ad sızdı)
    ("kisi", "kişi adı", r"\badi?\s*(?:ve\s+)?soyadi?|\bisim|personel\s+adi|kisi\s+adi|ad\s*soyad"
                         r"|^\s*(?:adi?|soyadi?|soyisim|ismi|kisi|kisiler|personel|katilimci|calisan|basvuran|hak\s+sahibi|ogrenci"
                         r"|surname|name|first\s+name|last\s+name)\s*(?:[:*]\s*)?$"
                         r"|(?:irtibat|yetkili|sorumlu|ilgili)\s+kisi|katilimci|yararlanici|hak\s+sahibi|(?:kizlik|onceki)\s+soyad|\byakini\b"
                         r"|(?:veli|ogrenci|hasta|musteri|uye|calisan|yetkili|sofor|surucu|isci|memur|kiraci|abone)[a-z]{0,5}\s+adi\b"),
]
_SUTUN_RX = [(e, a, re.compile(o)) for e, a, o in SUTUN_KURALLARI]
# Kişi sözcüğüyle başlayıp nicelik ya da kuruluş sözcüğüyle biten başlık ad sütunu değildir: "Katılımcı Sayısı", "Nihai
# Yararlanıcı Sayısı", "Yetkili Kişi Sayısı", "Yararlanıcı Kurum" (12.11.2026, belge ölçümü: sayılar [KİŞİ] oldu)
_NICELIK_BASLIK = re.compile(r"\b(?:sayisi|sayilari|adedi|adet|orani|yuzdesi|miktari|toplami|kurum[a-z]{0,2}"
                             r"|kurulus[a-z]{0,2})\s*(?:\(.{0,15}\))?\s*$")


# İnsana ait olmayan başlık öbekleri: "Tel Örgü (m)", "Çocuk Parkı", "Engelli Rampası", "İlaçlama Alanı (ha)", "Sağlık
# Ocağı Sayısı". Öbek çıkarılır, başlığın kalanı yine kurala sorulur ("Çocuk Parkı / Telefon"; 22.12.2026)
_BASLIK_MUAF = re.compile(r"\btel\s+(?:orgu|cit|kafes)[a-z]*|\bcocuk\s+(?:oyun\s+)?(?:park|bahce|alan|oyun|kutuphane)[a-z]*"
                          r"|\bengelli\s+(?:rampa|asansor|tuvalet|wc|lavabo|otopark|erisim|platform|yolu)[a-z]*"
                          r"|\b(?:zirai\s+)?ilaclama[a-z]*|\bsaglik\s+(?:ocagi|ocaklari|evi|evleri|tesis|yatirim)[a-z]*")


def excel_sutun_karari(baslik) -> tuple | None:
    """(eylem, açıklama) | None. Başlık boş ya da kural dışıysa None."""
    if not isinstance(baslik, str) or not baslik.strip():
        return None
    return _sutun_karari(baslik)


@lru_cache(maxsize=8192)
def _sutun_karari(baslik: str) -> tuple | None:
    k = re.sub(r"[_\s]+", " ", katla(baslik)).strip()        # "adi_soyadi", çok satırlı başlık (09.11.2026)
    k = _BASLIK_MUAF.sub(" ", k).strip()
    ayracsiz = re.sub(r"[-/,.\u2010-\u2015\s]+", " ", k).strip()       # "Ad-Soyad", "Adı/Soyadı" (22.12.2026): yalnız ad kuralında
    for eylem, aciklama, rx in _SUTUN_RX:
        if rx.search(k) or eylem == "kisi" and rx.search(ayracsiz):
            if eylem == "kisi" and _NICELIK_BASLIK.search(k):
                break
            return eylem, aciklama
    # Düz metinde "Etiket: değer" diye maskelenen alan tabloda sütun başlığıysa değerler olduğu gibi kalıyordu ("Sicil
    # No", "Plaka", "Hesap No", "Abone No", "Şasi No"; 12.11.2026 bağımsız denetim). Başlığın TAMAMI etiket olmalı.
    deneme = _etiket_temizle(baslik) + ": "
    for tur, e, _ in ETIKETLI_ALANLAR:
        if re.fullmatch(r"(?:" + e + r")[a-z]{0,3}[ \t]*(?:[:：][ \t]*)?", deneme):
            return "sil", "etiketli alan: " + MASKE_DAYANAK.get(tur, (katla(tur),))[0]
    return None


_HAYVAN_BASLIK = re.compile(r"\bkupe|hayvan|\bsigir|\binek|\bkoyun|\bkeci|buyukbas|kucukbas|\bsuru\b|\bkovan|\bari\b|\bbitki"
                            r"|\bparsel|\bfidan|\bcesit")
_HAYVAN_SUTUN = re.compile(r"\birki?\b|hastalik|\bilac|tedavi|teshis|\btani\b|\bgebe|saglik")


def satir_sutun_kararlari(satir) -> dict:
    """Başlık satırının sütun kararları: {sütun: (eylem, açıklama)}. Satır hayvan ya da bitki kaydının başlığıysa
    ("Küpe No | Irkı | Hastalık | İlaç") ırk, hastalık, ilaç, tedavi ve sağlık sütunları insana ait değildir, silinmez."""
    ham = {ci: x for ci, v in enumerate(satir) if (x := excel_sutun_karari(v))}
    if ham and any(isinstance(v, str) and _HAYVAN_BASLIK.search(katla(v)) for v in satir):
        ham = {ci: x for ci, x in ham.items()
               if not (x[1].startswith(("sağlık", "özel nitelikli")) and _HAYVAN_SUTUN.search(katla(satir[ci])))}
    return ham


_HANE = re.compile(r"(?:TR)?\d{1,4}", re.I)


def _numara_mi(birlesik: str) -> bool:
    """Hücreleri birleştirilmiş dizi doğrulanan bir T.C. kimlik no, cep telefonu, IBAN ya da kart numarası mı?"""
    rakam = re.sub(r"\D", "", birlesik)
    return bool((len(rakam) == 11 and tc_gecerli(rakam)) or re.fullmatch(r"(?:90|0)5\d{9}", rakam)
                or (birlesik.startswith("TR") and len(rakam) == 24)
                or (len(rakam) in (15, 16, 19) and kart_gecerli(rakam)))


def _bolunmus_dizide(satirlar, dikey: bool) -> dict:
    """{satır: sütunlar}. Bir satırdaki rakam dizileri; aradaki en çok iki boş hücre (birleştirilmiş kutu) atlanır.
    Aynı yerde başlayan, aynı uzunlukta beş ve daha çok dizi varsa ve yarısından azı numara çıkıyorsa veri tablosudur."""
    diziler: dict = {}                                   # (başlangıç, hane sayısı) → [(satır, sütunlar, numara mı)]
    for si, h in enumerate(satirlar):
        n, i = len(h), 0
        while i < n:
            if not _HANE.fullmatch(h[i]):
                i += 1
                continue
            bitisik, yer, j, bosluklu = [i], [i], i + 1, False
            while j < n:
                k = j
                while k < n and k - j < 2 and not h[k]:
                    k += 1
                if k >= n or not _HANE.fullmatch(h[k]):
                    break
                if k > j:
                    bosluklu = True
                yer.append(k)
                if not bosluklu:
                    bitisik.append(k)
                j = k + 1
            tek = all(len(h[x]) == 1 for x in yer)
            # dikey dizi ve boş hücre atlayan T.C. yalnız kutulu yazımda (her hücrede tek hane) aranır: sayı sütunu
            # rastgele tutabilir
            for aday in ([yer] if yer == bitisik else [bitisik, yer]):
                if len(aday) < 3:
                    continue
                birlesik = "".join(h[x] for x in aday).upper()
                hane = sum(c.isdigit() for c in birlesik)
                izin = tek or birlesik.startswith("TR") or not dikey and (aday is bitisik or yer == bitisik or hane != 11
                                                                         or birlesik.startswith("05"))
                diziler.setdefault((aday[0], hane), []).append((si, aday, izin and _numara_mi(birlesik)))
            i = max(j, i + 1)
    out: dict = {}
    for liste in diziler.values():
        tutan = [x for x in liste if x[2]]
        if len(liste) >= 5 and len(tutan) * 2 < len(liste):
            continue
        for si, yer, _ in tutan:
            out.setdefault(si, set()).update(yer)
    return out


def bolunmus_numaralar(satirlar) -> dict:
    """Kutulu form: her hanesi (ya da dörtlü grubu) ayrı hücrede duran numara. {satır no: sütun numaraları}.
    Ardışık kısa rakam hücreleri birleştirilince doğrulanan bir T.C. kimlik no, başında 0 ya da 90 olan cep telefonu,
    IBAN ya da ödeme kartı numarası çıkıyorsa o hücreler silinir. Hücre tek başına maskelenince örüntü tutmuyor, numara
    olduğu gibi çıkıyordu (12.11.2026 bağımsız denetim). Boş hücreyle aralanmış ve alt alta yazılmış numara da aranır;
    veri tablosu (anket puanı, ölçüm) satır sayısından değil, aynı yerdeki dizilerin çoğunun numara çıkmamasından
    anlaşılır (22.12.2026: beş kutulu satırı olan formda numaralar açık kalıyordu)."""
    def yazi(v):
        if v is None or isinstance(v, bool):
            return ""
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        return str(v).strip()

    tablo = [[yazi(v) for v in satir] for satir in satirlar]
    out = _bolunmus_dizide(tablo, False)
    en = max((len(x) for x in tablo), default=0)
    sutunlar = [[x[c] if c < len(x) else "" for x in tablo] for c in range(en)]
    for ci, satirda in _bolunmus_dizide(sutunlar, True).items():
        for si in satirda:
            out.setdefault(si, set()).add(ci)
    return out


# ------------------------------------------------------------------ tablo düzeni: form mu, başlıklı liste mi, ad sütunu mu
_AD_BICIMI = re.compile(_BUYUK_SOZ + r"(?:[ \t]+" + _BUYUK_SOZ + r"){1,3}")      # 2-4 sözcük, her biri büyük harfle başlar
_TEK_SOZ = re.compile(_BUYUK_SOZ)


def tam_ad_mi(h) -> bool:
    """Hücrenin TAMAMI tanınan bir kişi adı mı ("Fatma Kaya", "Mehmet Ali YILDIZ")?"""
    if not isinstance(h, str):
        return False
    s = h.strip()
    if not 4 <= len(s) <= 60 or not _AD_BICIMI.fullmatch(s):
        return False
    return sum(e - b for b, e in ad_araliklari(s)) >= len(s) - 1


def baslik_hucresi_mi(v) -> bool:
    """Hücre bir alan etiketi ya da kişisel veri sütunu başlığı mı? Tanınan kişi adı ("Ali Babacan": \\bbaba) başlık değildir."""
    return isinstance(v, str) and bool(v.strip()) and len(v.strip()) <= 40 \
        and (etiket_mi(v) or excel_sutun_karari(v) is not None) and not tam_ad_mi(v)


def form_sutunu_mu(komsular) -> bool:
    """Başlık adayının altındaki (üstündeki) hücreler de etiketse sütun başlık sütunu değil FORMUN ETİKET SÜTUNUDUR
    ("Adı Soyadı | değer" alt alta). Ölçü: dolu ilk sekiz hücrenin en az %40'ı etiket. Tek hücrelik eşik bilerek yüksek
    değil: iki alanlı form da formdur; ad sütununda etikete benzeyen tek ad ("Veli", "Malik") sütunu form yapmaz."""
    dolu = [v for v in komsular if v not in (None, "") and not (isinstance(v, str) and not v.strip())][:8]
    if not dolu:
        return False
    # dikey form: değer, etiket, değer … ("Adı Soyadı" / "Fatma Kaya" / "Anne Adı" / "Hatice"); ikinci hücre tam etikettir
    if len(dolu) >= 2 and isinstance(dolu[1], str) and etiket_mi(dolu[1]) and not baslik_hucresi_mi(dolu[0]) \
            and not tam_ad_mi(dolu[1]):
        return True
    return sum(1 for v in dolu if baslik_hucresi_mi(v)) * 5 >= len(dolu) * 2


def icerik_ad_sutunlari(sutunlar: dict) -> dict:
    """Başlığı ad göstermeyen (ya da başlıksız) sütunlardan içeriği kişi adı olanlar: {sütun: "cok" | "tek"}.
    "cok": dolu metin hücrelerinin en az yarısı (ve en az ikisi) tanınan tam ad ("Fatma Kaya"); listede olmayan ad
    aynı sütunda biçimiyle yakalanır. "tek": tek sözcüklü ad sütunu (en az %60'ı ad listesinde) ve hemen yanındaki tek
    sözcüklü soyad sütunu. 12.11.2026 5. tur: başlıksız listede nadir ad sızdı."""
    sik, nadir, soyadlar = _ad_listeleri()
    sonuc, tekler = {}, {}
    for ci, hucreler in sutunlar.items():
        metin = [h.strip() for h in hucreler if isinstance(h, str) and h.strip()][:200]
        if len(metin) < 2:
            continue
        cok = [h for h in metin if _AD_BICIMI.fullmatch(h)]
        if len(cok) * 2 >= len(metin):
            tam = sum(1 for h in cok if tam_ad_mi(h))
            if tam >= 2 and tam * 2 >= len(metin):
                sonuc[ci] = "cok"
            continue
        tek = [katla(h) for h in metin if _TEK_SOZ.fullmatch(h)]
        if len(tek) * 5 >= len(metin) * 4:
            tekler[ci] = tek
    for ci, tek in tekler.items():
        # Az sayıda değerin yinelendiği sütun (ilçe, birim) farklı değerleriyle ölçülür: ad listesinde de bulunan tek bir
        # ilçe adı 20 kez yinelenince bütün ilçe sütunu ad sanılıyordu (25.11.2026). Tek değer sık adsa eski ölçü kalır
        farkli = set(tek)
        if len(farkli) * 2 <= len(tek) and not (len(farkli) == 1 and tek[0] in sik):
            tek = sorted(farkli)
        ad = sum(1 for t in tek if (t in sik or t in nadir or t in YAYGIN_ADLAR) and t not in YER_KURUM)
        if ad >= 2 and ad * 5 >= len(tek) * 3:
            sonuc[ci] = "tek"
    for ci, tek in tekler.items():          # ad sütununun hemen yanındaki soyad sütunu
        if ci not in sonuc and (sonuc.get(ci - 1) == "tek" or sonuc.get(ci + 1) == "tek"):
            soy = sum(1 for t in tek if t in soyadlar or not sozluk_sozcugu(t))
            if soy >= 2 and soy * 2 >= len(tek):
                sonuc[ci] = "tek"
    return sonuc


def icerik_ad_hucresi(h, tur: str) -> bool:
    """İçeriğinden ad sütunu olduğu anlaşılan sütunda bu hücre kişi adı biçiminde mi? Etiket, kurum ve şirket değildir."""
    if not isinstance(h, str):
        return False
    s = h.strip()
    if not (_TEK_SOZ if tur == "tek" else _AD_BICIMI).fullmatch(s):
        return False
    k = katla(s)
    sozler = k.split()
    if _KISI_DEGIL.search(k) or any(t in KURUM_SONEKI or _KURUM_KOKU.match(t) for t in sozler):
        return False
    if all(t in YER_KURUM or t in KISALTMALAR for t in sozler):
        return False
    sik, nadir, soyadlar = _ad_listeleri()
    adli = any(t in sik or t in nadir or t in YAYGIN_ADLAR or t in soyadlar for t in sozler)
    if tur == "tek":                       # "Veli", "Malik" etikete benzese de ad sütununda addır
        return adli or not sozluk_sozcugu(k)
    # sütun başlığı ("Proje Sorumlusu") ve alan etiketi ad sayılmaz: en az bir sözcük ad listesinde ya da sözlük dışında
    return not etiket_mi(s) and (adli or any(not sozluk_sozcugu(t) for t in sozler))
