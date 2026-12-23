"""
Kişisel Veri Maskeleme — bağımsız, yapay zekâ içermeyen, internetsiz yerel belge tarama ve maskeleme programı
- Kaynak: pencereden seçilen ya da masaüstü simgesinin üzerine bırakılan dosya (docx, xlsx, pptx, pdf, udf, jpg/png/tif, txt/csv)
- Karar (kurallar.py): KIRMIZI belge (gizlilik dereceli, disiplin/soruşturma, ceza, mal bildirimi, m.6 özel nitelikli)
  HİÇ gönderilmez · SARI belge (bordro, özlük, izin, kişi listesi) kişi adları dâhil maskelenir · YEŞİL maskelenir.
- Çıktı: belge SIFIRDAN yeniden üretilir, temiz kopya Masaüstü\\KVKK Temiz Belgeler\\ klasörüne (ya da ayardaki
  klasöre) yazılır; kullanıcı yapay zekâ aracına o klasörden kendisi ekler. Asıl dosyaya dokunulmaz. PDF ve fotoğraftan yalnız maskeli metin (.txt) çıkar.
  Çıkış kapısı (fail-closed): tek bulgu, okunamayan görüntü ya da KIRMIZI belge → hiçbir dosya yazılmaz.

Kullanım:
    pythonw tarama.py [dosya ...]          # pencere (masaüstü "Kişisel Veri Maskeleme" kısayolu)
    python  tarama.py --konsol dosya ...   # pencere olmadan
    python  tarama.py --metin < metin.txt  # yapıştırılacak metni maskeler, dosya yazmaz

Son güncelleme: 2026-11-13
"""
import atexit
import base64
import binascii
import hashlib
import html
import io
import lzma
import os
import re
import shutil
import socket
import sys
import tempfile
import threading
import time
import unicodedata
import zipfile
import zlib
from collections import Counter
from datetime import date
from pathlib import Path


def _guvenli_xml(veri):
    """Office/UDF içi XML: varlık çözülmez, DTD yüklenmez, ağ yok (XXE ve varlık şişirmesine karşı, 27.11.2026)."""
    from lxml import etree
    # "Strict Open XML" kaydı aynı öğeleri başka ad alanıyla yazar; çevrilmezse belge boş görünür (22.12.2026)
    if b"purl.oclc.org/ooxml" in veri:
        veri = re.sub(rb"http://purl\.oclc\.org/ooxml/(\w+)/(\w+)", rb"http://schemas.openxmlformats.org/\1/2006/\2", veri)
    return etree.fromstring(veri, etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False))


# ------------------------------------------------------------------ 0) ağ kapalı: program hiçbir yere bağlanamaz
def _ag_yasak(*a, **k):
    raise OSError("Kişisel Veri Maskeleme: ağ bağlantısı kapalıdır")


class _YasakSoket(socket.socket):
    """ssl gibi modüller socket.socket'tan sınıf türetir; işlev atanırsa içe aktarma bozuluyordu (27.11.2026)."""
    def __init__(self, *a, **k):
        raise OSError("Kişisel Veri Maskeleme: ağ bağlantısı kapalıdır")


socket.socket = _YasakSoket
socket.create_connection = _ag_yasak
socket.getaddrinfo = _ag_yasak
# alan adı çözümleme de ağa çıkar (sorgunun kendisi veri taşıyabilir); dinleyen yuva da açılamaz (12.11.2026)
for _ad in ("gethostbyname", "gethostbyname_ex", "gethostbyaddr", "getnameinfo", "create_server"):
    setattr(socket, _ad, _ag_yasak)

# Yukarıdaki engel yalnız socket modülünün adlarını değiştirir; _socket ile doğrudan açılan yuva ve socket.fromfd
# açık kalıyordu (22.11.2026 sağlamlık denetimi). Python'un denetim kancası (PEP 578) her bağlanma, dinleme, gönderme
# ve ad çözümleme olayında çalışır ve kaldırılamaz: hangi yoldan açılırsa açılsın yuva ağa çıkamaz.
_AG_OLAYLARI = frozenset({"socket.connect", "socket.bind", "socket.sendto", "socket.sendmsg", "socket.getaddrinfo",
                          "socket.gethostbyname", "socket.gethostbyaddr", "socket.getnameinfo"})


def _ag_denetimi(olay, _args):
    if olay in _AG_OLAYLARI:
        raise OSError("Kişisel Veri Maskeleme: ağ bağlantısı kapalıdır")


if not getattr(sys, "_kvkk_tarama_ag_kancasi", False):     # modül yeniden yüklenirse kanca iki kez eklenmez
    sys.addaudithook(_ag_denetimi)
    sys._kvkk_tarama_ag_kancasi = True
# Tesseract'ın OpenMP iş parçacıkları tek sayfada yarardan çok bekleme üretir: tek iş parçacığı aynı okumayı 2-4 kat hızlı
# yapar (08.11.2026 ölçümü, form sayfası 4,8 sn → 1,8 sn). belge.ocr bunu her Tesseract çağrısına ayrıca verir.
os.environ.setdefault("OMP_THREAD_LIMIT", "1")

from PIL import Image  # noqa: E402

SURUM = "0.30.2"
UYARI = "Kişisel Verileri Koruma Kurumu ile ilgisi yoktur; tek başına KVKK uyumu sağlamaz."
PROGRAM = Path(__file__).resolve()
sys.path.insert(0, str(PROGRAM.parent))
import kurallar as K  # noqa: E402
# PDF: pypdfium2 (Apache-2.0/BSD-3) · OCR: Tesseract programı (Apache-2.0), tools/tesseract · 08.11.2026'da PyMuPDF'in yerine
from belge import (TESSDATA, Belge, BuyukGorsel, OcrHatasi, OcrMetni, gorsel_ac, islemci_suresi,  # noqa: E402,F401
                   ocr as _tess_ocr, ocr_dili)
# İkinci OCR: PP-OCRv6 (Apache-2.0) onnxruntime ile, yalnız Tesseract'ın okuyamadığı sayfada (27.11.2026)
import ikinci_ocr  # noqa: E402

# temiz kopya klasörü: ayardaki "temiz_klasor", yoksa Masaüstü (kullanıcı yapay zekâya buradan kendisi ekler)
TEMIZ = K._ayar_yolu("temiz_klasor") or Path.home() / "Desktop" / "KVKK Temiz Belgeler"
DPI = 200


# ------------------------------------------------------------------ 1) maskeleyici
_TIRELI = re.compile(r"-([A-ZÇĞİÖŞÜ][A-Za-zÇĞİÖŞÜçğıöşüÂâÎîÛû]+)(?![\w-])")


def _tireli_soyad(s, e):
    """KİŞİ aralığının bitişiğindeki "-SOYAD" parçasının sonu; yazım biçimi (büyük harf ya da baş harf) adın son
    sözcüğüyle aynı olmalı, yer ve kurum adı ("Yılmaz-Ankara Şubesi") girmez."""
    m = _TIRELI.match(s, e)
    if not m:
        return e
    son, k = (s[:e].split() or [""])[-1], K.katla(m.group(1))
    if son.isupper() != m.group(1).isupper() or k in K.YER_KURUM or k in K.KISALTMALAR or k in K._IL_SOYAD:
        return e
    return m.end()


class Maskeleyici:
    """Aynı değer aynı çalıştırmada aynı numarayı alır ([IBAN#1], [KİŞİ#2], [DAVACI#1]); numara değerden türetilmez.
    Türler numaralıdır (25.11.2026). Numarasız kalanlar: değeri birkaç
    seçenekten biri olan sağlık verisi (aynı numara aynı kan grubu demektir) ile şifre ve kart güvenlik bilgisi."""
    NUMARASIZ = frozenset({"SAĞLIK", "ŞİFRE", "ANAHTAR", "CVV", "SKT"})
    AD = {"GSM": "CEP"}             # etikette görünen ad; sayım ve döküm asıl türle tutulur
    # Önizlemede maskesi kaldırılamayan türler: son iki hanesi bile gitmemesi gereken numaralar ve m.6 verisi
    ACILMAZ = frozenset({"TC", "IBAN", "GSM", "TELEFON", "E-POSTA", "KART", "KİMLİK", "SAĞLIK", "ŞİFRE", "ANAHTAR", "CVV",
                         "SKT", "TERİM"})

    def __init__(self, adlar=False, kurum_kalsin=False, terimler=(), nadir_unvan=False, vkn_kalsin=False,
                 firma_kalsin=False, kuyruk=False, dosya_no=False):
        """vkn_kalsin, firma_kalsin: firma doğrulama ayarı. Firmayı VKN ile doğrulamak gereken işte
        açılır; VKN ve "… İnşaat Ltd. Şti." gibi ticaret unvanındaki ad maskelenmez.
        kuyruk: etikete numaranın son haneleri eklenir ([TC#1 …28], [IBAN#1 …1234]). Varsayılan kapalıdır: son haneler
        de numaranın parçasıdır ve yapay zekâ aracına gider; aynı değerin eşitliğini sıra numarası zaten gösterir.
        Yalnız iki belgedeki hesabın aynı olup olmadığına bakmak gereken işte açılır (12.11.2026)."""
        self.adlar, self.kurum_kalsin, self.no, self.sayac = adlar, kurum_kalsin, {}, Counter()
        self.terimler, self.nadir_unvan = list(terimler), nadir_unvan
        self.vkn_kalsin, self.firma_kalsin, self.kuyruk = vkn_kalsin, firma_kalsin, kuyruk
        self.dosya_no = dosya_no        # esas, karar, soruşturma, icra dosyası numarası da maskelenir (varsayılan kapalı)
        self.rol, self.rol_gec = {}, False    # kişi → rol adı; rol_gec: rolü belgenin ilerisinde öğrenilen kişi var
        self.acik = set()               # önizlemede maskesi kaldırılan değerler: (tür, katlanmış değer)
        self.adet = Counter()           # etiket adı → verilen numara sayısı
        self.taban = {}                 # girdide hazır duran etiketlerin en büyük numarası: yeni numara bunun üstünden başlar
        self.degerler = None            # sözlük verilirse etiket → (tür, katlanmış değer)ler: yalnız pencerede, bellekte
        self.kurum_adlari = set()       # açık bırakılan kurum personeli adları, katlanmış (adaş notu; çıktıya yazılmaz)
        self.ozel_silinen = 0           # silinen özel nitelikli (m.6, ceza/disiplin) sütun sayısı: Excel kurtarma şartı
        # Belge içi ad yayılımı (12.11.2026): kişi adı olarak maskelenen her ad kaydedilir ve belgenin sonraki
        # yerlerinde bağlam aranmadan maskelenir. (ilk sözcük → ad demetleri, ilk dört harf → tek başına aranan soyadlar)
        self.yayilim = ({}, {})
        self._es = {}                   # yayılan biçim (ters sıra, ilk + son ad, tek soyad) → asıl adın numara anahtarı
        self._baglamli = set()          # etiket, rol ya da hitapla tanınan adlar (katlanmış): tek soyad yayılımının şartı
        self._devam = None              # satır satır maskelemede alt satırın metni (satır sonuna bölünmüş özel ad öbeği)
        self.yalin_adlar = set()        # maskelenmeyen, tek başına yazılmış ön adlar, katlanmış (dikkat notu; çıktıya yazılmaz)

    def _gor(self, deger, anahtar, yeni, guvenli):
        cok, tek = self.yayilim
        demet = K.yayilim_demeti(deger)
        if not demet:
            # Tek sözcüklü ad bağlamla tanınmıştır ("Ahmet Bey", "Adı: Ayşe"); sonraki yalın yazımı da maskelenir
            t = K.yayilim_yalin(deger) if yeni else None       # yayılan biçim ("Şahin'in") yeni kayıt açmaz
            if t:
                tek.setdefault(t[0][:4], set()).add(t[0] + "'" if t[1] else t[0])
                self._es.setdefault(t[0], anahtar)
            return
        if not (yeni or "".join(demet) in self._es):
            return
        # Ön ad tek başına da aranır ("Rojda toplantıya katıldı"); sözlükte de bulunan ad yalnız kesme işaretli yazımda
        for t, kesmeli in K.yayilim_ilk(demet, guvenli):
            tek.setdefault(t[:4], set()).add(t + "'" if kesmeli else t)
            self._es.setdefault(t, anahtar)
        if yeni:
            # "Rojda Berzani" → "Berzani Rojda"; "Fatma Zehra Yılmaz" → "Fatma Yılmaz" de aynı kişidir
            for b in {demet, demet[::-1] if len(demet) == 2 else (demet[0], demet[-1])}:
                cok.setdefault(b[0], set()).add(b)
                self._es.setdefault("".join(b), anahtar)
        # Tek soyad ("Berzani ek süre istemiştir") yalnız bağlamla doğrulanmış addan ya da soyad listesinden yayılır
        t = K.yayilim_tek(demet, guvenli)
        if t:
            tek.setdefault(t[:4], set()).add(t)
            self._es.setdefault(t, anahtar)
            return
        # Sıradan sözcük olan soyad ("Kaya", "Demir") yalnız özel ad yazımıyla aranır: kesme işaretli ek ("Kaya'nın")
        # ve ad büyük harfli soyadla yazıldıysa cümle içinde büyük harfli yazım ("KAYA söz aldı")
        t = K.yayilim_kesmeli(demet, guvenli)
        if t:
            buyuk = any(w.isupper() and K.katla(w) == t for w in K._SOZCUK.findall(deger))
            tek.setdefault(t[:4], set()).update({t + "'", t + "^"} if buyuk else {t + "'"})
            self._es.setdefault(t, anahtar)

    def _kopya(self):
        yeni = Maskeleyici(self.adlar, self.kurum_kalsin, self.terimler, self.nadir_unvan, self.vkn_kalsin,
                           self.firma_kalsin, self.kuyruk, self.dosya_no)
        yeni.acik = set(self.acik)
        yeni.taban = self.taban
        return yeni

    def yeniden(self, sebep) -> bool:
        """İkinci üretim geçişi gerekli mi: ad ya da rol belgenin ilerisinde öğrenilmiş."""
        return self.rol_gec or (any(self.yayilim) and any("maskelenmemiş KİŞİ" in x for x in sebep))

    def yayilimli(self):
        """Aynı ayarla yeni maskeleyici; bu çalıştırmada kişi adı olarak maskelenen adları baştan bilir. Ad belgenin
        sonunda tanınıyorsa ("Hazırlayan: …") önceki yerlerdeki açık yazımı ikinci üretim geçişi maskeler."""
        yeni = self._kopya()
        yeni.degerler = None if self.degerler is None else {}
        # roller sayım anahtarıyla taşınır: ikinci geçişte kişi belgenin başından beri rolünün adını taşır
        yeni.rol = dict(self.rol)
        yeni.yayilim = tuple({k: set(v) for k, v in d.items()} for d in self.yayilim)
        yeni._es = dict(self._es)
        return yeni

    @staticmethod
    def _sade(tur, deger):
        """Aynı değerin farklı yazımları tek numara alsın: telefonda son 10 hane, ötekinde boşluksuz katlanmış yazım."""
        if tur in ("GSM", "TELEFON"):
            n = re.sub(r"\D", "", deger).lstrip("0")      # ülke kodu 90 dışındaysa numaranın parçasıdır
            return (n[-10:] if len(n) <= 10 or n.startswith("90") else n) or K.katla(deger)
        if tur in ("TC", "IBAN", "VKN", "KART", "PLAKA"):
            return K.katla(re.sub(r"[\W_]", "", deger))
        return K.katla(re.sub(r"\s", "", deger))

    @classmethod
    def acilmaz(cls, tur, ham) -> bool:
        """Bu değerin maskesi önizlemede kaldırılamaz mı: türü açılmaz ya da geniş değer (adres, hesap, aile, kişi)
        içinde açılmaz bir değer taşıyor. Değer etiket bağlamı olmadan yeniden taranır; ayrıca 10 ve daha çok haneli dizi
        (ayraçlı da), "@" ve etiketli şifre taşıyan değer hiç açılmaz: geniş eşleşme içindekini gizler (26.11.2026)."""
        return (tur in cls.ACILMAZ or "@" in ham or (tur != "VKN" and re.search(r"(?:\d[\s./()\-]{0,3}){10}", ham) is not None)
                or any(t in cls.ACILMAZ for m in (ham, ham.replace("/", " "), ham.partition(" ")[2])
                       for _, _, t, _ in K.bulgular(m))
                or (tur not in ("VKN", "PLAKA") and re.search(r"(?<![^\W\d_])[A-Za-z][ ]?\d{7,9}(?!\d)", ham) is not None)
                or re.search(r"(?<![a-z])(?:sifre|parola|password|pin|cvv|token|tr\d{2})", K.katla(ham)) is not None)

    def _acik_mi(self, tur, ham):
        return bool(self.acik) and (tur, K.katla(re.sub(r"\s", "", ham))) in self.acik and not self.acilmaz(tur, ham)

    def girdi(self, metin):
        """Girdide hazır etiket ("[KİŞİ#1]") varsa yeni kişi aynı numarayı almasın."""
        for m in re.finditer(r"\[([A-ZÇĞİÖŞÜÂ-]{2,14})#(\d{1,6})", metin or ""):
            self.taban[m.group(1)] = max(self.taban.get(m.group(1), 0), int(m.group(2)))

    def etiket(self, tur, deger, guvenli=False, rol=None, ham=None):
        """Değerin maske etiketi. rol: kişinin yanındaki rol sözcüğü ("davacı" → [DAVACI#1]). ham: metindeki yazım;
        kullanıcı bu değerin maskesini önizlemede kaldırdıysa etiket yerine o döner."""
        ham = deger if ham is None else ham
        if self._acik_mi(tur, ham):
            return ham
        self.sayac[tur] += 1
        if tur in self.NUMARASIZ:
            return f"[{tur} silindi]"
        ad, sade = self.AD.get(tur, tur), self._sade(tur, deger)
        if tur == "TELEFON" and len(sade) == 10 and sade[0] == "5":
            ad = "CEP"
        anahtar = (ad, sade)
        if tur == "KİŞİ":           # aynı kişinin öteki yazımları (tek soyad, ters sıra, ekli biçim) aynı numarayı alır
            k = sade
            if k not in self._es:
                k = next((k[:-len(e)] for e in K.AD_EKI if k.endswith(e) and k[:-len(e)] in self._es), k)
            yeni = k not in self._es
            if not yeni:
                anahtar = self._es[k]
            self._gor(deger, anahtar, yeni, guvenli or K.katla(deger) in self._baglamli)
            if rol and anahtar not in self.rol:      # ilk öğrenilen rol kalır: aynı kişi belge boyunca tek etiket taşır
                self.rol[anahtar] = rol
                self.rol_gec |= anahtar in self.no
        if anahtar not in self.no:
            ad = self.rol.get(anahtar, ad)
            self.adet[ad] += 1
            self.no[anahtar] = (ad, self.adet[ad] + self.taban.get(ad, 0))
        ad, n = self.no[anahtar]
        ek = {"TC": f" …{deger[-2:]}", "IBAN": f" …{deger[-4:]}", "VKN": f" …{deger[-4:]}"}.get(tur, "") \
            if self.kuyruk else ""
        if tur == "E-POSTA":       # alan adı yalnız genel sağlayıcı ya da kamu alanıysa yazılır; kişisel alan adı kişiyi gösterir
            alan = deger.partition("@")[2].strip().lower()
            ek = f" · {alan}" if K.GENEL_EPOSTA.search(alan) else ""
        # özel terim de kaydedilir: açılmaz, ama önizlemede elle eklenen terim "Maskeyi kaldır" ile geri alınabilsin
        if self.degerler is not None and (tur == "TERİM" or not self.acilmaz(tur, ham)):
            self.degerler.setdefault(f"[{ad}#{n}]", set()).add((tur, K.katla(re.sub(r"\s", "", ham))))
        return f"[{ad}#{n}{ek}]"

    def _araliklar(self, s, ocr=False, adlar=None):
        """(düzlenmiş metin, [[başlangıç, bitiş, tür, değer]]): silinecek aralıklar; örtüşenler birleşiktir."""
        # PDF metin katmanı sözcükleri bölünmez boşlukla ayırabilir; ad ve etiket tanıma düz boşluk bekler
        # NFKC: tam genişlikli rakam, bağlı harf gibi uyumluluk karakterleri düz karşılığına iner (OCR ve PDF çıktısı)
        s = unicodedata.normalize("NFKC", s.replace("\xa0", " ").replace("\u202f", " ").replace("\u2007", " "))
        s = K.gorunmez_temizle(s)          # sıfır genişlikli boşluk, yumuşak tire, Kiril benzeri harf (12.11.2026)
        araliklar = [(b, e, t, d) for b, e, t, d in K.bulgular(s, ocr) if not (self.vkn_kalsin and t == "VKN")]
        if self.dosya_no:
            araliklar += [(b, e, "DOSYA", s[b:e]) for b, e in K.dosya_no_araliklari(s)]
        araliklar += [(b, e, "TERİM", s[b:e]) for b, e in K.ozel_terim_araliklari(s, self.terimler)]
        if self.nadir_unvan:
            araliklar += [(b, e, "UNVAN", s[b:e]) for b, e in K.unvan_araliklari(s)]
        if self.adlar if adlar is None else adlar:
            kurum = self.kurum_kalsin and not K.hassas_birlesim(s)    # ad + disiplin/ceza birleşiminde personel adı da gider
            if not kurum:      # personel adı gidiyorsa ad.soyad@kurum adresi de gider (rol adresi kalır)
                araliklar += [(b, e, "E-POSTA", d) for b, e, d in K.kurum_kisi_epostalari(s)]
            acik, baglamli = [], []
            araliklar += [(b, e, "KİŞİ", s[b:e])
                          for b, e in K.ad_araliklari(s, kurum, self.firma_kalsin, acik, self.yayilim, baglamli,
                                                      self._devam)]
            # OCR'lı imza bloğu: bozuk okunmuş el yazısı ad, ad listesine dayanmadan bağlamdan maskelenir (30.11.2026)
            if ocr:
                kase_adresi = []
                blok = K.imza_blogu_araliklari(s, firma_haric=self.firma_kalsin, adres=kase_adresi)
                araliklar += [(b, e, "ADRES", s[b:e]) for b, e in kase_adresi]
                araliklar += [(b, e, "KİŞİ", s[b:e]) for b, e in blok + K.ocr_ad_etiketi_araliklari(s, self.firma_kalsin)
                              if not (kurum and K.kurum_kisisi_mi(s, b, e))]
            # tireli çift soyadın ikinci parçası ("Çağla ŞİMŞEK-YILDIZ") adla birlikte gider (26.11.2026 deneme)
            araliklar = [(b, _tireli_soyad(s, e), t, d) if t == "KİŞİ" else (b, e, t, d) for b, e, t, d in araliklar]
            # "Vekili: Av. Rojda": unvan kısaltması tek başına kişi değildir
            araliklar = [x for x in araliklar if x[2] != "KİŞİ" or K.katla(s[x[0]:x[1]]).strip(" .") not in _YALIN_UNVAN]
            self.kurum_adlari.update(K.katla(s[b:e]) for b, e in acik)
            self._baglamli.update(K.katla(s[b:e]) for b, e in baglamli)
            self.yalin_adlar |= K.yalin_adlar(s, [(b, e) for b, e, _, _ in araliklar] + acik)
        # Örtüşen aralıklar BİRLEŞTİRİLİR (ilkinin türüyle) ve kelime ortasında bitmez. Eski kural örtüşen ikinci aralığı
        # atıyordu: satır sonuna kadar uzanan adres, aynı satırdaki imza adının ilk harflerini yutunca geriye kalan
        # "…xx SOYAD SOYAD" ne ad ne adres sayıldı ve sızdı (09.11.2026 gerçek ihale belgesi ölçümü).
        birlesik = []
        for b, e, tur, deger in sorted(araliklar, key=lambda x: (x[0], -x[1])):
            while b > 0 and s[b - 1].isalnum() and s[b].isalnum():
                b -= 1
            while e < len(s) and s[e].isalnum() and s[e - 1].isalnum():
                e += 1
            if birlesik and b < birlesik[-1][1]:
                birlesik[-1][1] = max(birlesik[-1][1], e)
            else:
                birlesik.append([b, e, tur, deger])
        # Metin birden çok kez taranır (bütün, satır, etiketli satır): önceki geçişin etiketi yeniden değer sanılıp ikinci
        # kez numaralanmaz ("Adres: [ADRES#1]" → [ADRES#2])
        etiketler = [m.span() for m in _TEK_ETIKET.finditer(s)]
        return s, [x for x in birlesik if not (_TEK_ETIKET.fullmatch(s[x[0]:x[1]].strip(" \t:："))
                                               or any(b <= x[0] and x[1] <= e for b, e in etiketler))]

    @staticmethod
    def _roller(s, birlesik):
        """Kişi aralığı → rol adı: adın yanındaki rol sözcüğü ya da çoğul rolün sürdürdüğü liste ("davacılar A ve B")."""
        rol, son, son_rol = {}, 0, None
        for b, e, tur, _ in birlesik:
            if tur != "KİŞİ":
                continue
            r, cogul = K.kisi_rolu(s, b, e)
            if not r and son_rol and re.fullmatch(r"\s*(?:,|ve|ile|-|–)\s*", s[son:b]):
                r, cogul = son_rol, True
            if r:
                rol[b] = r
            son, son_rol = e, r if cogul else None
        return rol

    def metin(self, s, ocr=False, adlar=None):
        if not s:
            return s or ""
        s, birlesik = self._araliklar(s, ocr, adlar)
        roller = self._roller(s, birlesik)
        parca, son = [], 0
        for b, e, tur, deger in birlesik:
            parca += [s[son:b], self.etiket(tur, deger, rol=roller.get(b), ham=s[b:e])]
            son = e
        return "".join(parca) + s[son:]

    def kalinti(self, s, ocr=False, devam=None) -> list:
        """Maskelenmiş bir metin biriminde (paragraf, hücre, satır) bu maskeleyicinin HÂLÂ sileceği değerlerin türleri;
        boş liste = birim temiz. Çıkış kapısının ikinci geçişidir: maske etiketleri nötr işarete çevrilir, kalan metne
        aynı kurallar aynı ayarla yeniden uygulanır. Sayaçlara ve numaralara dokunmaz (gölge maskeleyici)."""
        s = _MASKE_ETIKETI.sub(" ▪ ", s or "")
        if not any(c.isalnum() for c in s):
            return []
        golge = self._kopya()
        golge.yayilim = self.yayilim     # bu belgede maskelenen ad, başka bir yerde açık kaldıysa kalıntıdır
        golge._devam = devam             # satır birimi: alt satır (maskeleme ile aynı satır sonu ölçüsü)
        duz, araliklar = golge._araliklar(s, ocr)
        return [tur for b, e, tur, _ in araliklar
                if any(c.isalnum() for c in duz[b:e]) and not self._acik_mi(tur, duz[b:e])]

    def etiketli(self, sol, s, ocr=False):
        """Değeri solundaki etiketle birlikte maskeler: Word tablosunda "Doğum Tarihi | 12.03.1985", alt alta iki
        paragraf "Anne Adı" / "Fatma". Hücre tek başına maskelenince etiket görülmüyordu (01.11.2026 sınaması)."""
        # değerin kendisi de etiketse ("Adı Soyadı | Telefon" başlık satırı) soldaki etiketin değeri değildir
        if s and not K.etiket_mi(sol) and K.telefon_etiketi_mi(sol) and not K.baslik_hucresi_mi(s):
            on = "Telefon: "                    # "Mobil Telefon | 5xx …": başında 0 olmayan numara etiketiyle tanınır
        elif not s or not K.etiket_mi(sol) or K.baslik_hucresi_mi(s):
            return self.metin(s, ocr=ocr)
        else:
            on = K.etiket_kanonik(sol) + ": "
        govde = s.lstrip(" \t:：")              # değer hücresi ": Fatma Kaya" diye başlayabilir
        m = self.metin(on + govde, ocr=ocr)
        return s[:len(s) - len(govde)] + m[len(on):] if m.startswith(on) else self.metin(s, ocr=ocr)

    def satirli(self, s, ocr=False):
        """Düz metni (PDF metin katmanı, OCR) satır satır maskeler; tablodan çıkan "etiket" satırının altındaki
        kısa değer satırı etiketle birlikte maskelenir ("Doğum Tarihi" ⏎ "12.03.1985"). Satır "Adı Soyadı" sütun
        başlığı taşıyorsa (katılımcı listesi) alttaki satırların başındaki 2-3 büyük harfli sözcük kişi adı sayılır;
        sütun, ad taşımayan iki satırdan sonra biter (09.11.2026 kırmızı takım: PDF tablosunda nadir ad sızdı)."""
        # önce metnin bütünü: satır sonuna bölünmüş IBAN ve adres yalnız bütünde görünür; satır kuralları üstüne eklenir
        self._devam = None
        if ocr:
            s = K.ocr_cerceve_temizle(s)
        s = self.metin(s, ocr=ocr)
        cikti, onceki, ad_sutunu, kalan_sil = [], "", 0, False
        satirlar = (s or "").split("\n")
        for no, satir in enumerate(satirlar):
            self._devam = satirlar[no + 1] if no + 1 < len(satirlar) else None
            if ad_sutunu and (m := RE_SATIR_BASI_AD.match(satir)) and not K.etiket_mi(m.group(2)) \
                    and K.satir_basi_ad_mi(m.group(2)):
                kalan = satir[m.end(2):]
                if kalan_sil and kalan.strip():
                    # Sütunların yeri bilinmiyor (OCR, düz metin): başlık "Baba Adı", "Sicil No" gibi örüntüsü olmayan
                    # kişisel veri sütunu taşıyorsa satırın addan sonrası silinir (12.11.2026)
                    self.sayac["silinen hücre"] += 1
                    kalan = " [satırın kalanı silindi: sütunlar ayrılamadı]"
                else:
                    kalan = self.metin(kalan, ocr=ocr)
                cikti.append(satir[:m.start(2)] + self.etiket("KİŞİ", m.group(2), True) + kalan)
                ad_sutunu = 2
                onceki = satir
                continue
            # Ad, metnin bütünü maskelenirken listeden tanınıp etikete dönmüşse satır başı ad örüntüsü tutmaz; örüntüsüz
            # sütun (baba adı, sicil no) yine açık kalmasın diye etiketten sonrası silinir (17.11.2026, geniş ad listesi)
            if ad_sutunu and kalan_sil and (m := RE_SATIR_BASI_ETIKET.match(satir)) and satir[m.end():].strip():
                self.sayac["silinen hücre"] += 1
                cikti.append(satir[:m.end()] + " [satırın kalanı silindi: sütunlar ayrılamadı]")
                ad_sutunu = 2
                onceki = satir
                continue
            if ad_sutunu and satir.strip():
                ad_sutunu -= 1
            if (RE_AD_SUTUN_BASLIGI.search(K.katla(satir)) or ocr and RE_AD_SUTUN_BASLIGI_OCR.search(K.katla(satir))) \
                    and ":" not in satir:
                ad_sutunu = 2
                # OCR'lı tabloda kimlik sütunu harfli okunabilir ("Tozor3s19446"): örüntüye uymaz, satırın kalanı silinir
                kalan_sil = bool(RE_ORUNTUSUZ_SUTUN.search(K.katla(satir))
                                 or ocr and re.search(r"kimlik|(?<![a-z])t\.?\s*c(?![a-z])", K.katla(satir)))
            kisa = 0 < len(satir.strip()) <= 60
            cikti.append(self.etiketli(onceki, satir, ocr) if kisa and onceki else self.metin(satir, ocr=ocr))
            if satir.strip():
                onceki = satir
        self._devam = None
        return K.okunaksiz_isaretle("\n".join(cikti)) if ocr else "\n".join(cikti)

    def json(self, obj):
        """JSON ağacındaki her metin değerini maskeler (ödeme kaydı gibi JSON çıktılar için)."""
        if isinstance(obj, dict):
            return {k: self.json(v) for k, v in obj.items()}
        if isinstance(obj, list):
            return [self.json(v) for v in obj]
        return self.deger(obj)

    def deger(self, v, adlar=None, para=False):
        if isinstance(v, str):
            return self.metin(v, adlar=adlar)
        # sayı hücresi (Excel): TC, kart ve başındaki 0'ı düşmüş cep telefonu ("5321234567"). Ondalıksız float da
        # tamsayı gibi bakılır: Excel'de 1,23457E+10 biçimli TC float okunur (12.11.2026 kırmızı takım 3. tur)
        if isinstance(v, float) and v.is_integer() and abs(v) < 1e20:
            v_s = str(int(v))
        elif isinstance(v, int) and not isinstance(v, bool):
            v_s = str(v)
        else:
            return self._hucre_terimi(v)
        if K.tc_gecerli(v_s):
            return self.etiket("TC", v_s)
        if K.kart_gecerli(v_s):
            return self.etiket("KART", v_s)
        if not para and len(v_s) == 10 and v_s[0] == "5":
            return self.etiket("GSM", v_s)
        return self._hucre_terimi(v)

    def _hucre_terimi(self, v):
        """Sayı ve tarih hücresi özel terimle (ya da "Seçileni maskele" ile) eşleşiyorsa maskelenir; görünen her yazım."""
        if v is None or isinstance(v, bool) or not self.terimler:
            return v
        for y in {str(v), _excel_goster(v)}:
            if K.ozel_terim_araliklari(y, self.terimler):
                return self.etiket("TERİM", y)
        return v


# Programın yazdığı maske etiketleri ve bilgi notları: [KİŞİ#3], [DAVACI#1], [IBAN#1 …1234], [E-POSTA#1 · gmail.com],
# [silindi], [silinen sütun: …], [satırın kalanı silindi: …], [SAYFA 2: …], [görsel 1], [Metin kutusu]
# Etiket adı yalnız programın bildiği türler ve rollerdir: belgede "[YILMAZ#1]" yazıyorsa etiket sayılmaz, taranır
# e-posta etiketindeki alan adı: yalnız GENEL_EPOSTA'nın tanıdığı, kişisel ad ya da numara taşımayan biçim
_ALAN_EKI = r" · (?:(?:gmail|hotmail|outlook|yahoo|icloud|yandex|windowslive|live|msn|mynet|protonmail)\.com(?:\.tr)?" \
    r"|proton\.me|(?:[a-z][a-z-]{0,30}\.){0,3}(?:gov|edu|k12|bel|pol|tsk|av|dr)\.tr)"
_NUMARALI = "(?:" + "|".join(
    sorted({t for t in K.MASKE_DAYANAK if re.fullmatch("[A-ZÇĞİÖŞÜÂ-]+", t)} | {*K.ROLLER, "CEP"})) \
    + r")#\d{1,6}(?: …[0-9A-Za-z]{1,4}|" + "|".join(rf"(?<=E-POSTA#\d{{{n}}}){_ALAN_EKI}" for n in range(1, 7)) + ")?"
_TEK_ETIKET = re.compile(r"\[(?:" + _NUMARALI + r"|(?:" + "|".join(sorted(Maskeleyici.NUMARASIZ)) + r") silindi)\]")
_YALIN_UNVAN = {"av", "avukat", "dr", "doc", "prof", "uzm", "op", "ecz", "muh"}
_MASKE_ETIKETI = re.compile(
    r"\[(?:" + _NUMARALI
    + r"|[^\[\]\n#]{0,60}silindi(?:: [^\[\]\n]{1,60})?"
    r"|e-posta · [A-Za-z0-9.\-]{1,80}"
    r"|silinen sütun: [^\[\]\n]{1,120}"
    r"|SAYFA \d+: [^\[\]\n]{1,200}"
    r"|görsel \d+|Metin kutusu|Form alanları ve notlar)\]")
RE_AD_SUTUN_BASLIGI = re.compile(r"(?<![a-z])(?:adi\s*soyadi|ad\s*soyad|isim\s*soyisim|katilimci\s*adi)(?![a-z])")
# OCR'da "Adı" sık "Ads", "Adi", "Ad1" okunur (27.11.2026 zor evrak denemesi); yalnız taranmış metinde
RE_AD_SUTUN_BASLIGI_OCR = re.compile(r"(?<![a-z])ad[a-z0-9]?\s*soyad")
# Değeri hiçbir örüntüye uymayan kişisel veri sütunu başlıkları (ad, yer, serbest numara, özel nitelikli veri)
RE_ORUNTUSUZ_SUTUN = re.compile(r"(?<![a-z])(?:baba|anne|es)\s*adi|dogum\s*yeri|nufusa\s*kayitli|sicil\s*n[ou]|kan\s*gr"
                                r"|saglik|sendika|engel(?:li|\s*(?:durum|oran))|medeni\s*hal|adli\s*sicil|uyru[kg]")
RE_SATIR_BASI_AD = re.compile(r"^([ \t]*(?:\d{1,4}[.)-]?[ \t]+)?)([A-ZÇĞİÖŞÜÂÊÎÔÛ][A-Za-zÇĞİÖŞÜçğıöşüÂÊÎÔÛâêîôû'’]+"
                              r"(?:[ \t]+[A-ZÇĞİÖŞÜÂÊÎÔÛ][A-Za-zÇĞİÖŞÜçğıöşüÂÊÎÔÛâêîôû'’]+){1,2})")
RE_SATIR_BASI_ETIKET = re.compile(r"^[ \t]*(?:\d{1,4}[.)-]?[ \t]+)?\[(?:KİŞİ|" + "|".join(K.ROLLER) + r")#\d{1,6}\]")


# ------------------------------------------------------------------ 2) yerel OCR
OCR_EN_BUYUK = 7000       # piksel: _ocr'un büyüttüğü görüntünün uzun kenarı bunu aşmaz


def _ocr(sayfa, dpi=300) -> str:
    """Sayfanın tamamını dpi çözünürlüğünde okur. PDF sayfası dpi/72 ölçekle çizilir; görüntü sayfası kendi DPI
    bilgisine göre büyütülür. 150'den küçük DPI bilgisi (telefon ve kamera 72 yazar) yok sayılır, 96 kabul edilir:
    72 DPI'ya göre 4,2 kat büyütülen JPEG'de sıkıştırma izleri rakam okumasını bozdu (08.11.2026, "8" → "/")."""
    if sayfa.pdf_mi:
        return _tess_ocr(sayfa.goruntu(dpi / 72), dpi=dpi)
    kaynak_dpi = sayfa.dpi if sayfa.dpi and sayfa.dpi >= 150 else 96
    olcek = min(dpi / kaynak_dpi, OCR_EN_BUYUK / max(sayfa.boyut))
    return _tess_ocr(sayfa.goruntu(olcek), dpi=dpi)


def _ocr_goruntu(img, hizli=False) -> str:
    """PIL görüntüsünü kendi piksel çözünürlüğünde OCR'lar (görüntü zaten büyütülmüş olduğundan yeniden ölçeklenmez).
    Tesseract'a 96 DPI bildirilir (PyMuPDF'in DPI bilgisi olmayan görüntüye verdiği değer; ölçümler bununla alındı).
    hizli: yalnız Türkçe model (yön şeridi). Tesseract programı her çağrıda dil dosyasını yükler: tur+eng 0,9 sn, tur
    0,2 sn (08.11.2026). Yön kararı Türkçe sık sözcüğe bakar; sayfanın asıl okuması tur+eng ile yapılır."""
    return _tess_ocr(img, dpi=96, dil="tur" if hizli and ocr_dili() == "tur+eng" else None)


def cizgi_sil(img, oran=0.12):
    """Tablo çizgilerini siler; yoksa None. Tesseract çizgili tablonun hücre yazılarını okuyamaz (06.11.2026 hakediş
    raporu: çizgiyle sık sözcük 3 ve tutar 0, çizgisiz sık sözcük 33 ve tutar 9). Uzun kenarın %12'sinden uzun kesintisiz
    koyu dizi çizgi sayılır, yazı bu boya ulaşmaz."""
    import numpy as np
    a = np.array(img)
    koyu = a < 140
    sil = np.zeros_like(koyu)
    esik = max(koyu.shape) * oran     # uzun kenar: dar görüntüde harf gövdesi çizgi sanılmasın
    for yatay, m in ((True, koyu), (False, koyu.T)):
        for i, s in enumerate(m):
            k = np.diff(np.concatenate(([0], s.astype(np.int8), [0])))
            for b, e in zip(np.where(k == 1)[0], np.where(k == -1)[0]):
                if e - b >= esik:
                    if yatay:
                        sil[i, b:e] = True
                    else:
                        sil[b:e, i] = True
    if not sil.any():
        return None
    a[sil] = 255
    return Image.fromarray(a)


SURE_BUTCE = 20           # saniye: yön şeritleri (en çok 8, 1.400 piksel) ve ilk sayfa okuması her durumda yapılır; ondan
                          # sonra bu süre dolmuşsa yeni deneme başlatılmaz (ters yön denemesi hariç). Güvenilir okuma çıkmamışsa sayfa okunamadı
                          # sayılır: süre sınırı da fail-closed'dur (yavaş bilgisayarda daha çok "okunamadı" çıkabilir)
                          # (24.11.2026: süre işlemci süresidir. Duvar saatiyle, yoğun makinede "güvenilir" ama eksik ilk
                          # okuma seçiliyor, T.C. satırı hiç okunmuyordu)
DUVAR_SINIRI = 120        # saniye: aşırı yüklü makinede pencere beklemesin diye duvar saati tavanı; aşılırsa sayfa bildirilir
OCR_BUTCE = 16_000_000   # piksel: bir görüntü için sayfa okumalarının toplam alanı (yoğun tablo 1 MP ~ 1,5-3 sn)
OCR_YETERLI_DIL = 10      # sayfa okumasında bu kadar farklı sık sözcük tutmuşsa öteki görüntü seçenekleri okunmaz


def aydinlatma_duzelt(img):
    """Gri görüntüde düzensiz aydınlatmayı (gölge, ışık gradyanı) giderir: yazıyı silen en büyük süzgeçle zemin kestirilir,
    görüntü zemine bölünür (08.11.2026 bozulma sınaması: gölgeli gerçek sayfada sık sözcük 23 → 13,5)."""
    import numpy as np
    from PIL import ImageFilter
    kucuk = img.resize((max(1, img.width // 4), max(1, img.height // 4)), Image.BILINEAR)
    zemin = kucuk.filter(ImageFilter.MaxFilter(9)).filter(ImageFilter.GaussianBlur(6)).resize(img.size, Image.BILINEAR)
    a = np.asarray(img, dtype=np.float32)
    return Image.fromarray(np.clip(a / np.maximum(np.asarray(zemin, dtype=np.float32), 1) * 255, 0, 255).astype(np.uint8))


def egiklik_acisi(img, aralik=10.0) -> float:
    """Yazı satırlarının eğikliği (derece; img.rotate(aci) düzeltir). Projeksiyon profili: ikili görüntü denenen açıyla
    döndürülür, satır (yatay yazı) ya da sütun (yan çekilmiş yazı) toplamlarının komşu farkı en keskin olan açı seçilir.
    Ek paket yok; 900 piksellik küçük kopya üzerinde yaklaşık 0,1 sn. Ayna görüntü düzeltilmez (okunamaz kalır)."""
    import numpy as np
    k = 900 / max(img.size)
    g = np.asarray(img.resize((max(1, round(img.width * k)), max(1, round(img.height * k))), Image.BILINEAR),
                   dtype=np.float32)
    if g.std() < 1:
        return 0.0
    ikili = Image.fromarray(((g < min(g.mean() - 0.5 * g.std(), 160)) * 255).astype(np.uint8))

    def puan(aci):
        r = np.asarray(ikili.rotate(float(aci), resample=Image.NEAREST), dtype=np.float32)
        return max(float((np.diff(r.sum(axis=e)) ** 2).sum()) for e in (1, 0))

    kaba = max(np.arange(-aralik, aralik + 0.01, 1.0), key=puan)
    return float(max(np.arange(kaba - 1, kaba + 1.01, 0.25), key=puan))


def egik_duzelt(img):
    """Gri görüntünün eğikliğini giderir (|açı| ≥ 0,5°); döndürmeyle açılan köşeler beyaz doldurulur."""
    aci = egiklik_acisi(img)
    return img.rotate(aci, expand=True, resample=Image.BICUBIC, fillcolor=255) if abs(aci) >= 0.5 else img


# ------------------------------------------------------------------ 2b) fotoğraf okuma hattı (08.11.2026)
# Telefonla çekilmiş belge: belge kenarı bulunup perspektif düzeltilir, arka plan kırpılır; aydınlatma ve gürültü giderilir;
# yazı satırları bağlantılı bileşenlerden bulunur (yazı var mı, harf boyu, satır yönü); yön dört yön ve ayna için yalnız
# yazının en yoğun şeridi okunarak seçilir; sayfa bir kez OCR'lanır. Yazı satırı bulunmayan görsel "yazısız" sayılır
# (saha fotoğrafı: yüz, plaka olabilir), okunamayan belgeden ayrılır ama o da temiz sayılmaz. OpenCV yalnız kendi
# işlevleriyle kullanılır, model dosyası yüklenmez; kurulu değilse perspektif ve gürültü adımı atlanır.
HEDEF_HARF = 22           # piksel: OCR öncesi harf (bağlı bileşen) yüksekliğinin ortancası bu boya getirilir
EN_BUYUK_KENAR = 3600     # piksel: bundan büyük görüntü küçültülür
YON_YETERLI = 6           # yön şeridinde bu kadar sık sözcük tutan aday kalan yönleri okutmaz
YAZI_ESIK = 12            # satıra dizilmiş en az bu kadar harf bileşeni yoksa görselde yazı yok sayılır
DOKU_ESIK = 0.8           # kâğıt oranı bundan düşükse yazı satırı dışı beyaza boyanmış sayfa da okunur (taramada ~0,95)
DOKU_ONCE = 0.3           # kâğıt oranı bundan da düşükse (fotoğraf) yalnız boyanmış sayfa okunur; arada (renkli ya da
                          # sıkıştırılmış tarama) önce boyanmış, tutmazsa boyanmamış okunur (boyama yazıyı da silebiliyor)
BELGE_ALAN = 0.022        # yazı satırı maskesi görüntünün bu oranını kaplıyorsa belgedir (tabela, levha kaplamaz)
KAGIT_ESIK = 0.45        # açık ve renksiz piksel oranı bundan yüksekse görsel kâğıttır: yazısız sayılmaz, okunamadı kalır


def _cv():
    try:
        import cv2
        return cv2
    except Exception:        # OpenCV yoksa perspektif, gürültü ve yazı ölçümü atlanır; okuma yine çalışır
        return None


def _np():
    import numpy as np
    return np


def yazi_olcumu(img) -> dict:
    """Gri görüntüde yazı satırları. Bağlantılı bileşenlerden harf boyundaki parçalar alınır, harf boyu kadar yatay (ya
    da dikey) genişletilip öbek kurulur; harf boyunda kalın, en az 3 harf boyu uzun ve en az 4 parça taşıyan öbek satırdır.
    Dönüş: yatay ve dikey satırlardaki parça sayısı, harf boyu (görüntü pikseli), satır yönü ve satır maskesi (küçük ölçek)."""
    np, cv2 = _np(), _cv()
    a = np.asarray(img)
    sonuc = {"yatay": 0, "dikey": 0, "harf": 0.0, "olcek": 1.0, "maske": None, "eksen": "yatay"}
    if cv2 is None or a.size == 0 or min(a.shape) < 8:
        return sonuc
    k = min(1.0, 1600 / max(a.shape))
    s = cv2.resize(a, None, fx=k, fy=k, interpolation=cv2.INTER_AREA) if k < 1 else a
    s = cv2.GaussianBlur(s, (3, 3), 0)
    bw = cv2.adaptiveThreshold(s, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY_INV, 31, 12)
    _, _, st, _ = cv2.connectedComponentsWithStats(bw, connectivity=8)
    x, y, w, h, alan = (st[1:, i] for i in range(5))
    ok = ((h >= 5) & (h <= 120) & (w >= 2) & (w <= 3 * h) & (h <= 12 * w) & (alan >= 10)
          & (alan <= 0.92 * w * h) & (alan >= 0.08 * w * h))
    sonuc["olcek"] = k
    if ok.sum() < 4:
        return sonuc
    sec = np.flatnonzero(ok)
    mh = float(np.median(h[sec]))
    my, mx = y[sec] + h[sec] // 2, x[sec] + w[sec] // 2
    H, W = bw.shape
    maske, harf = {}, {}
    for yon in ("yatay", "dikey"):
        # her parça kendi boyunun 0,6 katı kadar satır yönünde uzatılır, dik yönde ortadaki yarısına indirilir: harf
        # boyu farklı yazılar (başlık, dipnot, fotoğraf dokusu) birbirine karışmadan kendi satırını kurar
        kutu = np.zeros_like(bw)
        for i in sec:
            if yon == "yatay":
                e = int(0.6 * h[i]) + 1
                kutu[y[i] + h[i] // 4:y[i] + h[i] - h[i] // 4 + 1, max(0, x[i] - e):min(W, x[i] + w[i] + e)] = 255
            else:
                e = int(0.6 * w[i]) + 1
                kutu[max(0, y[i] - e):min(H, y[i] + h[i] + e), x[i] + w[i] // 4:x[i] + w[i] - w[i] // 4 + 1] = 255
        nn, ll, ss, _ = cv2.connectedComponentsWithStats(kutu, connectivity=4)
        etiket = ll[my, mx]
        uye = np.bincount(etiket, minlength=nn)
        boyut = (h if yon == "yatay" else w)[sec].astype(np.float64)
        ort = np.bincount(etiket, weights=boyut, minlength=nn) / np.maximum(uye, 1)
        uzun, kisa = (ss[:, 2], ss[:, 3]) if yon == "yatay" else (ss[:, 3], ss[:, 2])
        satir = (uye >= 4) & (kisa <= 1.6 * ort) & (uzun >= 3 * ort)
        satir[0] = False
        sonuc[yon] = int(uye[satir].sum())
        maske[yon] = satir[ll]
        icinde = satir[etiket]
        harf[yon] = float(np.median(boyut[icinde])) if icinde.sum() >= 4 else mh
    eksen = "yatay" if sonuc["yatay"] >= sonuc["dikey"] else "dikey"
    sonuc.update(harf=harf[eksen] / k, eksen=eksen, maske=maske[eksen])
    return sonuc


def belge_kirp(img, olcum=None):
    """Telefonla masada çekilmiş belgede kâğıdın dört köşesini bulur, perspektifi düzeltip arka planı atar. Kâğıt
    görüntünün %8-%93'ünü kaplamalı, dört köşeli ve dışbükey olmalı. Güvence: dışarıda kalacak bölgede yazı satırı varsa
    (taranmış sayfadaki tablo çerçevesi; damga ya da başlık dışarıda kalırdı) kırpılmaz, görüntü olduğu gibi döner."""
    np, cv2 = _np(), _cv()
    if cv2 is None:
        return img
    a = np.asarray(img)
    k = 640 / max(a.shape)
    s = cv2.GaussianBlur(cv2.resize(a, None, fx=k, fy=k, interpolation=cv2.INTER_AREA), (5, 5), 0)
    toplam = s.shape[0] * s.shape[1]
    adaylar = []
    _, parlak = cv2.threshold(s, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    parlak = cv2.morphologyEx(parlak, cv2.MORPH_CLOSE, np.ones((15, 15), np.uint8))
    kenar = cv2.dilate(cv2.Canny(s, 30, 100), np.ones((3, 3), np.uint8))
    for maske in (parlak, kenar):
        cs, _ = cv2.findContours(maske, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        for c in sorted(cs, key=cv2.contourArea, reverse=True)[:2]:
            hull = cv2.convexHull(c)
            cevre = cv2.arcLength(hull, True)
            q = None
            for eps in (0.02, 0.03, 0.045, 0.06):
                q = cv2.approxPolyDP(hull, eps * cevre, True)
                if len(q) == 4:
                    break
            if q is None or len(q) != 4 or not cv2.isContourConvex(q):
                continue
            oran = cv2.contourArea(q) / toplam
            if 0.08 <= oran <= 0.93:
                adaylar.append((oran, q.reshape(4, 2).astype(np.float32) / k))
    if not adaylar:
        return img
    q = max(adaylar, key=lambda t: t[0])[1]
    t = q[np.argsort(q.sum(1))]                        # sol üst x+y en küçük, sağ alt en büyük
    sol_ust, sag_alt = t[0], t[3]
    sag_ust, sol_alt = (t[1], t[2]) if t[1][0] - t[1][1] > t[2][0] - t[2][1] else (t[2], t[1])
    kose = np.array([sol_ust, sag_ust, sag_alt, sol_alt], np.float32)
    gen = int(max(np.linalg.norm(sag_ust - sol_ust), np.linalg.norm(sag_alt - sol_alt)))
    yuk = int(max(np.linalg.norm(sol_alt - sol_ust), np.linalg.norm(sag_alt - sag_ust)))
    if gen < 100 or yuk < 100:
        return img
    olcum = olcum or yazi_olcumu(img)
    if olcum.get("maske") is not None:
        satir = olcum["maske"]
        dis = np.ones(satir.shape, np.uint8)
        cv2.fillConvexPoly(dis, np.round(kose * olcum["olcek"]).astype(np.int32), 0)
        if satir.sum() and (satir & dis.astype(bool)).sum() > 0.03 * satir.sum():
            return img
    # kâğıt arka plandan açık olmalı: saha fotoğrafında bina cephesi, tabela ya da pencere dört köşeli bulunabiliyordu
    ic = np.zeros(s.shape, np.uint8)
    cv2.fillConvexPoly(ic, np.round(kose * k).astype(np.int32), 1)
    if ic.all() or float(np.median(s[ic == 1])) < 1.15 * float(np.median(s[ic == 0])):
        return img
    M = cv2.getPerspectiveTransform(kose, np.array([[0, 0], [gen - 1, 0], [gen - 1, yuk - 1], [0, yuk - 1]], np.float32))
    return Image.fromarray(cv2.warpPerspective(a, M, (gen, yuk), flags=cv2.INTER_CUBIC, borderValue=255))


def gurultu_duzeyi(img) -> float:
    """Gri görüntüde gürültünün standart sapması kestirimi (Immerkær 1996 süzgeci, ortanca ile; görüntü ortasındaki
    800 piksellik kare). Temiz tarama birkaç birim, karanlıkta çekilmiş fotoğraf ya da gürültülü tarama 8 üstü."""
    np, cv2 = _np(), _cv()
    a = np.asarray(img, dtype=np.float32)
    h, w = a.shape
    a = a[max(0, h // 2 - 400):h // 2 + 400, max(0, w // 2 - 400):w // 2 + 400]
    if cv2 is None or min(a.shape) < 10:
        return 0.0
    M = np.array([[1, -2, 1], [-2, 4, -2], [1, -2, 1]], np.float32)
    r = np.abs(cv2.filter2D(a, -1, M))[1:-1, 1:-1]
    return float(np.median(r) * 1.4826 / 6)


def gurultu_gider(img, duzey):
    """Gürültülü görüntüye yerel olmayan ortalamalar süzgeci (OpenCV fastNlMeans; yazı kenarını korur)."""
    cv2 = _cv()
    if cv2 is None:
        return img
    return Image.fromarray(cv2.fastNlMeansDenoising(_np().asarray(img), None, h=float(min(duzey * 1.2, 40)),
                                                    templateWindowSize=7, searchWindowSize=15))


def _seridi_al(img, olcum):
    """Yön sınaması için yazının en yoğun yatay şeridi (yaklaşık 10 satır); ölçüm yoksa ortadaki üçte bir."""
    np = _np()
    W, H = img.size
    m = olcum.get("maske")
    boy = int(max(olcum.get("harf", 0) * 2.4 * 10, H * 0.15, 200))
    if m is None or not m.any() or boy >= H:
        return img if boy >= H else img.crop((0, H // 3, W, min(H, H // 3 + boy)))
    k = olcum["olcek"]
    profil = m.sum(axis=1).astype(np.float64)
    pencere = max(1, min(len(profil), int(boy * k)))
    bas_k = int(np.argmax(np.convolve(profil, np.ones(pencere), mode="valid")))
    bas = int(bas_k / k)
    # şerit genişliği de 1.400 pikselle sınırlı: yön sınaması için birkaç satır yeter, OCR süresi alanla büyür
    sol, gen = 0, W
    if W > 1400:
        sutun = m[bas_k:bas_k + pencere].sum(axis=0).astype(np.float64)
        gp = max(1, min(len(sutun), int(1400 * k)))
        sol = int(np.argmax(np.convolve(sutun, np.ones(gp), mode="valid")) / k)
        gen = 1400
    return img.crop((sol, bas, min(W, sol + gen), min(H, bas + boy)))


def _yon_uygula(img, aci, ayna):
    from PIL import ImageOps
    g = img.rotate(aci, expand=True) if aci else img
    return ImageOps.mirror(g) if ayna else g


def _dil_tekil(metin) -> int:
    """Farklı sık sözcük sayısı. Ters okunan tabloda "TL" gibi kısa sözcük her satırda tutup puanı şişiriyordu (08.11.2026:
    baş aşağı hakediş tablosu 8 kez "TL" ile güvenilir sayıldı); yön ve güvenilirlik kararı farklı sözcüğe bakar."""
    return len({K.katla(t) for t in re.findall(r"[A-Za-zÇĞİÖŞÜçğıöşü]{2,}", metin) if K.katla(t) in K.SIK_SOZCUKLER})


def _okuma_puani(metin, g=None):
    """(farklı sık sözcük, okunan karakter); yön şüpheli okuma (-1, 0). g verilirse ölçü yazı satırındaki sözcüklerden."""
    metin = _olculecek(metin, g) if metin else metin
    if not metin or K.ocr_yon_supheli(metin):
        return (-1, 0)
    return (_dil_tekil(metin), K.ocr_puani(metin))


def goruntu_hazirla(img):
    """Gri görüntüyü OCR'a hazırlar: gürültü, perspektif ve arka plan, aydınlatma, harf boyuna ölçek, satır yönü (yatay),
    eğiklik. Dönüş: (hazır görüntü, yazı ölçümü, uygulanan adımlar)."""
    adim = []
    if max(img.size) > EN_BUYUK_KENAR:
        k = EN_BUYUK_KENAR / max(img.size)
        img = img.resize((round(img.width * k), round(img.height * k)), Image.LANCZOS)
    duzey = gurultu_duzeyi(img)
    if duzey >= 8:
        img = gurultu_gider(img, duzey)
        adim.append(f"gürültü {duzey:.0f}")
    olcum = yazi_olcumu(img)
    kirpik = belge_kirp(img, olcum)
    if kirpik is not img:
        o2 = yazi_olcumu(kirpik)
        m2 = o2.get("maske")
        # kırpılan bölge yazı taşımalı: gökyüzü, duvar ya da pencere dört köşeli ve açık renkli bulunabiliyor
        if o2["yatay"] + o2["dikey"] >= YAZI_ESIK and m2 is not None and m2.mean() >= BELGE_ALAN / 2:
            adim.append("perspektif")
            img, olcum = kirpik, o2
    img = aydinlatma_duzelt(img)
    harf = olcum.get("harf") or 0
    k = HEDEF_HARF / harf if harf else 2400 / max(img.size)
    k = min(3.0, max(0.5, k), EN_BUYUK_KENAR / max(img.size))
    if abs(k - 1) > 0.15:
        img = img.resize((max(1, round(img.width * k)), max(1, round(img.height * k))), Image.LANCZOS)
        adim.append(f"ölçek {k:.2f}")
    if olcum.get("eksen") == "dikey" and olcum["dikey"] > 1.3 * olcum["yatay"]:
        img = img.rotate(90, expand=True)
        adim.append("yan")
    aci = egiklik_acisi(img)
    egiksiz = None
    if abs(aci) >= 0.5:
        egiksiz = img
        img = img.rotate(aci, expand=True, resample=Image.BICUBIC, fillcolor=255)
        adim.append(f"eğik {aci:+.1f}")
    img.egiksiz = egiksiz if abs(aci) >= 3 else None    # büyük açı yanlış ölçülmüş olabilir: son okumada denenir
    return img, yazi_olcumu(img), adim


def goruntu_oku(img) -> dict:
    """PIL görüntüsünden güvenilir OCR metni. Dönüş: {"metin": str|None, "yazi": bool, "deneme": n, "adim": [...]}.
    metin None: güvenilir okunamadı (temiz sayılmaz). yazi False: satıra dizilmiş yazı bulunmadı (saha fotoğrafı
    olabilir; o da temiz sayılmaz). En çok 8 şerit ve 3 sayfa okuması yapılır."""
    from PIL import ImageFilter, ImageOps
    t0, c0, kesildi = time.perf_counter(), islemci_suresi(), False

    def sure_doldu(kat=1.0):
        return islemci_suresi() - c0 > kat * SURE_BUTCE or time.perf_counter() - t0 > DUVAR_SINIRI

    kagit = kagit_orani(img)
    hazir, olcum, adim = goruntu_hazirla(img.convert("L"))
    satir = olcum.get("yatay", 0) + olcum.get("dikey", 0)
    m = olcum.get("maske")
    alan = float(m.mean()) if m is not None else 0.0
    # belge mi, görsel mi? Kâğıt zemini (açık ve renksiz piksel), bulunan kâğıt kenarı ya da sayfayı kaplayan yazı
    # satırları belgedir: okunamazsa "okunamadı" (bulanık belge fotoğrafı satır vermez ama zemini kâğıttır, örnek 09).
    # Gerisi görseldir (saha fotoğrafı, tabela): yalnız iki yön şeridi denenir; yazı tutmazsa "yazısız" sayılır.
    belge = kagit >= KAGIT_ESIK or "perspektif" in adim or (satir >= YAZI_ESIK and alan >= BELGE_ALAN)
    deneme = 0
    butce = [OCR_BUTCE]       # sayfa okumalarında OCR'lanacak toplam piksel: zor sayfada süre sınırı (en kötü durum)
    if not belge and max(hazir.size) > 2400:      # görselde doku çoktur ve OCR süresi alanla büyür (08.11.2026: 73 sn)
        k = 2400 / max(hazir.size)
        hazir = hazir.resize((round(hazir.width * k), round(hazir.height * k)), Image.LANCZOS)
        olcum = yazi_olcumu(hazir)
    # fotoğraf dokusu (çimen, taş, masa, resim) Tesseract'a binlerce kırıntı ürettirip okumayı hem bozuyor hem dakikalara
    # uzatıyordu (08.11.2026: 2.253 piksellik şerit 11 sn, sayfa 55 sn). Yön şeridinde ve kâğıt zemini olmayan sayfada yazı
    # satırı bulunmayan bölge beyaza boyanır; taranmış kâğıtta (kağıt oranı yüksek) sayfa olduğu gibi okunur.
    seri = _seridi_al(hazir, olcum)
    seri = _beyazla(seri) if kagit < DOKU_ESIK else seri
    en_iyi, en_puan, duz_dil = (0, False), (-1, 0), 0
    guvenler = {}             # aday → (Tesseract güveni, sözlük oranı, harfli sözcük); yön kararının ikinci ölçüsü
    adaylar = ((0, False), (180, False), (0, True), (180, True), (90, False), (270, False))   # yan ayna aranmaz
    for aci, ayna in adaylar if belge else adaylar[:2]:
        if ayna and en_puan[0] >= 4:
            continue          # düz ya da ters yönde dil tuttu: ayna adayı okunmaz (yoğun sayfada her şerit 5-8 sn);
                              # 2-3 sözcük ayna sayfanın düz okumasında da rastlantıyla tutabiliyor
        if aci in (90, 270) and (en_puan[0] >= 2 or ("yan" not in adim
                                                     and olcum.get("dikey", 0) < 0.5 * olcum.get("yatay", 0))):
            break             # satır yönünde dil tuttu ya da satırlar açıkça yatay: dik yönler denenmez (yanlış yön + süre)
        g = _yon_uygula(seri, aci, ayna)
        metin = _ocr_goruntu(g, hizli=True)
        deneme += 1
        guvenler[(aci, ayna)] = (getattr(metin, "guven", 0.0), K.ocr_sozluk_orani(metin),
                                 len(re.findall(r"[A-Za-zÇĞİÖŞÜçğıöşü]{3,}", metin)))
        puan = _okuma_puani(metin, g)
        if (aci, ayna) == (0, False):
            duz_dil = max(puan[0], 0)
        elif ayna and (not (puan[0] >= YON_YETERLI and puan[0] >= 2 * max(en_puan[0], 1))
                       or guvenler[(aci, ayna)][0] <= max((v[0] for c, v in guvenler.items() if not c[1]), default=0)):
            continue          # ayna ancak açık farkla seçilir: zayıf okunan sayfada rastlantıyla "180 ayna" tutabiliyor;
                              # Tesseract güveni de düz/ters adaylardan yüksek olmalı (09.11.2026: güven 15 ayna, 6 sık
                              # sözcükle güveni 30 olan ters yönü geçti, sayfa okunamadı)
        elif aci in (90, 270) and (puan[0] < duz_dil + 2 or puan[0] < 2):
            continue          # döndürme ancak düz okumadan açıkça iyiyse seçilir: şerit tablo ya da rakama denk gelince
                              # düz sayfada dil 1, yan çevrilmişte rastlantıyla 2 tutuyordu (08.11.2026, gerçek sayfa 6)
        if puan > en_puan:
            en_iyi, en_puan = (aci, ayna), puan
        if en_puan[0] >= YON_YETERLI and (aci, ayna) != (0, False):
            break             # düz ve ters ikisi de okunur: ters sayfanın şeridi düz okumada da 6 sık sözcük tutabiliyor
                              # (08.11.2026, başvuru PDF'i: düz 6, ters 14; doğrusu ters)
    if en_puan[0] < YON_YETERLI and guvenler:
        # şeritte az sık sözcük tuttu (kısa yazılı sayfa, tablo): yön Tesseract güveniyle seçilir. Ters okumanın güveni
        # 17-33, doğrusunun 78-96 (09.11.2026, 25 gerçek sayfa; ters taranmış 5 sayfa bu yüzden okunamıyordu). Ayna
        # adayı bu yolla seçilmez; seçilen yön mevcut seçimden en az 30 puan güvenli olmalı.
        c, (gv, sz, hn) = max(((c, v) for c, v in guvenler.items() if not c[1]), key=lambda kv: kv[1][0])
        if c != en_iyi and gv >= K.YON_GUVEN and sz >= K.YON_SOZLUK and hn >= 5                 and gv >= guvenler.get(en_iyi, (0.0,))[0] + 30:
            en_iyi = c
            adim.append("yön güvenle")
    if en_iyi != (0, False):
        adim.append(f"yön {en_iyi[0]}" + (" ayna" if en_iyi[1] else ""))
    sonuc, s_puan, s_g, kapsam = None, (0, 0), None, 1.0     # s_g: seçilen okumanın görüntüsü
    if belge or en_puan[0] >= 3:                    # görselde (tabela, levha) şeritte en az 3 sık sözcük tutmalı
        # yazı satırlarının kapsadığı bölge (kenar payıyla) okunur: fotoğrafın yazısız dokusu (çimen, duvar, masa) OCR'a
        # sözcük kırıntısı ürettirip okumayı "güvenilmez"e düşürüyor ve süreyi katlıyordu. Dışarıda yazı satırı yoktur.
        sayfa = _yon_uygula(_yazi_bolgesi(hazir, olcum), *en_iyi)
        beyaz = _beyazla(sayfa) if kagit < DOKU_ESIK else None
        if beyaz is not None and kagit < DOKU_ONCE:
            sayfa, beyaz = beyaz, None
            adim.append("doku silindi")
        duz = ImageOps.autocontrast(sayfa, cutoff=1)
        cizgisiz = cizgi_sil(duz)
        keskin = duz.filter(ImageFilter.UnsharpMask(radius=2, percent=150, threshold=3))
        en_dil = -1
        # sıra: düz (keskinleştirme küçük yazıyı bozabiliyor: 08.11.2026 gerçek sayfada sık sözcük 24 → 4), çizgisiz,
        # keskin. İlk okuma yön şüpheliyse (sayfanın çoğu ters okunmuş) sıradaki deneme sayfanın ters çevrilmişidir:
        # şerit yanıltabiliyor (aynı sayfa: şerit düz 4 / ters 2, tam okuma düz şüpheli / ters 19 farklı sözcük)
        # kâğıt oranı orta düzeyde (0,3-0,8) olan sayfada önce beyaza boyanmışı okunur (dokulu sayfada hızlı ve temiz),
        # tutmazsa boyanmamışı (sıkıştırılmış renkli taramada boyama yazıyı da silebiliyor)
        sira_ = (([ImageOps.autocontrast(beyaz, cutoff=1), duz] if beyaz is not None else [duz])
                 + ([cizgisiz] if cizgisiz is not None else []) + [keskin])
        for sira in range(3):
            if sira >= len(sira_):
                break
            g = sira_[sira]
            ters_deneme = ("tam okumada ters" in adim and g is sira_[2 if beyaz is not None else 1]
                           and not sure_doldu(1.5))     # yön düzeltmesine ek süre
            if sira and ((sira == 2 and en_dil < 2 and not ters_deneme) or butce[0] < g.width * g.height
                         or (sure_doldu() and not ters_deneme)):
                kesildi = sure_doldu()              # eksik okuma sessiz geçmez: güvenilir sayılsa da bildirilir
                break                               # iki okumada da dil tutmadı ya da okuma bütçesi bitti
            metin = _ocr_goruntu(g)
            deneme += 1
            butce[0] -= g.width * g.height
            puan = _okuma_puani(metin, g)
            en_dil = max(en_dil, puan[0])
            # en az 2 sık sözcük: düzeltme silik sayfadan "Geni ede bü" gibi kırıntı çıkarıp oranla "güvenilir"
            # geçirebiliyordu (08.11.2026, örnek 09); yön şüpheli okuma da seçilmez
            if puan[0] >= 2 and puan > s_puan and _guvenilir(metin, g):
                sonuc, s_puan, s_g = metin, puan, g
            elif sonuc is None and _yuksek_guven(metin, g):
                sonuc, s_puan, s_g = metin, (max(puan[0], 0), puan[1]), g
                adim.append("yüksek güven")
            if s_puan[0] >= OCR_YETERLI_DIL:
                break
            if sira == 0 and puan[0] < 0 and not en_iyi[1]:
                # dokulu sayfada şüphenin sebebi kırıntı olabilir: önce beyaza boyanmışı, sonra tersi okunur
                sira_.insert(2 if beyaz is not None else 1, duz.rotate(180))
                adim.append("tam okumada ters")
        if sonuc is None and en_iyi != (0, False) and belge and butce[0] > 0 and not sure_doldu():
            g = ImageOps.autocontrast(_yazi_bolgesi(hazir, olcum), cutoff=1)     # seçilen yön tutmadı: düz yön son kez
            metin = _ocr_goruntu(g)
            deneme += 1
            if (_okuma_puani(metin, g)[0] >= 2 and _guvenilir(metin, g)) or _yuksek_guven(metin, g):
                sonuc, s_g = metin, g
        egiksiz = getattr(hazir, "egiksiz", None)
        if sonuc is None and egiksiz is not None and belge and not sure_doldu():
            # eğiklik ölçüsü çizim ve tablo çizgilerine kanıp sayfayı döndürebiliyor (12.11.2026: gerçek kapak/çizim
            # sayfası 9 derece çevrildi, düz hâli güven 95 ile okunuyordu): düzeltmesiz görüntü son kez okunur
            g = ImageOps.autocontrast(egiksiz, cutoff=1)
            metin = _ocr_goruntu(g)
            deneme += 1
            if (_okuma_puani(metin, g)[0] >= 2 and _guvenilir(metin, g)) or _yuksek_guven(metin, g):
                sonuc, s_g = metin, g
                adim.append("eğiklik düzeltmesiz")
        if sonuc is None and belge and not sure_doldu(1.5):
            # TABLO GEÇİŞİ (taranmış puantaj listesi): silik ya da gölgeli tek sayfa tabloda otomatik
            # sayfa bölümleme (psm 3) hücreleri parçalıyordu. Yerel eşikleme + çizgi silme ile tek blok (psm 6) ve
            # sütunlu satır (psm 4) okuması denenir. Güven ölçüsü aynıdır: tutmazsa sayfa okunamadı kalır (fail-closed).
            for g, psm in _tablo_secenekleri(duz):
                if sure_doldu(1.5):
                    break
                metin = _tess_ocr(g, dpi=96, psm=psm)
                deneme += 1
                if (_okuma_puani(metin, g)[0] >= 2 and _guvenilir(metin, g)) or _yuksek_guven(metin, g):
                    sonuc, s_g = metin, g
                    adim.append(f"tablo geçişi psm {psm}")
                    break
        if sonuc is not None and belge and _cv() is not None:
            sonuc, eklenen, okuma, kapsam = _eksik_satir_tamamla(sonuc, s_g, lambda: sure_doldu(1.5))
            deneme += okuma
            if eklenen:
                adim.append(f"eksik satır tamamlandı ({eklenen})")
    return {"metin": sonuc, "kapsam": round(kapsam, 2), "yazi": belge or sonuc is not None, "belge": belge, "deneme": deneme, "adim": adim, "kesildi": kesildi,
            "satir": satir, "alan": round(alan, 3), "kagit": round(kagit, 2), "sure": round(time.perf_counter() - t0, 1)}


def _ocr_satirlari(m) -> list:
    """OcrMetni sözcüklerini okuma sırasıyla satırlara toplar: [[(x0, y0, x1, y1, sözcük, güven), …], …]."""
    satirlar = {}
    for (x0, y0, x1, y1, w, b, s), g in zip(m.sozcukler, m.sozcuk_guven):
        satirlar.setdefault((b, s), []).append((x0, y0, x1, y1, w, g))
    return list(satirlar.values())


def _ortulmeyen(satir, kutular) -> int:
    """Satırın, öteki geçişte hiçbir sözcük kutusunun örtmediği harf sayısı. Güveni 60'ın altındaki ve tek harflik
    sözcük (mühür, imza, çizgi kırıntısı) sayılmaz."""
    n = 0
    for x0, y0, x1, y1, w, g in satir:
        if g < 60 or sum(c.isalnum() for c in w) < 2:
            continue
        cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
        if not any(a - 3 <= cx <= c + 3 and b - 3 <= cy <= d + 3 for a, b, c, d in kutular):
            n += len(w)
    return n


def _satir_birlestir(s1, s2) -> tuple:
    """Aynı görüntünün iki OCR okumasının satırlarını konuma göre birleştirir; (satırlar, öteki okumadan eklenen satır sayısı).
    Esas okuma, ötekinin gördüğü yazıyı daha az atlayandır. Ötekinde olup esasta hiç okunmamış yazı taşıyan satır
    bütünüyle (etiketi değerinden kopmasın, maskeleme bağlamı bozulmasın) sayfadaki yerine eklenir. Aynı yazıyı esasta
    parça hâlinde taşıyan satır, eklenen satırda aynen varsa düşer; farklı okunmuşsa ikisi de kalır."""
    k1, k2 = ([w[:4] for s in x for w in s] for x in (s1, s2))
    e1 = [_ortulmeyen(s, k1) for s in s2]            # birinci okumanın atladığı
    e2 = [_ortulmeyen(s, k2) for s in s1]            # ikinci okumanın atladığı
    esas, ek = (s1, [s for s, n in zip(s2, e1) if n >= 3]) if sum(e1) <= sum(e2) \
        else (s2, [s for s, n in zip(s1, e2) if n >= 3])

    def orta(s):
        return sum((w[1] + w[3]) / 2 for w in s) / len(s)

    cikti = [(s, orta(s)) for s in esas]
    for s in ek:
        y, boy = orta(s), max(w[3] - w[1] for w in s)
        sozcuk = {w[4] for w in s}
        ayni = [i for i, (e, ey) in enumerate(cikti) if abs(ey - y) <= boy * 0.6 and {w[4] for w in e} <= sozcuk]
        if ayni:
            yer = ayni[0]
            cikti = [c for i, c in enumerate(cikti) if i not in ayni]
        else:
            yer = max((i + 1 for i, (_, ey) in enumerate(cikti) if ey <= y), default=0, key=lambda i: cikti[i - 1][1])
        cikti.insert(yer, (s, y))
    return [s for s, _ in cikti], len(ek)


def _satir_metni(satirlar) -> str:
    return "".join(" ".join(w[4] for w in s) + "\n" for s in satirlar)


def gecis_birlestir(m1, m2) -> tuple:
    """İki OCR okumasını (OcrMetni) birleştirir: (metin, öteki okumadan eklenen satır sayısı)."""
    satirlar, n = _satir_birlestir(_ocr_satirlari(m1), _ocr_satirlari(m2))
    return _satir_metni(satirlar), n


def _eksik_satir_tamamla(metin, g, sure_doldu) -> tuple:
    """Güvenilir okunmuş ama yazı bölgesinin bir bölümü sözcük kutusu taşımayan sayfayı tek blok (psm 6) ve sütunlu satır
    (psm 4) kipleriyle yeniden okur, atlanan satırları yerine ekler. Çizgili formda ve sık yazılı sayfada otomatik bölümleme
    satır atlayabiliyor; okunan satırlar düzgün olduğu için güven ölçüsü bunu göstermiyordu (21.12.2026).
    Dönüş: (metin, eklenen satır, okuma sayısı, yazı bölgesinin okunan payı)."""
    kapsam, eklenen, okuma = _kapsama(metin, g), 0, 0
    for psm in (6, 4):
        if kapsam >= YG_KAPSAMA or sure_doldu():
            break
        okuma += 1
        try:
            m = _tess_ocr(g, dpi=96, psm=psm)
        except OcrHatasi:                # eldeki güvenilir okuma atılmaz; kapsama düşük kaldığı için sayfa uyarıyla bildirilir
            continue
        if not K.ocr_guvenilir(m) or K.ocr_yon_supheli(m):
            continue
        once = _ocr_satirlari(metin)
        satirlar, _ = _satir_birlestir(once, _ocr_satirlari(m))
        yeni = OcrMetni(_satir_metni(satirlar))
        yeni.sozcukler = [(*w[:5], 0, i) for i, s in enumerate(satirlar) for w in s]
        yeni.sozcuk_guven = [w[5] for s in satirlar for w in s]
        yeni.guven, yeni.dusuk = min(metin.guven, m.guven), max(metin.dusuk, m.dusuk)
        yeni_kapsam = _kapsama(yeni, g)
        if yeni_kapsam > kapsam:             # esas ikinci okuma olabilir: "eklenen" sayısına değil kapsamaya bakılır
            metin, eklenen, kapsam = yeni, eklenen + max(1, len(satirlar) - len(once)), yeni_kapsam
    return metin, eklenen, okuma, kapsam


def _tablo_secenekleri(img):
    """Tablo geçişi görüntüleri: yerel (uyarlamalı) eşiklenmiş ve tablo çizgileri silinmiş sayfa, psm 6 ve psm 4 ile.
    OpenCV yoksa geçiş yapılmaz."""
    np, cv2 = _np(), _cv()
    if cv2 is None:
        return []
    a = np.asarray(img.convert("L"), dtype=np.uint8)
    blok = max(15, (min(a.shape) // 40) | 1)          # tek sayı; harf boyunu aşan pencere
    esik = cv2.adaptiveThreshold(cv2.medianBlur(a, 3), 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, blok, 15)
    g = Image.fromarray(esik)
    g = cizgi_sil(g) or g
    return [(g, 6), (g, 4)]


def _beyazla(img):
    """Yazı satırı bulunmayan bölgeyi (harf boyu kadar kenar payıyla) beyaza boyar; satır yoksa görüntü olduğu gibi."""
    np, cv2 = _np(), _cv()
    o = yazi_olcumu(img)
    m = o.get("maske")
    if cv2 is None or m is None or not m.any():
        return img
    pay = max(3, int(2 * o.get("harf", 10) * o["olcek"]))
    m = cv2.dilate(m.astype(np.uint8), np.ones((pay, pay), np.uint8))
    m = cv2.resize(m, img.size, interpolation=cv2.INTER_NEAREST).astype(bool)
    a = np.array(img)
    a[~m] = 255
    return Image.fromarray(a)


def _yazi_ici(g, metin):
    """OCR sözcüklerinden yazı satırı maskesine düşenler (satır düzeninde) ve okunan karakterlerdeki payı. Fotoğraftaki doku
    (çimen, taş, logo, resim) OCR'a kırıntı ürettirip bütün sayfanın oranını ve yön ölçüsünü bozuyordu (08.11.2026: dil 24,
    oran 0,51). Sözcük konumu yoksa (None, 0)."""
    np, cv2 = _np(), _cv()
    sozcukler = getattr(metin, "sozcukler", None)
    if not sozcukler or cv2 is None:
        return None, 0.0
    o = yazi_olcumu(g)
    m = o.get("maske")
    if m is None or not m.any():
        return None, 0.0
    pay = max(1, int(o.get("harf", 10) * o["olcek"]))
    m = cv2.dilate(m.astype(np.uint8), np.ones((pay, pay), np.uint8)).astype(bool)
    k = o["olcek"]
    satirlar, ic_kr = {}, 0
    for x0, y0, x1, y1, w, b, s in sozcukler:
        cy, cx = int((y0 + y1) / 2 * k), int((x0 + x1) / 2 * k)
        if 0 <= cy < m.shape[0] and 0 <= cx < m.shape[1] and m[cy, cx]:
            satirlar.setdefault((b, s), []).append(w)
            ic_kr += len(w)
    toplam = sum(len(w[4]) for w in sozcukler) or 1
    return "\n".join(" ".join(v) for v in satirlar.values()), ic_kr / toplam


YAZI_ICI_PAY = 0.35       # yazı satırındaki sözcükler okunan karakterlerin en az bu kadarı olmalı (gerisi doku kırıntısı)


def _olculecek(metin, g):
    """Güvenilirlik ve yön ölçüsünün alınacağı metin: yazı satırındaki sözcükler yeterli paydaysa onlar, yoksa tamamı."""
    if g is None:
        return metin
    ic, pay = _yazi_ici(g, metin)
    if ic is None or pay < YAZI_ICI_PAY:
        return metin
    ic = OcrMetni(ic)
    ic.guven = getattr(metin, "guven", 0.0)     # bütün okumanın güveni (doku kırıntısıyla düşer; ihtiyatlı)
    ic.dusuk = getattr(metin, "dusuk", 1.0)
    return ic


def _kapsama(metin, g) -> float:
    """Görüntüde bulunan yazı satırı bölgesinin (bağlı bileşen maskesi) OCR sözcük kutularıyla örtüşen payı. Tesseract el
    yazısı ya da silik bir satırı hiç okumayabilir; o zaman güven düşmez ama kapsama düşer. Maske yoksa 0."""
    np = _np()
    o = yazi_olcumu(g)
    m = o.get("maske")
    sozcukler = getattr(metin, "sozcukler", None)
    if m is None or not m.any() or not sozcukler:
        return 0.0
    k = o["olcek"]
    pay = max(1, int(o.get("harf", 10) * k))
    kutu = np.zeros(m.shape, dtype=bool)
    for x0, y0, x1, y1, *_ in sozcukler:
        kutu[max(0, int(y0 * k) - pay):int(y1 * k) + pay + 1, max(0, int(x0 * k) - pay):int(x1 * k) + pay + 1] = True
    return float((m & kutu).sum() / m.sum())


YG_GUVEN = 85      # yüksek güven yolu: Tesseract güveni (okunan 45 gerçek sayfada ortanca 92, okunamayanların doğru
YG_DUSUK = 0.10    # okunmuş sayı tablosunda 87-95); güveni 60'ın altındaki karakter payı en çok bu kadar
YG_KAPSAMA = 0.85  # yazı satırı bölgesinin okunan sözcüklerle örtüşen payı (okunmamış satır kalmamalı)


def _yuksek_guven(metin, g) -> bool:
    """Sık sözcük tutmayan ama açıkça iyi okunmuş sayfa: sayı tablosu, kısa kapak, başlık (12.11.2026, okunamayan
    47 sayfanın ölçümü: 4 sayfa güven 87-95 ve kapsama %87-100 ile okunmuş ama 2 sık sözcük şartına
    takılmıştı). Tesseract el yazısını ya da silik satırı hiç okumayabilir ve güveni düşmez; kapsama bunu yakalar
    (güveni 92-96 olan 2 sayfada kapsama %29-37 kaldı, sayfada okunmamış yazı vardı; bunlar yine reddedilir)."""
    if not metin or len(metin.strip()) < 15 or K.ocr_yon_supheli(metin):
        return False
    soz = re.findall(r"\S+", metin)
    top = sum(len(x) for x in soz) or 1
    iyi = sum(len(x) for x in soz if len(re.sub(r"[^0-9A-Za-zÇĞİÖŞÜçğıöşü]", "", x)) >= 3) / top
    harfli = len(re.findall(r"[A-Za-zÇĞİÖŞÜçğıöşü]{3,}", metin))
    return (getattr(metin, "guven", 0.0) >= YG_GUVEN and getattr(metin, "dusuk", 1.0) <= YG_DUSUK and iyi >= 0.8
            and (harfli < 3 or K.ocr_sozluk_orani(metin) >= 0.6) and _kapsama(metin, g) >= YG_KAPSAMA)


def _guvenilir(metin, g=None) -> bool:
    """Sayfa okuması güvenilir mi? Bütün metin ya da yazı satırındaki sözcükler: oran, en az 2 sık sözcük, yön şüphesiz."""
    for m in ([metin] if g is None else [metin, _olculecek(metin, g)]):
        if K.ocr_guvenilir(m) and _dil_tekil(m) >= 2 and not K.ocr_yon_supheli(m):
            return True
    return False


def _yazi_bolgesi(img, olcum):
    """Yazı satırlarını kapsayan dikdörtgen (4 harf boyu kenar payıyla); bölge görüntünün %70'inden büyükse ya da satır
    yoksa görüntünün tamamı."""
    np = _np()
    m = olcum.get("maske")
    if m is None or not m.any():
        return img
    k = olcum["olcek"]
    ys, xs = np.nonzero(m)
    pay = 4 * olcum.get("harf", 10)
    x0, x1 = max(0, xs.min() / k - pay), min(img.width, xs.max() / k + pay)
    y0, y1 = max(0, ys.min() / k - pay), min(img.height, ys.max() / k + pay)
    if (x1 - x0) * (y1 - y0) >= 0.7 * img.width * img.height:
        return img
    return img.crop((int(x0), int(y0), int(x1), int(y1)))


def kagit_orani(img) -> float:
    """Görüntünün kâğıda benzeyen (açık ve renksiz) piksel oranı; küçük kopyada ölçülür."""
    np = _np()
    k = img.convert("RGB")
    k = k.resize((max(1, k.width * 200 // max(k.size)), max(1, k.height * 200 // max(k.size))), Image.BILINEAR)
    a = np.asarray(k.convert("HSV"), dtype=np.int16)
    return float(((a[..., 2] >= 170) & (a[..., 1] <= 45)).mean())


def _pix_goruntu(pix):
    """Sayfa görüntüsü artık doğrudan PIL görüntüsüdür (eski adı korunur)."""
    return pix


def ocr_iyilestir(pix) -> str | None:
    """Pixmap için güvenilir OCR metni (goruntu_oku); güvenilir okunamazsa None (sayfa okunamadı sayılır)."""
    return goruntu_oku(_pix_goruntu(pix))["metin"]


GORSEL_SINIRI = 40        # bir belgede okunan gömülü görsel sayısı (süre sınırı); fazlası "okunmadı" diye bildirilir
GRAFIK_SATIR = 2000       # bir grafikten tabloya alınan en çok veri noktası
_GORSEL_UZANTI = (".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".gif", ".webp", ".emf", ".wmf", ".svg")
_ORTAM_UZANTI = (".mp3", ".mp4", ".m4a", ".m4v", ".wav", ".wma", ".wmv", ".avi", ".mov", ".mpg", ".mpeg", ".mkv")


def _gorsel_ac(veri: bytes):
    """Gömülü görselin beyaz zemine oturtulmuş RGB görüntüsü; açılamayan biçimde None."""
    try:
        img = gorsel_ac(io.BytesIO(veri), gomulu=True)
        if img.format in ("WMF", "EMF"):
            img.load(dpi=200)                # vektör çizimi yalnız Windows çizer; çizilemezse biçim okunamadı sayılır
        if img.mode in ("RGBA", "LA", "PA") or (img.mode == "P" and "transparency" in img.info):
            img = img.convert("RGBA")
            zemin = Image.new("RGB", img.size, "white")
            zemin.paste(img, mask=img.getchannel("A"))
            return zemin
        return img.convert("RGB")
    except Exception:
        return None


def _gorsel_karari(veri: bytes, ad: str) -> tuple:
    """Gömülü tek görselin kararı: ("okundu", metin, okuma ölçüleri) | ("okunamadi", "") | ("yazisiz", "") |
    ("kucuk", "") | ("simge", "") | ("cizim", "") | ("bicim", "") | ("ortam", ""). Okuma, taranmış sayfayla aynı hattan geçer (yön, eğiklik, güvenilirlik ölçüsü):
    güvenilir okunamayan görselin kırıntısı çıktıya girmez. Kâğıt görünümlü (açık zeminli) ama okunamayan büyük görsel
    "okunamadı"dır: bulanık yazı, el yazısı ya da taranmış ek olabilir. Simge boyutundaki görsel okunmaz."""
    kucuk_ad = ad.lower()
    if kucuk_ad.endswith(_ORTAM_UZANTI):
        return "ortam", ""
    if kucuk_ad.endswith(".svg"):
        m = html.unescape(" ".join(re.findall(r"<(?:text|tspan|title|desc)\b[^>]*>([^<]+)",
                                              veri.decode("utf-8", errors="replace")))).strip()
        return ("okundu", m) if m else ("cizim", "")
    img = _gorsel_ac(veri)
    if img is None:
        return "bicim", ""
    w, h = img.size
    if max(w, h) < 120 or w * h < 20_000:
        return "kucuk" if max(w, h) >= 64 else "simge", ""
    if max(w, h) > EN_BUYUK_KENAR:
        img.thumbnail((EN_BUYUK_KENAR, EN_BUYUK_KENAR))
    o = _taranmis_sayfa_oku(img)
    if o["metin"] is not None and o["metin"].strip():
        return "okundu", o["metin"], {"kapsam": o.get("kapsam", 1.0), "kesildi": o.get("kesildi", False)}
    if o["yazi"] and min(w, h) >= 300 and w * h >= 250_000 and not _bos_sayfa(img):
        return "okunamadi", ""
    return "yazisiz", ""


def gomulu_gorseller(z, onek: str) -> dict:
    """Belgeye gömülü görseller (word/media, ppt/media, xl/media) yerel OCR ile okunur; görselin kendisi çıktıya hiç
    girmez. Dönüş: {"metinler": [okunan metin], "eksik": [bildirim], "bilgi": [bildirim], "say": Counter}.
    12.11.2026: eski hat yalnız Word'de çalışıyor ve güvenilirlik ölçmüyordu; okuyamadığı görseli de yazısız fotoğrafı
    da "metin okunamadı" diye geçiyor, belge "tamam" çıkıyordu. Sunum ve Excel'deki görsel hiç okunmuyordu."""
    # görsel klasörü paketin kökünde de olabilir (media/…); klasör dışında duran görsel uzantısından tanınır
    adlar = sorted((n for n in z.namelist() if not n.endswith("/") and not n.startswith("docProps/")
                    and "/embeddings/" not in n and ("/media/" in "/" + n or n.lower().endswith(_GORSEL_UZANTI))),
                   key=lambda n: [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", n)])
    gorulen, isler, fazla = set(), [], 0
    for n in adlar:
        veri = z.read(n)
        oz = hashlib.sha256(veri).digest()
        if oz in gorulen:                    # aynı logo her sayfada: bir kez okunur
            continue
        gorulen.add(oz)
        if len(isler) >= GORSEL_SINIRI:
            fazla += 1
            continue
        isler.append((n, veri))
    is_sayisi = ocr_is_sayisi()
    if is_sayisi > 1 and len(isler) > 1:
        from concurrent.futures import ThreadPoolExecutor
        with ThreadPoolExecutor(max_workers=min(is_sayisi, len(isler))) as h:
            kararlar = list(h.map(lambda x: _gorsel_karari(x[1], x[0]), isler))
    else:
        kararlar = [_gorsel_karari(v, n) for n, v in isler]
    say = Counter(k for k, *_ in kararlar)
    eksik, bilgi = [], []
    if say["okunamadi"]:
        eksik.append(f"belgeye gömülü {say['okunamadi']} görseldeki yazı güvenilir okunamadı (bulanık yazı, el yazısı, "
                     "çizim ya da taranmış ek olabilir); görsel ve yazısı temiz kopyaya alınmadı. Gerekiyorsa görseli "
                     "ayrıca tarayın.")
    if say["bicim"] or fazla:
        eksik.append(f"belgeye gömülü {say['bicim'] + fazla} görsel okunamadı (desteklenmeyen biçim ya da {GORSEL_SINIRI} "
                     "görsel sınırı); temiz kopyaya alınmadı.")
    yarim = sum(1 for k, _, *o in kararlar if k == "okundu" and o
                and (o[0]["kesildi"] or o[0]["kapsam"] < YG_KAPSAMA))
    if yarim:
        bilgi.append(f"belgeye gömülü {yarim} görseldeki yazının bir bölümü okunamadı; temiz kopyayı asıl belgeyle "
                     "karşılaştırın.")
    if say["kucuk"]:
        bilgi.append(f"belgedeki {say['kucuk']} küçük görsel okunmadı; içinde yazı varsa temiz kopyada yer almaz.")
    if say["cizim"] > len(kararlar) - say["cizim"]:       # Word her SVG'nin yanına PNG kopyasını koyar; o okunur
        bilgi.append("belgede yazı öğesi taşımayan SVG çizim var; yazı çizgiye çevrilmişse okunmamıştır.")
    ikinci = sum(1 for k, m, *_ in kararlar if k == "okundu" and isinstance(m, ikinci_ocr.OkumaSonucu))
    if ikinci:
        bilgi.append(f"belgeye gömülü {ikinci} görsel ikinci yazı tanıma motoruyla okundu; bu motor harfleri daha sık "
                     "yanlış okur ve yanlış okunan ad maskelenmeyebilir. Temiz kopyayı asıl belgeyle karşılaştırın.")
    if say["yazisiz"]:
        bilgi.append(f"belgedeki {say['yazisiz']} görselde okunabilir yazı bulunmadı (fotoğraf, logo ya da çizim); görseller "
                     "temiz kopyaya alınmaz. Fotoğraftaki yüz, plaka ya da kişi yalnız asıl belgede kalır.")
    if say["ortam"]:
        bilgi.append(f"belgedeki {say['ortam']} ses ya da video dosyası temiz kopyaya alınmaz.")
    return {"metinler": [m for k, m, *_ in kararlar if k == "okundu"], "eksik": eksik, "bilgi": bilgi, "say": say}


# ------------------------------------------------------------------ 3) okuma (her tür için: sınıflandırma metni + üretim verisi)
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
MC_FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"
ATLA = {W + "del", W + "moveFrom", MC_FALLBACK}   # izlenen değişiklikte silinen metin ve yedek kopya üretime alınmaz
A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
C_NS = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
D_NS = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}"
M_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
MC_NS = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
# İçeriği olduğu gibi taşıyan sarmalayıcılar blok, satır ve hücre düzeyinde açılır (içerik denetimi, özel XML, akıllı
# etiket, izlenen ekleme, uyumluluk seçimi). 12.11.2026: içerik denetimiyle (w:sdt) sarılmış tablo satırı ve hücresi
# sessizce düşüyor, sarılı ilk hücre yüzünden sütunlar başlığın altından kayıyordu; w:customXml içi hiç okunmuyordu.
_SARMAL = frozenset({W + "sdt", W + "sdtContent", W + "customXml", W + "smartTag", W + "ins", W + "moveTo",
                     W + "footnote", W + "endnote", MC_NS + "AlternateContent", MC_NS + "Choice"})


def _acik(kap):
    """kap'ın çocukları; sarmalayıcılar açılarak, silinen metin ve yedek kopya atlanarak."""
    for c in kap:
        if c.tag in _SARMAL:
            yield from _acik(c)
        elif c.tag not in ATLA:
            yield c


def _ust(el, dur):
    a = el.getparent()
    while a is not None and a is not dur:
        yield a
        a = a.getparent()


_GIZLI_OZ = (W + "vanish", W + "specVanish", W + "webHidden")


def _gizli_mi(el) -> bool:
    """Öğenin bağlı olduğu run gizli biçimli mi (w:vanish). Gizli harf görünür metnin arasına girip numarayı böler:
    "626018" + gizli "Q" + "15964" Word'de 11 haneli TC olarak okunur, örüntüden kaçar (22.11.2026 bağımsız denetim)."""
    r = next((a for a in el.iterancestors() if a.tag in (W + "r", W + "p")), None)
    if r is None or r.tag == W + "p":
        return False
    rpr = r.find(W + "rPr")
    if rpr is None:
        return False
    for oz in _GIZLI_OZ:
        g = rpr.find(oz)
        if g is not None and (g.get(W + "val") or "true").lower() not in ("0", "false", "off"):
            return True
    return False


def _p_metni(p, gorulen=None):
    """Paragrafın metni; denklem metni (m:t) dâhil. gorulen: okunan metin öğeleri (tamlık denetimi için).
    Gizli biçimli metin temiz kopyaya yazılmaz (görünmez; sınıflandırma ham XML'den yine de görür)."""
    out = []
    for el in p.iter(W + "t", M_NS + "t", *_P_AYRAC):
        if any(a.tag in ATLA or a.tag in (W + "p", W + "txbxContent") for a in _ust(el, p)):
            continue
        if el.tag in _P_AYRAC:
            out.append(_P_AYRAC[el.tag])
            continue
        if gorulen is not None:
            gorulen.add(el)
        if el.tag == W + "t" and _gizli_mi(el):
            continue
        out.append(el.text or "")
    return "".join(out)


# Metin taşımayan ama iki parçayı AYIRAN öğeler: okunmazsa alt alta iki numara bitişir, örüntüden kaçar
# (w:cr, w:ptab, dipnot imi 12.11.2026 bağımsız denetimde sızdı)
_P_AYRAC = {W + "tab": "\t", W + "ptab": "\t", W + "br": "\n", W + "cr": "\n", W + "noBreakHyphen": "-",
            W + "footnoteReference": " ", W + "endnoteReference": " ", W + "sym": " "}


def _bloklar(kap, gorulen=None):
    """Sırayla ("p", metin) | ("tablo", satırlar) | ("kutu", metin). Yorum, alan kodu, köprü adresi alınmaz."""
    onek = ""
    for c in _acik(kap):
        if onek and c.tag != W + "p":
            yield "p", onek
            onek = ""
        if c.tag == W + "p":
            onek += _p_metni(c, gorulen)
            # paragraf işareti silinmişse (izlenen değişiklik) Word iki paragrafı bitişik gösterir: ayrı okunursa numara
            # ikiye bölünüp örüntüden kaçar (22.12.2026)
            if c.find(f"{W}pPr/{W}rPr/{W}del") is None:
                yield "p", onek
                onek = ""
            for tx in c.iter(W + "txbxContent"):
                if not any(a.tag in (W + "txbxContent", MC_FALLBACK) for a in _ust(tx, c)):
                    for tur, m in _bloklar(tx, gorulen):
                        yield "kutu", m if tur != "tablo" else "\n".join("\t".join(s) for s in m)
        elif c.tag == W + "tbl":
            yield "tablo", [[_hucre(tc, gorulen) for tc in _acik(tr) if tc.tag == W + "tc"]
                            for tr in _acik(c) if tr.tag == W + "tr"]
        elif c.tag in (M_NS + "oMathPara", M_NS + "oMath"):      # paragraf dışına yazılmış denklem
            parca = [el for el in c.iter(M_NS + "t")]
            if gorulen is not None:
                gorulen.update(parca)
            yield "p", "".join(el.text or "" for el in parca)
    if onek:
        yield "p", onek


def _hucre(tc, gorulen=None):
    return "\n".join(m if t != "tablo" else "\n".join("\t".join(s) for s in m) for t, m in _bloklar(tc, gorulen))


def _a_metni(p) -> str:
    """DrawingML paragrafı; paragraf içi satır sonu (a:br) satır sonudur."""
    return "".join("\n" if t.tag == A_NS + "br" else (t.text or "") for t in p.iter(A_NS + "t", A_NS + "br"))


def _sema_ogeleri(xml: bytes) -> list:
    """Şema (SmartArt, diagrams/data*.xml): her kutu tablonun bir satırı, kutudaki her paragraf bir hücresi olur.
    Teşkilat şemasında kutu "Ad Soyad / Unvan" taşır ve cümle bağlamı yoktur; ad, tablodaki gibi sütunun içeriğinden
    tanınır. Şemanın görüntüsü üretilmez."""
    from lxml import etree
    kutular = []
    for pt in _guvenli_xml(xml).iter(D_NS + "pt"):
        satir = [x for x in (_a_metni(p).strip() for p in pt.iter(A_NS + "p")) if x]
        if satir:
            kutular.append(satir)
    return [("tablo", kutular)] if kutular else []


def _grafik_ogeleri(xml: bytes, tablo=True) -> list:
    """Grafik (charts/chart*.xml): başlıklar paragraf, seriler tablo ([Kategori, seri adları…]) olur; grafiğin görüntüsü
    üretilmez. Kategori adı çoğu kez kişi ya da birimdir, tablo kuralıyla maskelenir. tablo=False (Excel): seri verisi
    sayfadaki hücrelerin kopyasıdır ve sayfada başlığına göre maskelenmiştir; yalnız başlıklar alınır."""
    from lxml import etree
    kok = _guvenli_xml(xml)
    ogeler, alinan = [], set()
    for t in kok.iter(C_NS + "title"):
        alinan.update(t.iter(A_NS + "t"))
        m = "\n".join(x for x in (_a_metni(p) for p in t.iter(A_NS + "p")) if x.strip())
        if m:
            ogeler.append(("p", m))
    if not tablo:
        return ogeler

    def noktalar(el) -> dict:
        d = {}
        for pt in (el.iter(C_NS + "pt") if el is not None else ()):
            try:
                i = int(pt.get("idx", len(d)))
            except ValueError:
                continue
            v = (pt.findtext(C_NS + "v") or "").strip()
            d[i] = f"{d[i]} / {v}" if d.get(i) and v else d.get(i) or v          # çok düzeyli kategori
        return d

    seriler = []
    for ser in kok.iter(C_NS + "ser"):
        tx = ser.find(C_NS + "tx")
        kat = next((x for x in (ser.find(C_NS + e) for e in ("cat", "xVal")) if x is not None), None)
        deg = next((x for x in (ser.find(C_NS + e) for e in ("val", "yVal")) if x is not None), None)
        for el in (tx, kat, deg):
            if el is not None:
                alinan.update(el.iter(C_NS + "v"))
        ad = " ".join((v.text or "").strip() for v in tx.iter(C_NS + "v")) if tx is not None else ""
        seriler.append((ad, noktalar(kat), noktalar(deg)))
    if seriler:
        sira = sorted({i for _, k, d in seriler for i in (*k, *d)})[:GRAFIK_SATIR]
        satirlar = [["Kategori"] + [ad or f"Seri {i}" for i, (ad, _, _) in enumerate(seriler, 1)]]
        for i in sira:
            satirlar.append([next((k[i] for _, k, _ in seriler if k.get(i)), "")] + [d.get(i, "") for _, _, d in seriler])
        ogeler.append(("tablo", satirlar))
    # güvence: tabloya girmeyen yazı ve değer (veri etiketi, metin kutusu) sessizce düşmesin
    kalan = [m for el in kok.iter(A_NS + "t", C_NS + "v") if el not in alinan and (m := (el.text or "").strip())]
    if kalan:
        ogeler.append(("tablo", [[m] for m in kalan[:GRAFIK_SATIR]]))
    return ogeler


def _cizim_ogeleri(xml: bytes) -> list:
    """Çizim katmanındaki metin kutusu ve şekil yazıları (Excel sayfasına ya da grafiğe yerleştirilmiş)."""
    from lxml import etree
    out = []
    for govde in _guvenli_xml(xml).iter("{*}txBody"):
        m = "\n".join(x for x in (_a_metni(p) for p in govde.iter(A_NS + "p")) if x.strip())
        if m:
            out.append(("kutu", m))
    return out


def _ek_ogeler(z, onek: str, grafik_tablosu=True) -> tuple:
    """Belge gövdesinin dışında duran içerik: şema (SmartArt), grafik, çizim katmanı, gömülü dosya.
    Dönüş: (öğeler, eksik bildirimleri, sınıflandırmaya girecek ek metin). 12.11.2026: bu parçalar okunmuyor, içerikleri
    hiçbir bildirim olmadan düşüyordu. Gömülü dosya açılmaz (içinde başka bir belge vardır); varlığı bildirilir, Office
    biçimindeyse metni sınıflandırmaya katılır (gömülü tabloda gizlilik damgası ya da özel nitelikli veri kaçmasın)."""
    adlar = z.namelist()

    def sirali(desen):
        return sorted((n for n in adlar if re.fullmatch(desen, n)),
                      key=lambda n: [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", n)])

    ogeler, eksik, ek_metin, grafik_verisi = [], [], [], set()
    for desen, oku, ne in ((rf"{onek}/diagrams/data\d*\.xml", _sema_ogeleri, "şemanın (SmartArt)"),
                           (rf"{onek}/charts/chart\d*\.xml", lambda x: _grafik_ogeleri(x, grafik_tablosu), "grafiğin"),
                           (rf"{onek}/drawings/drawing\d*\.xml", _cizim_ogeleri, "çizim katmanının")):
        for n in sirali(desen):
            try:
                ogeler += oku(z.read(n))
            except Exception:
                eksik.append(f"bir {ne} metni okunamadı; temiz kopyaya alınmadı.")
            iliski = n.rsplit("/", 1)[0] + "/_rels/" + n.rsplit("/", 1)[1] + ".rels"
            if "/charts/" in n and iliski in adlar:          # grafiğin veri kaynağı: içeriği grafikten okundu
                grafik_verisi |= {t.rsplit("/", 1)[-1] for t in
                                  re.findall(r'Target="([^"]+)"', z.read(iliski).decode("utf-8", errors="replace"))}
    gomulu = [n for n in adlar if n.startswith(onek + "/embeddings/") and not n.endswith("/")
              and n.rsplit("/", 1)[-1] not in grafik_verisi]
    for n in gomulu[:20]:
        veri = z.read(n)
        if veri[:2] == b"PK":
            try:
                with zipfile.ZipFile(io.BytesIO(veri)) as ic:
                    zip_siniri(ic)
                    ek_metin += [_xml_duz(ic.read(x)) for x in ic.namelist()[:400]
                                 if x.endswith(".xml") and ic.getinfo(x).file_size <= 20_000_000]
            except Exception:
                pass
    if yeni_grafik := len(sirali(rf"{onek}/charts/chartEx\d*\.xml")):
        eksik.append(f"belgedeki {yeni_grafik} yeni tür grafiğin (şelale, ağaç haritası gibi) yazısı temiz kopyaya alınmadı.")
    if gomulu:
        eksik.append(f"belgeye gömülü {len(gomulu)} dosya (Excel tablosu ya da başka belge) açılmadı; içeriği temiz kopyaya "
                     "alınmadı. Gerekiyorsa o dosyayı ayrıca tarayın.")
    return ogeler, eksik, "\n".join(ek_metin)


def _ogeler_bos(ogeler) -> bool:
    return not any(any(h.strip() for s in m for h in s) if tur == "tablo" else m.strip() for tur, m in ogeler)


def _kok(xml: bytes):
    from lxml import etree
    kok = _guvenli_xml(xml)
    govde = kok.find(W + "body")
    return govde if govde is not None else kok


# Paragraf, satır sonu, hücre ve tablo satırı kapanışları satır sonuna çevrilir: gizlilik damgası "satırda tek başına"
# kuralıyla aranır (Gizlilik Dereceli Belgeler Yön. m.8/1); XML tek satır kalırsa ayrı paragraftaki damga görünmez.
_SATIR_SONU = re.compile(r"</(?:w:p|a:p|si|c|row|text|comment)>|<(?:w|a):br\b[^>]*/>|<w:tab\b[^>]*/>")


_METIN_OZNITELIGI = re.compile(r'''\s(?:string|descr|title|alt)="([^"]{2,300})"''')


def _xml_duz(veri: bytes) -> str:
    # karakter kodları (&#304; = İ) çözülür; yoksa kodla yazılmış damga sınıflandırmadan kaçar
    asil = veri.decode("utf-8", errors="replace")
    ham = _SATIR_SONU.sub("\n", asil)
    # Word filigranı damgayı öznitelikte tutar (v:textpath string="GİZLİ"); şekil açıklaması ve alternatif metin de
    # özniteliktir. Her biri kendi satırında sınıflandırmaya girer (12.11.2026 bağımsız denetim: filigran görülmüyordu)
    oznitelik = "\n".join(m.group(1) for m in _METIN_OZNITELIGI.finditer(asil))
    return html.unescape(re.sub(r"<[^>]+>", " ", ham) + ("\n" + oznitelik if oznitelik else ""))


def word_oku(kaynak: Path) -> dict:
    with zipfile.ZipFile(kaynak) as z:
        adlar = z.namelist()
        parcalar = [n for n in adlar if n == "word/document.xml"] + sorted(
            n for n in adlar if re.fullmatch(r"word/(header|footer)\d*\.xml|word/(foot|end)notes\.xml", n))
        bolumler, eksik, bilgi, artik, gizli = [], [], [], 0, 0
        for n in parcalar:
            kok, gorulen = _kok(z.read(n)), set()
            gizli += sum(1 for el in kok.iter(W + "t") if (el.text or "").strip() and _gizli_mi(el))
            bloklar = list(_bloklar(kok, gorulen))
            # Tamlık denetimi: belge düzeninde ulaşılamayan metin (tanınmayan sarmalayıcı) sessizce düşmez; paragrafıyla
            # birlikte bölümün sonuna eklenir (parça parça eklenirse bölünen numara örüntüden kaçar) ve bildirilir.
            gruplar = {}
            for el in kok.iter(W + "t", M_NS + "t"):
                if el not in gorulen and (el.text or "").strip() and not any(a.tag in ATLA for a in el.iterancestors()):
                    p = next((a for a in el.iterancestors() if a.tag == W + "p"), el)
                    gruplar.setdefault(p, []).append(el.text)
            bloklar += [("p", "".join(g)) for g in gruplar.values()]
            artik += len(gruplar)
            if next(kok.iter(W + "altChunk"), None) is not None:
                eksik.append("belgeye başka belgeden aktarılmış bölüm (dış içerik) okunamadı; temiz kopyaya alınmadı.")
            bolumler.append((n, bloklar))
        if artik:
            bilgi.append(f"belge düzeninde yeri belirlenemeyen {artik} metin parçası bölümün sonuna eklendi.")
        if gizli:
            bilgi.append(f"belgede gizli biçimli (görünmeyen) {gizli} metin parçası vardı; temiz kopyaya alınmadı.")
        ek, ek_eksik, ek_metin = _ek_ogeler(z, "word")
        gorsel = gomulu_gorseller(z, "word")
        # sınıflandırma her şeye bakar: yorum, silinen metin, dosya özelliği, customXml dâhil (gizli damga kaçmasın)
        tum = "\n".join(_xml_duz(z.read(n)) for n in adlar if n.endswith(".xml"))
    # Blok metinleri ayrıca, her biri kendi satırında: metin kutusuna yazılmış damga ham XML'de konum sayılarıyla
    # (wp:posOffset) aynı satıra düşüyor, "satırda tek başına" kuralı tutmuyordu (12.11.2026 bağımsız denetim)
    blok = "\n".join(m if t != "tablo" else "\n".join("\n".join(s) for s in m) for _, bl in bolumler for t, m in bl)
    return {"bolumler": bolumler, "ek": ek, "gorsel": gorsel, "eksik": eksik + ek_eksik + gorsel["eksik"],
            "bilgi": bilgi + gorsel["bilgi"], "govde_bos": not blok.strip() and _ogeler_bos(ek),
            "sinif_metni": "\n".join([tum, blok, ek_metin, *gorsel["metinler"]])}


def sunum_oku(kaynak: Path) -> dict:
    from lxml import etree
    A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    slaytlar = []
    with zipfile.ZipFile(kaynak) as z:
        adlar = sorted((n for n in z.namelist() if re.fullmatch(r"ppt/(slides/slide|notesSlides/notesSlide)\d+\.xml", n)),
                       key=lambda n: ("notes" in n, int(re.search(r"(\d+)\.xml", n).group(1))))
        for n in adlar:
            baslik = ("Not " if "notes" in n else "Slayt ") + re.search(r"(\d+)\.xml", n).group(1)
            kok = _guvenli_xml(z.read(n))

            def a_metni(p):     # paragraf içi satır sonu (a:br, Shift+Enter) satır sonudur; yoksa alt alta iki numara
                return "".join("\n" if t.tag == A + "br" else (t.text or "")      # bitişip örüntüden kaçar (12.11.2026)
                               for t in p.iter(A + "t", A + "br"))
            ogeler = [("p", a_metni(p)) for p in kok.iter(A + "p")
                      if not any(a.tag == A + "tbl" for a in p.iterancestors())]
            # tablo satır ve hücreleriyle: ad sütunu başlığa göre maskelenir (09.11.2026 kırmızı takım)
            for tbl in kok.iter(A + "tbl"):
                ogeler.append(("tablo", [["\n".join(a_metni(p) for p in tc.iter(A + "p"))
                                          for tc in tr.findall(A + "tc")] for tr in tbl.findall(A + "tr")]))
            slaytlar.append((baslik, ogeler))
        tum = "\n".join(_xml_duz(z.read(n)) for n in z.namelist() if n.endswith(".xml"))
        ek, ek_eksik, ek_metin = _ek_ogeler(z, "ppt")
        gorsel = gomulu_gorseller(z, "ppt")
    return {"slaytlar": slaytlar, "ek": ek, "gorsel": gorsel, "eksik": ek_eksik + gorsel["eksik"], "bilgi": gorsel["bilgi"],
            "govde_bos": all(_ogeler_bos(og) for _, og in slaytlar) and _ogeler_bos(ek),
            "sinif_metni": "\n".join([tum, ek_metin, *gorsel["metinler"]])}


_DEGERSIZ_FORMUL = re.compile(rb"<c\b[^>]*>\s*<f\b(?:[^>]*/>|[^>]*>[^<]*</f>)\s*(?:<v\s*/>|<v>\s*</v>)?\s*</c>")


def excel_oku(kaynak: Path) -> dict:
    import openpyxl
    wb = openpyxl.load_workbook(kaynak, data_only=True)      # formül değil son hesaplanan değer
    sayfalar = [(ws.title, ws.sheet_state, [list(r) for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]
    yorumlar = [c.comment.text for ws in wb.worksheets for row in ws.iter_rows() for c in row if c.comment]
    # sayfa üst/alt bilgisi (gizlilik damgasının yeri, m.8/1) parçalanmış hâliyle; "&C" gibi biçim kodları içermez
    ustalt = [b.text for ws in wb.worksheets
              for hf in (ws.oddHeader, ws.oddFooter, ws.evenHeader, ws.evenFooter, ws.firstHeader, ws.firstFooter)
              for b in (hf.left, hf.center, hf.right) if b.text]
    metin = "\n".join(t + "\n" + "\n".join("\t".join(str(v) for v in r if v is not None) for r in rows)
                      for t, _, rows in sayfalar)
    with zipfile.ZipFile(kaynak) as z:          # tanımlı adlar, özellikler, paylaşılan metinler: her hücre ayrı satır
        ham = "\n".join(_xml_duz(z.read(n)) for n in z.namelist() if n.endswith(".xml"))
        ek, ek_eksik, ek_metin = _ek_ogeler(z, "xl", grafik_tablosu=False)
        gorsel = gomulu_gorseller(z, "xl")
        # başka programın ürettiği kitapta formülün hesaplanmış değeri bulunmayabilir: hücre sessizce boş kalmasın
        degersiz = sum(len(_DEGERSIZ_FORMUL.findall(z.read(n))) for n in z.namelist()
                       if re.fullmatch(r"xl/worksheets/[^/]+\.xml", n))
    if degersiz:
        ek_eksik.append(f"{degersiz} formül hücresinin hesaplanmış değeri dosyada yok, temiz kopyada boş kaldı. Dosyayı "
                        "Excel'de açıp kaydedin, sonra yeniden bırakın.")
    bos = not any(v not in (None, "") for _, _, rows in sayfalar for r in rows for v in r)
    return {"sayfalar": sayfalar, "ek": ek, "gorsel": gorsel, "eksik": ek_eksik + gorsel["eksik"], "bilgi": gorsel["bilgi"],
            "govde_bos": bos and _ogeler_bos(ek),
            "sinif_metni": "\n".join([metin, *yorumlar, *ustalt, ham, ek_metin, *gorsel["metinler"]])}


def _sayfa_pix(d, s):
    """Sayfanın görüntüsü: PDF 200 DPI; fotoğraf kendi piksel çözünürlüğünde (eski sürüm 300 DPI'ya büyütüp 1440
    piksellik fotoğrafı 6.000 piksele çıkarıyor, belge başına dakikalar harcıyordu). Uzun kenar EN_BUYUK_KENAR'ı aşmaz."""
    z = DPI / 72 if d.is_pdf else 1.0
    uzun = max(s.boyut) * z
    if uzun > EN_BUYUK_KENAR:
        z *= EN_BUYUK_KENAR / uzun
    return s.goruntu(z)


def _taranmis_sayfa_oku(pix) -> dict:
    """Metin katmanı olmayan sayfanın okuma hattı (iş parçacığında çalışabilir: pdfium'a dokunmaz)."""
    o = goruntu_oku(_pix_goruntu(pix))
    if o["metin"] is None and o["yazi"] and pix.width * pix.height <= 1_500_000:
        # kısa tek satırlık görsel ("TC 123…") hattın 2 sık sözcük şartını tutturamaz: eski ilk okuma kuralı
        # (görüntü olduğu gibi, güvenilir ve yön şüphesiz) son çare olarak uygulanır
        ham = _ocr_goruntu(_pix_goruntu(pix).convert("L"))
        if K.ocr_guvenilir(ham) and not K.ocr_yon_supheli(ham):
            o["metin"] = ham
    if o["metin"] is None and ikinci_motor_acik():
        # Tesseract güvenilir okuyamadı: ikinci motor (PP-OCRv6) yalnız burada denenir ve kendi güven ölçüsünden geçmeli
        # (27.11.2026, 0.26.0). Geçmezse ya da motor çalışmazsa sayfa okunamadı kalır (fail-closed). Tesseract'ın
        # "yazısız" saydığı sayfa da denenir: ölçümde bazı görsellerde Tesseract yazı görmedi, ikinci motor
        # 330-460 karakteri 0,96-0,98 güvenle okudu.
        try:
            m = ikinci_ocr.oku(_pix_goruntu(pix))
        except Exception as e:      # motor hatası sayfayı okunmuş saymaz; adımda türüyle bildirilir
            o["adim"].append(f"ikinci motor hata: {e.__class__.__name__}")
        else:
            if m is not None and ikinci_ocr.guvenilir(m, K):
                o["metin"], o["ikinci"], o["yazi"] = m, True, True
                o["adim"].append("ikinci motor")
    return o


def ikinci_motor_acik() -> bool:
    """İkinci OCR motoru kullanılsın mı? KVKK_TARAMA_IKINCI=0 kapatır; motor kurulu değilse kendiliğinden kapalıdır."""
    return os.environ.get("KVKK_TARAMA_IKINCI", "1") != "0" and ikinci_ocr.durum() is None


def ocr_is_sayisi() -> int:
    """Aynı anda okunan sayfa sayısı. Zamanın dörtte üçü Tesseract programında geçiyor ve sayfalar bağımsız
    (12.11.2026 ölçümü); çekirdeklerin yarısı, en çok 4 kullanılır. Okuma süre sınırı (SURE_BUTCE) işlemci süresine
    bakar (24.11.2026), yine de çekirdek sayısını aşan paralellik DUVAR_SINIRI'na takılabilir; sınır düşük tutulur.
    KVKK_TARAMA_IS ortam değişkeniyle değiştirilebilir (1 = sırayla)."""
    try:
        return max(1, int(os.environ["KVKK_TARAMA_IS"]))
    except (KeyError, ValueError):
        return max(1, min(4, (os.cpu_count() or 2) // 2))


class SureAsimi(Exception):
    """Belgenin okunması belge başına süre sınırını aştı (ileti belge içeriği taşımaz)."""


class BuyukBelge(Exception):
    """Office belgesi (zip) açıldığında güvenli sınırı aşıyor: sıkıştırma bombası ya da aşırı büyük içerik."""


def belge_suresi() -> int:
    """Belge başına en uzun okuma süresi (saniye): KVKK_TARAMA_BELGE_SURE, yoksa 3.600. Taranmış 500 sayfalık PDF
    bu bilgisayarda yaklaşık 25 dakika sürer; sınır, takılan ya da bilerek ağırlaştırılmış belgede pencere sonsuza dek
    beklemesin diye vardır (22.11.2026)."""
    try:
        return max(60, int(os.environ["KVKK_TARAMA_BELGE_SURE"]))
    except (KeyError, ValueError):
        return 3600


ZIP_PARCA = 50_000_000         # açılınca 50 MB'ı aşan ve 100 katından çok büyüyen tek parça: sıkıştırma bombası
ZIP_ORAN = 100
ZIP_TOPLAM = 500_000_000       # bütün parçalar açılınca 500 MB'ı aşamaz
ZIP_PARCA_SAYISI = 20_000


def zip_siniri(z: zipfile.ZipFile) -> None:
    """Office belgesinin (zip) açılmış boyutu güvenli mi? 22.11.2026: 334 KB'lık bir Word dosyası 200 MB'lık XML
    parçası taşıyordu; okuma 92 saniye ve 1,6 GB bellek tuttu, belge "tamam" çıktı. Sınır parça başlıklarından okunur,
    hiçbir parça açılmaz."""
    parcalar = z.infolist()
    if len(parcalar) > ZIP_PARCA_SAYISI:
        raise BuyukBelge(f"belge {len(parcalar)} iç parçadan oluşuyor (sınır {ZIP_PARCA_SAYISI})")
    toplam = 0
    for i in parcalar:
        toplam += i.file_size
        if i.file_size > ZIP_PARCA and i.file_size > ZIP_ORAN * max(i.compress_size, 1):
            raise BuyukBelge("belgenin içinde açılınca yüzlerce kat büyüyen bir parça var (sıkıştırma bombası olabilir)")
    if toplam > ZIP_TOPLAM:
        raise BuyukBelge(f"belge açıldığında {toplam // 1_000_000} MB tutuyor (sınır {ZIP_TOPLAM // 1_000_000} MB)")


_OOXML = (".docx", ".docm", ".xlsx", ".xlsm", ".xltx", ".xltm", ".pptx", ".pptm")


def okuma_hatasi(e: BaseException, kaynak: Path) -> str:
    """Okuma hatasının kullanıcıya iletisi. Hata iletisi belge içeriği taşıyabileceği için yalnız programın kendi
    ürettiği iletiler (süre, boyut, OCR) olduğu gibi yazılır; ötekilerde türüne göre hazır ileti seçilir (22.11.2026:
    parolalı PDF, boş dosya ve dev görsel hep "dosya bozuk, şifreli ya da desteklenmeyen biçimde olabilir" diyordu)."""
    if isinstance(e, (SureAsimi, BuyukBelge, BuyukGorsel)):
        return f"işlenmedi: {e}"
    if isinstance(e, OcrHatasi):
        return f"yazı tanıma (OCR) çalışmadı: {e}. Program klasöründeki tesseract klasörü eksik olabilir"
    if isinstance(e, Image.DecompressionBombError):
        return "işlenmedi: görsel çok büyük (piksel sayısı güvenli sınırı aşıyor); görseli küçültüp yeniden kaydedin"
    if isinstance(e, MemoryError):
        return "işlenmedi: bellek yetmedi, belge bu bilgisayarda işlenemeyecek kadar büyük; parçalara bölün"
    try:
        with open(kaynak, "rb") as f:
            bas = f.read(1 << 20)
    except OSError:
        bas = b""
    uz = kaynak.suffix.lower()
    if uz in _OOXML and bas[:8] == bytes.fromhex("D0CF11E0A1B11AE1"):
        if "EncryptionInfo".encode("utf-16-le") in bas:
            return "parola korumalı Office belgesi: parolayı kaldırıp yeniden kaydedin, sonra yeniden bırakın"
        return "eski Office biçimi (uzantısı yeni biçimi gösteriyor): Word ya da Excel'de yeni biçimde kaydedin"
    if (uz == ".pdf" or bas[:5] == b"%PDF-") and (b"/Encrypt" in bas or "password" in str(e).lower()):
        return "parola korumalı PDF: parolayı kaldırıp (yazdır / PDF olarak kaydet) yeniden bırakın"
    if isinstance(e, zipfile.BadZipFile):
        return "dosya bozuk ya da uzantısıyla uyuşmuyor (Office ya da UDF belgesi olarak açılamadı)"
    return f"okunamadı: {e.__class__.__name__} (dosya bozuk, şifreli ya da desteklenmeyen biçimde olabilir)"


GORUNTU_PAYI = 0.02       # sayfanın bu kadarını kaplayan görselin yazısı okunur (madde imi, çizgi sayılmaz)
ARTIK_PAYI = 0.15         # görseller sayfanın bu kadarını kaplıyorsa okunamayan görüntü sayfayı okunamadı yapabilir
ARTIK_YARI = 0.5          # görsel sayfanın yarısına ulaşıyorsa sayfa taranmış sayfa sayılır, istisna uygulanmaz
ARTIK_METIN = 40          # metin katmanında bu kadar sözcük varsa sayfanın asıl içeriği okunmuştur
_ARTIK_SOZCUK = re.compile(r"\w{3,}")


def _artik_durdurur(o: dict, pay: float, katman: str) -> bool:
    """Metin katmanı olan sayfada okunamayan görüntü sayfayı "okunamadı" yapar mı? Sayfanın yarısından küçük görsel, kâğıda
    benzemiyorsa (kapak fotoğrafı) ya da sayfada yeterli metin varsa durdurmaz: metin çıkar, görüntü uyarıyla bildirilir.
    22.12.2026: koyu kapak görseli bütün belgeyi, küçük bir şekil sağlam metinli sayfayı düşürüyordu."""
    if not o["agir"] or pay < ARTIK_PAYI:
        return False
    return pay >= ARTIK_YARI or o["kagit"] >= KAGIT_ESIK and len(_ARTIK_SOZCUK.findall(katman)) < ARTIK_METIN


def _artik_oku(img, maske, katman: str) -> dict | None:
    """Metin katmanı olan sayfada katmanda BULUNMAYAN yazı: katman harfleri boyanmış görüntü taranmış sayfa hattından
    geçer. Dönüş None: geriye yazı kalmamış; yoksa hattın sonucu + "artik" (katmanda olmayan satırlar) ve "agir"
    (belge görünümlü görüntü okunamadı ve katmandan daha çok yer kaplıyor). 22.12.2026: altında bir satır e-imza metni
    bulunan taranmış sayfa yalnız o satırla "tamam" çıkıyordu; gizlilik damgası ve gövde hiç bildirilmiyordu."""
    import numpy as np
    w, h = img.size
    if max(w, h) < 120 or w * h < 20_000:
        return None
    gri, artik_h, katman_h = np.asarray(img.convert("L"), dtype=np.float32), 0, 0
    for i in range(16):
        for j in range(16):
            d = (slice(i * h // 16, (i + 1) * h // 16), slice(j * w // 16, (j + 1) * w // 16))
            if not gri[d].size:
                continue
            if maske[d].mean() >= 0.03:
                katman_h += 1
            elif gri[d].std() >= 6:
                artik_h += 1
    if not artik_h:
        return None
    o = _taranmis_sayfa_oku(img)
    bilinen = set(_ARTIK_SOZCUK.findall(K.katla(katman)))
    satirlar = []
    for satir in (o["metin"] or "").splitlines():
        s = _ARTIK_SOZCUK.findall(K.katla(satir))
        if s and 2 * sum(x not in bilinen for x in s) >= len(s):
            satirlar.append(satir)
    okunamadi = o["metin"] is None and o["yazi"] and not _bos_sayfa(img)
    return {**o, "artik": "\n".join(satirlar), "okunamadi": okunamadi,
            "agir": okunamadi and artik_h > katman_h and (o["belge"] or o["kagit"] >= KAGIT_ESIK)}


def gorsel_oku(kaynak: Path) -> dict:
    sayfalar, isler, tablo_olasi, gorunmez, olculmeyen, artiklar = [], [], False, 0, [], {}
    bitis = time.monotonic() + belge_suresi()
    with Belge.ac(kaynak) as d:
        n = ocr_is_sayisi()

        def calis(is_):
            i, tur, img, dpi_ = is_
            if tur == "artik":
                return i, tur, _artik_oku(img, dpi_, sayfalar[i]["katman"])
            return i, tur, (_tess_ocr(img, dpi=dpi_) if tur == "katman" else _taranmis_sayfa_oku(img))

        def bosalt():
            """Biriken OCR işlerini yürütür ve sayfa görüntülerini bırakır. 12.11.2026: bütün sayfaların 200 DPI
            görüntüsü belge bitene kadar bellekte tutuluyordu (sayfa başına 11 MB; 500 sayfalık PDF 5 GB'ı aşıyordu)."""
            if n > 1 and len(isler) > 1:
                from concurrent.futures import ThreadPoolExecutor
                with ThreadPoolExecutor(max_workers=min(n, len(isler))) as h:
                    sonuclar = list(h.map(calis, isler))
            else:
                sonuclar = [calis(x) for x in isler]
            for (i, tur, o), is_ in zip(sonuclar, isler):
                if tur == "katman":
                    sayfalar[i]["ocr"] = o
                    continue
                if tur == "artik":
                    if o is not None:
                        sayfalar[i].update({
                            "artik": o["artik"], "artik_ham": o["metin"] or "", "artik_okunamadi": o["okunamadi"],
                            "guvenilir": bool(o["artik"]), "kapsam": o.get("kapsam", 1.0), "kesildi": o["kesildi"],
                            "ikinci": o.get("ikinci", False),
                            "artik_agir": _artik_durdurur(o, sayfalar[i]["gorsel_payi"], sayfalar[i]["katman"])})
                    continue
                # güvenilirlik hattın kararıdır: yazı satırındaki sözcüklerle ölçülmüş olabilir (doku kırıntısı hariç)
                sayfalar[i].update({"ocr": o["metin"] or "", "guvenilir": o["metin"] is not None, "yazi": o["yazi"],
                                    "adim": o["adim"], "deneme": o["deneme"], "bos": _bos_sayfa(is_[2]),
                                    "ikinci": o.get("ikinci", False), "kapsam": o.get("kapsam", 1.0),
                                    **{a: o[a] for a in ("belge", "satir", "alan", "kagit", "sure", "kesildi")}})
            isler.clear()

        # pdfium iş parçacığına güvenli değildir: sayfalar sırayla çizilir, yalnız OCR (Tesseract programı ve görüntü
        # işleme) paralel yürür. Sonuç sayfa sırasıyla birleştirilir.
        for s in d:
            if len(isler) >= max(4, 2 * n):
                bosalt()
            if time.monotonic() > bitis:
                raise SureAsimi(f"belgenin okunması {belge_suresi() // 60} dakikayı aştı ({len(sayfalar)} sayfa "
                                "okunmuştu); belgeyi parçalara bölüp yeniden bırakın")
            katman = s.metin()
            # görünmeyen yazı (beyaz, örtülü, saydam) çıktıya girmez; sınıflandırma katmanın tamamına bakar
            ham = s.metin(ham=True) if s.pdf_mi and s.gorunmez_harfler() else katman
            if ham != katman:
                gorunmez += len(s.gorunmez_harfler())
            if s.pdf_mi and not getattr(s, "gorunmez_olculdu", True):
                olculmeyen.append(len(sayfalar) + 1)
            if len(katman.strip()) >= 20:
                # metin katmanı dolu ve görsel taşımayan sayfa OCR'lanmaz: OCR yalnız görüntüdeki yazıyı ekler
                # (01.11.2026: 83 sayfalık metinli PDF 643 sn sürüyordu)
                # pay görsellerin toplamıdır: ince şeritlere bölünmüş taramada tek şerit eşiğin altında kalır (22.12.2026)
                pay = s.gorsel_payi()
                cizgi = pay < GORUNTU_PAYI and s.cizgi_yazi_olasi()        # yazısı çizgiye (eğriye) çevrilmiş sayfa
                gorselli = pay >= GORUNTU_PAYI or cizgi
                p = {"katman": katman, "katman_ham": ham, "ocr": "", "bos": False, "yazi": True, "gorsel_payi": pay}
                # tablo geometrisi: kişisel veri başlığı görülen ilk sayfadan itibaren (tablo sonraki sayfada başlıksız sürer)
                if d.is_pdf and (tablo_olasi or _BASLIK_IPUCU.search(K.katla(katman))):
                    tablo_olasi = True
                    try:
                        p["parca"] = s.satir_parcalari()
                    except Exception:
                        p["parca"] = None
                sayfalar.append(p)
                if gorselli:
                    if s.pdf_mi:
                        img, dpi_ = s.goruntu(300 / 72), 300
                    else:
                        kaynak_dpi = s.dpi if s.dpi and s.dpi >= 150 else 96
                        img, dpi_ = s.goruntu(min(300 / kaynak_dpi, OCR_EN_BUYUK / max(s.boyut))), 300
                    isler.append((len(sayfalar) - 1, "katman", img, dpi_))
                    if s.pdf_mi:
                        z = min(DPI / 72, EN_BUYUK_KENAR / max(s.boyut))
                        img, maske = s.katmansiz_goruntu(z)
                        sinir = None if cizgi else s.gorsel_siniri(z)
                        if sinir and sinir[2] > sinir[0] and sinir[3] > sinir[1]:
                            img, maske = img.crop(sinir), maske[sinir[1]:sinir[3], sinir[0]:sinir[2]]
                        oz = hashlib.sha256(img.tobytes()).digest()       # her sayfadaki aynı logo bir kez okunur
                        if oz not in artiklar:
                            artiklar[oz] = len(sayfalar)
                            isler.append((len(sayfalar) - 1, "artik", img, maske))
                continue
            # metin katmanı yok (taranmış sayfa, fotoğraf): fotoğraf okuma hattı (perspektif, aydınlatma, gürültü,
            # harf boyu, eğiklik, yön ve ayna); güvenilir okunamazsa ocr boş kalır ve sayfa okunamadı kapısına düşer
            sayfalar.append({"katman": katman, "katman_ham": ham, "ocr": ""})
            isler.append((len(sayfalar) - 1, "tarama", _sayfa_pix(d, s), None))
        bosalt()
        ek = d.ek_adlari()
        # görselde not ve form alanı yoktur: kareler yeniden açılıp çevrilmez (çok sayfalı TIFF'te her kare iki kez daha
        # çevriliyordu)
        notlar = [m for s in d for _, m in s.notlar()] if d.is_pdf else []
        # doldurulmuş form alanının değeri ve not metni: sayfa metninde yoktur; sınıflandırmaya ve (maskeli) çıktıya girer
        for p, s in zip(sayfalar, d if d.is_pdf else ()):
            p["form"] = s.form_alanlari() if hasattr(s, "form_alanlari") else []
    formlar = "\n".join(f"{e}: {v}" for p in sayfalar for e, v in p.get("form", []))
    tum = "\n".join(p.get("katman_ham", p["katman"]) + "\n" + p["ocr"] + "\n" + p.get("artik_ham", "")
                    for p in sayfalar) + "\n" + "\n".join(notlar + ek) + "\n" + formlar
    bilgi = []
    if gorunmez:
        bilgi.append(f"belgede sayfada görünmeyen (beyaz, örtülü ya da saydam) {gorunmez} harflik yazı vardı; "
                     "temiz kopyaya alınmadı.")
    if olculmeyen:
        bilgi.append(f"sayfa {_sayfa_listesi(olculmeyen)}: görünmeyen yazı denetimi yapılamadı; temiz kopyayı asıl belgeyle "
                     "karşılaştırın.")
    if ek:
        bilgi.append(f"belgeye gömülü {len(ek)} ek dosyası vardı; açılmadı, temiz kopyaya alınmadı.")
    return {"sayfalar": sayfalar, "sinif_metni": tum, "bilgi": bilgi}


def _sayfa_listesi(sayfalar, en_cok=5) -> str:
    s = [str(i) for i in sayfalar]
    return ", ".join(s[:en_cok]) + (f" ve {len(s) - en_cok} sayfa daha" if len(s) > en_cok else "")


# UTF-8 metnin Windows kod sayfasıyla okunup yeniden kaydedilmiş hâli: "ü" yerine "Ã¼", "ı" yerine "Ä±"
_BOZUK_KODLAMA = re.compile("[\u00c3\u00c4\u00c5][\u0080-\u00bf\u0152-\u0192\u02c6\u02dc\u2010-\u203a\u20ac\u2122]")


def _tek_bayt(metin: str, kod: str) -> bytes:
    """Metnin tek baytlık kodlamadaki hâli. Kodlamada tanımsız bayt (Ş'nin ikinci baytı 0x9E) metinde aynı numaralı
    denetim karakteri olarak durur; o da kendi baytına döner."""
    return b"".join(bytes([ord(h)]) if "\x80" <= h <= "\x9f" else h.encode(kod) for h in metin)


def _kodlama_onar(metin: str) -> str:
    """İki kez kodlanmış Türkçe metni düzeltir; düzeltilemiyorsa olduğu gibi bırakır. Bozuk harfli ad ad listesinden,
    bozuk etiket ("DoÄŸum Tarihi") etiket kuralından kaçar (22.12.2026)."""
    if len(_BOZUK_KODLAMA.findall(metin)) < 3:
        return metin
    for kod in ("cp1254", "cp1252"):
        try:
            return _tek_bayt(metin, kod).decode("utf-8")
        except UnicodeError:
            continue
    # yalnız bir bölümü bozuk olan metin: satır satır denenir
    out = []
    for satir in metin.split("\n"):
        for kod in ("cp1254", "cp1252"):
            try:
                satir = _tek_bayt(satir, kod).decode("utf-8") if _BOZUK_KODLAMA.search(satir) else satir
                break
            except UnicodeError:
                continue
        out.append(satir)
    return "\n".join(out)


def _metin_coz(veri: bytes) -> str:
    """Metin dosyasının kodlaması: BOM (UTF-8/16/32), yoksa UTF-8, olmazsa Windows Türkçe (cp1254). UTF-16 dosya UTF-8
    sanılınca haneler arasına NUL girer, örüntü tutmaz ve numara maskelenmeden geçer; cp1254 CSV'de Türkçe harfli ad
    bozulup ad listesinden kaçar (09.11.2026 kırmızı takım)."""
    for bom, kod in ((b"\xef\xbb\xbf", "utf-8-sig"), (b"\xff\xfe\x00\x00", "utf-32"), (b"\x00\x00\xfe\xff", "utf-32"),
                     (b"\xff\xfe", "utf-16"), (b"\xfe\xff", "utf-16")):
        if veri.startswith(bom):
            return veri.decode(kod, errors="replace")
    if veri[:2000].count(b"\x00") * 4 >= len(veri[:2000]) > 0:           # BOM'suz UTF-16: her ikinci bayt NUL
        return veri.decode("utf-16-le" if veri[1:2] == b"\x00" else "utf-16-be", errors="replace")
    try:
        return _kodlama_onar(veri.decode("utf-8"))
    except UnicodeDecodeError:
        # birkaç baytı bozuk UTF-8 dosya cp1254 sayılırsa bütün Türkçe harfler bozulur, adlar tanınmaz (22.12.2026)
        m = veri.decode("utf-8", errors="replace")
        bozuk = m.count("\ufffd")
        if sum(c > "\x7f" for c in m) - bozuk >= max(3, 5 * bozuk):
            return m
        return veri.decode("cp1254", errors="replace")


def udf_oku(kaynak: Path) -> dict:
    """UYAP belgesi (.udf): content.xml taşıyan zip. Metnin tamamı <content> öğesindedir; paragraf, tablo, üst ve alt
    bilgi bu metne başlangıç + uzunluk (UTF-16 birimi) ile gönderme yapar. Hiçbir öğenin göstermediği metin düşmez,
    gövdenin sonuna eklenir. Görsel yerelde okunur. Çıktı yeni bir Word belgesidir; e-imza ve biçim alınmaz."""
    import base64
    from lxml import etree
    with zipfile.ZipFile(kaynak) as z:
        adlar = z.namelist()
        ad = next((n for n in adlar if n.lower().rsplit("/", 1)[-1] == "content.xml"), None)
        if ad is None:
            raise ValueError("content.xml yok")
        kok = etree.fromstring(z.read(ad), etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False, huge_tree=True))
        if kok.getroottree().docinfo.doctype:
            raise ValueError("DOCTYPE")
        baska = [_xml_duz(z.read(n)) for n in adlar if n.lower().endswith(".xml") and n != ad]
    icerik = kok.find("content")
    metin = "".join(icerik.itertext()) if icerik is not None else ""
    satir_ici = icerik is None          # bazı araçlar metni konumsuz, paragrafın kendi <content> öğesine yazar (26.11.2026)
    if satir_ici:
        metin = "\n".join("".join(p.itertext()) for p in kok.iter("paragraph"))
    if not metin.strip() and not any("imagedata" in k.lower() for el in kok.iter() for k in el.attrib):
        raise ValueError("metin yok")
    ortam, ozn, resim = io.BytesIO(), [], 0
    with zipfile.ZipFile(ortam, "w") as g:          # gömülü görsel hattı Office ile aynı; dosya adı sıra numarasıdır
        for el in kok.iter():
            for k, v in el.attrib.items():
                if "imagedata" in k.lower():
                    resim += 1
                    try:
                        g.writestr(f"udf/media/{resim}.png", base64.b64decode(v) or b"?")
                    except ValueError:
                        g.writestr(f"udf/media/{resim}.png", b"?")
                elif 2 < len(v) <= 300 and any(c.isalpha() for c in v):
                    ozn.append(v)
    with zipfile.ZipFile(ortam) as g:
        gorsel = gomulu_gorseller(g, "udf")
    birim = metin.encode("utf-16-le", errors="replace")
    kullanilan = bytearray(len(birim) // 2)
    kayik, okunan = False, 0        # kayik: düzenin gösterdiği sınır satır sonuna denk gelmiyor
    SON = (b"\n\x00", b"\r\x00")

    def sinir(b, son):
        """Paragrafın metindeki yeri satır başında başlayıp satır sonunda bitmeli. Kaymış düzen numarayı, adı iki paragrafa
        ya da iki hücreye böler; bölünen değer örüntüye uymaz ve maskelenmeden geçer (26.11.2026 bağımsız denetim)."""
        nonlocal kayik
        bas_ok = b == 0 or birim[2 * b - 2:2 * b] in SON
        son_ok = son >= len(kullanilan) or birim[2 * son:2 * son + 2] in SON or birim[2 * son - 2:2 * son] in SON
        kayik |= not (bas_ok and son_ok)

    def parca(el):
        b, n = el.get("startOffset") or "", el.get("length") or ""
        if not (b.isdecimal() and n.isdecimal()):
            return ""
        b, son = int(b), min(int(b) + int(n), len(kullanilan))
        if b >= son:
            return ""
        kullanilan[b:son] = b"\x01" * (son - b)
        nonlocal okunan
        okunan += son - b
        if okunan > 3 * len(kullanilan) + 100_000:       # aynı metni yüzlerce kez gösteren düzen
            raise ValueError("düzen metni şişiriyor")
        konum.append((b, son))
        return birim[2 * b:2 * son].decode("utf-16-le", errors="replace")

    def paragraf(p):
        yaprak = [x for x in p.iterdescendants() if x.get("startOffset") is not None
                  and not any(y.get("startOffset") is not None for y in x.iterdescendants())]
        konum.clear()
        m = "".join(map(parca, yaprak)) if yaprak else parca(p)
        if konum:                   # paragrafın parçaları metinde art arda durmalı
            sinir(min(b for b, _ in konum), max(s for _, s in konum))
        return m.replace("\r", "").replace("\u200b", "").rstrip("\n")

    def duz(kap):
        return "\n".join(m if t == "p" else "\n".join(" ".join(sat) for sat in m) for t, m in bloklar(kap))

    def bloklar(kap):
        for el in kap:
            if not isinstance(el.tag, str) or el.tag in ("header", "footer"):
                continue
            if el.tag == "table":
                yield "tablo", [[duz(h) for h in sat.iter("cell")] for sat in el.iter("row")]
            elif el.tag == "paragraph":
                yield "p", paragraf(el)
            elif len(el):
                yield from bloklar(el)
            elif el.get("startOffset") is not None:
                konum.clear()
                m = parca(el)
                if konum:
                    sinir(*konum[0])
                yield "p", m

    konum = []
    ogeler, govde, ekler, bilgi = kok.find("elements"), [], [], []
    if ogeler is not None:
        govde = list(bloklar(ogeler))
        ekler = [(f"word/{x.tag}{n}.xml", list(bloklar(x))) for n, x in enumerate(ogeler.iter("header", "footer"), 1)]
    artik, i = [], 0
    while i < len(kullanilan):
        j = i
        while j < len(kullanilan) and kullanilan[j] == kullanilan[i]:
            j += 1
        if not kullanilan[i]:
            if birim[2 * i:2 * j].decode("utf-16-le", errors="replace").strip():
                sinir(i, j)
            m = birim[2 * i:2 * j].decode("utf-16-le", errors="replace").replace("\r", "").replace("\u200b", "")
            artik += [x for x in m.split("\n") if x.strip()]
        i = j
    govde += [("p", x) for x in artik]
    if satir_ici:
        govde, ekler, artik = [("p", x) for x in metin.replace("\r", "").replace("\u200b", "").split("\n") if x.strip()], [], []
        bilgi.append("belgenin metni konum bilgisi olmadan paragraflarda: metin paragraf sırasıyla alındı.")
    elif kayik:     # düzen metinle uyuşmuyor: düzen bırakılır, metnin tamamı satır satır alınır (değer bölünmez)
        govde, ekler, artik = [("p", x) for x in metin.replace("\r", "").replace("\u200b", "").split("\n") if x.strip()], [], []
        bilgi.append("belgenin düzen bilgisi metniyle uyuşmuyor: tablo ve üst bilgi düzeni bırakıldı, metnin tamamı alındı.")
    if artik and ogeler is not None:
        bilgi.append(f"düzende yeri belirtilmeyen {len(artik)} metin parçası temiz kopyanın sonuna eklendi.")
    if any(n.lower().endswith((".sgn", ".p7s", ".imz")) for n in adlar):
        bilgi.append("belgedeki elektronik imza temiz kopyaya alınmaz.")
    ek_say = sum(1 for n in adlar if n != ad and not n.endswith("/") and not n.lower().endswith((".sgn", ".p7s", ".imz"))
                 and (not n.lower().endswith(".xml") or n.lower().rsplit("/", 1)[-1] == "content.xml"))
    if ek_say:
        bilgi.append(f"dosyanın içindeki {ek_say} ek parça (görsel, ek dosya) temiz kopyaya alınmadı.")
    blok = "\n".join(m if t == "p" else "\n".join("\n".join(sat) for sat in m)
                     for _, bl in [("", govde), *ekler] for t, m in bl)
    return {"bolumler": [("word/document.xml", govde), *ekler], "ek": [], "gorsel": gorsel, "eksik": gorsel["eksik"],
            "bilgi": bilgi + gorsel["bilgi"], "govde_bos": not blok.strip(),
            "sinif_metni": "\n".join([metin, blok, *baska, *ozn, *gorsel["metinler"]])}


def metin_coz(veri: bytes) -> str:
    """Kodlaması çözülmüş metin, satır sonu tek biçimde: CRLF olduğu gibi yazılınca Windows'ta satır arası çoğalıyordu."""
    return re.sub(r"\r\n?", "\n", _metin_coz(veri))


def metin_oku(kaynak: Path) -> dict:
    m = metin_coz(kaynak.read_bytes())
    return {"metin": m, "sinif_metni": m}


# ------------------------------------------------------------------ 4) üretim (asıl belge düzenlenmez, yenisi kurulur)
def _yeni_docx():
    from docx import Document
    return Document()


def _kaydet_docx(doc, cikti: Path) -> Path:
    cp = doc.core_properties
    for alan in ("author", "last_modified_by", "title", "subject", "keywords", "comments", "category"):
        setattr(cp, alan, "")
    doc.save(cikti.with_suffix(".docx"))
    return cikti.with_suffix(".docx")


def sutun_kararlari(satirlar) -> dict:
    """Word tablosunun ilk satırı başlıksa (Adı Soyadı | Telefon | …) sütun → (eylem, açıklama). Katılımcı listesinde
    nadir ad satır satır tanınmıyordu (09.11.2026 kırmızı takım). Form düzeninde ("Adı Soyadı | değer" alt alta
    etiketler) sütunun alt hücreleri de etikettir; o sütun başlık sütunu sayılmaz, hücre solundaki etiketle maskelenir."""
    kararlar = _Kararlar()
    kararlar.bolunmus = K.bolunmus_numaralar(satirlar)          # tek satırlı kutulu tablo da olabilir
    if len(satirlar) < 2:
        return kararlar
    # Başlık satırı Excel ile aynı kuralla aranır: ilk satır tablo adıysa ("PERSONEL LİSTESİ | 2026") sütun kuralı hiç
    # çalışmıyordu; alt hücrelerin tek biri etikete benziyor diye ("Ali Babacan": \bbaba, "Veli") sütun form sayılmaz
    # (12.11.2026 baştan sona inceleme ve bağımsız denetim)
    bs, bulunan, _ = _excel_baslik(satirlar)
    kararlar.update(bulunan)
    kararlar.baslik = bs if bulunan else 0
    # başlığı ad göstermeyen ya da başlıksız sütun: içeriğinin çoğu tanınan kişi adıysa ad sütunudur
    genislik = max(len(s) for s in satirlar)
    ilk = kararlar.baslik + 1 if bulunan else 0
    icerik = K.icerik_ad_sutunlari({ci: [s[ci] for s in satirlar[ilk:] if ci < len(s)]
                                    for ci in range(genislik) if ci not in kararlar})
    for ci, tur in icerik.items():
        kararlar[ci] = ("icerik", "kişi adı (içerikten)", tur)
    return kararlar


class _Kararlar(dict):
    """{sütun: karar} + başlık satırının sırası + hücrelere bölünmüş numaralar ({satır: sütunlar})."""
    baslik = 0
    bolunmus = {}


def _tablo_hucresi(mk: Maskeleyici, kararlar, si, i, s) -> str | None:
    """Word tablosu ve CSV hücresi (ortak kural). None: sütun silindi."""
    h = s[i]
    if i in getattr(kararlar, "bolunmus", {}).get(si, ()):      # kutulu form: hanesi ayrı hücrede duran numara
        mk.sayac["bölünmüş numara"] += i == min(kararlar.bolunmus[si])
        return ""
    bs = getattr(kararlar, "baslik", 0)
    si = si - bs                                    # başlıktan önceki satırlar (tablo adı) sütun kararına girmez
    if si < 0:
        sol = next((s[j] for j in range(i - 1, -1, -1) if s[j].strip(_AYRAC_HUCRE)), "")
        return mk.etiketli(sol, h) if sol else mk.metin(h)
    karar = kararlar.get(i)
    if karar and karar[0] == "icerik":              # başlıksız olabilir: ilk satır da veridir
        if K.icerik_ad_hucresi(h, karar[2]):
            return mk.etiket("KİŞİ", h, True)
        karar = None
    baslikli = any(k[0] != "icerik" for k in kararlar.values())
    if karar and si and h.strip():                  # başlığı kişisel veri gösteren sütun (Excel ile aynı kural)
        if karar[0] == "kisi":
            return mk.etiket("KİŞİ", h, True)
        mk.sayac["silinen hücre"] += 1
        return None
    if si == 0 and baslikli:                        # başlık satırı: hücre solundaki başlığın değeri değildir
        return mk.metin(h)
    # değer hücresi solundaki etiketle birlikte maskelenir; aradaki boş ya da yalnız ":" taşıyan hücre atlanır
    # ("Adı Soyadı | : | değer" üç sütunlu form, 12.11.2026 bağımsız denetim)
    sol = next((s[j] for j in range(i - 1, -1, -1) if s[j].strip(_AYRAC_HUCRE)), "")
    return mk.etiketli(sol, h) if sol else mk.metin(h)


_AYRAC_HUCRE = " \t\r\n:：.-–—=>|"


def _tablo_yaz(doc, m, mk: Maskeleyici) -> None:
    sutun = max((len(s) for s in m), default=0)
    if not sutun:
        return
    t = doc.add_table(rows=0, cols=sutun)
    t.style = "Table Grid"
    kararlar = sutun_kararlari(m)
    for si, s in enumerate(m):
        hucreler = t.add_row().cells
        for i in range(len(s)):
            x = _tablo_hucresi(mk, kararlar, si, i, s)
            hucreler[i].text = "[silindi]" if x is None else x


def _ek_yaz(doc, veri, mk: Maskeleyici) -> None:
    """Şema, grafik ve çizim metinleri ile okunan gömülü görsellerin metni (Word ve sunum çıktısının sonunda).
    Okunamayan ve yazısız görsel burada değil, sonuç bildiriminde yer alır."""
    ogeler = [(tur, m) for tur, m in veri.get("ek") or [] if tur == "tablo" or m.strip()]
    if ogeler:
        doc.add_heading("Şema, grafik ve çizim metinleri (görüntüleri alınmadı)", 2)
        for tur, m in ogeler:
            if tur == "tablo":
                _tablo_yaz(doc, m, mk)
            else:
                doc.add_paragraph(("[Metin kutusu] " if tur == "kutu" else "") + mk.satirli(m))
    metinler = (veri.get("gorsel") or {}).get("metinler") or []
    if metinler:
        doc.add_heading("Belgedeki görsellerin metni (yerel OCR; görseller alınmadı)", 2)
        for no, m in enumerate(metinler, 1):       # dosya adı kişi adı taşıyabilir: sıra numarası yazılır
            doc.add_paragraph(f"[görsel {no}] " + mk.satirli(m, ocr=True).strip())


def _paragraf(mk, onceki: str, m: str) -> str:
    """Kısa paragraf bir öncekinin değeri olabilir: alt alta yazılmış "Doğum Yeri:" / "Kars"."""
    return mk.etiketli(onceki, m) if len(m.strip()) <= 60 else mk.metin(m)


def word_uret(veri, cikti: Path, mk: Maskeleyici, ayar) -> list:
    doc = _yeni_docx()
    basliklar = {"header": "Üst bilgi", "footer": "Alt bilgi", "footnotes": "Dipnotlar", "endnotes": "Son notlar"}
    for n, bloklar in veri["bolumler"]:
        if n != "word/document.xml":
            doc.add_heading(basliklar[re.match(r"word/(header|footer|footnotes|endnotes)", n).group(1)], 2)
        onceki = ""                                   # bir önceki paragraf: alt alta yazılmış "etiket / değer" için
        for tur, m in bloklar:
            if tur == "tablo":
                sutun = max((len(s) for s in m), default=0)
                if sutun:
                    _tablo_yaz(doc, m, mk)
                onceki = ""
            elif m.strip():
                deger = _paragraf(mk, onceki, m)
                doc.add_paragraph(("[Metin kutusu] " if tur == "kutu" else "") + deger)
                onceki = m
    _ek_yaz(doc, veri, mk)
    return [_kaydet_docx(doc, cikti)]


def sunum_uret(veri, cikti: Path, mk: Maskeleyici, ayar) -> list:
    doc = _yeni_docx()
    for baslik, ogeler in veri["slaytlar"]:
        doc.add_heading(baslik, 2)
        onceki = ""
        for tur, m in ogeler:
            if tur == "tablo":
                _tablo_yaz(doc, m, mk)
                onceki = ""
            elif m.strip():
                doc.add_paragraph(_paragraf(mk, onceki, m))
                onceki = m
    _ek_yaz(doc, veri, mk)
    return [_kaydet_docx(doc, cikti)]


# Tutar sütunu: 10 haneli, 5 ile başlayan sayı burada cep telefonu sayılmaz (5.321.234.567 TL ödenek)
RE_SAYI_HUCRESI = re.compile(r"(?=[^\d]*\d)[\d.,%/:+\-₺ \t]+")     # yalnız rakam ve ayraçtan oluşan hücre yazısı
# "değer", "sayı", "adet", "miktar" gibi genel başlık tutar göstermez: "İletişim Değeri", "Telefon Sayısı" sütunundaki
# cep telefonu açık kalıyordu (22.11.2026 bağımsız denetim). Yalnız para bildiren başlık muaf tutulur.
RE_PARA_SUTUNU = re.compile(r"tutar|bedel|toplam|fiyat|odenek|maliyet|butce|harcama|gelir|gider|hakedis|katki"
                            r"|finansman|aktarilan|\btl\b|lira|kdv|ucret|bakiye|alacak|borc|₺")


def _para_sutunlari(satirlar, baslik, para) -> set:
    """Tutar başlıklı sütun, altındaki sayıların hepsi cep telefonu biçimindeyse (10 hane, 5 ile başlar) muaf değildir:
    gerçek tutar sütununda başka büyüklükte sayı da bulunur; iki ve daha çok sayının tamamı 5xx xxx xx xx ise sütun numara
    listesidir. Tek sayı belirsizdir ve tutar sayılır (5.321.234.567 TL ödenek)."""
    kalan = set()
    for ci in para:
        sayilar = [str(int(v)) for s in satirlar[(baslik or 0) + 1:] if ci < len(s)
                   for v in [s[ci]] if isinstance(v, (int, float)) and not isinstance(v, bool)
                   and float(v).is_integer() and abs(v) < 1e20]
        if len(sayilar) < 2 or any(not (len(x) == 10 and x[0] == "5") for x in sayilar):
            kalan.add(ci)
    return kalan


def _excel_baslik(satirlar) -> tuple:
    """(başlık satırı | None, {sütun: karar}, tutar sütunları).

    Başlık adayı: ilk 50 satırda en az iki kısa metin hücresi olan ve dolu hücrelerinin çoğu kısa metin olan satır (uzun
    açıklama hücresi başlık sayılmaz) ya da tek hücresi tam bir alan etiketi olan satır (tek sütunlu liste). 12.11.2026
    baştan sona inceleme, üç düzeltme:
    - FORM: karar hücresinin altı (üstü) da etiketse o sütun başlık değil formun etiket sütunudur ("Adı Soyadı | değer"
      alt alta). Eski kod ilk form satırını başlık sanıyor, etiketleri [KİŞİ] yapıp değerleri açıkta bırakıyordu.
    - BAŞLIK ÜSTÜ SATIR: "Kurum | ABC" gibi kararsız ilk satır aramayı bitirmez; kararı olan ilk aday başlıktır.
    - ÜST BAŞLIK: altındaki satırın daha çok hücresi olan ve hepsi metin olan satır ("KATILIMCI LİSTESİ | 2026")
      tablo başlığı değil sayfa başlığıdır.
    - VERİ SATIRI (12.11.2026, belge koşusu): keşif cetvelinde birim sütunundaki "AD" (adet) hücresi kişi adı
      başlığı sanılıyor, altındaki 22 birim hücresi [KİŞİ] oluyordu. Üstündeki ya da altındaki satırla aynı biçimde
      olan ve sayı taşıyan satır tablonun gövdesidir, başlık değildir."""
    def dolu(satir):
        return [v for v in satir if v not in (None, "")]

    def sutun(ci, bas, son):
        return [satirlar[k][ci] if ci < len(satirlar[k]) else None
                for k in range(max(bas, 0), min(son, len(satirlar)))]

    def eski_olcut(satir):
        d = dolu(satir)
        kisa = [v for v in d if isinstance(v, str) and len(v.strip()) <= 40]
        return len(kisa) >= 2 and len(kisa) * 2 >= len(d)

    def ust_baslik(si):
        n = len(dolu(satirlar[si]))
        for alt in satirlar[si + 1:si + 4]:
            d = dolu(alt)
            if d:
                return len(d) > n and all(isinstance(v, str) for v in d)
        return False

    def kararlar(si):
        satir = satirlar[si]
        ham = K.satir_sutun_kararlari(satir)
        kalan = {ci: x for ci, x in ham.items() if not K.form_sutunu_mu(sutun(ci, si + 1, si + 13))}
        if not kalan:
            return {}
        # yalın başlık satırı (en az iki karar, hiçbir hücresi kişisel değer değil) formun hemen altına yapışık olabilir;
        # öteki satırlarda üstündeki hücre etiketse bu hücre de formun son etiketidir
        dene = Maskeleyici(adlar=True)
        yalin = len(kalan) >= 2 and all(dene.deger(v) == v for v in dolu(satir))
        if not yalin:
            for ci in list(kalan):
                if any(K.baslik_hucresi_mi(u) for u in dolu(sutun(ci, si - 2, si))):
                    del kalan[ci]
        return kalan

    def tutar(satir):
        return {ci for ci, v in enumerate(satir) if isinstance(v, str) and RE_PARA_SUTUNU.search(K.katla(v))}

    def imza(si):
        """Satırın biçimi: her hücre için S (sayı, tarih ya da yalnız rakamdan oluşan yazı), M (metin) ya da boş."""
        if not 0 <= si < len(satirlar):
            return None
        out = []
        for v in satirlar[si]:
            if v in (None, "") or (isinstance(v, str) and not v.strip()):
                out.append("")
            elif isinstance(v, (int, float, date)) and not isinstance(v, bool):
                out.append("S")
            else:
                out.append("S" if RE_SAYI_HUCRESI.fullmatch(str(v).strip()) else "M")
        while out and not out[-1]:
            out.pop()
        return tuple(out)

    def veri_satiri(si, k):
        """Aday satır tablonun gövdesinde mi? Gövde satırı komşusuyla aynı sütunlarda sayı, karar sütununda değer taşır."""
        s, once, sonra = imza(si), imza(si - 1), imza(si + 1)
        if not once:
            return False                # üstünde satır yok: yıl sütunlu başlık ("Adı Soyadı | 2024 | 2025") korunur

        def govde_komsusu(b):
            sa, sb = ({i for i, x in enumerate(t) if x == "S"} for t in (s, b))
            return bool(sa) and len(sa & sb) * 3 >= len(sa) * 2 and all(ci < len(b) and b[ci] == "M" for ci in k)

        if "S" in s:
            if govde_komsusu(once):
                return True             # gövdenin ortası ya da sonu
            # gövdenin ilk satırı: üstünde her sütunu metin olan başlık, altında aynı sütunlarda sayı taşıyan satır
            return bool(sonra) and govde_komsusu(sonra) and all(i < len(once) and once[i] == "M"
                                                               for i, x in enumerate(s) if x)
        if once != s:
            return False
        # yalnız metin taşıyan liste ("Çimento | TON" altında "Vida | AD"): karar hücresinin üstü de kısa bir değerse
        ust = satirlar[si - 1]
        return all(isinstance(ust[ci], str) and len(ust[ci].strip()) <= 6 and not K.baslik_hucresi_mi(ust[ci])
                   for ci in k)

    ilk = None
    for si, satir in enumerate(satirlar[:50]):
        d = dolu(satir)
        # tek etiket: satırın tek dolu hücresi ya da ilk hücresi etiket, gerisi sayı ("Adı Soyadı | 2024 | 2025": yıl
        # sütunlu başlık; eski ölçüt iki metin hücresi istediği için bu başlığı görmüyor, adlar sızıyordu)
        tek = bool(d) and isinstance(d[0], str) and K.etiket_mi(d[0]) \
            and all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in d[1:])
        if not (tek or eski_olcut(satir)) or ust_baslik(si):
            continue
        if ilk is None and not tek:
            ilk = si
        k = kararlar(si)
        if not k or veri_satiri(si, k):
            continue
        if tek and len(dolu(sutun(next(iter(k)), si + 1, si + 13))) < 2:
            continue                    # tek alanlı dikey form: değer alttaki hücrede, etiketle maskelenir
        # ilk aday değilse veri satırı başlık sanılmasın ("Telefon santrali bakımı" iş kalemi): karar hücresi tam bir alan
        # etiketi olmalı ya da satırda en az iki karar bulunmalı
        if si != ilk and not tek and len(k) < 2 and not any(K.etiket_mi(satir[ci]) for ci in k):
            continue
        return si, k, tutar(satir)
    return (ilk, {}, tutar(satirlar[ilk])) if ilk is not None else (None, {}, set())


def _excel_goster(v) -> str:
    """Hücre değerinin görünen yazımı: etiketiyle birlikte maskelemek için (tarih hücresi "14.03.1985")."""
    if isinstance(v, date):             # datetime da date'tir
        return v.strftime("%d.%m.%Y")
    if isinstance(v, float) and v.is_integer() and abs(v) < 1e20:
        return str(int(v))
    return str(v)


def _excel_hucre(mk: Maskeleyici, satirlar, si, ci, v, adlar_ac, para):
    """Sütun kararı olmayan hücre. Solundaki en yakın dolu hücre ya da hemen üstündeki hücre bir alan etiketiyse değer
    o etiketle birlikte maskelenir: "Anne Adı | Hatice", "Doğum Tarihi | (tarih hücresi)", alt alta "Anne Adı" / "Hatice".
    Word tablosundaki kuralın Excel karşılığı (12.11.2026 5. tur: Excel formunda etiketli değerler sızdı)."""
    if v in (None, "") or isinstance(v, bool) or K.baslik_hucresi_mi(v):
        return mk.deger(v, adlar=adlar_ac, para=para)
    etiket, satir, sol_deger = None, satirlar[si], False
    for cj in range(min(ci, len(satir)) - 1, -1, -1):
        if satir[cj] not in (None, "") and not (isinstance(satir[cj], str) and not satir[cj].strip(_AYRAC_HUCRE)):
            etiket = satir[cj] if isinstance(satir[cj], str) and K.etiket_mi(satir[cj]) else None
            sol_deger = etiket is None
            break
    if etiket is None and si and ci < len(satirlar[si - 1]):
        # üstteki etiketin değeri kendi satırında sağındaysa (yatay form) alttaki hücre onun değeri değil, sıradaki
        # etikettir: "Adres | Kavak Mah. …" altındaki "Proje Konusu" adres sanılmasın
        ust_satir = satirlar[si - 1]
        ust = ust_satir[ci]
        sagi_bos = all(v in (None, "") for v in ust_satir[ci + 1:ci + 2])
        # tablo gövdesi: hem bu hücrenin hem üstteki "etiket"in solunda bir değer varsa ikisi de alt alta iki veri
        # satırının hücresidir ("Vida | AD" altında "Boru | MT"; AD burada adettir). Form etiketi satırında tek başına ya
        # da başka etiketlerin yanında durur (12.11.2026 belge koşusu)
        ust_solu = next((x for x in reversed(ust_satir[:ci]) if x not in (None, "")), None)
        govde = sol_deger and ust_solu is not None and not (isinstance(ust_solu, str) and K.baslik_hucresi_mi(ust_solu))
        etiket = ust if isinstance(ust, str) and sagi_bos and not govde and K.etiket_mi(ust) else None
    if etiket is None:
        return mk.deger(v, adlar=adlar_ac, para=para)
    yazi = _excel_goster(v)
    m = mk.etiketli(etiket, yazi)
    if m == yazi and not isinstance(v, str):
        return mk.deger(v, adlar=adlar_ac, para=para)       # değişmediyse hücre türü (sayı, tarih) korunur
    return m


def _satir_ekle(ys, hucreler) -> None:
    """Satırı ekler. "=" ile başlayan yazı formül değil yazı olarak kalır: aslında yazı olan hücre temiz kopyada çalışan
    bir formüle (dış bağlantı, komut) dönüşmesin (22.12.2026)."""
    ys.append(hucreler)
    for c, v in enumerate(hucreler, 1):
        if isinstance(v, str) and v.startswith("="):
            ys.cell(ys.max_row, c).data_type = "s"


def excel_uret(veri, cikti: Path, mk: Maskeleyici, ayar) -> list:
    """Değerlerden YENİ çalışma kitabı. Başlığı kişisel veri gösteren sütun silinir (m.6 sütunu dâhil), ad sütunu
    [KİŞİ#n] olur; geri kalan tablo kullanılabilir kalır (KVKK m.4/2-ç ölçülülük)."""
    import openpyxl
    yeni = openpyxl.Workbook()
    yeni.remove(yeni.active)
    adlar_ac = mk.adlar
    for i, (ad, durum, satirlar) in enumerate(veri["sayfalar"], 1):
        baslik_satiri, kararlar, para = _excel_baslik(satirlar)
        para = _para_sutunlari(satirlar, baslik_satiri, para)
        ilk = baslik_satiri + 1 if kararlar else 0      # kararsız "başlık" veri satırı olabilir (başlıksız liste)
        icerik = K.icerik_ad_sutunlari({ci: [s[ci] for s in satirlar[ilk:] if ci < len(s)]
                                        for ci in range(max((len(s) for s in satirlar), default=0)) if ci not in kararlar})
        sayfa_adi = mk.metin(ad) if durum == "visible" else f"gizli sayfa {i}"
        ys = yeni.create_sheet(re.sub(r"[\[\]:*?/\\]", "-", sayfa_adi)[:31] or f"sayfa {i}")
        bolunmus = K.bolunmus_numaralar(satirlar)
        for si, satir in enumerate(satirlar):
            out = []
            for ci, v in enumerate(satir):
                karar = kararlar.get(ci)
                if ci in bolunmus.get(si, ()):          # kutulu form: hanesi ayrı hücrede duran numara
                    mk.sayac["bölünmüş numara"] += ci == min(bolunmus[si])
                    out.append("")
                elif baslik_satiri is not None and si == baslik_satiri and karar and karar[0] == "sil":
                    out.append(f"[silinen sütun: {karar[1]}]")
                    mk.sayac["silinen sütun"] += 1
                    mk.ozel_silinen += "m.6" in karar[1] or karar[1].startswith("ceza")
                elif baslik_satiri is not None and si > baslik_satiri and karar:
                    if karar[0] == "sil":
                        out.append(None if v is None else "")
                    else:
                        out.append(mk.etiket("KİŞİ", str(v), True) if v not in (None, "") else v)
                elif ci in icerik and K.icerik_ad_hucresi(v, icerik[ci]):
                    out.append(mk.etiket("KİŞİ", v, True))
                elif baslik_satiri is not None and si == baslik_satiri and kararlar:
                    out.append(mk.deger(v, adlar=adlar_ac, para=ci in para))      # başlık hücresi değer değildir
                else:
                    out.append(_excel_hucre(mk, satirlar, si, ci, v, adlar_ac, ci in para))
            _satir_ekle(ys, out)  # yorum, ad tanımı, pivot önbelleği, dış bağlantı, formül alınmaz
    # Hücrede durmayan yazı: metin kutusu, şema, grafik başlığı ve okunan görsellerin metni ayrı sayfaya yazılır
    ek_satirlar = []
    for tur, m in veri.get("ek") or []:
        if tur == "tablo":
            kararlar = sutun_kararlari(m)
            ek_satirlar += [["[silindi]" if (x := _tablo_hucresi(mk, kararlar, si, ci, s)) is None else x
                             for ci in range(len(s))] for si, s in enumerate(m)]
        elif m.strip():
            ek_satirlar.append([mk.satirli(m)])
    ek_satirlar += [[f"[görsel {no}] " + mk.satirli(m, ocr=True).strip()]
                    for no, m in enumerate((veri.get("gorsel") or {}).get("metinler") or [], 1)]
    if ek_satirlar:
        ys = yeni.create_sheet("Çizim ve görsel metinleri")
        for s in ek_satirlar:               # denetim karakteri hücreye yazılamaz (OCR kırıntısı)
            _satir_ekle(ys, [re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", " ", h) for h in s])
    if not yeni.worksheets:
        yeni.create_sheet("sayfa 1")
    yeni.properties.creator = ""
    yeni.properties.lastModifiedBy = ""
    yeni.save(cikti.with_suffix(".xlsx"))
    return [cikti.with_suffix(".xlsx")]


def _png_bayt(img) -> bytes:
    b = io.BytesIO()
    img.save(b, format="PNG")
    return b.getvalue()


# --- PDF metin katmanında tablo. Düz metinde sütun arası boşluk tek boşluğa iner: başlığı "Baba Adı", "Sicil No" olan
# sütunun değeri etiketsiz kalır ve hiçbir örüntüye uymaz (12.11.2026: PDF kişi listesinde baba adı ve sicil numarası
# sızdı). Sütunlar harflerin sayfadaki yerinden (belge.Sayfa.satir_parcalari) kurulur, hücreler Word ve Excel
# tablosuyla aynı kuraldan geçer. Kuşkuda satır silinir: sütuna oturmayan çok parçalı satır çıktıya girmez.
_BASLIK_IPUCU = re.compile(r"soyad|\badi\b|\bisim|telefon|\btel\b|gsm|\bcep\b|kimlik|\bt\.?c\.?\b|sicil|dogum|\bbaba|\banne"
                           r"|iban|hesap\s+n|adres|e-?posta|personel|katilimci|sendika|saglik|engel|hastalik|plaka")
_BASLIK_DEVAMI = frozenset("""no nosu numarasi numara soyadi soyad adi ad isim tarihi tarih yeri yer telefon telefonu kimlik
    sicil unvani unvan gorevi gorev adresi adres tc t.c t.c. gsm cep dogum baba anne es esi kan grubu medeni hali durumu
    iban hesap banka imza imzasi birimi birim e-posta eposta posta tutar tutari aciklama ve bilgileri bilgisi""".split())
TABLO_KOPMA = 3           # sütunlara oturmayan bekleyen satır: tablo bitti sayılır
TABLO_SAYFA_BASI = 12     # sayfa değişiminden sonra ilk oturan satıra kadar hoş görülen satır (üst bilgi, başlık)
TABLO_AYKIRI = 5          # sütunlara oturan ama sütunun türüne uymayan bekleyen satır: tablo bitti sayılır
_CUMLE_SOZU = frozenset("ve veya ile bu su bir her icin ise de da ki gibi kadar gore ya".split())
_TUR_RX = (("eposta", re.compile(r"e-?\s*posta|\bmail")), ("telefon", re.compile(r"telefon|\btel\b|gsm|\bcep\b|\bmobil\b")),
           ("numara", re.compile(r"kimlik\s+n[ou]|tckn|\bt\.?\s*c\.?\b|iban|vergi\s+(?:kimlik\s+)?n[ou]|\bvkn\b")))


def _baslik_adayi(parcalar) -> dict:
    """PDF satırı tablo başlığı mı? Dönüş: {sütun: karar} (başlık değilse boş). Ölçü (12.11.2026, belge ölçümü: iki
    yana yaslı cümle satırı ve "etiket : değer" satırı başlık sanıldı, altındaki metin tablo diye silindi):
    - en az iki harfli ve rakamsız parça; parçalar kısadır, değer taşımaz ("Telefon: 0312…"), iki noktayla bitmez;
    - cümle parçası değildir: virgülle, noktalı virgülle ya da cümle sonu noktasıyla bitmez, bağlaç tek başına durmaz;
    - parçalar büyük harfle başlar. Parçaların yarısı kişisel veri sütunu başlığıysa küçük harfli yazım da başlıktır
      ("ad | soyad | telefon");
    - en az biri kişisel veri sütunu başlığıdır."""
    metin = [m.strip() for _, _, m in parcalar]
    if len(metin) < 2 or any(len(m) > 40 or re.search(r"\d{3}|[:：][ \t]*\S", m) or m[-1:] in ":：,;"
                             or re.fullmatch(r"[:：;.,=>|\-–—]+", m) for m in metin):
        return {}
    harfli = [m for m in metin if re.search(r"[^\W\d_]", m)]
    if sum(1 for m in harfli if not re.search(r"\d", m)) < 2:
        return {}
    if any(K.katla(m) in _CUMLE_SOZU or (m.endswith(".") and len(m.split()[-1]) > 5) for m in harfli):
        return {}
    karar = K.satir_sutun_kararlari(metin)
    if not karar or (len(karar) >= 2 and len(karar) * 2 >= len(harfli)):
        return karar
    if any(re.search(r"[^\W\d_]", m).group(0).islower() and not re.match(r"e-?\s?(?:posta|mail)", K.katla(m))
           for m in harfli):
        return {}
    return karar


def _ust_yazi_ayir(parcalar, sutunlar=None):
    """Satırın öteki parçalarının üstüne binen parçayı (filigran, damga yazısı) ayırır: (kalan parçalar, üst yazı).
    Gerçek hücreler yan yana durur, yatayda örtüşmez. Örtüşen parça ancak en az iki parçaya ya da (tablo açıkken) en az
    üç sütuna biniyorsa üst yazıdır; kalanlar da örtüşüyorsa satıra dokunulmaz. Parçalar soldan sağa sıralı döner."""
    def biner(a, b):
        return min(a[1], b[1]) - max(a[0], b[0]) > 1.5

    parcalar = sorted(parcalar, key=lambda q: q[0])
    ust = []
    for i, a in enumerate(parcalar):
        komsu = sum(1 for j, b in enumerate(parcalar) if j != i and biner(a, b))
        if komsu >= 2 or (komsu and sutunlar and sum(1 for c in sutunlar if biner(a, c)) >= 3):
            ust.append(i)
    kalan = [q for i, q in enumerate(parcalar) if i not in ust]
    if not ust or not kalan or any(biner(a, b) for i, a in enumerate(kalan) for b in kalan[i + 1:]):
        return parcalar, ""
    return kalan, " ".join(parcalar[i][2] for i in ust)


def _sutun_turu(baslik, karar):
    """Kişisel veri sütununun değer türü: "kisi", "eposta", "telefon", "numara" ya da None (türü bilinmiyor)."""
    k = K.katla(baslik)
    if karar[0] == "kisi":
        return "kisi"
    bulunan = [ad for ad, rx in _TUR_RX if rx.search(k)]
    return bulunan[0] if len(bulunan) == 1 and not re.search(r"soyad|\badi?\b|\bisim", k) else None


def _tablo_turleri(t):
    """Başlığa göre kişisel veri sütunları ve değer türleri (başlık satırı her değiştiğinde yeniden)."""
    bas = t["satir"][0][2]
    karar = K.satir_sutun_kararlari(bas)
    t["hassas"] = set(karar)
    t["tur"] = {i: _sutun_turu(bas[i], k) for i, k in karar.items()}
    t["turlu"] = any(t["tur"].values())


def _ad_uyumu(s) -> int:
    """Ad sütunundaki hücre: 1 kişi adı olabilir (tanınan ad ya da bütün sözcükleri ad listesinde, sözlük dışında),
    -1 olamaz (rakamla başlıyor ya da bütün sözcükleri sıradan sözcük: "GİDERLER", "Personel Giderleri"), 0 belirsiz."""
    if re.match(r"\s*\d", s) or len(re.findall(r"\d", s)) >= 3:
        return -1
    soz = [x for x in (K.katla(y) for y in re.findall(r"[^\W\d_]+", s)) if len(x) >= 2]
    if not soz:
        return 0
    sik, nadir, soyad = K._ad_listeleri()
    siradan = [x not in sik and x not in nadir and x not in soyad and x not in K.YAYGIN_ADLAR and K.sozluk_sozcugu(x)
               for x in soz]
    return -1 if all(siradan) else 1 if not any(siradan) or K.tam_ad_mi(s) else 0


def _hucre_uyumu(tur, h, turlu) -> int:
    """Hücre sütununun türüne uyuyor mu? 1 uygun, -1 aykırı, 0 belirsiz (boş, "yok", bölünmüş değerin kuyruğu)."""
    s = h.strip()
    if K.katla(s).strip(" .-_/") in ("", "yok"):
        return 0
    if tur == "kisi":
        return _ad_uyumu(s)
    if tur == "eposta":
        return 1 if "@" in s else -1 if re.search(r"[\s,:;()]", s) or (len(s) >= 3 and s.isupper()) else 0
    if tur in ("telefon", "numara"):
        n = sum(c.isdigit() for c in s)
        if tur == "telefon" and re.search(r"\d,\d|%|\bTL\b|₺", s):
            return -1                                        # para tutarı, oran
        return 1 if n >= (7 if tur == "telefon" else 5) else 0 if n else -1
    return 0 if turlu else 1             # türü bilinmeyen sütun: türlü sütun varsa karar ona bırakılır


def _satir_uyumu(t, hucre) -> int:
    """Sütunlara oturan satır tablonun kişisel veri sütunlarına uyuyor mu? 1 uygun (uygun hücre aykırıdan az değil),
    -1 aykırı (bütçe satırı, sayfa altlığı, başka tablonun başlığı), 0 belirsiz (kişisel veri sütunları boş ya da zayıf)."""
    d = [_hucre_uyumu(t["tur"][i], hucre[i], t["turlu"]) for i in t["hassas"] if hucre[i].strip()]
    arti, eksi = d.count(1), d.count(-1)
    return 1 if arti and arti >= eksi else -1 if eksi else 0


def _baslik_eki(t, parcalar) -> bool:
    """Başlığın alt satırını başlığa katar (dikeyde ortalanmış ya da iki satıra bölünmüş başlık: "Adı" altında "Soyadı",
    "T.C. Kimlik" altında "No", üç sütunun altında "TELEFON  E-POSTA"). Her parça kapalı sözcük kümesinden, kişisel veri
    sütunu başlığı ya da en çok iki harflik bölünmüş hece olmalıdır; hiçbir sütuna binmeyen parça yeni sütun açar."""
    def ek_mi(m):
        k = K.katla(m).strip(" .:")
        if not k or len(m) > 25 or re.search(r"\d", m):
            return False
        return (len(k) <= 2 and k.isalpha()) or all(s.strip(".:") in _BASLIK_DEVAMI for s in k.split()) \
            or K.baslik_hucresi_mi(m)

    if t["devam"] >= 2 or not all(ek_mi(m) for _, _, m in parcalar):
        return False
    sutun, bas = [list(c) for c in t["sutun"]], list(t["satir"][0][2])
    for x0, x1, m in parcalar:
        ort = [i for i, (a, b) in enumerate(sutun) if min(x1, b) - max(x0, a) > 1.5]
        if len(ort) > 1:
            return False
        if ort:
            bas[ort[0]] = (bas[ort[0]] + " " + m).strip()
            sutun[ort[0]] = [min(sutun[ort[0]][0], x0), max(sutun[ort[0]][1], x1)]
        else:
            sutun.append([x0, x1])
            bas.append(m)
    sira = sorted(range(len(sutun)), key=lambda i: sutun[i][0])
    sutun, bas = [sutun[i] for i in sira], [bas[i] for i in sira]
    if any(sutun[i][1] > sutun[i + 1][0] - 0.5 for i in range(len(sutun) - 1)):
        return False
    t["sutun"], t["satir"][0], t["devam"] = sutun, (*t["satir"][0][:2], bas), t["devam"] + 1
    _tablo_turleri(t)
    return True


def _sutuna_oturt(parcalar, sutunlar, hassas):
    """Satır parçalarını sütunlara yerleştirir: (hücreler, genişlemiş sütunlar) | None (oturmadı).
    Parça örtüştüğü sütuna girer ve o sütunu genişletir (sola, sağa ya da ortaya yaslı hücre). İki sütuna birden
    uzanan parça yalnız ikisi de kişisel veri sütunu değilse birleşik hücre sayılır (satırda en çok bir kez: ikincisi
    düz yazı satırıdır); iki sütunun ortasında kalan parça komşularından biri kişisel veri sütunuysa ve yakınlığı
    belirgin değilse oturmamış sayılır."""
    hucre, yeni, birlesik = [""] * len(sutunlar), [list(c) for c in sutunlar], 0
    for x0, x1, m in parcalar:
        ort = [i for i, (a, b) in enumerate(sutunlar) if min(x1, b) - max(x0, a) > 1.5]
        genislet = True
        if len(ort) > 1:
            birlesik += 1
            if birlesik > 1 or any(i in hassas for i in ort):
                return None
            ort, genislet = ort[:1], False
        elif not ort:
            sol = max((i for i, c in enumerate(sutunlar) if c[1] <= x0 + 1.5), default=None)
            sag = min((i for i, c in enumerate(sutunlar) if c[0] >= x1 - 1.5), default=None)
            if sol is None and sag is None:
                return None
            if sol is None or sag is None:
                ort = [sag if sol is None else sol]
            else:
                ds, dg = x0 - sutunlar[sol][1], sutunlar[sag][0] - x1
                if (sol in hassas or sag in hassas) and min(ds, dg) * 2 > max(ds, dg):
                    return None
                ort = [sol if ds <= dg else sag]
        i = ort[0]
        hucre[i] = (hucre[i] + " " + m).strip()
        if genislet:
            yeni[i][0], yeni[i][1] = min(yeni[i][0], x0), max(yeni[i][1], x1)
    if any(yeni[i][1] > yeni[i + 1][0] - 0.5 for i in range(len(yeni) - 1)):
        return None
    return hucre, yeni


_SAYFA_NO = re.compile(r"(?i)^\s*(?:sayfa\s*(?::\s*)?)?\d{1,4}\s*(?:/|of|-)\s*\d{1,4}\s*$|^\s*sayfa\s*(?::\s*)?\d{1,4}\s*$")
_ALTLIK = re.compile(r"(?i)sistemce\s+üretil|e-?\s*imza|elektronik\s+imza|doğrulama\s+kod|belge\s+doğrula|"
                     r"turkiye\.gov\.tr|güvenli\s+elektronik")


def _sayfa_altligi(parcalar) -> bool:
    """Sütunlara oturmayan satır sayfa altlığı mı? Parçalardan biri yalnız sayfa numarasıdır ("3/9", "Sayfa 2") ya da
    satır altlık ifadesi taşır. Kişi satırı bu ölçüye girmez; girse de düz metin kuralıyla maskelenir."""
    if not isinstance(parcalar, list):
        return False
    return any(_SAYFA_NO.match(p or "") for p in parcalar) or bool(_ALTLIK.search(" ".join(parcalar)))


def _pdf_tablo_yapisi(sayfalar) -> dict:
    """{(sayfa, satır): ("satir", tablo, sıra) | ("baslik", tablo, None) | ("sil", tablo, None) | ("yok", tablo, None)}.
    Maskeleme yapmaz; yalnız hangi satırın hangi tablonun hangi hücrelerine oturduğunu belirler. Kaydı olmayan satır
    düz metindir. Tablo, sütunlarına oturan ve kişisel veri sütunlarının türüne uyan satırlarla sürer. Oturmayan ya da
    türe aykırı satır bekletilir: ardından uyan satır gelirse tablonun içindedir (oturmayan çok parçalı satır silinir,
    öteki tablo satırı olur); gelmezse tablo son uyan satırda bitmiştir ve bekleyenler düz metindir (sayfa altlığı,
    sonraki bölümün başlığı, bütçe tablosu; 12.11.2026, belge ölçümü: bunlar kişi tablosuna oturtulup silindi).
    En az iki hücreli uygun satırı olmayan, başlığının sütun kararı içerikle doğrulanamayan tablo hiç kurulmaz."""
    yer, tablolar, t = {}, [], None

    def bosalt():
        for bp, bl, hucre, n, ust, _ in t["bekleyen"]:
            if hucre is None:
                altlik = bp < pi and _sayfa_altligi(ust)          # önceki sayfanın sonunda kalan sayfa altlığı
                t["ek"].append((bp, bl, "sil" if n >= 2 and not altlik else None))
            else:
                t["satir"].append((bp, bl, hucre))
                if ust:
                    t["ust"][(bp, bl)] = ust
        t["bekleyen"] = []

    for pi, p in enumerate(sayfalar):
        parca = p.get("parca")
        if p.get("haric") or not parca or len(parca) != len(p["katman"].split("\n")):
            t = None                         # geometrisi olmayan sayfa tabloyu böler
            continue
        for li, ham in enumerate(parca):
            if not ham:
                continue
            if t is not None:
                ps, ust = _ust_yazi_ayir(ham, t["sutun"])
                if len(t["satir"]) == 1 and not t["bekleyen"] and _baslik_eki(t, ps):
                    t["ek"].append((pi, li, "yok"))          # başlığın alt satırı: metni başlık hücrelerine katıldı
                    continue
                o = _sutuna_oturt(ps, t["sutun"], t["hassas"])
                if o and [K.katla(h) for h in o[0]] == [K.katla(h) for h in t["satir"][0][2]]:
                    bosalt()
                    t["ek"].append((pi, li, "baslik"))       # sayfa başında yinelenen başlık satırı
                    t["sutun"], t["son_sayfa"] = o[1], pi
                    continue
                uyum = _satir_uyumu(t, o[0]) if o else None
                if _baslik_adayi(ps) and (not o or uyum == -1 or any(K.baslik_hucresi_mi(o[0][i]) for i in t["hassas"])):
                    t = None                                 # başka bir tablonun başlığı
                elif o:
                    dolu = any(o[0][i].strip() for i in t["hassas"])
                    if uyum == 1 or (uyum == 0 and dolu and all(b[5] == "notr" for b in t["bekleyen"])):
                        bosalt()
                        t["satir"].append((pi, li, o[0]))
                        if ust:
                            t["ust"][(pi, li)] = ust
                        t["sutun"], t["son_sayfa"] = o[1], pi
                        t["dogru"] = t["dogru"] or (uyum == 1 and sum(1 for h in o[0] if h.strip()) >= 2)
                        continue
                    t["bekleyen"].append((pi, li, o[0], len(ham), ust, "aykiri" if uyum == -1 else "notr"))
                    if sum(1 for b in t["bekleyen"] if b[5] == "aykiri") < TABLO_AYKIRI:
                        continue
                    t = None
                else:
                    # tek parçaya yapışmış satır (sütun arası dar) iki kişisel veri sütununa uzanıyorsa çok parçalı sayılır
                    genis = sum(1 for i in t["hassas"] if any(min(x1, t["sutun"][i][1]) - max(x0, t["sutun"][i][0]) > 1.5
                                                              for x0, x1, _ in ham)) >= 2
                    t["bekleyen"].append((pi, li, None, 2 if genis else len(ham), [m for _, _, m in ham], "kacan"))
                    if sum(1 for b in t["bekleyen"] if b[5] == "kacan") < (
                            TABLO_SAYFA_BASI if pi != t["son_sayfa"] else TABLO_KOPMA):
                        continue
                    t = None
            ps, ust = _ust_yazi_ayir(ham)
            if _baslik_adayi(ps) and not any(ps[i][1] > ps[i + 1][0] - 0.5 for i in range(len(ps) - 1)):
                t = {"sutun": [[x0, x1] for x0, x1, _ in ps], "devam": 0, "son_sayfa": pi, "dogru": False,
                     "satir": [(pi, li, [m for _, _, m in ps])], "bekleyen": [], "ek": [], "ust": {(pi, li): ust}}
                _tablo_turleri(t)
                tablolar.append(t)
    for t in tablolar:
        if len(t["satir"]) < 2 or not t["dogru"]:
            continue                         # uygun satırı yok: satırlar düz metin kuralıyla işlenir
        kararlar = sutun_kararlari([h for _, _, h in t["satir"]])
        if not kararlar and not kararlar.bolunmus:
            continue                         # başlık doğrulanmadı: satırlar düz metin kuralıyla işlenir
        t["karar"] = kararlar
        for si, (pi, li, _) in enumerate(t["satir"]):
            yer[(pi, li)] = ("satir", t, si)
        for pi, li, tur in t["ek"]:
            if tur:
                yer[(pi, li)] = (tur, t, None)
    return yer


def _pdf_sayfa_metni(pi, p, yer, mk: Maskeleyici) -> str:
    """Tablo taşıyan PDF sayfasının maskeli metni: tablo satırları hücre hücre ("a | b | c"), öteki satırlar düz metin."""
    out, duz = [], []

    def duz_bosalt():
        if duz:
            out.append(mk.satirli("\n".join(duz)))
            duz.clear()

    for li, satir in enumerate(p["katman"].split("\n")):
        y = yer.get((pi, li))
        if y is None:
            duz.append(satir)
            continue
        duz_bosalt()
        tur, t, si = y
        if tur == "satir":
            s = t["satir"][si][2]
            h = ["[silindi]" if (x := _tablo_hucresi(mk, t["karar"], si, i, s)) is None else x for i in range(len(s))]
            while h and not h[-1]:
                h.pop()
            out.append(" | ".join(h))
            if t["ust"].get((pi, li)):
                duz.append(t["ust"][(pi, li)])       # satırın üstüne binen filigran: düz metin kuralıyla
        elif tur == "baslik":
            out.append(" | ".join(t["satir"][0][2]))
        elif tur == "sil":
            mk.sayac["silinen satır"] += 1
            out.append("[tablo satırı sütunlara oturtulamadı; satır silindi]")
    duz_bosalt()
    return "\n".join(out)


def gorsel_uret(veri, cikti: Path, mk: Maskeleyici, ayar) -> list:
    """PDF ve fotoğraf: yalnız maskeli METİN üretilir (metin katmanı, yoksa OCR). Karartılmış görüntü üretilmez:
    OCR'ın kaçırdığı yazı, imza, mühür ya da fotoğraf görüntüde kalır ve "temiz" sanılıp eklenebilir (31.10.2026)."""
    try:
        yer = _pdf_tablo_yapisi(veri["sayfalar"])
    except Exception:
        yer = {}                             # geometri kurulamadı: bütün sayfalar düz metin kuralıyla işlenir
    tablolu = {pi for pi, _ in yer}
    metinler = [f"[SAYFA {i}: {p['haric']}; bu sayfanın metni temiz kopyaya alınmadı]" if p.get("haric")
                else _pdf_sayfa_metni(i - 1, p, yer, mk) if i - 1 in tablolu
                else mk.satirli(p["katman"]) if len(p["katman"].strip()) >= 20 else mk.satirli(p["ocr"], ocr=True)
                for i, p in enumerate(veri["sayfalar"], 1)]
    # form alanı cevapları ve notlar: etiketiyle birlikte maskelenir ("Adı Soyadı: …" bağlamı adı tanıtır)
    for i, p in enumerate(veri["sayfalar"]):
        if p.get("artik") and not p.get("haric"):
            metinler[i] += "\n\n[Sayfadaki görüntünün yazısı]\n" + mk.satirli(p["artik"], ocr=True)
        if p.get("form") and not p.get("haric"):
            metinler[i] += "\n\n[Form alanları ve notlar]\n" + "\n".join(
                mk.satirli(f"{e}: {v}" if e else v) for e, v in p["form"])
    txt = cikti.with_suffix(".txt")
    txt.write_text("\n\f\n".join(metinler), encoding="utf-8")
    return [txt]


def metin_uret(veri, cikti: Path, mk: Maskeleyici, ayar) -> list:
    txt = cikti.with_suffix(".txt")
    txt.write_text(mk.satirli(veri["metin"]), encoding="utf-8")
    return [txt]


def csv_oku(kaynak: Path) -> dict:
    """CSV: kodlama çözülür, ayraç (; , sekme |) sezilir; tablo okunamazsa düz metin gibi işlenir."""
    import csv as _csv
    m = metin_coz(kaynak.read_bytes())
    try:
        lehce = _csv.Sniffer().sniff(m[:5000], delimiters=";,\t|")
        satirlar = [list(x) for x in _csv.reader(io.StringIO(m), lehce)]
    except _csv.Error:
        lehce, satirlar = None, None
    return {"metin": m, "satirlar": satirlar, "ayrac": lehce.delimiter if lehce else None, "sinif_metni": m}


def csv_uret(veri, cikti: Path, mk: Maskeleyici, ayar) -> list:
    """Başlığı kişisel veri gösteren sütun Excel ve Word tablosundaki kuralla silinir ya da [KİŞİ#n] olur; satırda nadir ad
    tanınmasa da sütun başlığı yeter (09.11.2026 kırmızı takım: "Ad;Soyad" CSV'de listede olmayan ad sızdı)."""
    import csv as _csv
    satirlar = veri.get("satirlar")
    ayrac, kararlar = veri["ayrac"], None
    if not satirlar or len(satirlar) < 2 or max(len(x) for x in satirlar) < 2:
        # tek sütunlu liste ("Ad Soyad" ve altında adlar): ayraç yoktur, sütun kuralı yine geçerlidir (22.12.2026)
        satirlar, ayrac = [[x] for x in veri["metin"].splitlines() if x.strip()], ","
        if len(satirlar) < 2 or re.search(r"[;,\t|]", satirlar[0][0]):
            return metin_uret(veri, cikti, mk, ayar)
        # başlık ve tek değer: başlık satırı ölçüsü iki satırda çalışmaz, başlığın kendisine bakılır
        kararlar = sutun_kararlari(satirlar) or (K.satir_sutun_kararlari(satirlar[0]) if len(satirlar) == 2 else {})
        if not kararlar:
            return metin_uret(veri, cikti, mk, ayar)
    if kararlar is None:
        kararlar = sutun_kararlari(satirlar)
    mk.csv_ayrac = ayrac                         # çıkış kapısı çıktıyı aynı ayraçla hücrelere böler
    b = io.StringIO()
    w = _csv.writer(b, delimiter=ayrac, lineterminator="\n")
    for si, x in enumerate(satirlar):
        w.writerow([_tablo_hucresi(mk, kararlar, si, i, x) or "" for i in range(len(x))])
    y = cikti.with_suffix(".csv")
    y.write_text(b.getvalue(), encoding="utf-8")
    return [y]


TURLER = {   # uzantı → (kısa ad, okuyucu, üretici)
    ".docx": ("word", word_oku, word_uret), ".pptx": ("sunum", sunum_oku, sunum_uret),
    ".xlsx": ("excel", excel_oku, excel_uret), ".xlsm": ("excel", excel_oku, excel_uret),
    # şablon ve makrolu kitap da değerlerden yeniden üretilir: çıktı her zaman makrosuz .xlsx (08.12.2026)
    ".xltx": ("excel", excel_oku, excel_uret), ".xltm": ("excel", excel_oku, excel_uret),
    ".udf": ("udf", udf_oku, word_uret),
    ".pdf": ("pdf", gorsel_oku, gorsel_uret), ".txt": ("metin", metin_oku, metin_uret),
    ".csv": ("csv", csv_oku, csv_uret),
    **{u: ("gorsel", gorsel_oku, gorsel_uret) for u in (".jpg", ".jpeg", ".png", ".tif", ".tiff")},
}


# ------------------------------------------------------------------ 5) çıkış kapısı (fail-closed)
YASAK_PARCA = re.compile(r"(^|/)(media|embeddings|comments|externalLinks|pivotCache|activeX|vbaProject)", re.I)


_KAPI_TURLERI = ("TC", "IBAN", "GSM", "E-POSTA", "KART")
# Yazı taşımayan biçim parçaları: ikinci geçişe girmez (örüntü denetimi bunlarda da yapılır)
_BICIM_PARCASI = re.compile(r"(?:^|/)(?:styles|stylesWithEffects|settings|fontTable|webSettings|numbering|theme\d*)\.xml$"
                            r"|^\[Content_Types\]\.xml$|^docProps/|\.rels$")
_BIRIM_SONU = re.compile(r"</(?:w:p|a:p|si|c|row|text|comment)>")
_BIRIM_ICI = [(re.compile(r"<(?:w|a):br\b[^>]*/>|<w:cr\b[^>]*/>"), "\n"), (re.compile(r"<w:tab\b[^>]*/>"), "\t")]
_SAYFA_ADI = re.compile(r'<sheet\b[^>]*?\bname="([^"]*)"')


def _xml_birimleri(veri: bytes) -> list:
    """Çıktı XML'inin metin birimleri: her paragraf, her hücre, her ortak dize ayrı birimdir (maskeleyici de bu
    birimleri tek tek görmüştür). Paragraf içi satır sonu ve sekme korunur; öteki etiketler sözcüğü bölmeden silinir."""
    asil = veri.decode("utf-8", errors="replace")
    birimler = []
    for b in _BIRIM_SONU.split(asil):
        for rx, yerine in _BIRIM_ICI:
            b = rx.sub(yerine, b)
        birimler.append(html.unescape(re.sub(r"<[^>]+>", "", b)))
    return birimler + [html.unescape(m.group(1)) for m in _SAYFA_ADI.finditer(asil)]


def _csv_birimleri(metin: str, ayrac) -> list:
    """CSV çıktısının hücreleri; ayraç bilinmiyorsa sezilir, sezilemezse satırlar."""
    import csv as _csv
    try:
        if not ayrac:
            ayrac = _csv.Sniffer().sniff(metin[:5000], delimiters=";,\t|").delimiter
        return [h for satir in _csv.reader(io.StringIO(metin), delimiter=ayrac) for h in satir]
    except _csv.Error:
        return metin.split("\n")


def _icerik_kontrol(metin: str, yer: str, ocr=False, mk=None, birimler=None) -> list:
    """mk verilirse ikinci geçiş de yapılır: maskeleyicinin kendi kuralları çıktıya yeniden uygulanır. Maskeden geçmeden
    yazılmış bir parça (yeni bir üretici yolu, unutulmuş bir alan) ad, adres ya da etiketli değer taşıyorsa burada
    yakalanır (12.11.2026). birimler: maskeleyicinin gördüğü parçalar; verilmezse satırlar ve " | " ile ayrılmış hücreler."""
    # NUL ya da çok sayıda çözülemeyen karakter: kodlaması anlaşılmamış metin örüntüyle taranamaz (fail-closed)
    s = [f"{yer}: çözülemeyen karakter"] if "\x00" in metin or metin.count("\ufffd") > 3 else []
    metin = K.gorunmez_temizle(unicodedata.normalize("NFKC", metin))   # görünmez karakterle bölünmüş numara geçmesin
    s += [f"{yer}: {b[2]}" for b in K.bulgular(metin, ocr) if b[2] in ("TC", "IBAN", "GSM", "E-POSTA", "KART")]
    # "kimlik belgesi" belge türü kararıdır, asıl belgenin tamamında verilir; çıktının tek parçasında yeniden sorulmaz
    s += [f"{yer}: KIRMIZI içerik ({k})" for k, _, _ in K.kirmizi_sebepleri(metin) if k != "kimlik belgesi"]
    if mk is not None:
        satir_birimi = birimler is None
        if birimler is None:
            birimler = [h for satir in metin.split("\n") for h in satir.split(" | ")]
        kalan = Counter(t for i, b in enumerate(birimler)
                        for t in mk.kalinti(b, ocr, birimler[i + 1] if satir_birimi and i + 1 < len(birimler) else None)
                        if t not in _KAPI_TURLERI)
        s += [f"{yer}: maskelenmemiş {t} kaldı ({n} yerde)" for t, n in sorted(kalan.items())]
    return s


def cikis_kapisi(yol: Path, mk=None) -> list:
    """Gönderilecek dosyada kalıntı var mı? Boş liste = temiz. Herhangi bir sorun = sebep listesi.
    mk: belgeyi maskeleyen Maskeleyici. Verilirse çıktının metni aynı kurallarla ikinci kez taranır (ad, adres,
    etiketli değer, özel terim); verilmezse yalnız örüntülü numaralar ve KIRMIZI içerik aranır."""
    sebep = []
    uz = yol.suffix.lower()
    try:
        if uz in (".docx", ".xlsx", ".pptx"):
            with zipfile.ZipFile(yol) as z:
                for n in z.namelist():
                    veri = z.read(n)
                    if YASAK_PARCA.search(n):
                        sebep.append(f"yasak iç parça: {n}")
                    elif n.endswith((".xml", ".rels")):
                        ham = veri.decode("utf-8", errors="replace")
                        # &#350; gibi sayısal karakter kodları çözülmeden taranırsa kodla yazılmış numara kapıdan geçer
                        # paragraf sonu satır sonu olur (_xml_duz): damga ve madde başlığı satır başında aranır
                        ikinci = mk if mk is not None and not _BICIM_PARCASI.search(n) else None
                        sebep += _icerik_kontrol(_xml_duz(veri), n, mk=ikinci,
                                                 birimler=_xml_birimleri(veri) if ikinci else None)
                        sebep += [f"{n}: {b[2]} (öznitelik)" for b in K.bulgular(html.unescape(ham))
                                  if b[2] in ("TC", "IBAN", "E-POSTA", "GSM", "TELEFON")]
                    elif not n.endswith("thumbnail.jpeg"):           # python-docx şablonunun sabit önizlemesi
                        sebep.append(f"beklenmeyen ikili parça: {n}")
        elif uz == ".pdf":
            with Belge.ac(yol) as d:
                if d.ek_adlari():
                    sebep.append("gömülü ek dosyası var")
                if any(v for k, v in d.meta().items() if k not in ("Producer", "Creator", "CreationDate", "ModDate")):
                    sebep.append("meta veri dolu")
                for i, s in enumerate(d, 1):
                    if s.metin().strip():
                        sebep.append(f"sayfa {i}: metin katmanı var (düz görüntü olmalı)")
                    if s.notlar():
                        sebep.append(f"sayfa {i}: açıklama/form alanı var")
                    sebep += _icerik_kontrol(_ocr(s), f"sayfa {i} görüntüsü")
        elif uz == ".png":
            with gorsel_ac(yol) as img:
                if img.getexif() or set(img.info) - {"dpi"}:
                    sebep.append(f"görüntü meta verisi var: {sorted(img.info)}")
            with Belge.ac(yol) as d:
                for s in d:
                    sebep += _icerik_kontrol(_ocr(s), "görüntü")
        elif uz in (".txt", ".csv"):
            metin = yol.read_text(encoding="utf-8")
            sebep += _icerik_kontrol(metin, "metin", mk=mk, birimler=_csv_birimleri(
                metin, getattr(mk, "csv_ayrac", None)) if uz == ".csv" and mk is not None else None)
        else:
            sebep.append(f"kapının tanımadığı tür: {uz}")
    except Exception as e:                                       # okunamayan çıktı temiz sayılmaz
        sebep.append(f"çıktı denetlenemedi: {e.__class__.__name__}")
    return sebep


# ------------------------------------------------------------------ 6) tek dosyanın işlenmesi
def program_ozeti() -> str:
    """Program + kural dosyasının birlikte özeti: biri değişirse özet değişir."""
    h = hashlib.sha256()
    for p in (PROGRAM, PROGRAM.parent / "kurallar.py"):
        h.update(p.read_bytes())
    return h.hexdigest()


def _bos_sayfa(pix) -> bool:
    """Sayfa boş mu (taranmış belgenin arka yüzü gibi)? Koyu piksel binde 5'ten az VE ton dağılımı düz olmalı;
    bulanık yazı koyu piksel üretmez ama tonu dalgalandırır, boş sayılmaz (şüphede okunamadı sayılır)."""
    from PIL import ImageFilter, ImageStat
    img = pix.convert("L")
    koyu = sum(img.point(lambda v: 255 if v < 128 else 0).histogram()[255:])
    if koyu >= 0.005 * img.width * img.height or ImageStat.Stat(img).stddev[0] >= 6:
        return False
    # bölge ölçüsü: sayfanın küçük bir bölümündeki bulanık yazı bütün sayfanın tonunu az oynatır (09.11.2026: A4 PDF'te
    # bulanık kimlik satırı boş sayıldı, belge boş metinle "tamam" geçti). Küçültülüp tozdan arındırılan sayfa 8 × 8
    # bölgeye ayrılır; tonu dalgalanan tek bölge varsa sayfa boş değildir (şüphede okunamadı sayılır).
    k = img.copy()
    k.thumbnail((400, 400))
    k = k.filter(ImageFilter.MedianFilter(3))
    w, h = k.size
    for i in range(8):
        for j in range(8):
            b = k.crop((i * w // 8, j * h // 8, (i + 1) * w // 8, (j + 1) * h // 8))
            if b.width and b.height and ImageStat.Stat(b).stddev[0] >= 6:
                return False
    return True


def isle(kaynak, cikis: Path = None, kuru: bool = False, ayar=None, duzelt=None) -> dict:
    """Belgeyi işler (ayrıntı _isle). Toplu işte tek belgenin beklenmeyen hatası (bellek yetmemesi dâhil) sıradakileri
    durdurmaz: belge "red" olur, ileti hatanın yalnız türünü taşır (içerik sızmasın). 22.11.2026: hedef klasör dosya
    olduğunda, sürücü yokken ya da yazma izni yokken hata pencereye kadar çıkıyordu."""
    cikis = TEMIZ if cikis is None else cikis    # varsayılan çağrı anında okunur (temiz_klasoru_yenile sonrası)
    try:
        return _isle(kaynak, cikis, kuru, ayar, duzelt)
    except MemoryError:
        return {"durum": "red", "sebep": [okuma_hatasi(MemoryError(), Path(kaynak))], "cikti": []}
    except OSError as e:
        return {"durum": "red", "cikti": [], "sebep": [
            f"temiz kopya klasörü kullanılamıyor ({e.__class__.__name__}): klasör yolu bir dosyayı gösteriyor, sürücü "
            "takılı değil ya da yazma izni yok. Ayardaki temiz_klasor yolunu denetleyin"]}
    except Exception as e:
        return {"durum": "red", "sebep": [f"beklenmeyen hata: {e.__class__.__name__}"], "cikti": []}


def _isle(kaynak, cikis: Path = None, kuru: bool = False, ayar=None, duzelt=None) -> dict:
    """Dönüş: {"durum": "tamam"|"kismi"|"deneme"|"kirmizi"|"yazisiz"|"red", "sinif", "sebepler", "sebep", "cikti", "sayim",
    "uyari", "eksik"}. kismi: çok sayfalı belgede okunamayan/yazısız sayfa metne alınmadı, okunan sayfalar çıktıda.
    Asıl dosyaya dokunulmaz. Temiz kopya YALNIZ "tamam" ve "kismi" durumunda cikis klasörüne yazılır; KIRMIZI ve red
    durumunda hiçbir dosya yazılmaz, sebep pencerede gösterilir. kuru=True: deneme, hiçbir dosya yazılmaz,
    yalnız sınıf, sayım ve uyarılar döner. ayar: belge sınıfını ("SARI"…) alıp Maskeleyici döndüren işlev; programı
    kütüphane olarak çağıran hatlar kendi ayarını verir, programın penceresi vermez. duzelt: önizlemedeki elle düzeltme,
    {"terimler": [ayrıca maskelenecek], "acik": {maskesi kaldırılan (tür, değer)}}; verilirse sonuç "degerler" (etiket →
    değerler) taşır. Bu eşleme yalnız açık pencerenin belleğindedir, diske ve günlüğe yazılmaz."""
    kaynak, cikis = Path(kaynak), Path(TEMIZ if cikis is None else cikis)
    kismi = []          # çok sayfalı belgede metne alınmayan sayfaların bildirimi (durum "kismi")
    if kaynak.is_dir():
        return {"durum": "red", "sebep": ["bu bir klasör; içindeki dosyalar tek tek işlenir (pencereye bırakın)"]}
    # WhatsApp gibi uygulamalar bırakma anında yolu bildirir, dosyayı birkaç saniye sonra yazar: kısa süre beklenir
    for _ in range(16):
        if kaynak.is_file():
            break
        time.sleep(0.5)
    if not kaynak.is_file():
        return {"durum": "red", "sebep": ["dosya diskte yok. WhatsApp ya da tarayıcıdan sürüklendiyse önce kaydedin (WhatsApp: İndir / Farklı kaydet), "
                                          "sonra dosyayı Dosya Gezgini klasöründen sürükleyin"]}
    tur = TURLER.get(kaynak.suffix.lower())
    if kaynak.suffix.lower() == ".eyp":     # dosyalari_ac paketi açamadıysa buraya gelir
        return {"durum": "red", "sebep": ["e-Yazışma paketi açılamadı: paket bozuk, çok büyük ya da içinde okunabilir "
                                          "belge yok. Üst yazıyı ve ekleri EBYS'den ayrı ayrı indirip bırakın"]}
    if kaynak.suffix.lower() == ".zip":     # dosyalari_ac zip'i açamadıysa ya da zip içinde ikinci kez zip varsa
        return {"durum": "red", "sebep": ["zip açılamadı: dosya bozuk, parolalı, çok büyük, boş ya da iç içe çok katlı "
                                          "zip. Zip'i Dosya Gezgini ile bir klasöre çıkarıp klasörü bırakın"]}
    if not tur:
        return {"durum": "red", "sebep": [f"desteklenmeyen tür: {kaynak.suffix or 'uzantısız'} (.xls ya da .xlsb ise Excel'de .xlsx olarak kaydedin)"]}
    kisa, okuyucu, uretici = tur
    # ayar ve özel terim dosyası okunamıyorsa belge işlenmez: kullanıcının maskelenmesini istediği terim sessizce düşmesin
    try:
        if sorun := K.ayar_sorunu():
            raise K.AyarHatasi(sorun)
        K.ozel_terimler()
    except K.AyarHatasi as e:
        return {"durum": "red", "sebep": [f"{e}. Dosyayı düzeltin ya da silin, sonra belgeyi yeniden bırakın."]}
    if kaynak.stat().st_size == 0:
        return {"durum": "red", "sebep": ["dosya boş (0 bayt): içinde temiz kopyası çıkarılacak bir şey yok"]}
    try:
        if kaynak.suffix.lower() in (*_OOXML, ".udf"):          # PDF sonundaki zip imzası yanlış alarm vermesin
            with zipfile.ZipFile(kaynak) as z:
                zip_siniri(z)
        veri = okuyucu(kaynak)
    except (Exception, MemoryError) as e:
        return {"durum": "red", "sebep": [okuma_hatasi(e, kaynak)]}

    # --- karar: KIRMIZI belge hiç gönderilmez. Excel'de m.6 "içerik" düzeyi sütun silinerek kurtarılabilir.
    sinif = K.siniflandir(veri["sinif_metni"], kaynak.name)
    if sinif["sinif"] == "KIRMIZI" and not (kisa == "excel" and not K.kirmizi_sebepleri(
            veri["sinif_metni"] + "\n" + kaynak.name, duzey="belge")):
        return {"durum": "kirmizi", "sinif": "KIRMIZI", "sebepler": sinif["sebepler"], "cikti": [], "sayim": {}}
    # --- okunamayan görüntü: metin katmanı olmayan sayfada OCR kırıntı üretmişse içerik bilinmiyordur, gönderilmez
    if kisa in ("gorsel", "pdf"):
        sorunlu = [(i, p) for i, p in enumerate(veri["sayfalar"], 1)
                   if p.get("artik_agir") or len(p["katman"].strip()) < 20
                   and not p.get("guvenilir", K.ocr_guvenilir(p["ocr"])) and not p.get("bos")]
        # yazısız görsel (saha fotoğrafı) okunamayan belgeden AYRI bildirilir; ikisi de temiz sayılmaz, dosya yazılmaz
        yazisiz = [i for i, p in sorunlu if p.get("yazi") is False]
        okunamayan = [i for i, p in sorunlu if p.get("yazi") is not False]
        dolu = [i for i, p in enumerate(veri["sayfalar"], 1)
                if len(p["katman"].strip()) >= 20 or not p.get("bos")]
        sebep = []
        if okunamayan:
            sebep.append(f"sayfa {_sayfa_listesi(okunamayan)}: görüntüdeki yazı güvenilir okunamadı (fotoğraf "
                         "bulanık, eğik, parlak ya da el yazısı olabilir). Belgeyi düz ve net tarayıp yeniden deneyin.")
        if yazisiz:
            sebep.append(f"sayfa {_sayfa_listesi(yazisiz)}: görselde okunabilir yazı yok (saha fotoğrafı gibi). "
                         "Program görüntüden yalnız yazı çıkarır; görselde yüz, araç plakası, ev ya da kişi bulunabilir. "
                         "Görseli elle kontrol edin.")
        if yazisiz and not okunamayan and yazisiz == dolu:
            return {"durum": "yazisiz", "sinif": sinif["sinif"], "cikti": [], "sayim": {}, "sebep": sebep}
        if kisa == "gorsel" and not dolu:
            # tek görsel tümüyle boş (düz renk): çıktı olarak boş metin üretmek kullanıcıyı yanıltır; yazısız sayılır
            return {"durum": "yazisiz", "sinif": sinif["sinif"], "cikti": [], "sayim": {}, "sebep": [
                "görsel boş ya da düz renk görünüyor; okunacak yazı yok. Görseli elle kontrol edin."]}
        okunan = [i for i in dolu if i not in okunamayan and i not in yazisiz]
        if 1 in okunamayan and okunan:
            # Kapak sayfası yazı taşıyıp okunamıyorsa belgenin türü ve damgası bilinmez (soruşturma başlığı, gizlilik
            # derecesi çoğu kez yalnız kapaktadır): okunan ek sayfalar da çıkarılmaz (12.11.2026 bağımsız denetim)
            sebep.insert(0, "ilk sayfa okunamadı: belgenin türü ve gizlilik derecesi bilinemiyor, öteki sayfalar da çıkarılmadı.")
        cogu = bool(okunan) and len(okunamayan) > len(okunan)
        if cogu:
            # Yazı taşıdığı hâlde okunamayan sayfa okunandan çoksa "kısmi" kopya belgenin küçük bir parçasıdır; tamamı
            # sanılıp yapay zekâ aracına verilirse eksik belge üzerinden iş yapılır (12.11.2026)
            sebep.insert(0, f"belgenin çoğu okunamadı ({len(okunamayan)} sayfa okunamadı, {len(okunan)} sayfa okundu): "
                            "temiz kopya üretilmedi.")
        if sebep and okunan and len(veri["sayfalar"]) > 1 and 1 not in okunamayan and not cogu:
            # çok sayfalı belgede okunamayan ya da yazısız sayfa belgenin tamamını durdurmaz (09.11.2026: gerçek
            # ölçüm setinde belgelerin bir bölümü yalnız kâğıda basılmış fotoğraf, çizim ya da harita sayfası yüzünden
            # reddediliyordu). O sayfanın metni çıktıya HİÇ girmez, yerine bilgi notu yazılır; sızan bir şey olmaz.
            # Sınıf kararı yine bütün sayfaların okunan metniyle verilmiştir (KIRMIZI belge yukarıda durdu).
            for i in okunamayan:
                veri["sayfalar"][i - 1]["haric"] = "görüntüdeki yazı güvenilir okunamadı"
            for i in yazisiz:
                veri["sayfalar"][i - 1]["haric"] = "okunabilir yazı yok (fotoğraf, çizim ya da harita)"
            eksik = sorted(okunamayan + yazisiz)
            kismi = [f"sayfa {', '.join(map(str, eksik))} metne alınmadı (okunan {len(okunan)} sayfa çıktıda). "
                     "Eksik sayfayı gerekiyorsa düz ve net tarayıp ayrıca deneyin; görselleri elle kontrol edin."]
        elif sebep:
            return {"durum": "red", "sinif": sinif["sinif"], "cikti": [], "sebep": sebep}
    # --- gömülü görsel, şema, gömülü dosya: metne alınamayan içerik sessizce düşmez (12.11.2026)
    g = veri.get("gorsel")
    if g and veri.get("govde_bos") and not g["metinler"]:
        if g["say"]["okunamadi"] or g["say"]["bicim"]:
            return {"durum": "red", "sinif": sinif["sinif"], "cikti": [], "sebep": [
                "belgede yazı yok; gömülü görseldeki yazı da güvenilir okunamadı (bulanık, eğik ya da el yazısı olabilir). "
                "Görseli düz ve net tarayıp ayrıca deneyin."]}
        if g["say"]["yazisiz"]:
            return {"durum": "yazisiz", "sinif": sinif["sinif"], "cikti": [], "sayim": {}, "sebep": [
                "belge yalnız görsel taşıyor ve görselde okunabilir yazı yok. Program görüntüden yalnız yazı çıkarır; "
                "görselde yüz, araç plakası, ev ya da kişi bulunabilir. Görseli elle kontrol edin."]}
    if veri.get("govde_bos") and not (g and g["metinler"]):
        return {"durum": "red", "sinif": sinif["sinif"], "cikti": [], "sebep": [
            "belgede okunabilir yazı bulunamadı; boş temiz kopya üretilmedi. Belge boş değilse Office'te açıp yeniden "
            "kaydedin (Farklı kaydet, .docx / .xlsx / .pptx), sonra bırakın."]}
    kismi = kismi + list(veri.get("eksik") or [])
    kirmizi_asil = None
    if sinif["sinif"] == "KIRMIZI":      # Excel, m.6 sütunu silinerek kurtarılıyor: kişisel veri belgesi gibi işlenir
        kirmizi_asil = sinif["sebepler"]
        sinif = {"sinif": "SARI", "sebepler": [("m.6 sütunu silindi", d, i) for _, d, i in sinif["sebepler"]]}

    # Seçenek yok (31.10.2026 kararı): kişi adları her belgede maskelenir.
    # Kurum personelinin adı (master'da kayıtlı) kalır; ancak SARI belgede (bordro, özlük, izin, personel listesi)
    # ad + maaş/izin birleşimi riskli olduğundan kurum personelinin adı da maskelenir (ölçülülük, KVKK m.4/2-ç).
    # Dolaylı tanımlayıcı uyarısı (Rehber, k-anonimlik): tek kişilik unvan SARI belgede silinir, 2 kişilik unvan bildirilir
    nadir = K.nadir_unvanlar(veri["sinif_metni"])
    uyari = [f"unvan '{u}' kurumda {n} kişide: adı maskeli belgede kişiyi gösterebilir"
             + (" (SARI belgede silindi)" if n <= 1 and sinif["sinif"] == "SARI" else "") for u, n in nadir]
    if sinif["sinif"] == "SARI":
        n = len(K._kurum_kisileri())
        uyari.append("SARI belge: ad maskeli olsa da unvan + birim + tarih birleşimi kişiyi gösterebilir"
                     + (f" (kurum {n} kişi); " if n else "; ") +
                     "gerekmeyen sütun ve satırı belgeden çıkarın")
    if kisa in ("gorsel", "pdf"):
        kesik = [i for i, p in enumerate(veri["sayfalar"], 1) if p.get("kesildi") and p.get("guvenilir")]
        if kesik:
            uyari.append(f"sayfa {_sayfa_listesi(kesik)}: okuma süresi doldu, sayfa eksik okunmuş olabilir; bilgisayar yoğun "
                         "değilken yeniden deneyin ya da temiz kopyayı asıl belgeyle karşılaştırın")
        atlanan = [i for i, p in enumerate(veri["sayfalar"], 1)
                   if p.get("guvenilir") and p.get("kapsam", 1.0) < YG_KAPSAMA and i not in kesik]
        if atlanan:
            uyari.append(f"sayfa {_sayfa_listesi(atlanan)}: sayfadaki yazının bir bölümü okunamadı (el yazısı, imza, kaşe ya da silik satır olabilir); "
                           "temiz kopyayı asıl belgeyle karşılaştırın")
        resimli = [i for i, p in enumerate(veri["sayfalar"], 1)
                   if p.get("artik_okunamadi") and not p.get("artik_agir") and p.get("gorsel_payi", 0) >= ARTIK_PAYI]
        if resimli:
            uyari.append(f"sayfa {_sayfa_listesi(resimli)}: sayfanın metni alındı, sayfadaki görüntünün yazısı okunamadı "
                         "(fotoğraf, çizim ya da taranmış ek olabilir); temiz kopyayı asıl belgeyle karşılaştırın")
        if _cv() is None and any(len(p["katman"].strip()) < 20 for p in veri["sayfalar"]):
            uyari.append("görüntü işleme kitaplığı (OpenCV) yüklenemedi: okunmayan satır olup olmadığı ölçülemedi, temiz "
                         "kopyayı asıl belgeyle karşılaştırın")
        for i, p in enumerate(veri["sayfalar"], 1):
            ozet = K.okunaksiz_ozeti(K.okunaksiz_isaretle(p.get("ocr") or p.get("artik") or "")) if p.get("guvenilir") else ""
            if ozet:
                uyari.append(f"sayfa {i}: {ozet} (el yazısı olabilir); temiz kopyada işaretlendi, değeri asıl belgeden alın")
        ikinci = [i for i, p in enumerate(veri["sayfalar"], 1) if p.get("ikinci") and p.get("guvenilir")]
        if ikinci:
            uyari.append(f"sayfa {_sayfa_listesi(ikinci)}: ikinci yazı tanıma motoruyla okundu; bu motor harfleri daha sık yanlış okur ve yanlış okunan "
                           "ad maskelenmeyebilir. Temiz kopyayı asıl belgeyle satır satır karşılaştırın")
    uyari += list(veri.get("bilgi") or [])
    mk = ayar(sinif["sinif"]) if ayar else Maskeleyici(
        adlar=True, kurum_kalsin=sinif["sinif"] != "SARI", terimler=K.ozel_terimler(), nadir_unvan=sinif["sinif"] == "SARI",
        dosya_no=K.ayarlar().get("dosya_no") is True)
    if hasattr(mk, "girdi"):
        mk.girdi(veri["sinif_metni"])
    if duzelt is not None:
        mk.terimler += duzelt.get("terimler", [])
        mk.acik |= duzelt.get("acik", set())
        mk.degerler = {}
    tarih = date.today().isoformat()
    cikis.mkdir(parents=True, exist_ok=True)
    sira = 1 + max([int(m.group(1)) for p in cikis.iterdir() if (m := re.match(rf"{tarih}-(\d{{3,}})-", p.name))],
                   default=0)
    ad = f"{tarih}-{sira:03d}-{kisa}"            # asıl ad (kişi adı taşıyabilir) kullanılmaz
    with tempfile.TemporaryDirectory(prefix="kvkk-tarama-") as gecici:
        try:
            ciktilar = uretici(veri, Path(gecici) / ad, mk, {"kaynak_uzanti": kaynak.suffix.lower()})
            sebep = [s for c in ciktilar for s in cikis_kapisi(c, mk)]
            # Belge içi ad yayılımı: ad belgenin sonunda tanındıysa (imza bloğu, "Hazırlayan: …", ad sütunu) önceki
            # yerlerdeki açık yazımı kapı kalıntı olarak görür. Üretim, adlar baştan bilinerek yinelenir (en çok iki kez);
            # kalıntı sürerse belge verilmez.
            for _ in range(2):
                if not (hasattr(mk, "yeniden") and mk.yeniden(sebep)):
                    break
                mk = mk.yayilimli()
                ciktilar = uretici(veri, Path(gecici) / ad, mk, {"kaynak_uzanti": kaynak.suffix.lower()})
                sebep = [s for c in ciktilar for s in cikis_kapisi(c, mk)]
        except Exception as e:           # hata iletisi belge içeriği taşıyabilir: yalnız hatanın türü yazılır
            sebep = [f"üretilemedi: {e.__class__.__name__}"]
        # Özel nitelikli işaret sütun başlığında değil de dosya adında, sayfa adında ya da yorumdaysa silinecek sütun
        # yoktur; liste "kimlerin" o veriyle ilgili olduğunu yine gösterir, kurtarma yolu kapalıdır (12.11.2026 denetim)
        if kirmizi_asil and not sebep and not getattr(mk, "ozel_silinen", 0):
            return {"durum": "kirmizi", "sinif": "KIRMIZI", "sebepler": kirmizi_asil, "cikti": [], "sayim": {}}
        if sebep:
            if any("KIRMIZI içerik" in s for s in sebep):  # sütun silindikten sonra hâlâ m.6 izi: kırmızıya döner
                return {"durum": "kirmizi", "sinif": "KIRMIZI", "cikti": [], "sayim": {},
                        "sebepler": [("özel nitelikli içerik kaldı", "KVKK m.6/1", "çıkış kapısı")]}
            return {"durum": "red", "sebep": sebep, "sayim": dict(mk.sayac), "sinif": sinif["sinif"], "cikti": []}
        # Taranmış sayfada imza bölümü var ama hiçbir ad maskelenmedi: el yazısı ad bozuk okunup kaçmış olabilir. Boş form
        # şablonu da böyle görünür; bu yüzden durdurmaz, uyarır (30.11.2026 izlem formu vakası)
        if kisa in ("gorsel", "pdf") and not mk.sayac.get("KİŞİ") and any(
                K.imza_basligi_mi(x) for p in veri["sayfalar"]
                for x in (p.get("artik", "") if len(p["katman"].strip()) >= 20 else p["ocr"] or "").splitlines()):
            uyari.append("taranmış sayfada imza bölümü var ama hiçbir ad maskelenmedi: el yazısı ad yanlış okunup açık kalmış "
                         "olabilir. İmza bölümünü asıl belgeyle karşılaştırın")
        if kuru:                                              # deneme: geçici klasörle birlikte silinir
            return {"durum": "deneme", "sinif": sinif["sinif"], "sebepler": sinif["sebepler"], "cikti": [],
                    "sayim": dict(mk.sayac), "uyari": uyari, "eksik": kismi, "dikkat": _dikkat(mk, veri["sinif_metni"])}
        # Hedef ad önce AYRILIR (O_EXCL): aynı anda çalışan iki süreç aynı sıra numarasını alıp birbirinin temiz kopyasını
        # eziyordu. Taşıma hatası (disk dolu, izin) "red" olur, yarım dosya bırakılmaz (12.11.2026 bağımsız denetim).
        hedefler = []
        try:
            while True:
                adaylar = [cikis / c.name.replace(ad, f"{tarih}-{sira:03d}-{kisa}", 1) for c in ciktilar]
                ayrilan = []
                try:
                    for h in adaylar:
                        os.close(os.open(h, os.O_CREAT | os.O_EXCL | os.O_WRONLY))
                        ayrilan.append(h)
                    break
                except FileExistsError:
                    for h in ayrilan:
                        h.unlink(missing_ok=True)
                    sira += 1
            for c, h in zip(ciktilar, adaylar):
                hedefler.append(h)
                os.replace(c, h) if Path(c).drive == h.drive else shutil.copyfile(c, h)
        except OSError as e:
            for h in hedefler:
                Path(h).unlink(missing_ok=True)
            return {"durum": "red", "sebep": [f"temiz kopya klasöre yazılamadı: {e.__class__.__name__}"],
                    "sayim": dict(mk.sayac), "sinif": sinif["sinif"], "cikti": []}
    return {"durum": "kismi" if kismi else "tamam", "sinif": sinif["sinif"], "sebepler": sinif["sebepler"],
            "cikti": [str(h) for h in hedefler], "sayim": dict(mk.sayac), "uyari": uyari, "eksik": kismi,
            "dikkat": _dikkat(mk, veri["sinif_metni"]),
            **({} if duzelt is None else {"degerler": mk.degerler})}


def _dikkat(mk, metin: str) -> list:
    """Durdurmayan dikkat notları: belge içeriğinden çıkanlar + açık bırakılan kurum personeli adı (adaş olasılığı)."""
    d = list(K.uyarilar(metin))
    n = len(getattr(mk, "kurum_adlari", ()))
    if n:
        d.append((f"kurum personeli listesindeki {n} ad maskelenmedi",
                  "aynı adı taşıyan kurum dışı kişi (adaş) olabilir; belgedeki kişi kurum personeli değilse adı elle silin",
                  ""))
    # ad belgenin ilerisinde tanınıp yayılımla maskelendiyse açık kalmamıştır; nota girmez
    y = sum(1 for k in getattr(mk, "yalin_adlar", ())
            if not {k, k + "'", k + "^"} & mk.yayilim[1].get(k[:4], set()))
    if y and not K.mevzuat_metni_mi(metin):
        d.append((f"tek başına yazılmış {y} ad maskelenmedi",
                  "yalnız ön adıyla anılan kişi olabilir; belgede tam adı geçmeyen kişinin adını elle silin", ""))
    return d


# ------------------------------------------------------------------ 6.b) dayanaklı döküm, klasör, yerel günlük
def rapor_satirlari(r: dict) -> list:
    """Tarama sonucunun dayanaklı dökümü: ne maskelendi, hangi maddeye göre; durdurmayan dikkat notları. Kişisel veri
    taşımaz (tür, sayı, madde). Kullanıcı neyin neden çıkarıldığını görür, kurum da gerekçeyi gösterebilir."""
    s = []
    for tur, n in sorted((r.get("sayim") or {}).items(), key=lambda x: -x[1]):
        ne, dayanak = K.MASKE_DAYANAK.get(tur, (tur.lower(), "KVKK m.3/1-d"))
        s.append(f"{ne}: {n} yerde ({dayanak})")
    s += [f"DİKKAT, {konu}: {dayanak}" for konu, dayanak, _ in r.get("dikkat", [])]
    return s


def metin_maskele(metin: str) -> dict:
    """Yapıştırılan düz metni dosya yazmadan maskeler (sohbet kutusuna yapıştırmadan önce). Dönüş: {"durum":
    "tamam"|"kirmizi"|"red", "sinif", "sebepler", "metin", "sayim", "dikkat", "sebep"}. Belgeyle aynı kural: KIRMIZI
    metin için maskeli metin ÜRETİLMEZ; çıkış denetiminden geçmeyen metin verilmez."""
    metin = metin_coz(metin.encode("utf-8", errors="replace")) if isinstance(metin, str) else metin_coz(metin)
    try:
        if sorun := K.ayar_sorunu():
            raise K.AyarHatasi(sorun)
        K.ozel_terimler()
    except K.AyarHatasi as e:
        return {"durum": "red", "sebep": [f"{e}. Dosyayı düzeltin ya da silin."], "metin": "", "sayim": {}}
    sinif = K.siniflandir(metin)
    if sinif["sinif"] == "KIRMIZI":
        return {"durum": "kirmizi", "sinif": "KIRMIZI", "sebepler": sinif["sebepler"], "metin": "", "sayim": {}}
    mk = Maskeleyici(adlar=True, kurum_kalsin=sinif["sinif"] != "SARI", terimler=K.ozel_terimler(),
                     nadir_unvan=sinif["sinif"] == "SARI", dosya_no=K.ayarlar().get("dosya_no") is True)
    temiz = mk.satirli(metin)
    sebep = _icerik_kontrol(temiz, "metin", mk=mk)
    for _ in range(2):          # belge içi ad yayılımı: sonda tanınan ad için ikinci geçiş (isle ile aynı kural)
        if not mk.yeniden(sebep):
            break
        mk = mk.yayilimli()
        temiz = mk.satirli(metin)
        sebep = _icerik_kontrol(temiz, "metin", mk=mk)
    if sebep:
        return {"durum": "red", "sinif": sinif["sinif"], "sebep": sebep, "metin": "", "sayim": dict(mk.sayac)}
    return {"durum": "tamam", "sinif": sinif["sinif"], "sebepler": sinif["sebepler"], "metin": temiz,
            "sayim": dict(mk.sayac), "dikkat": _dikkat(mk, metin)}


KLASOR_SINIRI = 300


EYP_BELGE = (".pdf", ".docx", ".xlsx", ".xlsm", ".xltx", ".xltm", ".pptx", ".udf", ".txt", ".csv", ".jpg", ".jpeg",
             ".png", ".tif", ".tiff")
_EYP_GECICI: list = []


def _eyp_gecici_sil() -> None:
    for d in _EYP_GECICI:
        shutil.rmtree(d, ignore_errors=True)


atexit.register(_eyp_gecici_sil)      # arşiv, paket ve base64 aynı listeyi kullanır: kayıt tek yerde


class Acilan(list):
    """Açılan belgelerin yolları + notlar: işlenmeyen dosyaların bildirimi (sınır, desteklenmeyen tür). 22.12.2026:
    300'den sonraki dosya, paketin tanınmayan eki ve klasördeki .doc hiçbir iz bırakmadan düşüyordu."""

    def __init__(self, yollar=(), notlar=()):
        super().__init__(yollar)
        self.notlar = list(notlar)

    def kat(self, diger) -> None:
        self += diger
        self.notlar += getattr(diger, "notlar", [])


def _tur_dokumu(adlar) -> str:
    """Yalnız uzantı ve sayı: dosya adı kişi adı taşıyabilir."""
    s = Counter(Path(a).suffix.lower()[:8] or "uzantısız" for a in adlar)
    return ", ".join(f"{u} {n}" for u, n in s.most_common(6)) + (" …" if len(s) > 6 else "")


# e-Yazışma paketinin belge olmayan parçaları (üstveri, imza, zaman damgası): açılmaz, bildirilmez
_PAKET_PARCASI = re.compile(r"(?i)\.(?:xml|rels|imz|p7s|p7m|cades|tsq|tsr|sig)$|(?:^|/)(?:imzalar?|ustveri|nihaiustveri|"
                            r"paketozeti|nihaiozet|belgehedef|_rels)(?:/|$)")


def _dosya_adi(ad: str) -> str:
    """Windows'un kabul etmediği karakterler (başka sistemde yapılmış zip) çıkarılırken hata vermesin."""
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", ad).rstrip(". ") or "_"


ARSIVLER = (".eyp", ".zip")
ARSIV_DERINLIK = 2          # zip içindeki zip bir kez daha açılır; daha derini açılmaz, "desteklenmeyen tür" olarak bildirilir


def _zip_ic_ad(i: zipfile.ZipInfo) -> str:
    """Zip içindeki dosyanın adı. UTF-8 işareti olmayan (Windows'un yerleşik sıkıştırmasıyla yapılmış) zipte ad cp437
    diye çözülür; Türkçe harf bozulmasın diye Türkçe DOS kod sayfasıyla (cp857) yeniden çözülür. Ad yalnız belge
    sınıflandırmasında kullanılır (adı "rapor-saglik" olan belge gibi); temiz kopyanın adı her zaman tarih ve sıradır."""
    ad = i.filename
    if not i.flag_bits & 0x800:
        try:
            ad = ad.encode("cp437").decode("cp857")
        except UnicodeError:
            pass
    return ad.replace("\\", "/").rsplit("/", 1)[-1]


def eyp_ac(paket: Path, derinlik: int = 0) -> list:
    """Arşiv dosyası belgelerine açılır; açılamazsa paketin kendisi döner, isle() sebebini bildirir. Geçici klasör
    program kapanırken silinir.
    e-Yazışma paketi (.eyp; kamu kurumlarının resmî yazışma paketi, zip biçiminde, 01.12.2026): yalnız belge dosyaları
    (üst yazı ve ekler) "<paket>__01_ustyazi.pdf" biçiminde çıkarılır. Üstveri XML'i ve imza dosyaları açılmaz:
    imzalayanın, dağıtımın ve muhatabın kimlik bilgisini taşır.
    Zip (13.12.2026): içindeki her dosya (klasörler, gizli dosyalar ve __MACOSX artıkları hariç, en çok 300) kendi adı ve
    uzantısıyla çıkarılır; desteklenmeyen tür de çıkarılır ki isle() onu "desteklenmeyen tür" diye bildirsin, kullanıcı
    zipteki her dosyanın akıbetini görsün. Parolalı zip açılmaz."""
    zip_mi, notlar = paket.suffix.lower() == ".zip", []
    try:
        with zipfile.ZipFile(paket) as z:
            zip_siniri(z)
            if zip_mi:
                belgeler = [i for i in z.infolist() if not i.is_dir() and not any(
                    p.startswith(".") or p == "__MACOSX" for p in i.filename.replace("\\", "/").split("/"))]
                if len(belgeler) > KLASOR_SINIRI:
                    notlar.append(f"zipte {len(belgeler)} dosya var, sınır {KLASOR_SINIRI}: {len(belgeler) - KLASOR_SINIRI} "
                                  "dosya İŞLENMEDİ. Zip'i klasöre çıkarıp parça parça bırakın.")
                    belgeler = belgeler[:KLASOR_SINIRI]
                if any(i.flag_bits & 0x1 for i in belgeler):      # parolalı zip: içerik okunamaz, paket reddedilir
                    return [str(paket)]
            else:
                belgeler = [i for i in z.infolist() if not i.is_dir() and i.filename.lower().endswith(EYP_BELGE)]
                oteki = [i.filename for i in z.infolist() if not i.is_dir() and i not in belgeler
                         and not _PAKET_PARCASI.search(i.filename.replace("\\", "/"))]
                if oteki:
                    notlar.append(f"e-Yazışma paketinde {len(oteki)} ek desteklenmeyen türde, İŞLENMEDİ: "
                                  f"{_tur_dokumu(oteki)}. Eki EBYS'den ayrı indirip uygun biçimde kaydedin.")
            if not belgeler:
                return [str(paket)]
            hedef = Path(tempfile.mkdtemp(prefix="kvkk-eyp-"))
            _EYP_GECICI.append(hedef)
            out = Acilan(notlar=notlar)
            for sira, i in enumerate(belgeler, 1):
                if zip_mi:
                    ic = Path(_dosya_adi(_zip_ic_ad(i)))
                    y = hedef / f"{paket.stem[:40]}__{sira:03d}_{ic.stem[:80]}{ic.suffix.lower()}"
                else:
                    tur = "ustyazi" if i.filename.lower().startswith("ustyazi") else "ek"
                    y = hedef / f"{paket.stem}__{sira:02d}_{tur}{Path(i.filename).suffix.lower()}"
                y.write_bytes(z.read(i))
                if y.suffix in ARSIVLER and derinlik + 1 < ARSIV_DERINLIK:
                    out.kat(eyp_ac(y, derinlik + 1))
                else:
                    out.append(str(y))
            return out
    except (zipfile.BadZipFile, BuyukBelge, OSError, RuntimeError, NotImplementedError, zlib.error, lzma.LZMAError,
            EOFError, ValueError):
        return [str(paket)]


# Base64 ile taşınan belge (14.12.2026): bir .json ya da .txt içine base64 olarak konmuş belge (örneğin tarayıcıdan tek
# dosyada indirilen evrak paketi). Örüntü eklenti/kanca.py içindeki B64_BELGE ile aynıdır (sınama denetler).
B64_BELGE = rb"(JVBERi0|UEsDB[A-Za-z0-9+/]|0M8R4KGx|iVBORw0KGgo|/9j/4|SUkqA|TU0AK)(?:[A-Za-z0-9+/\r\n]|\\[rn/]){200}"
_B64_OBEK = re.compile(rb"(?:[A-Za-z0-9+/\r\n]|\\[rn/])+={0,2}")


def _b64_tur(veri: bytes) -> str:
    """Çözülen baytın uzantısı: imzaya bakılır, zipte içindeki klasör adına göre Word, Excel ya da sunum ayrılır."""
    if veri[:5] == b"%PDF-":
        return ".pdf"
    if veri[:4] == b"PK\x03\x04":
        try:
            with zipfile.ZipFile(io.BytesIO(veri)) as z:
                adlar = z.namelist()
        except (zipfile.BadZipFile, RuntimeError, NotImplementedError):
            return ".zip"
        for klasor, uz in (("word/", ".docx"), ("xl/", ".xlsx"), ("ppt/", ".pptx")):
            if any(a.startswith(klasor) for a in adlar):
                return uz
        return ".zip"
    for imza, uz in ((b"\xd0\xcf\x11\xe0", ".doc"), (b"\x89PNG", ".png"), (b"\xff\xd8\xff", ".jpg"),
                     (b"II*\x00", ".tif"), (b"MM\x00*", ".tif")):
        if veri.startswith(imza):
            return uz
    return ".bin"


def b64_ac(dosya: Path) -> list:
    """Dosyadaki base64 belgeler çözülüp geçici klasöre yazılır; bulunmazsa boş liste. Okunan bayt ZIP_TOPLAM'la, belge
    sayısı KLASOR_SINIRI ile sınırlıdır. Çözülen zip, zip kuralıyla açılır. Geçici klasör program kapanırken silinir."""
    try:
        if dosya.stat().st_size > ZIP_TOPLAM:
            return []
        veri = dosya.read_bytes()
    except OSError:
        return []
    out, hedef, toplam, konum, desen = Acilan(), None, 0, 0, re.compile(B64_BELGE)
    while (m := desen.search(veri, konum)):
        ham = _B64_OBEK.match(veri, m.start()).group(0)
        konum = m.start() + len(ham)                       # öbeğin içindeki imzalar yeniden sayılmaz
        if m.group(1) in (b"iVBORw0KGgo", b"/9j/4", b"SUkqA", b"TU0AK") and veri[max(0, m.start() - 8):m.start()] == b";base64,":
            continue                                       # web sayfasına gömülü resim
        obek = re.sub(rb"\\[rn]|[\r\n]", b"", ham).replace(b"\\/", b"/")
        obek = obek.rstrip(b"=")
        try:
            cozulen = base64.b64decode(obek + b"=" * (-len(obek) % 4))
        except (ValueError, binascii.Error):
            continue
        toplam += len(cozulen)
        if toplam > ZIP_TOPLAM or len(out) >= KLASOR_SINIRI:
            out.notlar.append(f"dosyadaki base64 belgelerin ilk {len(out)} tanesi açıldı, kalanı İŞLENMEDİ (boyut ya da "
                              f"{KLASOR_SINIRI} belge sınırı).")
            break
        if hedef is None:
            hedef = Path(tempfile.mkdtemp(prefix="kvkk-b64-"))
            _EYP_GECICI.append(hedef)
        y = hedef / f"{dosya.stem[:40]}__{len(out) + 1:03d}{_b64_tur(cozulen)}"
        y.write_bytes(cozulen)
        out.kat(eyp_ac(y) if y.suffix in ARSIVLER else [str(y)])
    return out


def dosyalari_ac(yollar) -> list:
    """Klasör bırakıldıysa içindeki desteklenen dosyalar (alt klasörler dâhil, ada göre sıralı, en çok 300); dosya olduğu
    gibi kalır, e-Yazışma paketi (.eyp) ve zip içindeki belgelere açılır. Temiz belgeler klasörünün kendisi ve gizli
    klasörler taranmaz. İşlenmeyen dosyalar dönen listenin notlar özelliğindedir."""
    out = Acilan()
    for y in yollar:
        p = Path(y)
        if not p.is_dir():
            out.kat(eyp_ac(p) if p.suffix.lower() in ARSIVLER and p.is_file() else [y])
            continue
        hepsi = sorted(f for f in p.rglob("*") if f.is_file() and TEMIZ not in f.parents
                       and not any(x.startswith((".", "~$")) for x in f.relative_to(p).parts)
                       and f.name.lower() not in ("thumbs.db", "desktop.ini"))
        ic = [f for f in hepsi if f.suffix.lower() in TURLER or f.suffix.lower() in ARSIVLER]
        if len(ic) < len(hepsi):
            oteki = [f.name for f in hepsi if f not in set(ic)]
            out.notlar.append(f"klasördeki {len(oteki)} dosya desteklenmeyen türde, İŞLENMEDİ: {_tur_dokumu(oteki)}.")
        if len(ic) > KLASOR_SINIRI:
            out.notlar.append(f"klasörde {len(ic)} belge var, sınır {KLASOR_SINIRI}: {len(ic) - KLASOR_SINIRI} belge "
                              "İŞLENMEDİ. Klasörü parçalara bölün.")
        for f in ic[:KLASOR_SINIRI]:
            out.kat(eyp_ac(f) if f.suffix.lower() in ARSIVLER else [str(f)])
    return out


GUNLUK = K.AYAR_KLASORU / "tarama-gunlugu.jsonl"


def gunluk_ayikla() -> None:
    """Süresi dolan günlük satırlarını siler (KVKK m.4/2-d: amaç için gerekli olan süre kadar; gün sayısı program seçimidir).
    Yalnız en eski satırın süresi dolduysa yazar; okunamayan satıra dokunmaz."""
    gun = K.ayarlar().get("gunluk_gun", 180)
    if isinstance(gun, bool) or not isinstance(gun, (int, float)) or gun <= 0 or not GUNLUK.exists():
        return
    import json
    sinir = time.strftime("%Y-%m-%dT%H:%M:%S", time.localtime(time.time() - gun * 86400))

    def eski(satir):
        try:
            return str(json.loads(satir).get("zaman") or sinir) < sinir
        except (ValueError, AttributeError):
            return False
    satirlar = GUNLUK.read_text(encoding="utf-8").splitlines()
    if satirlar and eski(satirlar[0]):
        yeni = GUNLUK.with_suffix(".yeni")
        yeni.write_text("".join(s + "\n" for s in satirlar if not eski(s)), encoding="utf-8")
        os.replace(yeni, GUNLUK)


_GUNLUK_KILIT = threading.Lock()   # ayıklama ve ekleme aynı anda iki iş parçacığından yapılmaz


def gunluk_yaz(kaynak, r: dict) -> None:
    """Yerel tarama günlüğü (KVKK m.12/1 tedbirlerine yardımcı; Kanun böyle bir kaydı ayrıca istemez): zaman, sürüm, belgenin SHA-256 özeti, tür, karar ve maske
    sayıları. Dosya adı, yol ve içerik YAZILMAZ (dosya adı kişi adı taşıyabilir); özetten içerik okunamaz, ama belgeyi
    elinde tutan kişi hangi kayda ait olduğunu bulabilir. Kayıt "gunluk_gun" gün durur (varsayılan 180, 0 = süresiz; m.4/2-d). ayarlar.json içinde "gunluk": false ile kapatılır. Hata sessiz geçilir."""
    try:
        if K.ayarlar().get("gunluk") is False:
            return
        ozet = hashlib.sha256()
        with open(kaynak, "rb") as f:
            for parca in iter(lambda: f.read(1 << 20), b""):
                ozet.update(parca)
        kayit = {"zaman": time.strftime("%Y-%m-%dT%H:%M:%S"), "surum": SURUM, "ozet": ozet.hexdigest(),
                 "tur": Path(kaynak).suffix.lower(), "durum": r.get("durum"), "sinif": r.get("sinif"),
                 "sayim": r.get("sayim") or {}, "sebep": sorted({s[0] for s in r.get("sebepler") or []}),
                 "dikkat": [d[0] for d in r.get("dikkat") or []]}
        GUNLUK.parent.mkdir(parents=True, exist_ok=True)
        import json
        with _GUNLUK_KILIT:
            gunluk_ayikla()
            with open(GUNLUK, "a", encoding="utf-8") as f:
                f.write(json.dumps(kayit, ensure_ascii=False) + "\n")
    except Exception:       # günlük yazılamadı diye tarama durmaz
        pass


# ------------------------------------------------------------------ 7) pencere
def dosya_ac(yol) -> None:
    """Klasörü ya da dosyayı işletim sisteminin kendi programıyla açar (Windows, macOS, Linux)."""
    yol = str(yol)
    if sys.platform == "win32":
        os.startfile(yol)  # noqa: S606
    else:
        import subprocess
        subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", yol])


def _surukle_birak(kok, teslim) -> bool:
    """Pencereye dosya sürükle-bırak: Windows'un kendi WM_DROPFILES iletisi, yalnız ctypes (dış paket ve derlenmiş
    dosya yok). Bırakılan yollar teslim(list) ile kuyruğa konur; Tk'ye bu geri çağrıdan dokunulmaz (Tcl kilidi)."""
    if sys.platform != "win32":
        return False
    import ctypes
    from ctypes import wintypes
    u32, s32 = ctypes.windll.user32, ctypes.windll.shell32
    WM_DROPFILES, GWLP_WNDPROC = 0x0233, -4
    LRESULT = ctypes.c_ssize_t
    WNDPROC = ctypes.WINFUNCTYPE(LRESULT, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)
    u32.GetParent.argtypes, u32.GetParent.restype = [wintypes.HWND], wintypes.HWND
    u32.SetWindowLongPtrW.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_void_p]
    u32.SetWindowLongPtrW.restype = ctypes.c_void_p
    u32.CallWindowProcW.argtypes = [ctypes.c_void_p, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
    u32.CallWindowProcW.restype = LRESULT
    s32.DragQueryFileW.argtypes = [ctypes.c_void_p, wintypes.UINT, wintypes.LPWSTR, wintypes.UINT]
    s32.DragQueryFileW.restype = wintypes.UINT
    s32.DragFinish.argtypes = [ctypes.c_void_p]
    s32.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]
    kok.update_idletasks()
    hwnd = u32.GetParent(kok.winfo_id())
    if not hwnd:
        return False
    eski = ctypes.c_void_p()

    def wndproc(h, msg, wp, lp):
        if msg == WM_DROPFILES:
            yollar = []
            for i in range(s32.DragQueryFileW(wp, 0xFFFFFFFF, None, 0)):
                uz = s32.DragQueryFileW(wp, i, None, 0) + 1
                tampon = ctypes.create_unicode_buffer(uz)
                s32.DragQueryFileW(wp, i, tampon, uz)
                yollar.append(tampon.value)
            s32.DragFinish(wp)
            teslim(yollar)
            return 0
        return u32.CallWindowProcW(eski.value, h, msg, wp, lp)

    cb = WNDPROC(wndproc)
    eski.value = u32.SetWindowLongPtrW(hwnd, GWLP_WNDPROC, ctypes.cast(cb, ctypes.c_void_p))
    s32.DragAcceptFiles(hwnd, True)
    kok._surukle_cb = cb            # çöp toplayıcı geri çağrıyı silmesin
    kok._surukle_hwnd = hwnd
    return True


RENK = {"zemin": "#f4f6fa", "kart": "#ffffff", "lacivert": "#1f2a44", "mavi": "#2457c5", "cizgi": "#c9d2e3",
        "soluk": "#5d6b82", "yesil": "#1b6e3a", "yesil_z": "#e6f4ea", "sari": "#8a5300", "sari_z": "#fff4dc",
        "kirmizi": "#b00020", "kirmizi_z": "#fde7ea", "mor": "#6a1b9a", "mor_z": "#f3e8f7", "gri_z": "#eef1f6"}


def _sayim_ozeti(sayim: dict, en_cok=3) -> str:
    """Maske sayılarının kısa özeti: "KİŞİ 2 · GSM 1 · +2 tür"."""
    if not sayim:
        return "yok"
    s = sorted(sayim.items(), key=lambda x: -x[1])
    return " · ".join(f"{k} {n}" for k, n in s[:en_cok]) + (f" · +{len(s) - en_cok} tür" if len(s) > en_cok else "")


def _sonuc_ozeti(r: dict):
    """(sonuç metni, renk etiketi, ayrıntı satırları). Kişisel veri taşımaz: tür, sayı, madde, sebep."""
    d, sinif = r["durum"], r.get("sinif", "")
    sebepler = "; ".join(f"{k} ({a})" for k, a, _ in r.get("sebepler") or [])
    if d == "deneme":
        bas, renk = f"◌ {sinif} olarak geçerdi", "sari" if sinif == "SARI" else "kirmizi" if sinif == "KIRMIZI" else "yesil"
    elif d == "kirmizi":
        bas, renk = "⛔ KIRMIZI · temiz kopya yok", "kirmizi"
    elif d in ("tamam", "kismi"):
        bas = f"{'◐' if d == 'kismi' else '✔'} {sinif}{' · kısmi' if d == 'kismi' else ''}"
        renk = "sari" if sinif == "SARI" or d == "kismi" else "yesil"
    elif d == "yazisiz":
        bas, renk = "▣ Yazısız görsel · kopya yok", "sari"
    else:
        bas, renk = "✖ Temiz kopya üretilmedi", "red"
    ayrinti = []
    if d == "kirmizi":
        ayrinti.append("Bu belgeyi yapay zekâ aracına EKLEMEYİN. Sebep: " + sebepler)
    elif d == "deneme" and sinif != "YEŞİL" and sebepler:
        ayrinti.append("Sınıf sebebi: " + sebepler)
    if r.get("cikti"):
        ayrinti.append("Temiz kopya: " + ", ".join(Path(c).name for c in r["cikti"]) + " (çift tıklayınca açılır)")
    if d in ("deneme", "tamam", "kismi"):
        ayrinti += rapor_satirlari(r) or ["Program maskelenecek bilgi bulamadı; belgeyi gözle okuyun."]
    ayrinti += [f"Eksik: {e}" for e in r.get("eksik", [])]
    ayrinti += [f"Uyarı: {u}" for u in r.get("uyari", [])]
    if d in ("red", "yazisiz"):
        ayrinti += list(r.get("sebep", [])[:6])
    return bas, renk, ayrinti


def onizleme_metni(yol) -> str:
    """Temiz kopyanın düz metni (yalnız göstermek için; diske yazılmaz). Biçim aranmaz, görünen ve üst/alt bilgideki metin."""
    yol, son = Path(yol), Path(yol).suffix.lower()
    if son == ".xlsx":
        import openpyxl
        wb = openpyxl.load_workbook(yol, read_only=True, data_only=True)
        try:
            return "\n\n".join(f"{s.title}\n" + "\n".join("\t".join("" if h is None else str(h) for h in r).rstrip()
                                                         for r in s.iter_rows(values_only=True)) for s in wb.worksheets)
        finally:
            wb.close()
    if son in (".docx", ".pptx"):
        ek = r"word/(document|header\d*|footer\d*)\.xml" if son == ".docx" else r"ppt/slides/slide\d+\.xml"
        with zipfile.ZipFile(yol) as z:
            adlar = sorted((n for n in z.namelist() if re.fullmatch(ek, n)),
                           key=lambda n: [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", n)])
            return "\n\n".join(re.sub(r"\n{3,}", "\n\n", html.unescape(re.sub(r"<[^>]+>", "", re.sub(
                r"</(?:w|a):p>|<w:br/>", "\n", re.sub(r"</(?:w|a):tc>", "\t", z.read(n).decode("utf-8")))))).strip()
                for n in adlar)
    return yol.read_text(encoding="utf-8-sig", errors="replace")


ONIZLEME_SINIRI = 200_000      # karakter: büyük tabloda pencere donmasın; aşılırsa yazılır


def temiz_klasoru_yenile() -> None:
    """Ayar ekranından sonra temiz kopya klasörünü yeniden okur."""
    global TEMIZ
    TEMIZ = K._ayar_yolu("temiz_klasor") or Path.home() / "Desktop" / "KVKK Temiz Belgeler"


def _olcek(kok) -> float:
    try:
        return max(1.0, kok.winfo_fpixels("1i") / 96)
    except Exception:
        return 1.0


def _stiller(kok):
    """ttk biçimleri: yalın, açık zeminli, Windows'ta Segoe UI (öteki sistemde öntanımlı yazı tipi)."""
    import tkinter.font as tkfont
    from tkinter import ttk
    aile = "Segoe UI" if sys.platform == "win32" else tkfont.nametofont("TkDefaultFont").actual("family")
    for ad in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
        try:
            tkfont.nametofont(ad).configure(family=aile, size=10)
        except Exception:
            pass
    st = ttk.Style(kok)
    st.theme_use("clam")
    st.configure(".", background=RENK["zemin"], font=(aile, 10))
    st.configure("TFrame", background=RENK["zemin"])
    st.configure("Kart.TFrame", background=RENK["kart"])
    st.configure("Ust.TFrame", background=RENK["lacivert"])
    st.configure("Baslik.TLabel", background=RENK["lacivert"], foreground="white", font=(aile, 17, "bold"))
    st.configure("Alt.TLabel", background=RENK["lacivert"], foreground="#c8d3ea", font=(aile, 10))
    st.configure("Rozet.TLabel", background="#33415f", foreground="white", font=(aile, 9), padding=(8, 2))
    st.configure("Soluk.TLabel", foreground=RENK["soluk"], font=(aile, 9))
    st.configure("Durum.TLabel", font=(aile, 10, "bold"))
    st.configure("TButton", padding=(12, 5), background="#e3e8f2", bordercolor=RENK["cizgi"])
    st.map("TButton", background=[("active", "#d5ddec")])
    st.configure("Ana.TButton", background=RENK["mavi"], foreground="white", font=(aile, 10, "bold"))
    st.map("Ana.TButton", background=[("active", "#1c47a3")])
    st.configure("Treeview", rowheight=int(26 * _olcek(kok)), background=RENK["kart"], fieldbackground=RENK["kart"],
                 bordercolor=RENK["cizgi"])
    st.configure("Treeview.Heading", font=(aile, 10, "bold"), background="#e3e8f2", relief="flat")
    st.configure("TProgressbar", background=RENK["mavi"], troughcolor="#e3e8f2", bordercolor=RENK["cizgi"])
    return aile


def pencere(ilk_dosyalar):
    """Pencereyi açar; kapanınca Tk nesnelerini ana iş parçacığında toplar.

    Pencere kapandıktan sonra Tk nesneleri döngüsel başvurularla bellekte kalır. Çöp toplama sonradan yan iş
    parçacığında (ör. subprocess.communicate okuyucusu) çalışırsa Tcl "yanlış iş parçacığı" diye süreci düşürür
    (Windows 0x80000003; 13.11.2026 toplu pytest koşusunda görüldü). Toplama burada, ana iş parçacığında yapılır.
    """
    import gc
    try:
        _pencere_govde(ilk_dosyalar)
    finally:
        gc.collect()


def _pencere_govde(ilk_dosyalar):
    """Ana pencere. Tarama ayrı iş parçacığında yürür (pencere donmaz); Tk'ye yalnız ana iş parçacığı dokunur."""
    import queue
    import tkinter as tk
    from tkinter import filedialog, ttk
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)      # yüksek çözünürlükte bulanık yazı olmasın
        except Exception:
            pass
    kok = tk.Tk()
    kok.title(f"Kişisel Veri Maskeleme {SURUM}")
    kok.configure(background=RENK["zemin"])
    aile, o = _stiller(kok), _olcek(kok)
    kok.geometry(f"{int(900 * o)}x{int(680 * o)}")
    kok.minsize(int(720 * o), int(560 * o))

    ust = ttk.Frame(kok, style="Ust.TFrame", padding=(18, 12))
    ust.pack(fill="x")
    sol = ttk.Frame(ust, style="Ust.TFrame")
    sol.pack(side="left", fill="x", expand=True)
    ttk.Label(sol, text="Kişisel Veri Maskeleme", style="Baslik.TLabel").pack(anchor="w")
    ttk.Label(sol, style="Alt.TLabel", text="KVKK için: belge yapay zekâya gitmeden kişisel veriyi maskeler. "
              "Asıl belgeye dokunulmaz.").pack(anchor="w")
    ttk.Label(sol, style="Alt.TLabel", text=UYARI).pack(anchor="w")
    rozet = ttk.Frame(ust, style="Ust.TFrame")
    rozet.pack(side="right", anchor="n")
    for r_ in ("İnternetsiz", "Yapay zekâ yok", f"Sürüm {SURUM}"):
        ttk.Label(rozet, text=r_, style="Rozet.TLabel").pack(side="left", padx=(6, 0))

    # alt çubuk önce yerleşir: pencere küçülse de düğmeler görünür kalır
    alt = ttk.Frame(kok, padding=(14, 6, 14, 10))
    alt.pack(side="bottom", fill="x")
    alt_yazi = ttk.Label(alt, style="Soluk.TLabel")
    alt_yazi.pack(side="left")
    ozet_kisa = program_ozeti()[:16]

    def alt_yaz():
        alt_yazi.configure(text=f"Temiz kopyalar: {TEMIZ}   ·   Program özeti (SHA-256): {ozet_kisa}…")
    alt_yaz()

    govde = ttk.Frame(kok, padding=(14, 12, 14, 0))
    govde.pack(fill="both", expand=True)

    # bırakma alanı: kesik çizgili kart
    alan = tk.Canvas(govde, height=int(128 * o), background=RENK["zemin"], highlightthickness=0, cursor="hand2")
    alan.pack(fill="x")

    def alan_ciz(_=None):
        alan.delete("all")
        g, y = alan.winfo_width(), alan.winfo_height()
        alan.create_rectangle(2, 2, g - 3, y - 3, outline="#8ea3cc", dash=(6, 4), width=2, fill="#eef3fc")
        alan.create_text(g / 2, y * 0.33, text="Belgeyi buraya sürükleyip bırakın ya da tıklayıp seçin",
                         font=(aile, 13, "bold"), fill=RENK["lacivert"])
        alan.create_text(g / 2, y * 0.58, fill=RENK["soluk"], font=(aile, 9),
                         text="Word · Excel · PowerPoint · PDF · UDF · fotoğraf · metin · CSV   (klasör bırakılırsa içindekiler de taranır)")
        alan.create_text(g / 2, y * 0.80, fill=RENK["soluk"], font=(aile, 9),
                         text="Temiz kopya 'KVKK Temiz Belgeler' klasörüne düşer; yapay zekâ aracına oradan ekleyin.")
    alan.bind("<Configure>", alan_ciz)

    dugme = ttk.Frame(govde, padding=(0, 10, 0, 6))
    dugme.pack(fill="x")
    lejant = ttk.Frame(govde)
    lejant.pack(fill="x", pady=(0, 6))
    for ad, renk, aciklama in (("YEŞİL", "yesil", "özel tür işareti yok; bulunan kişisel veri maskelendi"),
                               ("SARI", "sari", "kişisel veri maskelendi"),
                               ("KIRMIZI", "kirmizi", "gizli ya da özel nitelikli işaret: kopya ÇIKMAZ")):
        tk.Label(lejant, text=f" {ad} ", bg=RENK[renk + "_z"], fg=RENK[renk], font=(aile, 9, "bold")).pack(side="left")
        ttk.Label(lejant, text=f" {aciklama}    ", style="Soluk.TLabel").pack(side="left")

    durum_satiri = ttk.Frame(govde)
    durum_satiri.pack(fill="x", pady=(2, 4))
    durum = ttk.Label(durum_satiri, text="Hazır. Belge bekleniyor.", style="Durum.TLabel")
    durum.pack(side="left")
    ilerleme = ttk.Progressbar(durum_satiri, length=int(220 * o), mode="determinate")
    ilerleme.pack(side="right")

    bolme = ttk.PanedWindow(govde, orient="vertical")
    bolme.pack(fill="both", expand=True)
    tablo_kap = ttk.Frame(bolme)
    sutunlar = (("belge", "Belge", 300), ("sonuc", "Sonuç", 210), ("maske", "Maskelenen", 230))
    tablo = ttk.Treeview(tablo_kap, columns=[s[0] for s in sutunlar], show="headings", selectmode="browse")
    for ad, baslik, gen in sutunlar:
        tablo.heading(ad, text=baslik, anchor="w")
        tablo.column(ad, width=int(gen * o), anchor="w", stretch=True)
    kaydir = ttk.Scrollbar(tablo_kap, orient="vertical", command=tablo.yview)
    tablo.configure(yscrollcommand=kaydir.set)
    tablo.pack(side="left", fill="both", expand=True)
    kaydir.pack(side="right", fill="y")
    for ad in ("yesil", "sari", "kirmizi", "red"):
        renk = "mor" if ad == "red" else ad
        tablo.tag_configure(ad, background=RENK[renk + "_z"], foreground=RENK[renk])
    tablo.tag_configure("suruyor", background=RENK["gri_z"], foreground=RENK["soluk"])
    bolme.add(tablo_kap, weight=3)
    ayrinti = tk.Text(bolme, height=7, wrap="word", relief="flat", background=RENK["kart"], padx=10, pady=8,
                      font=(aile, 10), highlightthickness=1, highlightbackground=RENK["cizgi"])
    bolme.add(ayrinti, weight=2)
    for ad in ("yesil", "sari", "kirmizi", "red"):
        ayrinti.tag_config(ad, foreground=RENK["mor" if ad == "red" else ad], font=(aile, 10, "bold"))
    ayrinti.tag_config("soluk", foreground=RENK["soluk"])

    def ayrinti_yaz(satirlar):
        ayrinti.configure(state="normal")
        ayrinti.delete("1.0", "end")
        for metin, etiket in satirlar:
            ayrinti.insert("end", metin + "\n", etiket)
        ayrinti.configure(state="disabled")

    hos_geldin = [("Nasıl kullanılır", "yesil"),
                  ("1. Belgeyi yukarıdaki alana sürükleyin ya da 'Dosya seç…' düğmesine basın.", None),
                  ("2. Program TC, IBAN, telefon, adres ve kişi adlarını maskeler; Excel'de kişisel veri sütununu siler.",
                   None),
                  ("3. 'Önizle' ile temiz kopyayı okuyun, sonra temiz belgeler klasöründen yapay zekâ aracına ekleyin.", None),
                  ("Gizlilik damgalı, disiplin, adli sicil, sağlık, sendika ya da kimlik belgesi KIRMIZI sayılır ve "
                   "kopyası çıkmaz. Asıl belgeye dokunulmaz.", "soluk")]
    try:
        if sorun := K.ayar_sorunu():
            hos_geldin.append((f"UYARI: {sorun}. Belgeler işlenmeyecek; dosyayı düzeltin ya da silin.", None))
        if n := len(K.ozel_terimler()):
            hos_geldin.append((f"Özel terim listesi: {n} terim her belgede maskelenir.", "soluk"))
    except K.AyarHatasi as e:
        hos_geldin.append((f"UYARI: {e}. Belgeler işlenmeyecek; dosyayı düzeltin ya da silin.", None))
    ayrinti_yaz(hos_geldin)

    sonuclar = {}                       # satır kimliği → (dosya yolu, sonuç)

    def secildi(_=None):
        sec = tablo.selection()
        if not sec or sec[0] not in sonuclar:
            return
        f, r = sonuclar[sec[0]]
        bas, renk, satirlar = _sonuc_ozeti(r)
        not_ = [("", None), (K.CIKTI_NOTU, "soluk")] if r["durum"] in ("tamam", "kismi") else []
        ayrinti_yaz([(f"{Path(f).name}: {bas}", renk)] + [(s, "sari" if s.startswith(("DİKKAT", "Uyarı", "Eksik"))
                                                           else None) for s in satirlar] + not_)

    def cift_tik(_=None):
        sec = tablo.selection()
        if sec and sec[0] in sonuclar:
            cikti = sonuclar[sec[0]][1].get("cikti") or []
            if cikti and Path(cikti[0]).exists():
                dosya_ac(cikti[0])
                return
        temizi_ac()
    tablo.bind("<<TreeviewSelect>>", secildi)
    tablo.bind("<Double-1>", cift_tik)

    kuyruk, olay = queue.Queue(), queue.Queue()

    def isci():
        """Tarama iş parçacığı: Tk'ye dokunmaz, yalnız olay kuyruğuna yazar."""
        sira = 0
        while True:
            parti = kuyruk.get()
            if parti is None:               # pencere kapandı: iş parçacığı biter
                return
            if isinstance(parti, dict):     # önizlemeden elle düzeltme: aynı belge yeniden üretilir
                r = isle(parti["dosya"], cikis=TEMIZ, duzelt=parti["duzelt"])
                gunluk_yaz(parti["dosya"], r)
                olay.put(("duzeltildi", parti, r))
                continue
            acik = []
            for f in parti:
                yol = f[1] if isinstance(f, tuple) else f
                try:
                    acilan = dosyalari_ac([yol])
                except Exception:           # açılamayan arşiv ya da klasör iş parçacığını düşürmez: isle() sebebini yazar
                    acilan = [yol]
                acik += [("deneme", x) for x in acilan] if isinstance(f, tuple) else acilan
                if notlar := getattr(acilan, "notlar", None):
                    sira += 1
                    olay.put(("basla", f"s{sira}", yol, False))
                    olay.put(("not", f"s{sira}", yol, {"durum": "red", "sebep": notlar}))
            olay.put(("toplam", len(acik)))
            for f in acik:
                kuru, f = (True, f[1]) if isinstance(f, tuple) else (False, f)
                sira += 1
                olay.put(("basla", f"s{sira}", f, kuru))
                try:
                    r = isle(f, cikis=TEMIZ, kuru=kuru, duzelt=None if kuru else {})
                except Exception as e:      # beklenmeyen hata: dosya yazılmadı, sıradaki dosyaya geçilir
                    r = {"durum": "red", "sebep": [f"beklenmeyen hata: {e.__class__.__name__}"]}
                if not kuru:
                    gunluk_yaz(f, r)
                olay.put(("sonuc", f"s{sira}", f, r))
            olay.put(("bitti",))
    threading.Thread(target=isci, daemon=True).start()

    sayac = {"toplam": 0, "biten": 0}

    def olaylari_isle():
        try:
            while True:
                o = olay.get_nowait()
                if o[0] == "toplam":
                    sayac["toplam"] += o[1]
                elif o[0] == "basla":
                    _, iid, f, kuru = o
                    tablo.insert("", "end", iid=iid, tags=("suruyor",), values=(
                        Path(f).name, "… deneniyor" if kuru else "… taranıyor", ""))
                    tablo.see(iid)
                    durum.configure(text=f"{Path(f).name} {'deneniyor' if kuru else 'taranıyor'} "
                                         f"({sayac['biten'] + 1}/{sayac['toplam']}). OCR gerekirse sürebilir.")
                elif o[0] == "not":         # işlenmeyen dosyaların bildirimi: belge sayısına girmez
                    _, iid, f, r = o
                    sonuclar[iid] = (f, r)
                    tablo.item(iid, tags=("red",), values=(Path(f).name, "✖ İşlenmeyen dosya var", "işlenmedi"))
                elif o[0] == "sonuc":
                    _, iid, f, r = o
                    sonuclar[iid] = (f, r)
                    zaman[iid] = yazim_ani(r)
                    onizlemeleri_kapat(iid)
                    bas, renk, _ = _sonuc_ozeti(r)
                    tablo.item(iid, tags=(renk,), values=(Path(f).name, bas, "işlenmedi" if r["durum"] in (
                        "kirmizi", "red", "yazisiz") else _sayim_ozeti(r.get("sayim"))))
                    sayac["biten"] += 1
                    ilerleme.configure(maximum=max(1, sayac["toplam"]), value=sayac["biten"])
                    tablo.selection_set(iid)
                elif o[0] == "duzeltildi":
                    duzeltme_bitti(o[1], o[2])
                elif o[0] == "bitti" and kuyruk.empty() and sayac["biten"] >= sayac["toplam"]:
                    durum.configure(text=f"Bitti: {sayac['biten']} belge. Satıra tıklayınca ayrıntı, çift tıklayınca "
                                         "temiz kopya açılır.")
        except queue.Empty:
            pass
        kok.after(100, olaylari_isle)

    def temizi_ac():
        TEMIZ.mkdir(parents=True, exist_ok=True)
        dosya_ac(TEMIZ)

    def terimleri_ac():
        K.OZEL_TERIMLER.parent.mkdir(parents=True, exist_ok=True)
        if not K.OZEL_TERIMLER.exists():
            K.OZEL_TERIMLER.write_text("# Her satıra bir terim: burada yazan her şey her belgede [TERİM#1] olur.\n"
                                       "# Büyük/küçük harf ve Türkçe karakter farkına bakılmaz. # ile başlayan satır yorumdur.\n",
                                       encoding="utf-8")
        dosya_ac(K.OZEL_TERIMLER)

    # satır → elle düzeltme (bellekte) · yeniden üretilenler · satır → {kopya: yazım anı} · satır → açık önizlemeler
    duzeltmeler, suren, zaman, onizlemeler = {}, set(), {}, {}

    def onizlemeleri_kapat(iid):
        """Düzeltmeyle numaralar kayar: eski önizlemede [KİŞİ#2] başka kişi olabilir, o satırın pencereleri kapanır."""
        for w in onizlemeler.pop(iid, []):
            if w.winfo_exists():
                w.destroy()

    def yazim_ani(r):
        return {str(y): os.stat(y).st_mtime_ns for y in r.get("cikti") or [] if Path(y).exists()}

    def duzeltme_bitti(is_, r):
        iid, eski = is_["iid"], sonuclar[is_["iid"]][1]
        suren.discard(iid)
        if r["durum"] not in ("tamam", "kismi"):
            durum.configure(text="Düzeltme uygulanamadı, önceki temiz kopya duruyor: "
                                 + ("; ".join(r.get("sebep") or ["belge KIRMIZI"]))[:160])
            return
        duzeltmeler[iid] = is_["duzelt"]
        kalan = []
        # programın bu satır için ürettiği önceki kopya; kullanıcı değiştirdiyse ya da aynı adı sonradan başka belge
        # aldıysa dokunulmaz (26.11.2026: elle silinen kopyanın numarası yeniden veriliyor, başka belgenin kopyası gidiyordu)
        baska = {str(y) for k, (_, x) in sonuclar.items() if k != iid for y in x.get("cikti") or []}
        for y in eski.get("cikti") or []:
            try:
                if Path(y).exists():
                    if str(y) in baska:
                        continue
                    if os.stat(y).st_mtime_ns != zaman.get(iid, {}).get(str(y)):
                        raise OSError
                    Path(y).unlink()
            except OSError:
                kalan.append(Path(y).name)
        etkisiz = len(is_["duzelt"]["terimler"]) > len(is_.get("onceki", [])) and \
            (r.get("sayim") or {}).get("TERİM", 0) <= (eski.get("sayim") or {}).get("TERİM", 0)
        sonuclar[iid] = (is_["dosya"], r)
        zaman[iid] = yazim_ani(r)
        onizlemeleri_kapat(iid)
        bas, renk, _ = _sonuc_ozeti(r)
        tablo.item(iid, tags=(renk,), values=(Path(is_["dosya"]).name, bas + " · elle", _sayim_ozeti(r.get("sayim"))))
        tablo.selection_set(iid)
        onizle()
        if etkisiz:
            durum.configure(text="DİKKAT: seçtiğiniz yer belgede bulunamadı, maskelenmedi. Daha kısa bir parça seçin (tek "
                                 "hücre, tek satır).")
            return
        durum.configure(text="Düzeltme uygulandı, yeni temiz kopya öncekinin yerine yazıldı." if not kalan else
                        f"Düzeltme uygulandı; önceki kopya açık ya da değiştirilmiş, silinmedi: {', '.join(kalan)}")

    def onizle(_=None):
        """Seçili belgenin temiz kopyası: göndermeden önce gözle okumak için. Maske etiketleri renklidir. Seçilen metin
        maskelenebilir, yanlış maskelenen etiket açılabilir; belge aynı kurallarla yeniden üretilir."""
        sec = tablo.selection()
        cikti = [c for c in (sonuclar[sec[0]][1].get("cikti") or []) if Path(c).exists()] if sec and sec[0] in sonuclar else []
        if not cikti:
            durum.configure(text="Önizleme için temiz kopyası çıkmış bir belge seçin.")
            return
        p = tk.Toplevel(kok)
        onizlemeler.setdefault(sec[0], []).append(p)
        anlik = sonuclar[sec[0]][1].get("degerler") or {}       # bu pencerede görünen numaraların karşılığı
        p.title(f"Temiz kopya: {Path(cikti[0]).name}")
        p.configure(background=RENK["zemin"])
        p.geometry(f"{int(780 * o)}x{int(600 * o)}")
        c = ttk.Frame(p, padding=12)
        c.pack(fill="both", expand=True)
        try:
            metin = "\n\n".join(onizleme_metni(y) for y in cikti)
        except Exception as e:      # bozuk ya da kilitli dosya: önizleme açılmaz, temiz kopya etkilenmez
            metin = f"Önizleme açılamadı ({e.__class__.__name__}). Temiz kopyayı kendi programıyla açın."
        n = len(_MASKE_ETIKETI.findall(metin))
        kesik = len(metin) > ONIZLEME_SINIRI
        ttk.Label(c, wraplength=int(740 * o), justify="left", text=f"{n} maske etiketi renkli gösterildi. Açık kalan ad, "
                  "numara ya da adres varsa seçip 'Seçileni maskele'ye basın. Yanlış maskelenen etikete tıklayıp 'Maskeyi "
                  "kaldır'a basın (TC, IBAN, telefon, e-posta, kart, kimlik, şifre ve sağlık bilgisi ile bunlardan birini taşıyan değer açılmaz; bu pencerede elle maskelediğiniz yer aynı düğmeyle geri alınır)."
                  + (" Belge uzun: yalnız başı gösteriliyor, tamamı için 'Dosyayı aç'." if kesik else "")).pack(anchor="w")
        dugmeler = ttk.Frame(c)
        dugmeler.pack(side="bottom", fill="x", pady=(8, 0))
        ttk.Button(dugmeler, text="Dosyayı aç", command=lambda: dosya_ac(cikti[0])).pack(side="left")
        ttk.Button(dugmeler, text="Özel terimler…", command=terimleri_ac).pack(side="left", padx=6)
        iid = sec[0]
        ileti = ttk.Label(dugmeler, style="Soluk.TLabel")

        def gonder(terim=None, ac=(), cikar=()):
            if iid in suren:
                return
            eski = duzeltmeler.get(iid, {})
            suren.add(iid)
            kuyruk.put({"iid": iid, "dosya": sonuclar[iid][0], "onceki": eski.get("terimler", []), "duzelt": {
                "terimler": [*(t for t in eski.get("terimler", []) if t not in cikar), *([terim] if terim else [])],
                "acik": {*eski.get("acik", ()), *ac}}})
            durum.configure(text="Temiz kopya düzeltmeyle yeniden üretiliyor…")
            onizlemeleri_kapat(iid)

        def secili():
            return kutu.get("sel.first", "sel.last") if kutu.tag_ranges("sel") else ""

        def maskele():
            if not secili().strip():
                ileti.configure(text="Önce maskelenecek yeri seçin.")
                return
            t = kutu.get("sel.first wordstart" if kutu.get("sel.first").isalnum() else "sel.first",
                         "sel.last -1c wordend" if kutu.get("sel.last -1c").isalnum() else "sel.last").strip()
            if len(K.katla(t)) < 2 or "\n" in t or "#" in t or _MASKE_ETIKETI.search(t):
                ileti.configure(text="Seçim tek satırda, en az iki harf olmalı; etiket içermemeli.")
                return
            gonder(terim=t)

        def kaldir():
            m = _MASKE_ETIKETI.fullmatch(secili().strip())
            degerler = anlik.get(m.group()) if m else None
            if degerler and all(t == "TERİM" for t, _ in degerler):
                # yalnız bu belgede elle eklenen terim geri alınır; "Özel terimler" dosyasındaki terim orada silinir
                vs = {v for _, v in degerler}
                cikar = [t for t in duzeltmeler.get(iid, {}).get("terimler", []) if K.katla(re.sub(r"\s", "", t)) in vs]
                if not cikar:
                    ileti.configure(text="Bu terim 'Özel terimler' dosyasından geliyor; oradan silip belgeyi yeniden tarayın.")
                    return
                gonder(cikar=cikar)
                return
            degerler = {d for d in degerler or () if d[0] != "TERİM"}
            if not degerler:
                ileti.configure(text="Bu maske kaldırılamaz." if m else "Önce bir maske etiketine tıklayın.")
                return
            gonder(ac=degerler)

        if "degerler" in sonuclar[iid][1]:
            ttk.Button(dugmeler, text="Seçileni maskele", command=maskele).pack(side="left")
            ttk.Button(dugmeler, text="Maskeyi kaldır", command=kaldir).pack(side="left", padx=6)
        ileti.pack(side="left")
        kap = ttk.Frame(c)
        kap.pack(fill="both", expand=True, pady=(6, 0))
        kutu = tk.Text(kap, wrap="word", relief="flat", background=RENK["kart"], padx=10, pady=8, font=(aile, 10),
                       highlightthickness=1, highlightbackground=RENK["cizgi"])
        cubuk = ttk.Scrollbar(kap, orient="vertical", command=kutu.yview)
        kutu.configure(yscrollcommand=cubuk.set)
        cubuk.pack(side="right", fill="y")
        kutu.pack(side="left", fill="both", expand=True)
        kutu.tag_config("maske", foreground=RENK["sari"], background=RENK["sari_z"])
        son = 0
        metin = metin[:ONIZLEME_SINIRI]
        for m in _MASKE_ETIKETI.finditer(metin):
            kutu.insert("end", metin[son:m.start()])
            kutu.insert("end", m.group(), "maske")
            son = m.end()
        kutu.insert("end", metin[son:])
        kutu.configure(state="disabled")

        def etiket_sec(olay_):
            if a := kutu.tag_prevrange("maske", kutu.index(f"@{olay_.x},{olay_.y}") + "+1c"):
                kutu.tag_remove("sel", "1.0", "end")
                kutu.tag_add("sel", *a)
        kutu.tag_bind("maske", "<ButtonRelease-1>", etiket_sec)

    def ayar_penceresi():
        """Ayarlar: ayarlar.json elle düzenlenmeden. Değişiklik sonraki belgeden başlayarak geçerlidir."""
        p = tk.Toplevel(kok)
        p.title("Ayarlar")
        p.configure(background=RENK["zemin"])
        p.geometry(f"{int(720 * o)}x{int(500 * o)}")
        p.transient(kok)
        c = ttk.Frame(p, padding=16)
        c.pack(fill="both", expand=True)
        c.columnconfigure(0, weight=1)
        d = K.ayarlar()
        temiz = tk.StringVar(p, str(d.get("temiz_klasor") or ""))
        liste = tk.StringVar(p, str(d.get("personel_listesi") or ""))
        alanlar = d.get("kurum_eposta_alanlari")
        alan_v = tk.StringVar(p, ", ".join(map(str, alanlar)) if isinstance(alanlar, list) else str(alanlar or ""))
        gunluk = tk.BooleanVar(p, d.get("gunluk") is not False)
        dosya_no = tk.BooleanVar(p, d.get("dosya_no") is True)
        hukuk = tk.BooleanVar(p, d.get("hukuk_belgesi") is True)

        def satir(i, baslik, aciklama, degisken, sec=None):
            ttk.Label(c, text=baslik, style="Durum.TLabel").grid(row=3 * i, column=0, sticky="w")
            ttk.Label(c, text=aciklama, style="Soluk.TLabel", wraplength=int(680 * o), justify="left").grid(
                row=3 * i + 1, column=0, columnspan=2, sticky="w")
            ttk.Entry(c, textvariable=degisken).grid(row=3 * i + 2, column=0, sticky="ew", pady=(2, 10))
            if sec:
                ttk.Button(c, text="Seç…", command=sec).grid(row=3 * i + 2, column=1, padx=(6, 0), pady=(2, 10))

        def klasor_sec():
            if y := filedialog.askdirectory(parent=p, title="Temiz kopyaların yazılacağı klasör"):
                temiz.set(str(Path(y)))

        def liste_sec():
            if y := filedialog.askopenfilename(parent=p, title="Kurum personeli listesi",
                                               filetypes=[("Liste", "*.xlsx *.xlsm *.txt *.csv")]):
                liste.set(str(Path(y)))
        satir(0, "Temiz kopya klasörü", "Boş bırakılırsa Masaüstü\\KVKK Temiz Belgeler.", temiz, klasor_sec)
        satir(1, "Kurum personeli listesi (isteğe bağlı)", "Listedeki kişilerin adı YEŞİL belgede açık kalır. Boş bırakılırsa "
              "her ad maskelenir. Excel'de 'Adı Soyadı' sütunu, metin dosyasında her satırda bir ad.", liste, liste_sec)
        satir(2, "Maskelenmeyecek kurum e-posta alanları", "Virgülle ayırın: ornek.gov.tr, ornek.com. Boş bırakılırsa kişi "
              "adresleri maskelenir.", alan_v)
        sar = "Sar.TCheckbutton"   # uzun seçenek yazısı pencereye sığsın, sağdan kesilmesin (05.12.2026)
        ttk.Style(p).configure(sar, background=RENK["zemin"], wraplength=int(660 * o))
        ttk.Checkbutton(c, variable=gunluk, style=sar, text="Yerel tarama günlüğü tut (dosya adı ve içerik yazılmaz, yalnız özet ve "
                        "sayılar; olağan süresi 180 gün)").grid(row=9, column=0, columnspan=2, sticky="w")
        ttk.Checkbutton(c, variable=dosya_no, style=sar, text="Dosya numarasını da maskele (esas, karar, soruşturma, icra); emsal karar "
                        "künyesi de maskelenir").grid(row=10, column=0, columnspan=2, sticky="w")
        ttk.Checkbutton(c, variable=hukuk, style=sar, text="Hukuk belgesi ayarı (avukat): soruşturma, disiplin, iddianame gibi usul "
                        "sözcükleri belgeyi durdurmaz. Sağlık, sendika, din ve kişi hakkındaki mahkûmiyet yine durdurur").grid(
            row=11, column=0, columnspan=2, sticky="w")
        uyari = ttk.Label(c, foreground=RENK["kirmizi"], wraplength=int(680 * o), justify="left")
        uyari.grid(row=12, column=0, columnspan=2, sticky="w", pady=(6, 0))

        def kaydet():
            if sayac["biten"] < sayac["toplam"] or not kuyruk.empty():
                uyari.configure(text="Tarama sürüyor; bitince kaydedin.")
                return
            t, li = temiz.get().strip(), liste.get().strip()
            e = [a.strip().lower().lstrip("@.") for a in re.split(r"[,;\s]+", alan_v.get()) if a.strip()]
            if t and not Path(os.path.expandvars(os.path.expanduser(t))).is_absolute():
                uyari.configure(text="Temiz kopya klasörü tam yol olmalı (örnek: D:\\Temiz).")
                return
            hedef = Path(os.path.expandvars(os.path.expanduser(li)))
            if li and not (hedef if hedef.is_absolute() else K.AYAR_KLASORU / hedef).is_file():
                uyari.configure(text="Personel listesi dosyası bulunamadı.")
                return
            if hata := [a for a in e if not re.fullmatch(r"[a-z0-9-]+(\.[a-z0-9-]+)+", a)]:
                uyari.configure(text=f"E-posta alanı geçersiz: {hata[0]}")
                return
            try:
                K.ayar_yaz({"temiz_klasor": t, "personel_listesi": li, "kurum_eposta_alanlari": e,
                            "gunluk": None if gunluk.get() else False, "dosya_no": True if dosya_no.get() else None,
                            "hukuk_belgesi": True if hukuk.get() else None})
            except K.AyarHatasi as h:
                uyari.configure(text=f"Kaydedilmedi: {h}")
                return
            temiz_klasoru_yenile()
            alt_yaz()
            n = len(K._personel())
            durum.configure(text="Ayarlar kaydedildi." + (f" Personel listesi: {n} ad." if n else
                            " DİKKAT: personel listesinden ad okunamadı, her ad maskelenir." if li else ""))
            p.destroy()
        dugmeler = ttk.Frame(c)
        dugmeler.grid(row=13, column=0, columnspan=2, sticky="ew", pady=(14, 0))
        ttk.Button(dugmeler, text="Kaydet", style="Ana.TButton", command=kaydet).pack(side="left")
        ttk.Button(dugmeler, text="Vazgeç", command=p.destroy).pack(side="left", padx=6)
        ttk.Button(dugmeler, text="Özel terimler…", command=terimleri_ac).pack(side="right")

        def gunlugu_sil():
            from tkinter import messagebox
            if messagebox.askyesno("Kişisel Veri Maskeleme", "Yerel tarama günlüğü silinsin mi? Geri alınamaz.", parent=p):
                try:
                    GUNLUK.unlink(missing_ok=True)
                    uyari.configure(text="Günlük silindi.")
                except OSError as h:
                    uyari.configure(text=f"Günlük silinemedi: {h.__class__.__name__}")
        ttk.Button(dugmeler, text="Günlüğü sil", command=gunlugu_sil).pack(side="right", padx=6)

    def metin_penceresi():
        """Dosya yok, metin var: yapıştır, maskele, panoya al. Hiçbir şey diske yazılmaz."""
        p = tk.Toplevel(kok)
        p.title("Metin yapıştır · maskele · kopyala")
        p.configure(background=RENK["zemin"])
        p.geometry(f"{int(780 * o)}x{int(600 * o)}")
        cerceve = ttk.Frame(p, padding=12)
        cerceve.pack(fill="both", expand=True)
        ttk.Label(cerceve, text="Yapay zekâ aracına yapıştıracağınız metni önce buraya yapıştırın. Hiçbir şey diske "
                  "yazılmaz.").pack(anchor="w")
        kutu = dict(wrap="word", relief="flat", background=RENK["kart"], padx=8, pady=6, font=(aile, 10),
                    highlightthickness=1, highlightbackground=RENK["cizgi"])
        giris = tk.Text(cerceve, height=10, **kutu)
        giris.pack(fill="both", expand=True, pady=(4, 6))
        dugmeler = ttk.Frame(cerceve)
        dugmeler.pack(fill="x")
        sonuc = ttk.Label(cerceve, justify="left", wraplength=int(740 * o))
        cikis_kutusu = tk.Text(cerceve, height=10, **kutu)

        def maskele():
            cikis_kutusu.delete("1.0", "end")       # önce silinir: hata olursa önceki metnin sonucu kutuda kalmasın
            try:
                r = metin_maskele(giris.get("1.0", "end-1c"))
            except Exception as e:
                r = {"durum": "red", "sebep": [f"beklenmeyen hata: {e.__class__.__name__}"]}
            if r["durum"] == "kirmizi":
                sonuc.configure(foreground=RENK["kirmizi"], text="KIRMIZI: maskeli metin üretilmedi, yapay zekâ "
                                "aracına YAPIŞTIRMAYIN. Sebep: " + "; ".join(f"{k} ({d})" for k, d, _ in r["sebepler"]))
            elif r["durum"] == "red":
                sonuc.configure(foreground=RENK["mor"], text="Metin verilmedi: " + "; ".join(r["sebep"]))
            else:
                cikis_kutusu.insert("1.0", r["metin"])
                sonuc.configure(foreground=RENK["yesil"], text="Maskelendi (" + r["sinif"] + "). " + (
                    "; ".join(rapor_satirlari(r)) or "Program maskelenecek bilgi bulamadı; belgeyi gözle okuyun."))

        def kopyala():
            p.clipboard_clear()
            p.clipboard_append(cikis_kutusu.get("1.0", "end-1c"))
            sonuc.configure(text=sonuc.cget("text").split(" · Panoya")[0] + " · Panoya kopyalandı.")

        ttk.Button(dugmeler, text="Maskele", style="Ana.TButton", command=maskele).pack(side="left")
        ttk.Button(dugmeler, text="Maskeli metni panoya kopyala", command=kopyala).pack(side="left", padx=6)
        sonuc.pack(fill="x", pady=(8, 4))
        cikis_kutusu.pack(fill="both", expand=True)
        giris.focus_set()

    def dosya_sec(kuru=False):
        secilen = filedialog.askopenfilenames(parent=kok, title="Taranacak belgeleri seçin")
        if secilen:
            kuyruk.put([("deneme", f) for f in secilen] if kuru else list(secilen))

    ttk.Button(dugme, text="Dosya seç…", style="Ana.TButton", command=dosya_sec).pack(side="left")
    ttk.Button(dugme, text="Metin yapıştır…", command=metin_penceresi).pack(side="left", padx=6)
    ttk.Button(dugme, text="Deneme…", command=lambda: dosya_sec(True)).pack(side="left")
    ttk.Button(dugme, text="Ayarlar…", command=ayar_penceresi).pack(side="right")
    ttk.Button(dugme, text="Temiz belgeler klasörü", command=temizi_ac).pack(side="right", padx=6)
    ttk.Button(dugme, text="Önizle", command=onizle).pack(side="right")
    tablo.bind("<Return>", onizle)
    tablo.bind("<space>", onizle)
    alan.bind("<Button-1>", lambda _: dosya_sec())

    if not _surukle_birak(kok, kuyruk.put):
        durum.configure(text="Hazır. Dosyayı masaüstündeki 'Kişisel Veri Maskeleme' simgesine bırakın ya da 'Dosya seç…'e basın.")
    if ilk_dosyalar:
        kuyruk.put(list(ilk_dosyalar))
    kok.after(100, olaylari_isle)
    try:
        kok.mainloop()
    finally:
        kuyruk.put(None)


def gecici_artiklari_temizle(yas_sn: int = 3600) -> int:
    """Önceki çalışmadan kalan geçici klasörler (ara çıktı, açılan arşiv ve paket): program elektrik kesintisi ya da zorla kapatma ile
    düşerse TemporaryDirectory silinmez, maskeli ama denetimden geçmemiş ara çıktı %TEMP%'te kalır (22.11.2026 bağımsız
    denetim). Bir saatten eski olanlar silinir; o sırada çalışan başka bir pencerenin klasörüne dokunulmaz."""
    import shutil
    n, simdi = 0, time.time()
    try:
        adaylar = [p for d in ("kvkk-tarama-*", "kvkk-eyp-*", "kvkk-b64-*", "kvm-mcp-*")
                   for p in Path(tempfile.gettempdir()).glob(d)]
    except OSError:
        return 0
    for p in adaylar:
        try:
            if p.is_dir() and simdi - p.stat().st_mtime > yas_sn:
                shutil.rmtree(p, ignore_errors=True)
                n += not p.exists()
        except OSError:
            continue
    return n


KULLANIM = """Kişisel Veri Maskeleme: belgedeki kişisel veriyi bu bilgisayarda maskeler (internetsiz).

Kullanım:
  tarama.py [belge ...]                      pencereyi açar (belge verilirse taramaya alır)
  tarama.py --konsol belge.pdf [klasor ...]  pencere olmadan tarar; temiz kopya Masaüstündeki KVKK Temiz Belgeler klasörüne
  tarama.py --konsol --hedef KLASOR belge    temiz kopyayı KLASOR içine yazar
  tarama.py --konsol --rapor belge           her belgenin altına dayanaklı döküm ekler
  tarama.py --metin < metin.txt              metni standart girişten okur, maskeli hâlini çıkışa verir; dosya yazmaz
  tarama.py --surum                          sürümü ve OCR kurulumunu yazar (OCR eksikse dönüş kodu 1)
  tarama.py --help                           bu yardım

Dönüş kodu: 0 tamam; 1 temiz kopya çıkmayan belge var (KIRMIZI ya da okunamadı) ya da kurulum eksik; 2 hatalı seçenek.
Maskeli belge anonim sayılmaz; temiz kopyayı paylaşmadan önce okuyun."""

if __name__ == "__main__":
    arg = sys.argv[1:]
    try:
        if arg[:1] != ["--metin"] and "--hedef" not in arg:                   # boru kipi diske hiçbir şey yazmaz, klasör de açmaz
            TEMIZ.mkdir(parents=True, exist_ok=True)     # klasör ilk temiz kopyayı beklemeden masaüstünde görünsün
            gecici_artiklari_temizle()
    except OSError:
        pass
    if sys.platform == "win32":
        for akis in (sys.stdout, sys.stderr):                # hata iletisi de UTF-8: Türkçe harf bozuk basılmasın
            if akis:
                akis.reconfigure(encoding="utf-8", errors="replace")
    from belge import kurulum_eksigi
    eksik = kurulum_eksigi()
    if arg[:1] in (["--help"], ["-h"], ["--yardim"], ["--yardım"], ["/?"]):
        print(KULLANIM)
        sys.exit(0)
    if arg[:1] in (["--surum"], ["--version"]):
        # Kurulum denetimi: OCR eksikse dönüş kodu 1 (otomatik sınama ve kurulum betiği eksiği yakalasın)
        print(f"Kişisel Veri Maskeleme {SURUM} · OCR: {eksik or 'hazır'}")
        sys.exit(1 if eksik else 0)
    if arg[:1] and arg[0].startswith("--") and arg[0] not in ("--metin", "--konsol") and not Path(arg[0]).exists():
        # Bilinmeyen seçenek pencere açıp beklemez (komut satırı ve ajan takılmasın)
        print(f"Bilinmeyen seçenek: {arg[0]}", file=sys.stderr)
        print(KULLANIM, file=sys.stderr)
        sys.exit(2)
    if arg[:1] == ["--metin"]:
        # Boru kipi: metin standart girişten okunur, maskeli hâli standart çıkışa verilir; hiçbir dosya yazılmaz.
        # KIRMIZI ya da çıkış denetiminden geçmeyen metin için çıkışa HİÇBİR ŞEY yazılmaz, kod 1 döner.
        if sys.platform == "win32" and sys.stderr:
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
        r = metin_maskele(sys.stdin.buffer.read())
        if r["durum"] != "tamam":
            print("KIRMIZI: metin verilmedi. " + "; ".join(f"{k} ({d})" for k, d, _ in r.get("sebepler", []))
                  if r["durum"] == "kirmizi" else "Metin verilmedi: " + "; ".join(r.get("sebep", [])), file=sys.stderr)
            sys.exit(1)
        sys.stdout.write(r["metin"])
        for satir in rapor_satirlari(r):
            print(satir, file=sys.stderr)
        sys.exit(0)
    if arg[:1] == ["--konsol"]:
        # --hedef klasör: temiz kopya o klasöre yazılır (yerel ajan bağlantısı; belgeler/YAPAY-ZEKA-ARACLARI.md)
        hedef = TEMIZ
        if "--hedef" in arg:
            i = arg.index("--hedef")
            if i + 1 >= len(arg) or arg[i + 1].startswith("--"):
                print("--hedef için klasör yazın.", file=sys.stderr)
                sys.exit(2)
            hedef = Path(arg[i + 1])
            hedef.mkdir(parents=True, exist_ok=True)
            arg = arg[:i] + arg[i + 2:]
        if sys.platform == "win32":
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        if eksik:
            print(f"UYARI: OCR kurulumu eksik, PDF görüntüsü ve fotoğraf okunamaz: {eksik}", file=sys.stderr)
        kod = 0
        rapor = "--rapor" in arg        # her belgenin altına dayanaklı döküm (ne maskelendi, hangi maddeye göre)
        belgeler = Acilan()
        for a in (x for x in arg[1:] if x != "--rapor"):
            try:
                belgeler.kat(dosyalari_ac([a]))
            except Exception:           # açılamayan arşiv öteki belgeleri durdurmaz: isle() sebebini yazar
                belgeler.append(a)
        for satir in belgeler.notlar:
            print("İŞLENMEYEN DOSYA · " + satir)
            kod = 1
        for f in belgeler:
            r = isle(f, cikis=hedef)
            gunluk_yaz(f, r)
            print(f"{r['durum'].upper()} · {r.get('sinif', '')} · {r.get('sayim') or {}} · "
                  + (", ".join(Path(c).name for c in r.get("cikti", [])) or "; ".join(r.get("sebep", []))))
            for satir in [f"Eksik: {e}" for e in r.get("eksik") or []] + [f"Uyarı: {u}" for u in r.get("uyari") or []]:
                print("   · " + satir)
            if rapor:
                for satir in rapor_satirlari(r):
                    print("   · " + satir)
                for k, d, _ in (r.get("sebepler") or []) if r["durum"] == "kirmizi" else []:
                    print(f"   · KIRMIZI, {k}: {d}")
            kod |= r["durum"] not in ("tamam", "kismi")
        if rapor:
            print("   ℹ " + K.CIKTI_NOTU)
        sys.exit(kod)
    if eksik:
        import tkinter as tk
        from tkinter import messagebox
        k = tk.Tk()
        k.withdraw()
        messagebox.showwarning("Kişisel Veri Maskeleme", "OCR kurulumu eksik: taranmış PDF ve fotoğraflar okunamaz, bu belgeler "
                               f"için temiz kopya çıkmaz.\n\n{eksik}")
        k.destroy()
    pencere(arg)
