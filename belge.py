"""
Kişisel Veri Maskeleme: belge açma ve yerel OCR katmanı (PyMuPDF yerine serbest lisanslı parçalar)
- Kaynak: PDF (pypdfium2, Apache-2.0 / BSD-3), görüntü (Pillow, HPND), OCR (Tesseract programı, Apache-2.0)
- Çıktı: Belge / Sayfa nesneleri (metin katmanı, görüntü, gömülü görsel kutuları, ek, not, meta) ve ocr(img) → OcrMetni
- Kullanım: from belge import Belge, ocr;  with Belge.ac(yol) as d: for s in d: s.metin(), s.goruntu(z)
- Tesseract: program klasöründe ya da bir üstünde tesseract/ (taşınabilir), yoksa PATH; dil dosyaları tessdata/. Ağ kullanmaz,
  görüntü diske yazılmaz (stdin → stdout).
Son güncelleme: 2026-11-08
"""
import io
import os
import shutil
import subprocess
import sys
import threading
import time
from pathlib import Path

import pypdfium2 as pdfium
import pypdfium2.raw as pdfium_c
from PIL import Image, ImageOps

_PROG = Path(__file__).resolve().parent
# Tesseract ve dil dosyaları önce program klasöründe (kurulum paketi), sonra bir üst klasörde (geliştirme düzeni) aranır;
# ikisi de yoksa sistemdeki kurulum kullanılır (Linux/macOS paket yöneticisi)
_KOKLER = (_PROG, _PROG.parent)
_SISTEM_TESSDATA = [Path(p) for p in (os.environ.get("TESSDATA_PREFIX", ""), "/usr/share/tesseract-ocr/5/tessdata",
                                      "/usr/share/tesseract-ocr/4.00/tessdata", "/usr/share/tessdata",
                                      "/opt/homebrew/share/tessdata", "/usr/local/share/tessdata") if p]
TESSDATA = next((k for k in [k / "tessdata" for k in _KOKLER] + _SISTEM_TESSDATA
                 if (k / "tur.traineddata").is_file()), _PROG / "tessdata")
_TESS_YOLLAR = [k / "tesseract" / ad for k in _KOKLER for ad in ("tesseract.exe", "tesseract")]
OCR_SURE = 300   # saniye: tek görüntü okuması bundan uzun sürerse kesilir (yoğun 300 DPI sayfa paralel işte 60 sn'yi aşıyordu)


class OcrHatasi(RuntimeError):
    """Yazı tanıma (Tesseract) çalışmadı: program yok, süre doldu ya da hata kodu döndü. İleti belge içeriği taşımaz;
    pencerede hatanın türü yerine bu ileti gösterilir (22.11.2026, 0.19.0)."""


def tesseract_yolu() -> str:
    for y in _TESS_YOLLAR:
        if y.is_file():
            return str(y)
    y = shutil.which("tesseract")
    if y:
        return y
    raise OcrHatasi("Tesseract programı bulunamadı (program klasöründe tesseract/ ya da sistemde)")


def kurulum_eksigi():
    """OCR kurulumu eksikse kullanıcıya gösterilecek açıklama, tamsa None. Eksik kurulumda program yine güvenli
    çalışır (görüntü "okunamadı" sayılır, dosya yazılmaz) ama her fotoğraf reddedilir; sebep açıkça söylenmeli."""
    try:
        tesseract_yolu()
    except OcrHatasi as h:
        return str(h)
    if not (TESSDATA / "tur.traineddata").is_file():
        return f"Türkçe dil dosyası yok: {TESSDATA / 'tur.traineddata'}"
    if not (TESSDATA / "configs" / "tsv").is_file():
        return f"Tesseract çıktı ayarı yok: {TESSDATA / 'configs' / 'tsv'} (tessdata/configs klasörünü kopyalayın)"
    return None


def ocr_dili():
    diller = {p.stem for p in TESSDATA.glob("*.traineddata")}
    return "tur+eng" if {"tur", "eng"} <= diller else ("tur" if "tur" in diller else "eng")


class OcrMetni(str):
    """OCR metni; .sozcukler: [(x0, y0, x1, y1, sözcük, blok, satır)] görüntü pikseli cinsinden; .guven: Tesseract'ın
    sözcük güveninin karakter ağırlıklı ortalaması (0-100, sözcük yoksa 0)."""
    sozcukler = ()
    guven = 0.0
    dusuk = 1.0          # güveni 60'ın altındaki sözcüklerin karakter payı (sözcük yoksa 1)


_is = threading.local()      # bu iş parçacığının Tesseract'a harcattığı işlemci süresi (sayfalar paralel okunur)


def islemci_suresi() -> float:
    """Bu iş parçacığının ve çağırdığı Tesseract'ın işlemci süresi (saniye). Duvar saati yük altında hızlı akar: aynı sayfa
    boş makinede tam, yoğun makinede eksik okunuyordu (24.11.2026)."""
    return time.thread_time() + getattr(_is, "tesseract", 0.0)


def _surec_islemci(p, duvar: float) -> float:
    """Biten sürecin işlemci süresi; ölçülemiyorsa (Windows dışı) duvar saati."""
    if sys.platform == "win32":
        import ctypes
        from ctypes import wintypes
        t = [wintypes.FILETIME() for _ in range(4)]
        islev = ctypes.WinDLL("kernel32", use_last_error=True).GetProcessTimes
        islev.argtypes = [wintypes.HANDLE] + [ctypes.POINTER(wintypes.FILETIME)] * 4
        if islev(int(p._handle), *(ctypes.byref(x) for x in t)):
            return sum((x.dwHighDateTime << 32) + x.dwLowDateTime for x in t[2:]) / 1e7
    return duvar


def ocr(img, dpi=None, dil=None, psm=3) -> OcrMetni:
    """PIL görüntüsünü Tesseract ile okur (varsayılan otomatik sayfa bölümleme, psm 3; tablo geçişinde 6 ya da 4).
    Görüntü bellekten borulanır, diske yazılmaz. Okuma hatası istisna fırlatır: çağıran taraf okunamadı sayar
    (fail-closed). dil verilmezse tur+eng."""
    b = io.BytesIO()
    img.save(b, format="PNG")
    komut = [tesseract_yolu(), "stdin", "stdout", "-l", dil or ocr_dili(), "--tessdata-dir", str(TESSDATA), "--psm", str(int(psm))]
    if dpi:
        komut += ["--dpi", str(int(dpi))]
    komut.append("tsv")
    ortam = dict(os.environ, OMP_THREAD_LIMIT="1")
    bayrak = getattr(subprocess, "CREATE_NO_WINDOW", 0) if sys.platform == "win32" else 0
    try:
        t0 = time.perf_counter()
        with subprocess.Popen(komut, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE, env=ortam,
                              creationflags=bayrak) as r:
            try:
                cikti, _ = r.communicate(b.getvalue(), timeout=OCR_SURE)
            except BaseException:
                r.kill()
                raise
            _is.tesseract = getattr(_is, "tesseract", 0.0) + _surec_islemci(r, time.perf_counter() - t0)
    except subprocess.TimeoutExpired:
        raise OcrHatasi(f"bir görüntünün okunması {OCR_SURE} saniyeyi aştı") from None
    except OSError:
        raise OcrHatasi("Tesseract programı çalıştırılamadı") from None
    if r.returncode != 0:
        raise OcrHatasi(f"Tesseract hata kodu {r.returncode}")
    satirlar, sozcukler, guvenler, sira, gt, gn, gd = {}, [], [], [], 0.0, 0, 0
    for i, satir in enumerate(cikti.decode("utf-8", errors="replace").splitlines()):
        p = satir.split("\t")
        if i == 0 or len(p) < 12 or p[0] != "5":
            continue
        w = p[11].strip()
        if not w:
            continue
        blok, par, sat = int(p[2]), int(p[3]), int(p[4])
        x, y, gen, yuk = (int(v) for v in p[6:10])
        anahtar = (blok, par * 1000 + sat)
        if anahtar not in satirlar:
            satirlar[anahtar] = []
            sira.append(anahtar)
        satirlar[anahtar].append(w)
        sozcukler.append((float(x), float(y), float(x + gen), float(y + yuk), w, anahtar[0], anahtar[1]))
        guvenler.append(0.0)
        try:
            gv = max(0.0, float(p[10]))
            guvenler[-1] = gv
            gt, gn, gd = gt + gv * len(w), gn + len(w), gd + (len(w) if gv < 60 else 0)
        except ValueError:
            pass
    m = OcrMetni("".join(" ".join(satirlar[a]) + "\n" for a in sira))
    m.sozcukler = sozcukler
    m.sozcuk_guven = guvenler        # sozcukler ile aynı sırada (iki geçiş birleştirilirken kırıntı ayıklanır)
    m.guven = gt / gn if gn else 0.0
    m.dusuk = gd / gn if gn else 1.0
    return m


GORSEL_UZANTI = {".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp", ".gif", ".webp"}


HARF_SINIRI = 400_000     # görünmez harf ölçüsünün sayfa başına sınırı
CIZGI_YAZI = 2000
BICIMLER = ["JPEG", "PNG", "TIFF"]         # çok kareli telefon fotoğrafını (MPO) JPEG çözücüsü açar
GOMULU_BICIMLER = ["GIF", "BMP", "DIB", "WEBP", "WMF"]      # Pillow EMF'yi de "WMF" eklentisiyle açar


def gorsel_ac(kaynak, gomulu=False):
    """Pillow ile görsel açar, yalnız desteklenen biçimlerle: uzantısı .png olan dosyanın içeriği Pillow'un tanıdığı
    onlarca biçimden (PSD, FITS, EPS …) herhangi biri olabilir ve o biçimin çözücüsü çalışır (22.12.2026)."""
    return Image.open(kaynak, formats=[*BICIMLER, *GOMULU_BICIMLER] if gomulu else BICIMLER)


class Sayfa:
    """Tek sayfa. PDF sayfasında boyut punto (1/72 inç); görüntü sayfasında piksel."""

    def __init__(self, belge, pdf_sayfa=None, img=None):
        self._b, self._p, self._img = belge, pdf_sayfa, img

    @property
    def pdf_mi(self) -> bool:
        return self._p is not None

    @property
    def dpi(self):
        """Görüntü sayfasının dosyadaki DPI bilgisi (yoksa None)."""
        if self._img is None:
            return None
        d = self._img.info.get("dpi")
        try:
            return float(d[0]) if d and float(d[0]) > 1 else None
        except (TypeError, ValueError):
            return None

    @property
    def boyut(self):
        if self._p is not None:
            return self._p.get_size()
        return self._img.size

    def metin(self, ham=False) -> str:
        """PDF metin katmanı (görüntü sayfasında boş). Görünmeyen harfler (gorunmez_harfler) çıkarılır; ham=True
        katmanın tamamını verir (sınıflandırma: görünmeyen damga da belgenin türünü söyler)."""
        if self._p is None:
            return ""
        gizli = set() if ham else self.gorunmez_harfler()
        tp = self._p.get_textpage()
        try:
            t = tp.get_text_range()
            if gizli:
                n = pdfium_c.FPDFText_CountChars(tp.raw)
                harfler = [chr(pdfium_c.FPDFText_GetUnicode(tp.raw, i)) for i in range(n)]
                if "".join(harfler) == t:
                    t = "".join(h for i, h in enumerate(harfler) if i not in gizli)
        finally:
            tp.close()
        return t.replace("\r\n", "\n").replace("\r", "\n")

    def gorunmez_harfler(self) -> set:
        """Metin katmanında olup sayfada görünmeyen harflerin sırası: beyaz zemine beyaz yazı, üstü kutuyla örtülmüş
        yazı, çizilmeyen (görünmez kipli, saydam) yazı, bir puntonun altındaki yazı. Sayfa çizilir; harfin kutusu
        (yarım punto payla) tek renkse harf görünmüyordur. Görünür "626018" + görünmez "Q" + "15964" ekranda 11
        haneli numaradır, metin katmanında örüntüden kaçar; kara kutuyla "karartılmış" yazı da katmanda durur
        (22.11.2026 bağımsız denetim). Taranmış sayfanın görünmez OCR katmanı resmin üstündedir, kutusu tek renk
        değildir ve korunur. Kutuya komşu harfin mürekkebi taşıyorsa komşunun yeri çıkarılıp kalana, kalan azsa harfin
        kendi rengine bakılır (22.12.2026: iki siyah hane arasındaki beyaz "Q" görünür sayılıyor, numarayı bölüyordu).
        Ölçülemeyen sayfa gorunmez_olculdu = False ile bildirilir."""
        if self._p is None:
            return set()
        if getattr(self, "_gorunmez", None) is not None:
            return self._gorunmez
        import ctypes
        import numpy as np
        gizli, adaylar = set(), []
        self.gorunmez_olculdu = True
        tp = self._p.get_textpage()
        try:
            n = pdfium_c.FPDFText_CountChars(tp.raw)
            if n > HARF_SINIRI:
                self.gorunmez_olculdu = False
            if 0 < n <= HARF_SINIRI:
                olcek = 2.0
                bm = self._p.render(scale=olcek, draw_annots=True)
                a = np.asarray(bm.to_pil().convert("RGB"), dtype=np.int16)
                bm.close()                                   # çizim belleği hemen bırakılır (27.11.2026)
                yuk, gen = a.shape[:2]
                sol, sag, alt, ust = (ctypes.c_double() for _ in range(4))
                dx, dy = ctypes.c_int(), ctypes.c_int()
                resimler = self.gorsel_kutulari()

                def aygit(x, y):
                    pdfium_c.FPDF_PageToDevice(self._p.raw, 0, 0, gen, yuk, 0, x, y, dx, dy)
                    return dx.value, dy.value

                for i in range(n):
                    ch = chr(pdfium_c.FPDFText_GetUnicode(tp.raw, i))
                    if ch.isspace() or ch == "\x00" or pdfium_c.FPDFText_IsGenerated(tp.raw, i) == 1:
                        continue
                    if 0 < pdfium_c.FPDFText_GetFontSize(tp.raw, i) < 1.0:
                        gizli.add(i)
                        continue
                    if not pdfium_c.FPDFText_GetCharBox(tp.raw, i, sol, sag, alt, ust):
                        continue
                    nesne = pdfium_c.FPDFText_GetTextObject(tp.raw, i)
                    kip = pdfium_c.FPDFTextObj_GetTextRenderMode(nesne) if nesne else -1
                    if kip in (pdfium_c.FPDF_TEXTRENDERMODE_INVISIBLE, pdfium_c.FPDF_TEXTRENDERMODE_CLIP):
                        # çizilmeyen harf: resmin üstündeyse taranmış sayfanın OCR katmanıdır (korunur), değilse görünmez
                        ox, oy = (sol.value + sag.value) / 2, (alt.value + ust.value) / 2
                        if not any(min(x0_, x1_) <= ox <= max(x0_, x1_) and min(y0_, y1_) <= oy <= max(y0_, y1_)
                                   for x0_, y0_, x1_, y1_ in resimler):
                            gizli.add(i)
                        continue
                    kose =[aygit(x, y) for x in (sol.value, sag.value) for y in (alt.value, ust.value)]
                    x0, x1 = min(k[0] for k in kose) - 1, max(k[0] for k in kose) + 2
                    y0, y1 = min(k[1] for k in kose) - 1, max(k[1] for k in kose) + 2
                    x0, y0, x1, y1 = max(0, x0), max(0, y0), min(gen, x1), min(yuk, y1)
                    if x1 - x0 < 2 or y1 - y0 < 2:
                        continue                     # sayfa dışı ya da ölçülemeyen kutu: karar verilmez
                    bolge = a[y0:y1, x0:x1].reshape(-1, 3)
                    if int((bolge.max(axis=0) - bolge.min(axis=0)).max()) < 12:
                        gizli.add(i)
                    adaylar.append((i, x0, y0, x1, y1))
                rk = [ctypes.c_uint() for _ in range(4)]
                for s, (i, x0, y0, x1, y1) in enumerate(adaylar):
                    if i in gizli:
                        continue
                    komsu = [k for k in adaylar[max(0, s - 2):s] + adaylar[s + 1:s + 3]
                             if k[1] < x1 and k[3] > x0 and k[2] < y1 and k[4] > y0]
                    if not komsu or not pdfium_c.FPDFText_GetFillColor(tp.raw, i, *rk):
                        continue
                    bolge = a[y0:y1, x0:x1]
                    kalan = np.ones(bolge.shape[:2], dtype=bool)
                    for _, kx0, ky0, kx1, ky1 in komsu:
                        kalan[max(0, ky0 - y0):max(0, ky1 - y0), max(0, kx0 - x0):max(0, kx1 - x0)] = False
                    k = bolge[kalan]
                    if len(k) and int((k.max(axis=0) - k.min(axis=0)).max()) >= 12:
                        continue                     # komşuya ait olmayan mürekkep var: harf görünüyor
                    if rk[3].value < 8 or len(k) >= 0.5 * kalan.size:
                        gizli.add(i)
                        continue
                    renk, say = np.unique(bolge.reshape(-1, 3), axis=0, return_counts=True)
                    zemin = renk[say.argmax()]
                    if max(abs(int(z) - r.value) for z, r in zip(zemin, rk)) < 12:
                        gizli.add(i)                 # harf zeminle aynı renkte; kutudaki mürekkep komşunundur
        except Exception:
            gizli = set()
            self.gorunmez_olculdu = False
        finally:
            tp.close()
        self._gorunmez = gizli
        return gizli

    def katmansiz_goruntu(self, olcek: float):
        """Sayfanın görüntüsü, metin katmanındaki harflerin yeri zemin rengine boyanmış: geriye katmanda OLMAYAN yazı
        (taranmış resim, çizgiye çevrilmiş yazı) kalır. Dönüş: (görüntü, katmanın kapladığı yer maskesi). 22.12.2026:
        altında e-imza satırı olan taranmış sayfanın resmi okunmadan "tamam" çıkıyordu."""
        import ctypes
        import numpy as np
        gizli = self.gorunmez_harfler()
        a = np.array(self.goruntu(olcek))
        yuk, gen = a.shape[:2]
        maske = np.zeros((yuk, gen), dtype=bool)
        tp = self._p.get_textpage()
        sol, sag, alt, ust = (ctypes.c_double() for _ in range(4))
        dx, dy = ctypes.c_int(), ctypes.c_int()
        try:
            for i in range(min(pdfium_c.FPDFText_CountChars(tp.raw), HARF_SINIRI)):
                if i in gizli or chr(pdfium_c.FPDFText_GetUnicode(tp.raw, i)).isspace() \
                        or not pdfium_c.FPDFText_GetCharBox(tp.raw, i, sol, sag, alt, ust):
                    continue
                kose = []
                for x in (sol.value, sag.value):
                    for y in (alt.value, ust.value):
                        pdfium_c.FPDF_PageToDevice(self._p.raw, 0, 0, gen, yuk, 0, x, y, dx, dy)
                        kose.append((dx.value, dy.value))
                pay = 2 + int(0.12 * (max(k[1] for k in kose) - min(k[1] for k in kose)))
                x0, x1 = max(0, min(k[0] for k in kose) - pay), min(gen, max(k[0] for k in kose) + pay)
                y0, y1 = max(0, min(k[1] for k in kose) - pay), min(yuk, max(k[1] for k in kose) + pay)
                if x1 > x0 and y1 > y0:
                    maske[y0:y1, x0:x1] = True
                    a[y0:y1, x0:x1] = np.median(np.concatenate([a[y0, x0:x1], a[y1 - 1, x0:x1]]), axis=0)
        finally:
            tp.close()
        return Image.fromarray(a), maske

    def gorsel_payi(self) -> float:
        """Sayfanın görsellerle kaplı payı (kutuların birleşimi): yüz ince şeride bölünmüş tarama da tam sayfadır."""
        import numpy as np
        if self._p is None:
            return 1.0
        izgara = np.zeros((200, 200), dtype=bool)
        x_0, y_0, x_1, y_1 = self._p.get_bbox()
        w, h = (x_1 - x_0) or 1, (y_1 - y_0) or 1
        for x0, y0, x1, y1 in self.gorsel_kutulari():
            x0, x1 = sorted(((x0 - x_0) / w * 200, (x1 - x_0) / w * 200))
            y0, y1 = sorted(((y0 - y_0) / h * 200, (y1 - y_0) / h * 200))
            izgara[max(0, int(y0)):max(0, int(y1) + 1), max(0, int(x0)):max(0, int(x1) + 1)] = True
        return float(izgara.mean())

    def gorsel_siniri(self, olcek: float):
        """Görselleri kapsayan dikdörtgen, goruntu(olcek) pikselinde (x0, y0, x1, y1); görsel yoksa None."""
        import ctypes
        if self._p is None or not (kutular := self.gorsel_kutulari()):
            return None
        gen, yuk = (max(1, round(v * olcek)) for v in self.boyut)
        dx, dy, n = ctypes.c_int(), ctypes.c_int(), []
        for x0, y0, x1, y1 in kutular:
            for x, y in ((x0, y0), (x0, y1), (x1, y0), (x1, y1)):
                pdfium_c.FPDF_PageToDevice(self._p.raw, 0, 0, gen, yuk, 0, x, y, dx, dy)
                n.append((min(max(dx.value, 0), gen), min(max(dy.value, 0), yuk)))
        return min(a for a, _ in n), min(b for _, b in n), max(a for a, _ in n), max(b for _, b in n)

    def cizgi_yazi_olasi(self) -> bool:
        """Sayfada yazı olabilecek kadar çok çizgi parçası var mı? Harfleri çizgiye (eğriye) çevrilmiş yazının metin
        katmanı ve görseli yoktur; yaklaşık 80 harf 2.000 çizgi parçasıdır."""
        if self._p is None:
            return False
        parca = 0
        for n, o in enumerate(self._p.get_objects(filter=[pdfium_c.FPDF_PAGEOBJ_PATH], max_depth=15)):
            k = pdfium_c.FPDFPath_CountSegments(o.raw)
            parca += k if k >= 10 else 0          # tablo çizgisi ve kutusu (en çok 5 parça) harf değildir
            if parca >= CIZGI_YAZI or n > 20_000:
                return True
        return False

    def satir_parcalari(self):
        """Metin katmanının satırları, her satır yatay boşlukla ayrılmış parçalarıyla: [[(x0, x1, metin), …], …].
        metin() sütun arasındaki boşluğu tek boşluğa indirir; tablonun sütunu yalnız harflerin sayfadaki yerinden
        anlaşılır (12.11.2026: PDF kişi listesinde başlığı "Telefon", "Sicil No" olan sütunun değeri düz metinde
        etiketsiz kalıyor ve maskelenmiyordu). Satır sayısı ve sırası metin() ile aynıdır; karakter dizisi metin() ile
        aynı çıkmazsa ya da sayfa PDF değilse None döner (geometri güvenilmez: çağıran düz metin kuralına düşer)."""
        if self._p is None:
            return None
        import ctypes
        tp = self._p.get_textpage()
        try:
            n = pdfium_c.FPDFText_CountChars(tp.raw)
            if n <= 0 or n > 400_000:
                return None
            asil = tp.get_text_range()
            sol, sag, alt, ust = (ctypes.c_double() for _ in range(4))
            dizi = []
            for i in range(n):
                ch = chr(pdfium_c.FPDFText_GetUnicode(tp.raw, i))
                if ch.isspace() or ch == "\x00":
                    dizi.append((ch, 0.0, 0.0, 0.0))
                    continue
                if not pdfium_c.FPDFText_GetCharBox(tp.raw, i, sol, sag, alt, ust):
                    return None
                dizi.append((ch, min(sol.value, sag.value), max(sol.value, sag.value), abs(ust.value - alt.value)))
        except (ValueError, OverflowError):
            return None
        finally:
            tp.close()
        if "".join(c for c, *_ in dizi) != asil:
            return None
        gizli = self.gorunmez_harfler()       # metin() ile aynı harfler çıkarılır: satır sayısı ve sırası tutar
        if gizli:
            dizi = [h for i, h in enumerate(dizi) if i not in gizli]
        satirlar, satir, parca = [], [], None     # parca: [x0, x1, harf boyu, karakterler]

        def parcayi_bitir():
            nonlocal parca
            if parca is not None and (m := "".join(parca[3]).strip()):
                satir.append((parca[0], parca[1], m))
            parca = None

        for i, (ch, x0, x1, boy) in enumerate(dizi):
            if ch == "\r" and i + 1 < len(dizi) and dizi[i + 1][0] == "\n":
                continue
            if ch in "\r\n":
                parcayi_bitir()
                satirlar.append(satir)
                satir = []
            elif ch.isspace() or ch == "\x00":
                if parca is not None:
                    parca[3].append(" ")
            elif parca is not None and parca[0] - 2 * max(parca[2], boy) <= x0 \
                    and x0 - parca[1] < max(5.0, 0.8 * max(parca[2], boy)):
                # aynı parça: sözcük arası boşluk harf boyunun altındadır; sütun arası boşluk onu aşar
                parca[1], parca[2] = max(parca[1], x1), max(parca[2], boy)
                parca[3].append(ch)
            else:
                parcayi_bitir()
                parca = [x0, x1, boy, [ch]]
        parcayi_bitir()
        satirlar.append(satir)
        return satirlar

    def goruntu(self, olcek=1.0) -> Image.Image:
        """RGB görüntü. PDF: olcek × 72 DPI (açıklamalar dâhil çizilir). Görüntü: kendi pikseli × olcek."""
        if self._p is not None:
            return self._p.render(scale=olcek, draw_annots=True).to_pil().convert("RGB")
        if abs(olcek - 1.0) < 1e-6:
            return self._img
        w, h = self._img.size
        return self._img.resize((max(1, round(w * olcek)), max(1, round(h * olcek))), Image.LANCZOS)

    def form_alanlari(self) -> list:
        return _form_ve_notlar(self)

    def gorsel_kutulari(self):
        """Sayfadaki görsel nesnelerin kutuları (x0, y0, x1, y1), punto. Görüntü sayfasında tüm sayfa."""
        if self._p is None:
            w, h = self._img.size
            return [(0, 0, w, h)]
        kutular = []
        for o in self._p.get_objects(filter=[pdfium_c.FPDF_PAGEOBJ_IMAGE], max_depth=15):
            try:
                kutular.append(tuple(o.get_bounds()))
            except Exception:
                continue
        return kutular

    def notlar(self) -> list:
        """Açıklama (annotation) ve form alanı sayısı ile metinleri: [(alt tür, metin)]."""
        if self._p is None:
            return []
        sonuc = []
        for i in range(pdfium_c.FPDFPage_GetAnnotCount(self._p.raw)):
            a = pdfium_c.FPDFPage_GetAnnot(self._p.raw, i)
            try:
                tur = pdfium_c.FPDFAnnot_GetSubtype(a)
                sonuc.append((tur, _annot_metin(a, b"Contents")))
            finally:
                pdfium_c.FPDFPage_CloseAnnot(a)
        return sonuc


FORM_ALANI = 20      # FPDF_ANNOT_WIDGET
_NOT_TURLERI = (1, 3, 9, 10, 11, 12)   # metin notu, serbest metin, vurgu, altı çizili, dalgalı, üstü çizili


def _form_ve_notlar(sayfa) -> list:
    """Doldurulmuş form alanlarının değeri ve not metinleri: [(etiket, değer)]. Etiket, alanın solunda aynı satırdaki
    sayfa metnidir ("Adı Soyadı:"); değer ad gibi bağlamla tanınan veriyi taşıyabileceği için etiketle birlikte
    maskelenir. Not için etiket "Not". Değer sayfa metin katmanında yoktur (alanın görünümü ayrı çizilir; 12.11.2026:
    doldurulmuş başvuru formunda cevaplar temiz kopyaya hiç girmiyordu)."""
    if sayfa._p is None:
        return []
    sonuc, tp = [], None
    try:
        for i in range(pdfium_c.FPDFPage_GetAnnotCount(sayfa._p.raw)):
            a = pdfium_c.FPDFPage_GetAnnot(sayfa._p.raw, i)
            try:
                tur = pdfium_c.FPDFAnnot_GetSubtype(a)
                if tur == FORM_ALANI:
                    deger = _annot_metin(a, b"V").strip()
                    if not deger or deger.lower() in ("off", "yes", "on"):
                        continue
                    r = pdfium_c.FS_RECTF()
                    etiket = ""
                    if pdfium_c.FPDFAnnot_GetRect(a, r):
                        tp = tp or sayfa._p.get_textpage()
                        sol = tp.get_text_bounded(left=0, bottom=min(r.bottom, r.top), right=min(r.left, r.right),
                                                  top=max(r.bottom, r.top))
                        etiket = " ".join(sol.split())[-60:]
                    sonuc.append((etiket, deger))
                elif tur in _NOT_TURLERI:
                    m = _annot_metin(a, b"Contents").strip()
                    if m:
                        sonuc.append(("Not", m))
            finally:
                pdfium_c.FPDFPage_CloseAnnot(a)
    finally:
        if tp is not None:
            tp.close()
    return sonuc


def _annot_metin(a, anahtar: bytes) -> str:
    import ctypes
    n = pdfium_c.FPDFAnnot_GetStringValue(a, anahtar, None, 0)
    if n <= 2:
        return ""
    tampon = ctypes.create_string_buffer(n)
    pdfium_c.FPDFAnnot_GetStringValue(a, anahtar, ctypes.cast(tampon, ctypes.POINTER(pdfium_c.FPDF_WCHAR)), n)
    return tampon.raw[:n - 2].decode("utf-16-le", errors="replace")


KARE_SINIRI = 1000   # çok sayfalı görsel (TIFF) en çok bu kadar kare: kareler tek tek açılır, hepsi bellekte tutulmaz


class BuyukGorsel(ValueError):
    """Görsel bu bilgisayarda güvenle işlenemeyecek kadar büyük (kare sayısı)."""


class _Kareler:
    """Çok sayfalı görselin kareleri: her kare istendiğinde açılır ve RGB'ye çevrilir. 22.11.2026: 40 karelik A4 TIFF'in
    bütün kareleri baştan çevrilip bellekte tutuluyordu (1,85 GB tepe bellek)."""

    def __init__(self, img, n):
        self._img, self._n = img, n

    def __len__(self):
        return self._n

    def __iter__(self):
        for i in range(self._n):
            self._img.seek(i)
            k = self._img
            k = ImageOps.exif_transpose(k)       # yön EXIF'te durabilir; çok sayfalı TIFF'te her karenin kendi etiketi
            yield k.convert("RGB")

    def close(self):
        self._img.close()


class Belge:
    """PDF ya da görüntü dosyası (çok sayfalı TIFF dâhil). Kapatmak için with bloğu."""

    def __init__(self, pdf=None, gorseller=None):
        self._pdf, self._gorseller = pdf, gorseller or []
        self.is_pdf = pdf is not None

    @classmethod
    def ac(cls, kaynak, uzanti: str | None = None):
        """kaynak: dosya yolu ya da bayt. Bayt verilirse uzanti ("pdf", "png" …) ile türü belirtilir."""
        if isinstance(kaynak, (bytes, bytearray)):
            veri, uz = bytes(kaynak), (uzanti or "").lower().lstrip(".")
        else:
            veri, uz = Path(kaynak).read_bytes(), Path(kaynak).suffix.lower().lstrip(".")
        if uz == "pdf" or veri[:5] == b"%PDF-":
            return cls(pdf=pdfium.PdfDocument(veri))
        img = gorsel_ac(io.BytesIO(veri))
        n = getattr(img, "n_frames", 1)
        if n > KARE_SINIRI:
            raise BuyukGorsel(f"görsel {n} kareden (sayfadan) oluşuyor, sınır {KARE_SINIRI}; dosyayı parçalara bölün")
        return cls(gorseller=_Kareler(img, n))

    def __enter__(self):
        return self

    def __exit__(self, *a):
        self.close()

    def close(self):
        if self._pdf is not None:
            self._pdf.close()
            self._pdf = None
        if hasattr(self._gorseller, "close"):     # görüntü dosyası tanıtıcısı da bırakılır (27.11.2026)
            self._gorseller.close()
            self._gorseller = []

    def __len__(self):
        return len(self._pdf) if self.is_pdf else len(self._gorseller)

    def __iter__(self):
        if self.is_pdf:
            for i in range(len(self._pdf)):
                yield Sayfa(self, pdf_sayfa=self._pdf[i])
        else:
            for img in self._gorseller:
                yield Sayfa(self, img=img)

    def ek_adlari(self) -> list:
        if not self.is_pdf:
            return []
        adlar = []
        for i in range(self._pdf.count_attachments()):
            try:
                adlar.append(self._pdf.get_attachment(i).get_name())
            except Exception:
                adlar.append("(adı okunamayan ek)")
        return adlar

    def meta(self) -> dict:
        if not self.is_pdf:
            return {}
        try:
            return {k: v for k, v in self._pdf.get_metadata_dict(skip_empty=True).items()}
        except Exception:
            return {"okunamadı": "meta veri okunamadı"}
