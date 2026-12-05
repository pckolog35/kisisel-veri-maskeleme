"""
İkinci yazı tanıma motoru: PP-OCRv6 (PaddleOCR) modelleri onnxruntime ile, yalnız Tesseract'ın okuyamadığı sayfada
- Kaynak: program klasöründe (kurulum paketi) ya da bir üst klasörde (geliştirme düzeni) ppocr/ altındaki üç ONNX modeli
  (algılama, satır yönü, tanıma). Modeller RapidOCR 3.10.0 paketiyle dağıtılan resmî dosyalardır; SHA-256 özetleri
  aşağıda sabittir, tutmayan dosya yüklenmez.
- Çıktı: oku(img) → OkumaSonucu (satırlar, güvenler) ya da None (motor yok). Ağ kodu yoktur, model indirmez.
- Algılama ve tanıma adımları RapidOCR'ın (Apache-2.0, RapidAI) ve PaddleOCR'ın (Apache-2.0, PaddlePaddle) işleyişinin
  sadeleştirilmiş aktarımıdır; RapidOCR'ın indirme, yapılandırma ve günlük katmanları alınmamıştır (requests, omegaconf
  gibi bağımlılıklar gerekmez). Dikdörtgen kutunun genişletilmesi (unclip) pyclipper yerine kenar payıyla yapılır.

Metin katmanlı sayfalarda sözcük bulma ve Türkçe harf doğruluğu Tesseract'tan düşüktür. Bu yüzden ana motor değildir: Tesseract'ın güvenilir okuyamadığı sayfada denenir ve kendi güven ölçüsünden
(guvenilir) geçmezse sayfa okunamadı kalır.

Son güncelleme: 2026-11-27
"""
import hashlib
import math
import os
import threading
from pathlib import Path

_PROG = Path(__file__).resolve().parent
MODELLER = {   # dosya adı → SHA-256 (RapidOCR 3.10.0 default_models.yaml kaydıyla aynı)
    "PP-OCRv6_det_small.onnx": "090f04abcd9d9a7498bc4ebf677e4cb9bdce1fe4197ddb7e529f1ef44e1ff94f",
    "PP-OCRv6_rec_small.onnx": "6f327246b50388f3c176ae304bd95767ea6dc0c9ae92153ef8cbe210b3c14884",
    "ch_ppocr_mobile_v2.0_cls_mobile.onnx": "e47acedf663230f8863ff1ab0e64dd2d82b838fceb5957146dab185a89d6215c",
}
KLASORLER = (_PROG / "ppocr", _PROG.parent / "ppocr")

EN_BUYUK = 2000        # piksel: görüntünün uzun kenarı (RapidOCR varsayılanı)
ALGI_KISA = 736        # algılama girişinin kısa kenarı
ALGI_ESIK, KUTU_ESIK, GENIS_ORAN = 0.3, 0.5, 1.6
SATIR_SKOR = 0.5       # bu güvenin altındaki satır atılır (RapidOCR text_score)
YON_ESIK = 0.9         # satır yönü sınıflayıcısı 180 dereceyi bu güvenin üstünde söylerse satır çevrilir

_kilit = threading.Lock()
_motor = None          # (algı, yön, tanıma oturumları, karakterler) ya da hata iletisi (str)


class OkumaSonucu(str):
    """Okunan metin (satırlar alt alta); satirlar: [(metin, güven)], guven: karakter ağırlıklı ortalama güven,
    dusuk: güveni DUSUK_SATIR altındaki satırların karakter payı."""
    satirlar = ()
    guven = 0.0
    dusuk = 1.0


def _model_yolu(ad):
    for k in KLASORLER:
        y = k / ad
        if y.is_file():
            return y
    return None


def durum() -> str | None:
    """Motor kullanılamıyorsa nedeni (kısa, içerik taşımaz), kullanılabiliyorsa None. Model dosyası sınanır, yüklenmez."""
    try:
        import onnxruntime  # noqa: F401
    except Exception:
        return "onnxruntime kütüphanesi yok"
    eksik = [ad for ad in MODELLER if _model_yolu(ad) is None]
    return f"model dosyası yok: {', '.join(eksik)}" if eksik else None


def _yukle():
    global _motor
    if _motor is not None:
        return _motor
    neden = durum()
    if neden:
        _motor = neden
        return _motor
    import onnxruntime as ort
    # Resmî Windows derlemesinde Windows kullanım kaydı (TraceLogging telemetrisi) varsayılan açıktır; olaylar belge
    # içeriği taşımaz ama işletim sistemi onayına göre Microsoft'a gidebilir (onnxruntime Privacy.md). Oturum açılmadan
    # kapatılır; kapatılamıyorsa motor kullanılmaz.
    try:
        ort.disable_telemetry_events()
    except Exception as e:
        _motor = f"onnxruntime kullanım kaydı kapatılamadı: {e.__class__.__name__}"
        return _motor
    oturumlar = []
    for ad, ozet in MODELLER.items():
        veri = _model_yolu(ad).read_bytes()
        if hashlib.sha256(veri).hexdigest() != ozet:
            _motor = f"model özeti tutmadı: {ad}"
            return _motor
        sec = ort.SessionOptions()
        sec.log_severity_level = 3
        sec.enable_cpu_mem_arena = False
        sec.intra_op_num_threads = max(1, min(4, (os.cpu_count() or 2) // 2))   # pencere tepkisiz kalmasın (27.11.2026)
        oturumlar.append(ort.InferenceSession(veri, sess_options=sec, providers=["CPUExecutionProvider"]))
    algi, tanima, yon = oturumlar          # MODELLER sırası: algılama, tanıma, satır yönü
    karakter = tanima.get_modelmeta().custom_metadata_map.get("character")
    if not karakter:
        _motor = "tanıma modelinde karakter listesi yok"
        return _motor
    _motor = (algi, yon, tanima, ["blank", *karakter.splitlines(), " "])
    return _motor


# ------------------------------------------------------------------ algılama (DB)
def _normal(a):
    return ((a.astype("float32") / 255.0) - 0.5) / 0.5


def _algila(oturum, img):
    import cv2
    import numpy as np
    h, w = img.shape[:2]
    oran = ALGI_KISA / min(h, w) if min(h, w) < ALGI_KISA else 1.0
    rh, rw = max(32, int(round(int(h * oran) / 32) * 32)), max(32, int(round(int(w * oran) / 32) * 32))
    giris = _normal(cv2.resize(img, (rw, rh))).transpose(2, 0, 1)[None].astype(np.float32)
    olasilik = oturum.run(None, {oturum.get_inputs()[0].name: giris})[0][0, 0]
    maske = cv2.dilate((olasilik > ALGI_ESIK).astype(np.uint8), np.ones((2, 2), np.uint8))
    konturlar = cv2.findContours(maske * 255, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)[-2]
    kutular = []
    if len(konturlar) > 1000:                # sınırda küçük gürültü değil büyük yazı bölgesi kalsın (27.11.2026)
        konturlar = sorted(konturlar, key=cv2.contourArea, reverse=True)[:1000]
    for k in konturlar:
        dik = cv2.minAreaRect(k)
        if min(dik[1]) < 3:
            continue
        noktalar = cv2.boxPoints(dik)
        xs, ys = noktalar[:, 0], noktalar[:, 1]
        x0, x1 = int(np.clip(np.floor(xs.min()), 0, rw - 1)), int(np.clip(np.ceil(xs.max()), 0, rw - 1))
        y0, y1 = int(np.clip(np.floor(ys.min()), 0, rh - 1)), int(np.clip(np.ceil(ys.max()), 0, rh - 1))
        m = np.zeros((y1 - y0 + 1, x1 - x0 + 1), np.uint8)
        cv2.fillPoly(m, [(noktalar - [x0, y0]).astype(np.int32)], 1)
        if cv2.mean(olasilik[y0:y1 + 1, x0:x1 + 1], m)[0] < KUTU_ESIK:
            continue
        (cx, cy), (bw, bh), aci = dik
        pay = bw * bh * GENIS_ORAN / max(1e-6, 2 * (bw + bh))     # alan × oran / çevre (DB unclip uzaklığı)
        bw, bh = bw + 2 * pay, bh + 2 * pay
        if min(bw, bh) < 5:
            continue
        kutu = cv2.boxPoints(((cx, cy), (bw, bh), aci))
        kutu[:, 0] = np.clip(np.round(kutu[:, 0] / rw * w), 0, w - 1)
        kutu[:, 1] = np.clip(np.round(kutu[:, 1] / rh * h), 0, h - 1)
        kutu = _sirala(kutu)
        if np.linalg.norm(kutu[0] - kutu[1]) <= 3 or np.linalg.norm(kutu[0] - kutu[3]) <= 3:
            continue
        kutular.append(kutu)
    # yukarıdan aşağı, aynı satırda (10 piksel) soldan sağa
    kutular.sort(key=lambda b: b[0, 1])
    satir, onceki, sirali = 0, None, []
    for b in kutular:
        if onceki is not None and b[0, 1] - onceki >= 10:
            satir += 1
        onceki = b[0, 1]
        sirali.append((satir, b[0, 0], b))
    return [b for _, _, b in sorted(sirali, key=lambda t: (t[0], t[1]))]


def _sirala(p):
    """Dört köşe: sol üst, sağ üst, sağ alt, sol alt."""
    import numpy as np
    x = p[np.argsort(p[:, 0])]
    sol, sag = x[:2][np.argsort(x[:2, 1])], x[2:][np.argsort(x[2:, 1])]
    return np.array([sol[0], sag[0], sag[1], sol[1]], dtype=np.float32)


def _kes(img, p):
    import cv2
    import numpy as np
    gw = int(max(np.linalg.norm(p[0] - p[1]), np.linalg.norm(p[2] - p[3])))
    gh = int(max(np.linalg.norm(p[0] - p[3]), np.linalg.norm(p[1] - p[2])))
    hedef = np.array([[0, 0], [gw, 0], [gw, gh], [0, gh]], dtype=np.float32)
    k = cv2.warpPerspective(img, cv2.getPerspectiveTransform(p, hedef), (gw, gh), borderMode=cv2.BORDER_REPLICATE,
                            flags=cv2.INTER_CUBIC)
    return np.rot90(k) if k.shape[0] / max(1, k.shape[1]) >= 1.5 else k


def _hazirla(parca, yukseklik, genislik):
    import cv2
    import numpy as np
    h, w = parca.shape[:2]
    gw = min(genislik, int(math.ceil(yukseklik * w / max(1, h))))
    a = _normal(cv2.resize(parca, (max(1, gw), yukseklik))).transpose(2, 0, 1)
    dolgu = np.zeros((3, yukseklik, genislik), dtype=np.float32)
    dolgu[:, :, :gw] = a
    return dolgu


def _yon(oturum, parcalar):
    import cv2
    import numpy as np
    sira = np.argsort([p.shape[1] / max(1, p.shape[0]) for p in parcalar])
    for i in range(0, len(sira), 6):
        grup = sira[i:i + 6]
        giris = np.stack([_hazirla(parcalar[j], 48, 192) for j in grup])
        olas = oturum.run(None, {oturum.get_inputs()[0].name: giris})[0]
        for j, o in zip(grup, olas):
            if int(o.argmax()) == 1 and o[1] > YON_ESIK:
                parcalar[j] = cv2.rotate(parcalar[j], cv2.ROTATE_180)
    return parcalar


# Türkçe harf düzeltmesi (27.11.2026 ölçümü, metin katmanlı 34 sayfa): model büyük Ğ'yi Č diye (68 Č'nin 67'si),
# Ş'yi Š diye (11'in 10'u), İ'yi Í diye (93'ün 80'i) okuyor. Yanlış okunan ad maskeden kaçmasın diye bu harfler Türkçe
# karşılığına çevrilir. Belirsiz karışmalar (ì, Ó) ve Türkçede kullanılan â, î, û değiştirilmez.
DUZELT = str.maketrans({"Č": "Ğ", "č": "ğ", "Ǧ": "Ğ", "ǧ": "ğ", "Ĝ": "Ğ", "ĝ": "ğ", "Ġ": "Ğ", "ġ": "ğ",
                        "Š": "Ş", "š": "ş", "Ș": "Ş", "ș": "ş", "Í": "İ", "í": "i"})


def _tani(oturum, karakter, parcalar):
    import numpy as np
    sonuc = [("", 0.0)] * len(parcalar)
    sira = np.argsort([p.shape[1] / max(1, p.shape[0]) for p in parcalar])
    for i in range(0, len(sira), 6):
        grup = sira[i:i + 6]
        en = max([320 / 48] + [parcalar[j].shape[1] / max(1, parcalar[j].shape[0]) for j in grup])
        genislik = int(48 * en)
        giris = np.stack([_hazirla(parcalar[j], 48, genislik) for j in grup])
        cikti = oturum.run(None, {oturum.get_inputs()[0].name: giris})[0]
        for j, c in zip(grup, cikti):
            idx, ol = c.argmax(axis=1), c.max(axis=1)
            sec = np.ones(len(idx), dtype=bool)
            sec[1:] = idx[1:] != idx[:-1]
            sec &= idx != 0
            metin = "".join(karakter[t] for t in idx[sec] if t < len(karakter)).translate(DUZELT)
            sonuc[j] = (metin, float(np.mean(ol[sec])) if sec.any() else 0.0)
    return sonuc


def oku(img) -> OkumaSonucu | None:
    """PIL görüntüsünü okur. Motor kurulu değilse None. Satır yönü modeli yan ya da ters sayfada bazı satırları
    çeviremiyor; o satır anlamsız okunur ama ortalama güven yüksek kalabilir (27.11.2026: 90 derecede 0,88, 180 derecede
    0,96 ve bir satır 0,54). Düz okuma temiz değilse sayfa dört yönde okunur, en temiz okuma alınır."""
    from PIL import Image
    en = _oku_tek(img)
    if en is None or (en.guven >= GUVEN_ESIK and en.dusuk == 0.0):     # tek anlamsız satır da öbür yönleri denetir
        return en
    if len(en.strip()) < EN_AZ_KARAKTER:      # yazısız fotoğraf: öbür yönler süreyi dörde katlar, yazı çıkarmaz
        return en
    for aci in (Image.ROTATE_180, Image.ROTATE_90, Image.ROTATE_270):
        m = _oku_tek(img.transpose(aci))
        if m is not None and _puan(m) > _puan(en):
            en = m
    return en


def _puan(m) -> float:
    return m.guven * (1.0 - m.dusuk)


def _oku_tek(img) -> OkumaSonucu | None:
    import numpy as np
    from PIL import Image
    with _kilit:      # tek oturum: sayfalar paralel okunsa da motor sırayla çalışır (oturum çekirdekleri kendisi kullanır)
        motor = _yukle()
        if isinstance(motor, str):
            return None
        algi, yon, tanima, karakter = motor
        g = img.convert("RGB")
        if max(g.size) > EN_BUYUK:
            k = EN_BUYUK / max(g.size)
            g = g.resize((max(32, round(g.width * k / 32) * 32), max(32, round(g.height * k / 32) * 32)),
                         Image.BILINEAR)
        a = np.asarray(g)[:, :, ::-1].copy()      # RapidOCR BGR görüntüyle sınandı
        h, w = a.shape[:2]
        ust = 0
        if h <= 30 or w / h > 8:                  # çok yatık şerit: üstüne ve altına siyah dolgu (RapidOCR dikey dolgusu)
            import cv2
            ust = int(abs(max(int(w / 8), 30) * 2 - h) / 2)
            a = cv2.copyMakeBorder(a, ust, ust, 0, 0, cv2.BORDER_CONSTANT, value=(0, 0, 0))
        kutular = _algila(algi, a)
        if not kutular:
            return _sonuc([])
        parcalar = _yon(yon, [_kes(a, b) for b in kutular])
        satirlar = [(t.strip(), s) for t, s in _tani(tanima, karakter, parcalar)]
    return _sonuc([(t, s) for t, s in satirlar if t and s >= SATIR_SKOR])


def _sonuc(satirlar):
    r = OkumaSonucu("\n".join(t for t, _ in satirlar))
    r.satirlar = tuple(satirlar)
    top = sum(len(t) for t, _ in satirlar)
    r.guven = sum(len(t) * s for t, s in satirlar) / top if top else 0.0
    r.dusuk = sum(len(t) for t, s in satirlar if s < DUSUK_SATIR) / top if top else 1.0
    return r


# ------------------------------------------------------------------ güven ölçüsü
GUVEN_ESIK = 0.93      # karakter ağırlıklı model güveni (26.11.2026: yanlış okunan tek sayfa 0,88; doğrular 0,95-0,99)
SOZLUK_ESIK = 0.5      # harfli sözcüklerde sözlükte bulunan payı
EN_AZ_KARAKTER = 40
DUSUK_SATIR = 0.8      # bu güvenin altındaki satır düşük güvenli sayılır (anlamsız okunan satırlar 0,54-0,65)
DUSUK_PAY = 0.10       # düşük güvenli satırların karakter payı en çok bu kadar olabilir
EN_AZ_SOZCUK = 5       # en az bu kadar üç harfli sözcük (kısa etiket ve kırıntı geçmez)


def guvenilir(metin, kurallar) -> bool:
    """İkinci motorun okuması güvenilir mi? Programın Tesseract kapısı (kurallar.ocr_guvenilir) bu motorda yetmez:
    sözcüklerin %27'sini yanlış okuyan PP-OCRv5'i de geçirdi (26.11.2026). Model güveni, sözlük payı ve uzunluk birlikte
    aranır; yön şüphesi olan okuma geçmez."""
    import re
    if not metin or len(metin.strip()) < EN_AZ_KARAKTER or getattr(metin, "guven", 0.0) < GUVEN_ESIK             or getattr(metin, "dusuk", 1.0) > DUSUK_PAY:
        return False
    if len(re.findall(r"[A-Za-zÇĞİÖŞÜçğıöşü]{3,}", metin)) < EN_AZ_SOZCUK:
        return False
    return (kurallar.ocr_guvenilir(metin) and kurallar.ocr_sozluk_orani(metin) >= SOZLUK_ESIK
            and not kurallar.ocr_yon_supheli(metin))
