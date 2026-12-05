"""
Kişisel Veri Maskeleme: sağlamlık ve hız (0.19.0, Faz 2)
- Kaynak: bu dosyada üretilen uydurma belgeler ve cümleler; gerçek kişi verisi yoktur
- Çıktı: pytest sonucu; yazım yalnız tmp_path altında
- Neden: 22.11.2026 sağlamlık denetimi. (1) Uzun boşluk ya da sekme dizisi bazı düzenli ifadelerde karesel süre
  alıyordu (IBAN + 16 bin sekme 42 sn). (2) Hedef klasör dosya olduğunda, sürücü yokken ya da yazma izni yokken hata
  pencereye kadar çıkıyordu. (3) Parolalı PDF, boş dosya, dev görsel ve OCR arızası hep "dosya bozuk" diyordu.
  (4) 334 KB'lık Word dosyası 200 MB'lık XML taşıyınca okuma 92 sn ve 1,6 GB bellek tuttu. (5) Çok sayfalı TIFF'in
  bütün kareleri bellekte tutuluyordu. (6) Ağ engeli yalnız socket modülünün adlarını değiştiriyordu; _socket ile
  açılan yuva işletim sistemine ulaşıyordu. (7) Sözlük sorgusu her çağrıda eki yeniden soyuyordu.

Son güncelleme: 2026-11-22
"""
import io
import os
import subprocess
import sys
import time
import zipfile
from pathlib import Path

import pytest

KOK = Path(__file__).resolve().parents[2]
_ACIK = Path(__file__).resolve().parents[1]
PROG = _ACIK if (_ACIK / "tarama.py").is_file() else KOK / "tools" / "kvkk-tarama"
AYAR = Path(__file__).resolve().parent / "veri" / "kvkk-tarama-ayar"
os.environ["KVKK_TARAMA_AYAR"] = str(AYAR)
sys.path.insert(0, str(PROG))
import socket  # noqa: E402

AG_ISLEVLERI = ("socket", "create_connection", "getaddrinfo", "gethostbyname", "gethostbyname_ex", "gethostbyaddr",
                "getnameinfo", "create_server")
_soket = {a: getattr(socket, a) for a in AG_ISLEVLERI}
import reportlab.lib.utils  # noqa: E402,F401  (ağ kapanmadan önce yüklenir)
import belge as B  # noqa: E402
import kurallar as K  # noqa: E402
import tarama as T  # noqa: E402
for _a, _f in _soket.items():      # pytest süreci etkilenmesin; ağ engeli alt süreçte sınanır
    setattr(socket, _a, _f)
from docx import Document  # noqa: E402
from PIL import Image, ImageDraw  # noqa: E402

TC = "10000000146"                 # hane denetimi tutan uydurma numara


def _txt(tmp_path, metin, ad="girdi.txt"):
    y = tmp_path / ad
    y.write_text(metin, encoding="utf-8")
    return y


# ------------------------------------------------------------------ (1) uzun boşlukta doğrusal süre
@pytest.mark.parametrize("onek, bosluk", [("tel", "\t"), ("IBAN", "\t"), ("Adı Soyadı", " \n"), ("Cep", " "),
                                          ("T.C.", " "), ("Ad", "\n"), ("adres", " ")])
def test_uzun_bosluk_dogrusal(onek, bosluk):
    T.metin_maskele("ısınma")
    sure = []
    for n in (4000, 16000):
        m = onek + bosluk * (n // len(bosluk)) + "x"
        t = time.perf_counter()
        T.metin_maskele(m)
        sure.append(time.perf_counter() - t)
    assert sure[1] < 6, f"{onek!r}+{bosluk!r}: 16 bin karakter {sure[1]:.1f} sn"
    assert sure[1] < max(0.5, sure[0] * 8), f"karesel büyüme: {sure}"


@pytest.mark.parametrize("metin, gizli", [
    ("Ad-Soyad: Rojda Berzani", "Berzani"),
    ("Ad / Soyad : Rojda Berzani", "Berzani"),
    (f"T.C. Kimlik No: {TC}", TC),
    (f"TC Kimlik No {TC}", TC),
    ("Tel No: 0312 215 10 00", "215 10 00"),
    ("Telefon : 0312 215 10 00", "215 10 00"),
])
def test_yeniden_yazilan_kaliplar_ayni_degeri_bulur(metin, gizli):
    """Karesel geri izlemeyi kaldırmak için yeniden yazılan etiket kalıpları aynı değeri yakalamaya devam eder."""
    assert gizli not in T.metin_maskele(metin)


def test_ocr_gsm_etiketi_bosluklu_ayracla():
    for metin in ("Cep Tel: 0532 444 55 66", "GSM no : 0532 444 55 66", "Cep 0532 444 55 66"):
        bul = [b for b in K.bulgular(metin, ocr=True) if b[2] == "GSM"]
        assert bul, metin


# ------------------------------------------------------------------ (2) hedef klasör ve toplu işte çökme
def test_hedef_klasor_dosya_ise_red(tmp_path):
    hedef = tmp_path / "hedef"
    hedef.write_text("dosya", encoding="utf-8")
    r = T.isle(_txt(tmp_path, "Toplantı notu."), cikis=hedef)
    assert r["durum"] == "red" and "temiz kopya klasörü kullanılamıyor" in r["sebep"][0]


def test_beklenmeyen_hata_red_olur(tmp_path, monkeypatch):
    def patla(*a, **k):
        raise KeyError("belge içeriği burada olabilir")
    monkeypatch.setattr(T.K, "siniflandir", patla)
    r = T.isle(_txt(tmp_path, "Toplantı notu."), cikis=tmp_path / "c")
    assert r["durum"] == "red" and r["sebep"] == ["beklenmeyen hata: KeyError"]


def test_bellek_yetmezse_red(tmp_path, monkeypatch):
    def patla(*a, **k):
        raise MemoryError
    monkeypatch.setattr(T.K, "siniflandir", patla)
    r = T.isle(_txt(tmp_path, "Toplantı notu."), cikis=tmp_path / "c")
    assert r["durum"] == "red" and "bellek yetmedi" in r["sebep"][0]


# ------------------------------------------------------------------ (3) anlaşılır hata iletileri
@pytest.mark.parametrize("uz", [".docx", ".xlsx", ".pptx", ".pdf", ".png", ".txt", ".csv"])
def test_bos_dosya(tmp_path, uz):
    y = tmp_path / f"bos{uz}"
    y.write_bytes(b"")
    r = T.isle(y, cikis=tmp_path / "c")
    assert r["durum"] == "red" and "dosya boş" in r["sebep"][0]


def test_parolali_office_belgesi(tmp_path):
    y = tmp_path / "parolali.docx"
    y.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"\x00" * 600 + "EncryptionInfo".encode("utf-16-le") + b"\x00" * 600)
    r = T.isle(y, cikis=tmp_path / "c")
    assert r["durum"] == "red" and "parola korumalı Office" in r["sebep"][0]


def test_eski_office_bicimi(tmp_path):
    y = tmp_path / "eski.docx"
    y.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"\x01" * 2000)
    r = T.isle(y, cikis=tmp_path / "c")
    assert r["durum"] == "red" and "eski Office biçimi" in r["sebep"][0]


def test_parolali_pdf(tmp_path):
    pypdf = pytest.importorskip("pypdf")
    from reportlab.pdfgen import canvas
    b = io.BytesIO()
    c = canvas.Canvas(b)
    c.drawString(72, 720, "Toplanti notu")
    c.save()
    w = pypdf.PdfWriter(clone_from=pypdf.PdfReader(io.BytesIO(b.getvalue())))
    w.encrypt(user_password="gizli1", owner_password="sahip1")
    y = tmp_path / "parolali.pdf"
    with open(y, "wb") as f:
        w.write(f)
    r = T.isle(y, cikis=tmp_path / "c")
    assert r["durum"] == "red" and "parola korumalı PDF" in r["sebep"][0]


def test_bozuk_office_belgesi(tmp_path):
    y = tmp_path / "bozuk.xlsx"
    y.write_bytes(b"bu bir Excel dosyasi degil" * 20)
    r = T.isle(y, cikis=tmp_path / "c")
    assert r["durum"] == "red" and "uzantısıyla uyuşmuyor" in r["sebep"][0]


def test_dev_gorsel(tmp_path, monkeypatch):
    monkeypatch.setattr(Image, "MAX_IMAGE_PIXELS", 10_000)
    y = tmp_path / "dev.png"
    Image.new("RGB", (400, 400), "white").save(y)
    r = T.isle(y, cikis=tmp_path / "c")
    assert r["durum"] == "red" and "görsel çok büyük" in r["sebep"][0]


def test_ocr_arizasi_iletisi(tmp_path, monkeypatch):
    monkeypatch.setattr(B, "_TESS_YOLLAR", [])
    monkeypatch.setattr(B.shutil, "which", lambda *_: None)
    with pytest.raises(B.OcrHatasi):
        B.ocr(Image.new("RGB", (50, 50), "white"))
    ileti = T.okuma_hatasi(B.OcrHatasi("Tesseract programı bulunamadı"), tmp_path / "x.png")
    assert ileti.startswith("yazı tanıma (OCR) çalışmadı")


def test_belge_suresi_asilinca_red(tmp_path, monkeypatch):
    y = tmp_path / "sayfa.png"
    img = Image.new("RGB", (600, 200), "white")
    ImageDraw.Draw(img).text((10, 80), "Toplanti notu", fill="black")
    img.save(y)
    monkeypatch.setattr(T, "belge_suresi", lambda: -1)
    r = T.isle(y, cikis=tmp_path / "c")
    assert r["durum"] == "red" and "dakikayı aştı" in r["sebep"][0]


def test_belge_suresi_ayari(monkeypatch):
    monkeypatch.setenv("KVKK_TARAMA_BELGE_SURE", "5")
    assert T.belge_suresi() == 60                  # alt sınır
    monkeypatch.setenv("KVKK_TARAMA_BELGE_SURE", "abc")
    assert T.belge_suresi() == 3600


# ------------------------------------------------------------------ (4) sıkıştırma bombası
def test_zip_bombasi_reddedilir(tmp_path):
    y = tmp_path / "bomba.docx"
    d = Document()
    d.add_paragraph("Toplantı notu.")
    d.save(y)
    with zipfile.ZipFile(y, "a", compression=zipfile.ZIP_DEFLATED) as z:
        z.writestr("customXml/item9.xml", b"<a>" + b" " * 60_000_000 + b"</a>")
    assert y.stat().st_size < 1_000_000
    t = time.perf_counter()
    r = T.isle(y, cikis=tmp_path / "c")
    assert r["durum"] == "red" and "sıkıştırma bombası" in r["sebep"][0]
    assert time.perf_counter() - t < 10


def test_zip_siniri_parca_sayisi_ve_toplam(monkeypatch):
    b = io.BytesIO()
    with zipfile.ZipFile(b, "w") as z:
        for i in range(5):
            z.writestr(f"p{i}.xml", b"x" * 1000)
    monkeypatch.setattr(T, "ZIP_PARCA_SAYISI", 3)
    with zipfile.ZipFile(b) as z, pytest.raises(T.BuyukBelge):
        T.zip_siniri(z)
    monkeypatch.setattr(T, "ZIP_PARCA_SAYISI", 100)
    monkeypatch.setattr(T, "ZIP_TOPLAM", 4000)
    with zipfile.ZipFile(b) as z, pytest.raises(T.BuyukBelge):
        T.zip_siniri(z)


def test_olagan_belge_zip_sinirindan_gecer(tmp_path):
    y = tmp_path / "olagan.docx"
    d = Document()
    for _ in range(200):
        d.add_paragraph("Toplantıda bütçe ve proje takvimi görüşüldü. " * 5)
    d.save(y)
    with zipfile.ZipFile(y) as z:
        T.zip_siniri(z)


# ------------------------------------------------------------------ (5) çok sayfalı TIFF
def _tiff(yol, n):
    kareler = [Image.new("RGB", (300, 200), (255, 255, 255)) for _ in range(n)]
    kareler[0].save(yol, save_all=True, append_images=kareler[1:])


def test_tiff_kareleri_tembel_acilir(tmp_path):
    y = tmp_path / "kare.tif"
    _tiff(y, 3)
    with B.Belge.ac(y) as d:
        assert len(d) == 3
        assert not isinstance(d._gorseller, list)
        assert sum(1 for _ in d) == 3
        assert sum(1 for _ in d) == 3            # ikinci geçiş de bütün kareleri verir


def test_tiff_kare_siniri(tmp_path, monkeypatch):
    y = tmp_path / "kare.tif"
    _tiff(y, 4)
    monkeypatch.setattr(B, "KARE_SINIRI", 3)
    r = T.isle(y, cikis=tmp_path / "c")
    assert r["durum"] == "red" and "4 kareden" in r["sebep"][0]


# ------------------------------------------------------------------ (6) işletim sistemi düzeyinde ağ engeli
def test_ag_denetim_kancasi_alt_surecte():
    """_socket ile doğrudan açılan yuva da bağlanamaz, dinleyemez, ad çözemez (alt süreçte: kanca kaldırılamaz)."""
    betik = (
        "import os, sys; sys.path.insert(0, sys.argv[1]); os.environ['KVKK_TARAMA_AYAR'] = sys.argv[2]\n"
        "import reportlab.lib.utils, tarama, _socket\n"
        "sonuc = []\n"
        "for ad, f in (('connect', lambda: _socket.socket().connect(('127.0.0.1', 9))),\n"
        "              ('bind', lambda: _socket.socket().bind(('127.0.0.1', 0))),\n"
        "              ('getaddrinfo', lambda: _socket.getaddrinfo('localhost', 80)),\n"
        "              ('gethostbyname', lambda: _socket.gethostbyname('localhost'))):\n"
        "    try:\n"
        "        f(); sonuc.append(ad + ':ACIK')\n"
        "    except OSError as e:\n"
        "        sonuc.append(ad + (':KAPALI' if 'Kişisel Veri Maskeleme' in str(e) else ':BASKA'))\n"
        "print(' '.join(sonuc))\n")
    r = subprocess.run([sys.executable, "-c", betik, str(PROG), str(AYAR)], capture_output=True, text=True,
                       timeout=120, env=dict(os.environ, PYTHONIOENCODING="utf-8"))
    assert r.stdout.split() == ["connect:KAPALI", "bind:KAPALI", "getaddrinfo:KAPALI", "gethostbyname:KAPALI"], \
        r.stdout + r.stderr[-500:]


# ------------------------------------------------------------------ (7) sözlük önbelleği
def test_sozluk_sorgusu_onbellekli_ve_ayni_sonuc():
    K.sozluk_sozcugu.cache_clear()
    for k in ("teorisi", "bilimlerin", "berzani", "toplanti"):
        assert K.sozluk_sozcugu(k) == K.sozluk_sozcugu.__wrapped__(k) == K.sozluk_sozcugu(k)
    assert K.sozluk_sozcugu.cache_info().hits >= 4
