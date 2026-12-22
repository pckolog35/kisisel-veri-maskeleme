"""22.12.2026 bütün depo denetiminin tarama.py ve belge.py bulguları. Bütün kişiler ve numaralar uydurmadır."""
import io
import os
import subprocess
import sys
import zipfile
import zlib
from pathlib import Path

import pytest

_ACIK = Path(__file__).resolve().parents[1]                 # açık depo düzeni: sinamalar/ kökün altında
PROG = _ACIK if (_ACIK / "tarama.py").is_file() else _ACIK.parent / "tools" / "kvkk-tarama"
os.environ.setdefault("KVKK_TARAMA_AYAR", str(Path(__file__).resolve().parent / "veri" / "kvkk-tarama-ayar"))
sys.path.insert(0, str(PROG))
import belge  # noqa: E402
import tarama as T  # noqa: E402

pytest.importorskip("reportlab")
from PIL import Image, ImageDraw, ImageFilter, ImageFont  # noqa: E402
from reportlab.pdfbase import pdfmetrics  # noqa: E402
from reportlab.pdfbase.ttfonts import TTFont  # noqa: E402
from reportlab.pdfgen import canvas  # noqa: E402

TC = "62601815964"
FONT = next((p for p in ("C:/Windows/Fonts/arial.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
                         "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf") if Path(p).exists()), None)
pytestmark = pytest.mark.skipif(FONT is None, reason="Türkçe harfli yazı tipi yok")
ALTLIK = "Bu belge güvenli elektronik imza ile imzalanmıştır. Belge doğrulama adresi kurum sayfasındadır."
GOVDE = ["Toplantı tutanağı ile ilgili olarak yapılan inceleme sonucunda", "aşağıdaki hususlar tespit edilmiştir ve gereği için bilgi verilmiştir.",
         "Başvuru sahibinin telefonu 0532 111 22 33 olarak kayda geçmiştir.", "Belgelerin bir örneği dosyada saklanmak üzere birime teslim edilmiştir.",
         "Çalışmanın takvimi ile bütçesi için ayrıca bir yazı gönderilecektir.", "Bu kapsamda gerekli olan bütün işlemler süresinde yapılacaktır."]


def _tarama_resmi(satirlar=GOVDE, bulanik=0, damga=None):
    img = Image.new("RGB", (1654, 2000), (250, 250, 248))
    c, f = ImageDraw.Draw(img), ImageFont.truetype(FONT, 38)
    if damga:
        c.text((760, 60), damga, font=f, fill=(20, 20, 20))
    for i, s in enumerate(satirlar * 2):
        c.text((120, 200 + i * 110), s, font=f, fill=(20, 20, 20))
    return img.filter(ImageFilter.GaussianBlur(bulanik)) if bulanik else img


def _pdf(yol, sayfalar):
    """sayfalar: [(resim ya da None, [resmin altına yazılacak metin satırları], şerit sayısı)]"""
    from reportlab.lib.utils import ImageReader
    pdfmetrics.registerFont(TTFont("DenetimYazi", FONT))
    c = canvas.Canvas(str(yol), pagesize=(595, 842))
    for img, satirlar, serit in sayfalar:
        c.setFont("DenetimYazi", 10)
        if img is not None:
            w, h = img.size
            for i in range(serit):
                parca = img.crop((0, h * i // serit, w, h * (i + 1) // serit))
                c.drawImage(ImageReader(parca), 0, 842 - 720 * (i + 1) / serit, 595, 720 / serit)
        for i, s in enumerate(satirlar):
            c.drawString(50, (90 if img is not None else 780) - i * 16, s)
        c.showPage()
    c.save()
    return yol


def _oku(r):
    return Path(r["cikti"][0]).read_text(encoding="utf-8")


# ---------------------------------------------------------------- metin katmanı olan sayfadaki görüntü
def test_altinda_metin_olan_bulanik_tarama_tamam_sayilmaz(tmp_path):
    y = _pdf(tmp_path / "a.pdf", [(_tarama_resmi(bulanik=9, damga="GİZLİ"), [ALTLIK], 1)])
    r = T.isle(y, cikis=tmp_path / "c")
    assert r["durum"] == "red" and not r["cikti"], r


@pytest.mark.parametrize("serit", [1, 60])
def test_altinda_metin_olan_net_taramanin_yazisi_ciktiya_maskeli_girer(tmp_path, serit):
    y = _pdf(tmp_path / "a.pdf", [(_tarama_resmi(), [ALTLIK], serit)])
    r = T.isle(y, cikis=tmp_path / "c")
    assert r["durum"] == "tamam", r
    m = _oku(r)
    assert "elektronik imza" in m and "Toplantı tutanağı" in m and "[CEP#1]" in m and "111 22 33" not in m


def test_altinda_metin_olan_net_taramada_damga_kirmizidir(tmp_path):
    y = _pdf(tmp_path / "a.pdf", [(_tarama_resmi(damga="GİZLİ"), [ALTLIK], 1)])
    assert T.isle(y, cikis=tmp_path / "c")["durum"] == "kirmizi"


def test_sonraki_sayfa_okunamazsa_kismi_olur(tmp_path):
    metin = GOVDE[:2] + GOVDE[3:]
    y = _pdf(tmp_path / "a.pdf", [(None, metin, 1), (None, metin, 1), (_tarama_resmi(bulanik=9), [ALTLIK], 1)])
    r = T.isle(y, cikis=tmp_path / "c")
    assert r["durum"] == "kismi" and "sayfa 3" in r["eksik"][0], r


@pytest.mark.parametrize("agir,kagit,pay,sozcuk,beklenen", [
    (True, 0.06, 0.39, 9, False),       # koyu görselli kapak: yalnız uyarı
    (True, 0.87, 0.21, 122, False),     # sağlam metinli sayfada küçük şekil: yalnız uyarı
    (True, 0.90, 0.30, 9, True),        # kısa yazılı sayfada kâğıt görünümlü tarama
    (True, 0.61, 1.0, 59, True),        # tam sayfa tarama: metin katmanı olsa da
    (True, 0.06, 0.5, 200, True),
    (False, 0.90, 1.0, 9, False),
    (True, 0.90, 0.10, 9, False)])
def test_okunamayan_goruntu_ne_zaman_durdurur(agir, kagit, pay, sozcuk, beklenen):
    assert T._artik_durdurur({"agir": agir, "kagit": kagit}, pay, "sözcük " * sozcuk) is beklenen


@pytest.mark.parametrize("metin_cok", [True, False])
def test_kucuk_bulanik_goruntu_yeterli_metni_durdurmaz(tmp_path, metin_cok):
    from reportlab.lib.utils import ImageReader
    pdfmetrics.registerFont(TTFont("DenetimYazi", FONT))
    y = tmp_path / "a.pdf"
    c = canvas.Canvas(str(y), pagesize=(595, 842))
    c.setFont("DenetimYazi", 10)
    c.drawImage(ImageReader(_tarama_resmi(bulanik=9)), 0, 0, 595, 330)          # sayfanın yüzde 39'u
    for i, s in enumerate((GOVDE[:2] + GOVDE[3:]) if metin_cok else [ALTLIK[:51]]):
        c.drawString(50, 780 - i * 16, s)
    c.save()
    r = T.isle(y, cikis=tmp_path / "c")
    if metin_cok:
        assert r["durum"] == "tamam" and "inceleme sonucunda" in _oku(r), r
        assert any("görüntünün yazısı okunamadı" in u for u in r["uyari"]), r
    else:
        assert r["durum"] == "red" and not r["cikti"], r


def test_fotografli_metin_sayfasi_calismaya_devam_eder(tmp_path):
    """Okunacak yazısı olmayan fotoğraf ve düz renkli zemin sayfayı okunamadı yapmaz."""
    import numpy as np
    a = np.random.default_rng(3).normal(120, 40, (60, 50, 3)).clip(0, 255).astype("uint8")
    foto = Image.fromarray(a).resize((1000, 1200), Image.BICUBIC)
    metin = GOVDE[:2] + GOVDE[3:]
    y = _pdf(tmp_path / "a.pdf", [(foto, metin, 1), (Image.new("RGB", (900, 900), (225, 235, 250)), metin, 1)])
    r = T.isle(y, cikis=tmp_path / "c")
    assert r["durum"] == "tamam" and "inceleme sonucunda" in _oku(r), r


def test_resimsiz_metin_sayfasi_ocr_ettirmez(tmp_path, monkeypatch):
    monkeypatch.setattr(T, "_tess_ocr", lambda *a, **k: pytest.fail("gereksiz okuma"))
    y = _pdf(tmp_path / "a.pdf", [(None, GOVDE, 1)])
    assert "artik" not in T.gorsel_oku(y)["sayfalar"][0]


def test_beyaz_harf_iki_hane_arasinda_da_gorunmezdir(tmp_path):
    y = tmp_path / "a.pdf"
    c = canvas.Canvas(str(y), pagesize=(595, 842))
    c.setFont("Helvetica", 14)
    c.drawString(60, 700, "Bu satir belgenin siradan bir metin satiridir.")
    x = 60
    for h, renk in [(h, 0) for h in TC[:6]] + [("Q", 1)] + [(h, 0) for h in TC[6:]]:
        c.setFillGray(renk)
        c.drawString(x, 660, h)
        x += pdfmetrics.stringWidth(h, "Helvetica", 14) * (0.3 if h == "Q" else 1)
    c.save()
    with belge.Belge.ac(y) as d:
        m = next(iter(d)).metin()
    assert TC in m.replace(" ", "") and "Q" not in m and "siradan bir metin satiridir." in m


def test_olagan_metinde_harf_dusmez(tmp_path):
    y = _pdf(tmp_path / "a.pdf", [(None, GOVDE + ["AVAVA Tijjfl WWW fifi ... ,,, 11111 ---"], 1)])
    with belge.Belge.ac(y) as d:
        for s in d:
            assert not s.gorunmez_harfler() and s.gorunmez_olculdu


# ---------------------------------------------------------------- biçim denetimi, kodlama, sayfa listesi
def test_uzantisi_png_olan_baska_bicim_acilmaz(tmp_path):
    y = tmp_path / "a.png"
    Image.new("RGB", (300, 300), "white").save(y, format="PPM")
    r = T.isle(y, cikis=tmp_path / "c")
    assert r["durum"] == "red"


@pytest.mark.parametrize("uzanti,bicim", [("png", "PNG"), ("jpg", "JPEG"), ("jpg", "MPO"), ("tif", "TIFF")])
def test_desteklenen_gorsel_bicimleri_acilir(tmp_path, uzanti, bicim):
    y = tmp_path / f"a.{uzanti}"
    ek = {"save_all": True, "append_images": [Image.new("RGB", (60, 40))]} if bicim == "MPO" else {}
    Image.new("RGB", (300, 200), "white").save(y, format=bicim, **ek)
    assert belge.gorsel_ac(y).size == (300, 200)
    for b in belge.GOMULU_BICIMLER:
        assert b in Image.OPEN or not Image.init() and b in Image.OPEN


def test_kodlama():
    duz = "Doğum Yeri: Iğdır\nŞükrü Öztürk çalışıyor\n"
    assert T.metin_coz(duz.encode("cp1254")) == duz
    bozuk = (duz * 5).encode("utf-8") + b"\xfe\n"
    assert "Şükrü Öztürk" in T.metin_coz(bozuk)
    ad = "Şükrü Öztürk gözlükçü, İl: Iğdır"
    for kod in ("cp1254", "cp1252"):          # tanımsız bayt aynı numaralı denetim karakterine döner
        iki_kez = "".join(bytes([b]).decode(kod, "ignore") or chr(b) for b in ad.encode("utf-8"))
        assert T.metin_coz(iki_kez.encode("utf-8")) == ad


def test_sayfa_listesi():
    assert T._sayfa_listesi([1, 2]) == "1, 2"
    assert T._sayfa_listesi(range(1, 9)) == "1, 2, 3, 4, 5 ve 3 sayfa daha"


# ---------------------------------------------------------------- Office
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _docx(yol, govde, ns=W_NS, ek=()):
    with zipfile.ZipFile(yol, "w") as z:
        z.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        z.writestr("word/document.xml", f'<w:document xmlns:w="{ns}"><w:body>{govde}</w:body></w:document>')
        for ad, veri in ek:
            z.writestr(ad, veri)
    return yol


def _word_metni(r):
    import docx
    d = docx.Document(r["cikti"][0])
    return "\n".join([p.text for p in d.paragraphs] + [c.text for t in d.tables for s in t.rows for c in s.cells])


def test_silinmis_paragraf_isareti_numarayi_bolmez(tmp_path):
    y = _docx(tmp_path / "a.docx", '<w:p><w:pPr><w:rPr><w:del w:id="1"/></w:rPr></w:pPr><w:r><w:t>No '
              f'{TC[:6]}</w:t></w:r></w:p><w:p><w:r><w:t>{TC[6:]} kayitli</w:t></w:r></w:p>')
    r = T.isle(y, cikis=tmp_path / "c")
    assert r["durum"] == "tamam" and TC[6:] not in _word_metni(r) and "[TC#1]" in _word_metni(r)


def test_strict_docx_okunur_bos_docx_bos_kopya_vermez(tmp_path):
    p = "<w:p><w:r><w:t>Cep: 0532 111 22 33 numarası arandı</w:t></w:r></w:p>"
    r = T.isle(_docx(tmp_path / "s.docx", p, ns="http://purl.oclc.org/ooxml/wordprocessingml/main"), cikis=tmp_path / "c")
    assert r["durum"] == "tamam" and "arandı" in _word_metni(r) and "111 22" not in _word_metni(r)
    r = T.isle(_docx(tmp_path / "b.docx", "<w:p/>"), cikis=tmp_path / "c")
    assert r["durum"] == "red" and not r["cikti"]


def test_kokteki_media_klasorundeki_gorsel_okunur(tmp_path):
    b = io.BytesIO()
    _tarama_resmi().save(b, "PNG")
    y = _docx(tmp_path / "a.docx", "<w:p><w:r><w:t>Ekteki yazı</w:t></w:r></w:p>", ek=[("media/image1.png", b.getvalue())])
    r = T.isle(y, cikis=tmp_path / "c")
    assert "Toplantı tutanağı" in _word_metni(r) and "111 22 33" not in _word_metni(r)


def test_sunumda_alt_alta_etiket_ve_deger(tmp_path):
    pptx = pytest.importorskip("pptx")
    s = pptx.Presentation()
    k = s.slides.add_slide(s.slide_layouts[6]).shapes.add_textbox(0, 0, 5000000, 3000000).text_frame
    k.text = "Baba Adı:"
    k.add_paragraph().text = "Zülküfcan"
    s.save(tmp_path / "a.pptx")
    r = T.isle(tmp_path / "a.pptx", cikis=tmp_path / "c")
    assert "Zülküfcan" not in _word_metni(r)


def test_excelde_esittir_ile_baslayan_yazi_formul_olmaz(tmp_path):
    openpyxl = pytest.importorskip("openpyxl")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Açıklama", "Tutar"])
    ws.append(["x", 5])
    ws["A2"].value = '=HYPERLINK("http://ornek.test","aç")'
    ws["A2"].data_type = "s"
    wb.save(tmp_path / "a.xlsx")
    r = T.isle(tmp_path / "a.xlsx", cikis=tmp_path / "c")
    with zipfile.ZipFile(r["cikti"][0]) as z:
        assert not any(b"<f>" in z.read(n) or b"<f " in z.read(n) for n in z.namelist() if "worksheets" in n)
    assert openpyxl.load_workbook(r["cikti"][0]).worksheets[0]["B2"].value == 5


def test_excelde_degeri_olmayan_formul_bildirilir(tmp_path):
    openpyxl = pytest.importorskip("openpyxl")
    wb = openpyxl.Workbook()
    wb.active.append(["Birinci", "Toplam"])
    wb.active.append([4, "=A2*2"])
    wb.save(tmp_path / "a.xlsx")
    r = T.isle(tmp_path / "a.xlsx", cikis=tmp_path / "c")
    assert r["durum"] == "kismi" and any("formül" in e for e in r["eksik"])


def test_tek_sutunlu_csv(tmp_path):
    y = tmp_path / "a.csv"
    y.write_text("Ad Soyad\nZülküfcan Örnekoğlugil\nPırıltı Denemelioğlu\n", encoding="utf-8")
    m = _oku(T.isle(y, cikis=tmp_path / "c"))
    assert "Zülküfcan" not in m and "Denemelioğlu" not in m and m.count("[KİŞİ#") == 2
    y.write_text("Ad Soyad\nZülküfcan Örnekoğlugil\n", encoding="utf-8")
    assert "Zülküfcan" not in _oku(T.isle(y, cikis=tmp_path / "c"))
    y.write_text("Not\nToplantı yarın yapılacak\n", encoding="utf-8")
    assert "Toplantı yarın" in _oku(T.isle(y, cikis=tmp_path / "c"))


# ---------------------------------------------------------------- arşiv ve işlenmeyen dosyalar
def test_islenmeyen_dosyalar_bildirilir(tmp_path, monkeypatch):
    monkeypatch.setattr(T, "KLASOR_SINIRI", 3)
    k = tmp_path / "k"
    k.mkdir()
    for i in range(5):
        (k / f"{i}.txt").write_text("a", encoding="utf-8")
    (k / "Zülküfcan.doc").write_bytes(b"x")
    a = T.dosyalari_ac([str(k)])
    assert len(a) == 3 and any("2 belge İŞLENMEDİ" in n for n in a.notlar) and any(".doc 1" in n for n in a.notlar)
    assert not any("Zülküfcan" in n for n in a.notlar)
    with zipfile.ZipFile(tmp_path / "z.zip", "w") as z:
        for i in range(5):
            z.writestr(f"{i}.txt", "a")
    a = T.dosyalari_ac([str(tmp_path / "z.zip")])
    assert len(a) == 3 and "2 dosya İŞLENMEDİ" in a.notlar[0]
    with zipfile.ZipFile(tmp_path / "p.eyp", "w") as z:
        for n in ("UstYazi/u.pdf", "Ekler/ek.doc", "Ustveri/Ustveri.xml", "Imzalar/ImzaCades.imz", "_rels/.rels"):
            z.writestr(n, "a")
    a = T.dosyalari_ac([str(tmp_path / "p.eyp")])
    assert len(a) == 1 and a.notlar == [n for n in a.notlar if "1 ek" in n and ".doc 1" in n] and a.notlar


def test_bozuk_zip_ve_gecersiz_ad_programi_dusurmez(tmp_path, monkeypatch):
    y = tmp_path / "a.zip"
    with zipfile.ZipFile(y, "w") as z:
        z.writestr("k/ad: soru?.txt", "deneme")
    a = T.dosyalari_ac([str(y)])
    assert len(a) == 1 and Path(a[0]).read_text() == "deneme"
    monkeypatch.setattr(zipfile.ZipFile, "read", lambda *a, **k: (_ for _ in ()).throw(zlib.error("bozuk")))
    assert T.dosyalari_ac([str(y)]) == [str(y)]


def test_gecici_klasorler_temizlenir(tmp_path, monkeypatch):
    monkeypatch.setattr(T.tempfile, "gettempdir", lambda: str(tmp_path))
    for ad in ("kvkk-tarama-1", "kvkk-eyp-1", "kvkk-b64-1", "kvm-mcp-1", "baska-1"):
        (tmp_path / ad).mkdir()
        os.utime(tmp_path / ad, (1, 1))
    assert T.gecici_artiklari_temizle() == 4 and (tmp_path / "baska-1").exists()


def test_konsol_uyari_ve_islenmeyeni_yazar(tmp_path):
    k = tmp_path / "k"
    k.mkdir()
    (k / "a.txt").write_text("Bu bir deneme metnidir.", encoding="utf-8")
    (k / "b.doc").write_bytes(b"x")
    p = subprocess.run([sys.executable, str(PROG / "tarama.py"), "--konsol", "--hedef", str(tmp_path / "c"), str(k)],
                       capture_output=True, text=True, encoding="utf-8", timeout=120)
    assert "İŞLENMEYEN DOSYA" in p.stdout and ".doc 1" in p.stdout and "TAMAM" in p.stdout and p.returncode == 1


def test_eklenti_araci_acilmayan_eki_bildirir(tmp_path):
    sys.path.insert(0, str(PROG / "eklenti"))
    import sunucu
    with zipfile.ZipFile(tmp_path / "p.eyp", "w") as z:
        z.writestr("Ekler/a.txt", "Deneme metni burada.")
        z.writestr("Ekler/Zülküfcan.doc", "x")
    m, hata = sunucu.maskeli_oku(str(tmp_path / "p.eyp"))
    assert not hata and "Deneme metni" in m and "İşlenmeyen:" in m and ".doc 1" in m and "Zülküfcan" not in m
