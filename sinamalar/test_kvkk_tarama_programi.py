"""
Kişisel Veri Maskeleme programı kanarya sınaması: KIRMIZI belge durur mu, gizli yerdeki veri silinir mi,
sızan çıktı reddedilir mi
- Kaynak: sentetik kanarya belgeler (algoritması tutan sahte TC, örnek IBAN/e-posta, uydurma ad); gerçek kişi verisi YOK
- Çıktı: pytest sonucu; yazım yalnız tmp_path altında (temiz kopya klasörü geçici dizin)

Kullanım:
    python -m pytest sinamalar/test_kvkk_tarama_programi.py -q

Son güncelleme: 2026-10-31
"""
import html
import io
import re
import socket
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest

KOK = Path(__file__).resolve().parents[2]
# açık depoda sınamalar programın alt klasöründedir (sinamalar/), geliştirme düzeninde program ayrı klasördedir
_ACIK = Path(__file__).resolve().parents[1]
PROG = _ACIK if (_ACIK / "tarama.py").is_file() else KOK / "tools" / "kvkk-tarama"
_AG = ("socket", "create_connection", "getaddrinfo", "gethostbyname", "gethostbyname_ex", "gethostbyaddr",
       "getnameinfo", "create_server")
_soket = {a: getattr(socket, a) for a in _AG}
# kuruma özel ayar (personel listesi, e-posta alanları, özel terimler) kullanıcının klasöründen değil, uydurma
# sınama ayarından okunur: sonuç makineye bağlı olmaz (09.11.2026)
import os  # noqa: E402
os.environ["KVKK_TARAMA_AYAR"] = str(Path(__file__).resolve().parent / "veri" / "kvkk-tarama-ayar")
sys.path.insert(0, str(PROG))
import tarama as m  # noqa: E402
import kurallar as K  # noqa: E402
from ornek_uret import FONT, pdf_olustur  # noqa: E402
for _a, _f in _soket.items():   # pytest süreci etkilenmesin; kip alt süreçte sınanır
    setattr(socket, _a, _f)

from PIL import Image, ImageDraw, ImageFont  # noqa: E402



def tc(ilk9):
    d = [int(c) for c in ilk9]
    d.append(((sum(d[0:9:2]) * 7) - sum(d[1:8:2])) % 10)
    d.append(sum(d) % 10)
    return "".join(map(str, d))


TC = {ad: tc(i9) for ad, i9 in {
    "govde": "123456780", "ust": "234567891", "tablo": "345678912", "resim": "456789123", "ozellik": "567891234",
    "yorum": "678912345", "silinen": "789123456", "eklenen": "891234567", "kutu": "912345678", "gizli": "135792468",
    "sayi": "246813579", "ad_tanim": "357924681", "pdf_metin": "468135792", "pdf_resim": "579246813",
    "pdf_not": "681357924", "pdf_ek": "792468135", "exif": "813579246", "foto": "924681357"}.items()}
IBAN = "TR33 0006 1005 " + "1978 6457 8413 26"   # yaygın örnek IBAN; parçalı: kaynak dosya kapıdan temiz geçsin
EPOSTA = "ornek.kisi" + "@gmail.com"
KISI = "Hüseyin TAŞDEMİR"                         # uydurma ad


def resim(metin, boyut=(900, 160)):
    img = Image.new("RGB", boyut, "white")
    ImageDraw.Draw(img).text((20, 50), metin, fill="black", font=ImageFont.truetype(FONT, 40))
    return img


def png_bayt(img):
    b = io.BytesIO()
    img.save(b, format="PNG")
    return b.getvalue()


def ocr_metni(yol: Path) -> str:
    with m.Belge.ac(yol) as d:
        return "\n".join(m._ocr(s) for s in d)


def tum_icerik(yol: Path) -> str:
    """Çıktının bütün iç parçaları; PDF ve görüntüde OCR'lı metin."""
    if yol.suffix in (".docx", ".xlsx"):
        with zipfile.ZipFile(yol) as z:
            return html.unescape("\n".join(z.read(n).decode("utf-8", "replace")
                                           for n in z.namelist() if not n.endswith(".jpeg")))
    if yol.suffix in (".pdf", ".png", ".jpg"):
        return ocr_metni(yol)
    return yol.read_text(encoding="utf-8")


@pytest.fixture
def dizin(tmp_path):
    d = {"gelen": tmp_path / "temiz", "kaynak": tmp_path / "kaynak"}
    d["kaynak"].mkdir()
    return d


def calistir(dosya, dizin, **k):
    r = m.isle(dosya, cikis=dizin["gelen"], **k)
    return r, [Path(c) for c in r.get("cikti", [])]


def sizinti_yok(ciktilar, anahtarlar):
    toplam = "\n".join(tum_icerik(c) for c in ciktilar)
    for a in anahtarlar:
        assert TC[a] not in toplam, f"sızdı: {a}"
    assert EPOSTA not in toplam and "8413 26" not in toplam
    return toplam


def gonderilen_hepsi(dizin):
    return "\n".join(tum_icerik(p) for p in dizin["gelen"].rglob("*") if p.is_file())


def docx(yol, paragraflar, ust=None):
    from docx import Document
    d = Document()
    for p in paragraflar:
        d.add_paragraph(p)
    if ust:
        d.sections[0].header.paragraphs[0].text = ust
    d.save(yol)


# ================================================================== YEŞİL / SARI: gizli yerlerdeki veri silinir
def word_kanarya(yol: Path):
    from docx import Document
    doc = Document()
    doc.add_paragraph("Dilekçe sahibi TCKN " + TC["govde"] + " e-posta " + EPOSTA)
    doc.add_paragraph("Doğum Tarihi: 12.03.1985")
    doc.add_paragraph("Adres: Yenişehir Mah. Atatürk Cad. No: 12 Daire 3 Eskişehir")
    doc.sections[0].header.paragraphs[0].text = "Üst bilgi TC " + TC["ust"]
    t = doc.add_table(rows=1, cols=2)
    t.rows[0].cells[0].text, t.rows[0].cells[1].text = "IBAN", IBAN + " TC " + TC["tablo"]
    doc.add_picture(io.BytesIO(png_bayt(resim("TC " + TC["resim"]))))
    doc.core_properties.author = EPOSTA
    doc.core_properties.comments = TC["ozellik"]
    doc.save(yol)
    with zipfile.ZipFile(yol) as z:
        parcalar = {n: z.read(n) for n in z.namelist()}
    ek = ('<w:p><w:del w:id="1" w:author="x"><w:r><w:delText>silinen ' + TC["silinen"] + '</w:delText></w:r></w:del>'
          '<w:ins w:id="2" w:author="x"><w:r><w:t>eklenen ' + TC["eklenen"] + '</w:t></w:r></w:ins></w:p>'
          '<w:p><w:r><w:pict><v:textbox xmlns:v="urn:schemas-microsoft-com:vml"><w:txbxContent><w:p><w:r>'
          '<w:t>Kutu ' + TC["kutu"] + '</w:t></w:r></w:p></w:txbxContent></v:textbox></w:pict></w:r></w:p>')
    govde = parcalar["word/document.xml"].decode("utf-8")
    parcalar["word/document.xml"] = govde.replace("<w:sectPr", ek + "<w:sectPr", 1).encode("utf-8")
    parcalar["word/comments.xml"] = ('<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                                     '<w:comment w:id="0"><w:p><w:r><w:t>yorum ' + TC["yorum"] +
                                     '</w:t></w:r></w:p></w:comment></w:comments>').encode("utf-8")
    with zipfile.ZipFile(yol, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in parcalar.items():
            z.writestr(n, v)


def test_word_gizli_yerler(dizin):
    k = dizin["kaynak"] / "Ahmet_YILMAZ_dilekce.docx"
    word_kanarya(k)
    r, ciktilar = calistir(k, dizin)
    assert r["durum"] == "tamam" and r["sinif"] == "YEŞİL", r
    assert r["sayim"]["TC"] >= 6 and r["sayim"]["DOĞUM"] == 1 and r["sayim"]["ADRES"] >= 1
    toplam = sizinti_yok(ciktilar, ["govde", "ust", "tablo", "resim", "ozellik", "yorum", "silinen", "eklenen", "kutu"])
    assert "silinen " not in toplam and "yorum " not in toplam and "1985" not in toplam and "Daire 3" not in toplam
    assert "[Metin kutusu]" in toplam and "eklenen [TC#" in toplam and "[IBAN#1]" in toplam and "1326" not in toplam
    assert "YILMAZ" not in " ".join(c.name for c in ciktilar)
    assert k.exists() and ciktilar[0].parent == dizin["gelen"]          # asıl dosyaya dokunulmaz


KURUM = ((frozenset({"mehmet", "ali", "karakaya"}), frozenset({"karakaya"}), frozenset({"mehmet", "ali"})),)  # uydurma


def test_kurum_personeli_adi_kalir_vatandas_maskelenir(dizin, monkeypatch):
    monkeypatch.setattr(K, "_kurum_kisileri", lambda: KURUM)
    k = dizin["kaynak"] / "yazi.docx"
    docx(k, ["Konu: Toplantı", f"Toplantıya {KISI} ile Mehmet Ali KARAKAYA katılacak, Mehmet Bey bilgilendirildi."])
    r, ciktilar = calistir(k, dizin)
    assert r["durum"] == "tamam" and r["sinif"] == "YEŞİL", r
    toplam = tum_icerik(ciktilar[0])
    assert "TAŞDEMİR" not in toplam and "[KİŞİ#" in toplam               # kurum dışı kişi maskelenir
    assert "Mehmet Ali KARAKAYA" in toplam and "Mehmet Bey" in toplam    # kurum personelinin adı kalır


def test_sari_belgede_kurum_personeli_de_maskelenir(dizin, monkeypatch):
    monkeypatch.setattr(K, "_kurum_kisileri", lambda: KURUM)
    k = dizin["kaynak"] / "izin.docx"
    docx(k, ["Yıllık izin formu", "Mehmet Ali KARAKAYA 10 gün yıllık izin kullanacaktır."])
    r, ciktilar = calistir(k, dizin)
    assert r["durum"] == "tamam" and r["sinif"] == "SARI", r
    assert "KARAKAYA" not in tum_icerik(ciktilar[0])                     # ad + izin birleşimi gitmez


def test_sari_kisi_listesi_adlar_maskelenir(dizin):
    k = dizin["kaynak"] / "liste.docx"
    docx(k, ["Personel Listesi", f"Adı Soyadı: {KISI}, görevi: şoför", "Zekeriya Bey'e iletildi"])
    r, ciktilar = calistir(k, dizin)
    assert r["durum"] == "tamam" and r["sinif"] == "SARI", r
    toplam = tum_icerik(ciktilar[0])
    assert "TAŞDEMİR" not in toplam and "Zekeriya" not in toplam and "[KİŞİ#1]" in toplam and "şoför" in toplam


def test_excel_sutun_silme_gizli_sayfa_yorum(dizin):
    import openpyxl
    from openpyxl.comments import Comment
    from openpyxl.workbook.defined_name import DefinedName
    k = dizin["kaynak"] / "liste.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Adı Soyadı", "T.C. Kimlik No", "IBAN", "Sendika", "Engel Oranı", "Unvan", "Brüt Tutar"])
    ws.append([KISI, int(TC["sayi"]), IBAN, "Örnek-Sen", "%40", "Şoför", 1234.5])
    ws["A1"].comment = Comment("not " + TC["yorum"], "x")
    gz = wb.create_sheet("Gizli")
    gz.append(["TC " + TC["gizli"]])
    gz.sheet_state = "hidden"
    wb.defined_names["kisi"] = DefinedName("kisi", attr_text='"' + TC["ad_tanim"] + '"')
    wb.properties.creator = EPOSTA
    wb.save(k)
    r, ciktilar = calistir(k, dizin)
    assert r["durum"] == "tamam", r
    toplam = sizinti_yok(ciktilar, ["sayi", "yorum", "gizli", "ad_tanim"])
    assert r["sayim"]["silinen sütun"] == 4                    # TC, IBAN, sendika, engel oranı
    assert "Örnek-Sen" not in toplam and "%40" not in toplam and "TAŞDEMİR" not in toplam
    assert "Şoför" in toplam and "1234.5" in toplam and "[KİŞİ#1]" in toplam   # kullanılabilir veri kalır
    assert "gizli sayfa 2" in toplam and "[TC#" in toplam


def test_excel_hucredeki_m6_kirmiziya_doner(dizin):
    import openpyxl
    k = dizin["kaynak"] / "takip.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append(["Konu", "Açıklama"])
    wb.active.append(["izin", "Sağlık kurulu raporu ile 10 gün"])
    wb.save(k)
    r, ciktilar = calistir(k, dizin)
    assert r["durum"] == "kirmizi" and "Sağlık" not in gonderilen_hepsi(dizin)


# ================================================================== PDF ve fotoğraf
def test_pdf_metin_resim_not_ek_meta(dizin):
    k = dizin["kaynak"] / "tutanak.pdf"
    pdf_olustur(k, metinler=[(60, 90, "Muayene tutanağı TCKN " + TC["pdf_metin"], 14)],
                gorseller=[((60, 200, 520, 280), resim("TC " + TC["pdf_resim"]))],
                notlar=[(60, 400, "not " + TC["pdf_not"])], ekler=[("ek.txt", ("ek " + TC["pdf_ek"]).encode())],
                meta={"author": EPOSTA})
    assert TC["pdf_resim"] in tum_icerik(k)                 # pozitif kontrol: OCR görüyor
    r, ciktilar = calistir(k, dizin)
    assert r["durum"] == "tamam", r
    assert [c.suffix for c in ciktilar] == [".txt"]          # yalnız maskeli metin; görüntü üretilmez
    assert r["sayim"]["TC"] >= 1
    sizinti_yok(ciktilar, ["pdf_metin", "pdf_resim", "pdf_not", "pdf_ek"])


def test_fotograftan_yalniz_maskeli_metin_cikar(dizin):
    k = dizin["kaynak"] / "kimlik.jpg"
    img = resim("TC " + TC["foto"], (1000, 200))
    exif = Image.Exif()
    exif[270] = "aciklama " + TC["exif"]
    img.save(k, exif=exif)
    assert TC["foto"] in tum_icerik(k)
    r, ciktilar = calistir(k, dizin)
    assert r["durum"] == "tamam", r
    assert [c.suffix for c in ciktilar] == [".txt"]          # görüntü üretilmez
    assert not any(dizin["gelen"].glob("*.png")) and k.exists()
    sizinti_yok(ciktilar, ["foto", "exif"])


# ================================================================== KIRMIZI: hiçbir içerik gönderilmez
def test_gizli_kelimesi_damga_sayilmaz(dizin):
    """Başlıkta veya cümlede geçen "gizli" kelimesi gizlilik derecesi değildir (damga satırda tek başına durur)."""
    k = dizin["kaynak"] / "egitim.docx"
    docx(k, ["GİZLİ BİLGİLERİN KORUNMASI EĞİTİMİ", "Toplantıda gizli oylama yapılmıştır.",
             "Bilgi güvenliği politikası gizlilik ilkesini düzenler."], "ÖZEL KALEM MÜDÜRLÜĞÜ")
    r, _ = calistir(k, dizin)
    assert r["durum"] == "tamam" and r["sinif"] == "YEŞİL", r


def test_excel_ust_bilgideki_damga(dizin):
    import openpyxl
    k = dizin["kaynak"] / "tablo.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append(["Proje", "Tutar"])
    wb.active.append(["Sulama", 1000])
    wb.active.oddHeader.center.text = "GİZLİ"
    wb.save(k)
    r, _ = calistir(k, dizin)
    assert r["durum"] == "kirmizi", r


@pytest.mark.parametrize("ad, paragraflar, ust", [
    ("yazi.docx", ["Sayı: 123", "Konu: Bilgi"], "GİZLİ"),
    ("yazi.docx", ["ÇOK GİZLİ", "Sayı: 123", "Konu: Bilgi"], None),          # damga gövdede ayrı paragraf
    ("yazi.docx", ["Gizlilik Derecesi: Hizmete Özel", "Konu: Bilgi"], None),
    ("yazi.docx", ["Konu: Savunma istemi", f"{KISI} hakkında 657 sayılı Kanun m.125"], None),
    ("yazi.docx", ["Kınama cezası verilmesine karar verilmiştir."], None),
    ("2026-09-01-sorusturma-dosyasi.docx", ["Ekte sunulmuştur."], None),
    ("yazi.docx", ["Mal bildirimi formu ektedir."], None),
    ("yazi.docx", ["Adli sicil kaydı bulunmaktadır."], None),
    ("yazi.docx", ["Sendikaya üyelik formu"], None),
])
def test_kirmizi_word(dizin, ad, paragraflar, ust):
    k = dizin["kaynak"] / ad
    docx(k, paragraflar, ust)
    r, ciktilar = calistir(k, dizin)
    assert r["durum"] == "kirmizi", r
    assert ciktilar == [] and not (dizin["gelen"].exists() and any(dizin["gelen"].iterdir()))  # hiçbir dosya yazılmaz
    assert k.exists()


def test_kirmizi_taranmis_saglik_raporu(dizin):
    k = dizin["kaynak"] / "belge.pdf"
    pdf_olustur(k, gorseller=[((40, 40, 560, 140), resim("SAĞLIK KURULU RAPORU", (900, 160)))])
    r, _ = calistir(k, dizin)
    assert r["durum"] == "kirmizi" and r["sebepler"][0][0] == "sağlık verisi"


def test_kirmizi_sebebi_kisisel_veri_tasimaz(dizin):
    """Pencerede gösterilen KIRMIZI sebebi yalnız kategori, dayanak ve anahtar ifadedir; ad ve numara taşımaz."""
    k = dizin["kaynak"] / f"{KISI}.docx"
    docx(k, [f"{KISI} hakkında soruşturma açılmıştır. TC {TC['govde']}"])
    r, ciktilar = calistir(k, dizin)
    assert r["durum"] == "kirmizi" and ciktilar == []
    sebep = str(r["sebepler"])
    assert "TAŞDEMİR" not in sebep and "Hüseyin" not in sebep and TC["govde"] not in sebep


# ================================================================== kapı ve genel
def test_kapi_kalintiyi_reddeder(tmp_path):
    from docx import Document
    yol = tmp_path / "sizan.docx"
    doc = Document()
    doc.add_paragraph("temiz")
    doc.core_properties.comments = TC["ozellik"]
    doc.save(yol)
    assert m.cikis_kapisi(yol)
    with zipfile.ZipFile(yol, "a") as z:
        z.writestr("word/comments.xml", "<x/>")
    assert any("yasak iç parça" in s for s in m.cikis_kapisi(yol))


def _kodla(metin):
    return "".join(f"&#{ord(c)};" for c in metin)


def test_karakter_koduyla_yazilan_veri_kacmaz(tmp_path, dizin):
    """&#49; gibi sayısal kodla yazılmış numara ve damga hem kapıda hem sınıflandırmada yakalanır."""
    from docx import Document
    yol = tmp_path / "kodlu.docx"
    Document().save(yol)
    with zipfile.ZipFile(yol) as z:
        parcalar = {n: z.read(n) for n in z.namelist()}
    govde = parcalar["word/document.xml"].decode("utf-8")
    govde = govde.replace("<w:body>", f"<w:body><w:p><w:r><w:t>{_kodla('TC ' + TC['govde'])}</w:t></w:r></w:p>", 1)
    parcalar["word/document.xml"] = govde.encode("utf-8")
    with zipfile.ZipFile(yol, "w") as z:
        for n, v in parcalar.items():
            z.writestr(n, v)
    assert any("TC" in s for s in m.cikis_kapisi(yol))

    k = dizin["kaynak"] / "damga.docx"
    Document().save(k)
    with zipfile.ZipFile(k) as z:
        parcalar = {n: z.read(n) for n in z.namelist()}
    govde = parcalar["word/document.xml"].decode("utf-8")
    govde = govde.replace("<w:body>", f"<w:body><w:p><w:r><w:t>{_kodla('GİZLİ')}</w:t></w:r></w:p>", 1)
    parcalar["word/document.xml"] = govde.encode("utf-8")
    with zipfile.ZipFile(k, "w") as z:
        for n, v in parcalar.items():
            z.writestr(n, v)
    r, _ = calistir(k, dizin)
    assert r["durum"] == "kirmizi", r


def test_sizan_uretici_reddedilir_asil_yerinde(dizin, monkeypatch):
    k = dizin["kaynak"] / "not.txt"
    k.write_text("TC " + TC["govde"], encoding="utf-8")

    def bozuk(veri, cikti, mk, ayar):                       # maskelemeyi "unutan" üretici
        t = cikti.with_suffix(".txt")
        t.write_text(veri["metin"], encoding="utf-8")
        return [t]

    monkeypatch.setitem(m.TURLER, ".txt", ("metin", m.metin_oku, bozuk))
    r, _ = calistir(k, dizin)
    assert r["durum"] == "red" and k.exists()
    assert not any(dizin["gelen"].rglob("*.txt"))


def test_desteklenmeyen_tur_reddedilir(dizin):
    k = dizin["kaynak"] / "eski.xls"
    k.write_bytes(b"\xd0\xcf\x11\xe0")
    r, _ = calistir(k, dizin)
    assert r["durum"] == "red" and k.exists()


@pytest.mark.parametrize("metin, beklenen", [
    ("Bütçe disiplini sağlanmıştır.", "YEŞİL"), ("Proje başvurularının ön incelemesi yapıldı.", "YEŞİL"),
    ("Gizli kalmasını rica ederim.", "YEŞİL"), ("GİZLİ BİLGİLERİN KORUNMASI EĞİTİMİ", "YEŞİL"),
    ("KİŞİSEL VERİLERİN GİZLİLİĞİ", "YEŞİL"), ("Toplantıda GİZLİ oylama yapıldı.", "YEŞİL"),
    ("Özel Kalem Müdürlüğü", "YEŞİL"), ("ÖZEL KALEM MÜDÜRLÜĞÜ", "YEŞİL"),
    ("GİZLİ\nSayı: 12", "KIRMIZI"), ("- ÇOK GİZLİ -", "KIRMIZI"), ("Konu: Bilgi\n GIZLI \n", "KIRMIZI"),
    ("ÖZEL\nSayı: 12", "KIRMIZI"),("Fiziki güvenlik tedbirleri alınmıştır.", "YEŞİL"),
    ("TÜİK nüfus verisi", "YEŞİL"), ("Yıllık izin formu", "SARI"), ("Bordro ektedir", "SARI"),
])
def test_yanlis_alarm_vermez(metin, beklenen):
    assert K.siniflandir(metin)["sinif"] == beklenen


def test_ag_kapali():
    kod = ("import sys; sys.path.insert(0, r'%s'); import tarama, socket\n"
           "try:\n socket.create_connection(('example.invalid', 80)); print('ACIK')\n"
           "except OSError as e:\n print('KAPALI' if 'Kişisel Veri Maskeleme' in str(e) else 'BASKA')") % PROG
    r = subprocess.run([sys.executable, "-c", kod], capture_output=True, text=True, timeout=120)
    assert r.stdout.strip() == "KAPALI", r.stderr


def test_ornek_belgeler_beklenen_sonucu_verir(tmp_path):
    """Masaüstü örnek klasöründeki belgeler _NASIL_KULLANILIR.txt'de yazan sonucu verir."""
    import ornek_uret
    ornekler = {p.name[:2]: p for p in ornek_uret.uret(tmp_path / "ornek")}
    temiz = tmp_path / "temiz"
    beklenen = {"01": "YEŞİL", "02": "SARI", "04": "KIRMIZI", "05": "KIRMIZI", "06": "KIRMIZI", "07": "KIRMIZI",
                "08": "YEŞİL"}
    sonuc = {no: m.isle(p, cikis=temiz) for no, p in ornekler.items()}
    for no, sinif in beklenen.items():
        assert sonuc[no]["sinif"] == sinif, (no, sonuc[no])
    for no in ("01", "02", "03", "08", "10"):
        assert sonuc[no]["durum"] == "tamam", (no, sonuc[no])
    assert sonuc["04"]["durum"] == "kirmizi" and sonuc["09"]["durum"] == "red", (sonuc["04"], sonuc["09"])
    assert all(p.exists() for p in ornekler.values())                # asıl belgelere dokunulmaz
    assert sorted(p.suffix for p in temiz.iterdir()) == [".docx", ".docx", ".txt", ".txt", ".xlsx"]
    toplam = {no: "\n".join(tum_icerik(Path(c)) for c in sonuc[no]["cikti"]) for no in ("01", "02", "03", "10")}
    assert "Selim KARAOĞLU" in toplam["01"] and "TAŞDEMİR" not in toplam["01"] and "0532" not in toplam["01"]
    assert "Şoför" in toplam["02"] and "YILDIRIM" not in toplam["02"] and "%40" not in toplam["02"]
    assert "ARSLANTAŞ" not in toplam["03"] and "Yenişehir" not in toplam["03"]
    assert "[TC#" in toplam["10"] and "ARSLANTAŞ" not in toplam["10"] and all(c.endswith(".txt") for c in sonuc["10"]["cikti"])


@pytest.mark.skipif(sys.platform != "win32", reason="Windows sürükle-bırak")
def test_pencereye_surukle_birak(tmp_path, monkeypatch):
    """Gezgin'in gönderdiği WM_DROPFILES iletisinin aynısı pencereye gönderilir; dosya işleme kuyruğuna düşer."""
    import ctypes
    import struct
    import tkinter as tk
    from ctypes import wintypes
    alinan = []
    monkeypatch.setattr(m, "isle", lambda f, **k: (alinan.append(f), {"durum": "red", "sebep": ["sınama"]})[1])
    yollar = [str(tmp_path / "bir.txt"), str(tmp_path / "iki ğüş.pdf")]
    k32, u32 = ctypes.windll.kernel32, ctypes.windll.user32
    k32.GlobalAlloc.restype, k32.GlobalLock.restype = ctypes.c_void_p, ctypes.c_void_p
    k32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
    k32.GlobalLock.argtypes = k32.GlobalUnlock.argtypes = [ctypes.c_void_p]
    u32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
    asil = tk.Tk.mainloop

    def kisa(self, n=0):
        def birak():
            veri = struct.pack("<IiiII", 20, 0, 0, 0, 1) + ("\0".join(yollar) + "\0\0").encode("utf-16-le")
            h = k32.GlobalAlloc(0x42, len(veri))
            ctypes.memmove(k32.GlobalLock(h), veri, len(veri))
            k32.GlobalUnlock(h)
            u32.PostMessageW(self._surukle_hwnd, 0x0233, h, 0)
        self.after(300, birak)
        self.after(1500, self.destroy)
        asil(self, n)

    monkeypatch.setattr(tk.Tk, "mainloop", kisa)
    m.pencere([])
    assert alinan == yollar


@pytest.mark.parametrize("metin, guvenilir", [
    ("", False), ("a\n1\nB\n.\n7\nx\n|\n3\n", False), ("TC 12345678901", True),
    ("TAHSİLAT MAKBUZU\nÖdeyen: Kemal\nTutar: 1.250,00 TL", True), ("i l . 1 ; ARK 4 . ' ' 1 i", False),
])
def test_ocr_guvenilirlik(metin, guvenilir):
    assert K.ocr_guvenilir(metin) is guvenilir


def _tablolu_form(genislik=1654, yukseklik=2338):
    """Uydurma tutarlı, çizgili hakediş benzeri form (çizgi yazıyı okutmuyordu, yön yanlış seçiliyordu)."""
    img = Image.new("L", (genislik, yukseklik), 255)
    c = ImageDraw.Draw(img)
    f = ImageFont.truetype(FONT, 34)
    satirlar = ["Toplam Tutar", "Fatura Tutari", "Odeme Tutari", "Kesinti Toplam", "Hizmet Bedeli", "Proje Destek", "Birim Fiyat", "Net Tutar"]
    c.text((200, 150), "HAKEDIS RAPORU", font=f, fill=0)
    for i, s in enumerate(satirlar):
        y = 300 + i * 90
        c.line((150, y, 1500, y), fill=0, width=3)
        c.text((180, y + 20), s, font=f, fill=0)
        c.text((1100, y + 20), f"{(i + 1) * 1111},00 TL", font=f, fill=0)
    c.line((1050, 300, 1050, 300 + len(satirlar) * 90), fill=0, width=3)
    c.line((150, 300, 150, 300 + len(satirlar) * 90), fill=0, width=3)
    return img


def _piksel(img):
    return img.convert("RGB")


def test_cizgi_sil_tabloyu_temizler_yaziya_dokunmaz():
    temiz = m.cizgi_sil(_tablolu_form())
    assert temiz is not None
    assert temiz.getpixel((800, 300)) == 255             # yatay çizgi gitti
    assert temiz.crop((180, 320, 500, 370)).getextrema()[0] < 100     # yazı kaldı
    assert m.cizgi_sil(resim("Yalniz duz yazi", (1000, 200)).convert("L")) is None


def test_tablo_gecisi_esikli_cizgisiz_goruntu_okunur():
    # 03.12.2026: silik tek sayfa tablo (puantaj) için yerel eşikleme + çizgi silme + psm 6/4 son geçişi
    import numpy as np
    from PIL import ImageFilter
    w, h = 1600, 700
    img = Image.fromarray(np.tile(np.linspace(255, 150, w), (h, 1)).astype(np.uint8))   # soldan sağa gölge
    c, f = ImageDraw.Draw(img), ImageFont.truetype(FONT, 30)
    for r, s in enumerate(["Sıra Görevi Gün", "1 İşyeri Hekimi 22", "2 İş Güvenliği Uzmanı 22", "Toplam Fatura Tutarı"]):
        y = 100 + r * 120
        c.text((80, y + 40), s, fill=120, font=f)
        c.line((50, y, 1550, y), fill=120, width=3)
    img = img.filter(ImageFilter.GaussianBlur(1.2))
    secenek = m._tablo_secenekleri(img)
    assert [p for _, p in secenek] == [6, 4]
    g = secenek[0][0]
    assert g.mode == "L" and g.getpixel((800, 100)) == 255          # tablo çizgisi silindi
    metin = m._tess_ocr(g, dpi=96, psm=6)
    assert "Toplam" in metin and "Hekimi" in metin


@pytest.mark.parametrize("aci", [0, 180])
def test_tablolu_form_dogru_yonde_okunur(aci):
    img = _tablolu_form()
    metin = m.ocr_iyilestir(_piksel(img.rotate(aci, expand=True) if aci else img))
    assert metin and "Toplam" in metin and "Fatura" in metin



def test_kimlik_karti_kirmizi():
    assert K.siniflandir("T.C. KİMLİK KARTI\nSoyadı / Surname\nDoğum Tarihi")["sinif"] == "KIRMIZI"
    assert K.siniflandir("Yurt dışı görevlendirmede pasaport gereklidir.")["sinif"] != "KIRMIZI"


def test_ayracli_tc_ve_etiketli_vkn():
    t = TC["govde"]
    b = K.bulgular(f"Kimlik: {t[:3]} {t[3:6]} {t[6:9]} {t[9:]} · {t[:3]}-{t[3:6]}-{t[6:9]}-{t[9:]} · Vergi No: 4540536920")
    assert [x[2] for x in b] == ["TC", "TC", "VKN"]
    assert not K.bulgular("31 10 2026 12 34 tarihinde 1 250 000 00 TL")          # ayraçlı rakam dizisi yanlış alarm vermez
    assert K.vkn_gecerli("4540536920") and not K.vkn_gecerli("4540536921")
    assert m.Maskeleyici().metin("VKN: 4540536920") == "VKN: [VKN#1]"            # son haneler de gitmez (12.11.2026)
    assert m.Maskeleyici(kuyruk=True).metin("VKN: 4540536920") == "VKN: [VKN#1 …6920]"   # son haneler isteğe bağlı


@pytest.mark.parametrize("metin, beklenen", [
    (lambda t: f"T.C. KİMLİK KARTI\n{t}\nKAN GRUBU", "belge türü + kimlik numarası"),
    (lambda t: "I<TURA12B345675<<<<<<<<<<<<<<\n8506127M3010316TUR<<<<<<<<<<<6\nKOCAK<<MURAT<<<<<<<<<<<<<<<<<",
     "makine okunur bölge"),
    (lambda t: "Surname KOCAK Given Name(s) MURAT Date of Birth 12.06.1985", "kart alan adları"),
    (lambda t: "Dilekçe. Kimlik kartı fotokopim ektedir. " * 60 + f"TC {t}", ""),
    (lambda t: "Konu: Sulama << ek >> bilgi", ""),
])
def test_kimlik_belgesi_tanima(metin, beklenen):
    assert K.kimlik_belgesi_mi(metin(TC["govde"])) == beklenen


@pytest.mark.parametrize("bozma", ["yan", "ters", "bulanik"])
def test_bozuk_fotograf_iyilestirilerek_okunur(tmp_path, bozma):
    """Yan/ters çekilmiş ya da küçük-bulanık fotoğraf ikinci denemede (döndürme, büyütme, karşıtlık) okunur, TC maskelenir."""
    from PIL import ImageFilter
    img = resim("Tahsilat makbuzu TCKN " + TC["foto"], (1100, 160))
    img = {"yan": lambda i: i.rotate(90, expand=True), "ters": lambda i: i.rotate(180),
           "bulanik": lambda i: i.resize((380, 55)).filter(ImageFilter.GaussianBlur(0.8))}[bozma](img)
    k = tmp_path / f"{bozma}.jpg"
    img.save(k, quality=75)
    r = m.isle(k, cikis=tmp_path / "temiz")
    assert r["durum"] == "tamam" and r["sayim"].get("TC", 0) >= 1, r
    assert TC["foto"] not in tum_icerik(Path(r["cikti"][0]))


@pytest.mark.parametrize("metin, beklenen", [
    ("Proje ADI", []), ("Eskişehir VALİLİĞİ", []), ("Ağrı DAĞI", []), ("Adı SOYADI", []), ("Sivrihisar SULAMASI", []),
    ("Kemal Projesi", []), ("Kemal ARSLANTAŞ", ["Kemal ARSLANTAŞ"]), ("Şahin ÇELİK", ["Şahin ÇELİK"]),
    ("Ayşe Yıldırım geldi", ["Ayşe Yıldırım"]), ("Başkan Yardımcısı Selim KARAOĞLU", ["Selim KARAOĞLU"]),
])
def test_yer_kurum_sozcugu_ad_sanilmaz(metin, beklenen):
    assert [metin[a:b] for a, b in K.ad_araliklari(metin)] == beklenen


def test_ozel_terimler_her_belgede_maskelenir(dizin, monkeypatch):
    monkeypatch.setattr(K, "ozel_terimler", lambda: ["Ayazma Taş Köprüsü", "kozak"])
    k = dizin["kaynak"] / "yazi.docx"
    docx(k, ["Ayazma Taş köprüsü projesi ve KOZAK jeoparkı görüşüldü."])
    r, ciktilar = calistir(k, dizin)
    toplam = tum_icerik(ciktilar[0])
    assert r["sayim"]["TERİM"] == 2 and "Ayazma" not in toplam and "KOZAK" not in toplam and "jeoparkı" in toplam


UNVANLAR = {"peyzaj mimari": 1, "sofor": 2, "baskan": 1, "baskan yardimcisi": 2, "sosyolog": 3}


def test_nadir_unvan_uyari_ve_sari_belgede_silme(dizin, monkeypatch):
    monkeypatch.setattr(K, "_unvan_sayilari", lambda: UNVANLAR)
    assert K.nadir_unvanlar("Başkan Yardımcısı ve Sosyolog") == [("baskan yardimcisi", 2)]   # "Başkan" ayrıca sayılmaz
    k = dizin["kaynak"] / "izin.docx"
    docx(k, ["Yıllık izin formu", "Peyzaj Mimarı 5 gün, Şoför 3 gün izin kullanacaktır."])
    r, ciktilar = calistir(k, dizin)
    assert r["sinif"] == "SARI" and r["sayim"]["UNVAN"] == 1
    toplam = tum_icerik(ciktilar[0])
    assert "Peyzaj" not in toplam and "Şoför" in toplam                 # tek kişilik silinir, iki kişilik kalır
    assert any("peyzaj mimari" in u and "silindi" in u for u in r["uyari"])
    assert any("sofor" in u for u in r["uyari"]) and any("unvan + birim + tarih" in u for u in r["uyari"])
    k2 = dizin["kaynak"] / "yazi.docx"
    docx(k2, ["Toplantıya Peyzaj Mimarı katılacaktır."])
    r2, c2 = calistir(k2, dizin)
    assert r2["sinif"] == "YEŞİL" and "Peyzaj Mimarı" in tum_icerik(c2[0])   # YEŞİL belgede ad kaldığından unvan da kalır


def test_deneme_kipi_dosya_uretmez(dizin):
    k = dizin["kaynak"] / "yazi.docx"
    docx(k, [f"{KISI} TC {TC['govde']}"])
    r = m.isle(k, cikis=dizin["gelen"], kuru=True)
    assert r["durum"] == "deneme" and r["sayim"]["TC"] == 1 and r["cikti"] == []
    assert not dizin["gelen"].exists() or not any(dizin["gelen"].iterdir())
    assert k.exists()


def test_olcum_seti_gerilemez():
    """olcum.py uydurma cümle seti: her tür tam yakalanır, kalması gereken hiçbir ifade silinmez (01.11.2026 düzeyi).
    Yeni bir kaçırma bulununca önce olcum.py'ye cümle eklenir, sonra kural düzeltilir."""
    import olcum
    s = olcum.olc()
    assert not s["kacan"], s["kacan"]
    assert not s["silinen_celdirici"], s["silinen_celdirici"]


@pytest.mark.parametrize("metin, beklenen", [
    ("Hasta: yok", []), ("Davalı: Örnek Ulaşım İdaresi Başkanlığı", []), ("Ödeyen: Berfin Aslantürk", ["Berfin Aslantürk"]),
    ("Mehmet Akif Ersoy Üniversitesi", []), ("Kazım Karabekir Paşa Caddesi", []), ("ali ağa ilçesi", []),
    ("ayşe yıldırım ve mehmet kaya", ["ayşe yıldırım", "mehmet kaya"]), ("Dilşat Karabıyık geldi", ["Dilşat Karabıyık"]),
])
def test_ad_listesi_ve_etiketli_ad(metin, beklenen):
    assert [metin[a:b] for a, b in K.ad_araliklari(metin)] == beklenen

# --- 01.11.2026: internetten indirilen 14 resmî boş form ve bir Resmî Gazete derlemesiyle sınama
@pytest.mark.parametrize("metin, beklenen", [
    ("Medeni Durumu: Evli", []), ("Adalet Bakanlığından:", []), ("Hava Durumu: güneşli", []), ("görevi sona ermiş", []),
    ("SEVİYE TESPİT TUTANAĞI", []), ("İBRAZ EDECEĞİ BİLGİ VE BELGELER", []), ("Kuzey KAYA", []),
    ("MEHMET ALİ KAYA geldi", ["MEHMET ALİ KAYA"]), ("Umut Kaya geldi", ["Umut Kaya"]), ("Can Demir", ["Can Demir"]),
    ("Deniz YILDIZ", ["Deniz YILDIZ"]), ("Adalet Yılmaz geldi", ["Adalet Yılmaz"]),
])
def test_sozluk_obegi_ad_sayilmaz(metin, beklenen):
    assert [metin[a:b] for a, b in K.ad_araliklari(metin)] == beklenen


def _mevzuat(ek=""):
    maddeler = "\n".join(f"MADDE {i} – Disiplin kurulu kararı, adli sicil kaydı, sağlık kurulu raporu ve mal bildirimi "
                          f"istenir; sicil no ve izin belgesi aranır." for i in range(1, 7))
    return "YÖNETMELİK\n" + ek + maddeler


def test_mevzuat_metni_yesil_damga_kirmizi():
    assert K.siniflandir(_mevzuat())["sinif"] == "YEŞİL"
    assert K.siniflandir(_mevzuat("GİZLİ\n"))["sinif"] == "KIRMIZI"
    # madde başlığı az olan disiplin yazısı mevzuat sayılmaz
    assert K.siniflandir("MADDE 1 – Savunma istem yazısı. Disiplin kurulu toplanır.")["sinif"] == "KIRMIZI"


def test_kimlik_kurali_uzun_formda_calismaz():
    kisa = "Passport\nSurname: X\nGiven name: Y\nNationality: Z"
    assert any(k == "kimlik belgesi" for k, _, _ in K.kirmizi_sebepleri(kisa))
    uzun = kisa + "\n" + "Please describe your research interests in Turkology and planned summer school work. " * 50
    assert not any(k == "kimlik belgesi" for k, _, _ in K.kirmizi_sebepleri(uzun))


def test_eyp_paketi_belgelerine_acilir(dizin):
    """e-Yazışma paketi (01.12.2026): üst yazı ve ek ayrı ayrı temizlenir; üstveri XML'i ve imza dosyası açılmaz."""
    paket = dizin["kaynak"] / "Evrak.eyp"
    with zipfile.ZipFile(paket, "w") as z:
        z.writestr("UstYazi/ustyazi.txt", f"Üst yazı. İlgili kişi {KISI}, T.C. Kimlik No {TC['govde']}.")
        z.writestr("Ekler/ek1.txt", f"Ek liste. Başvuru sahibi T.C. Kimlik No {TC['ust']}.")
        z.writestr("NihaiOzet/NihaiOzet.xml", f"<imzalayan tc='{TC['tablo']}'/>")
        z.writestr("Imzalar/imza.imz", b"imza")
    acilan = m.dosyalari_ac([str(paket)])
    assert [Path(a).name for a in acilan] == ["Evrak__01_ustyazi.txt", "Evrak__02_ek.txt"]
    ciktilar = []
    for a in acilan:
        r, c = calistir(a, dizin)
        assert r["durum"] == "tamam", r
        ciktilar += c
    toplam = sizinti_yok(ciktilar, ["govde", "ust", "tablo"])
    assert "TAŞDEMİR" not in toplam
    assert m.dosyalari_ac([str(dizin["kaynak"])]) and paket.exists()       # klasörde de açılır, paket yerinde kalır
    bozuk = dizin["kaynak"] / "bozuk.eyp"
    bozuk.write_bytes(b"zip degil")
    assert m.dosyalari_ac([str(bozuk)]) == [str(bozuk)]
    assert calistir(bozuk, dizin)[0]["durum"] == "red"
    m._eyp_gecici_sil()
    assert not any(Path(a).exists() for a in acilan)


def test_zip_belgelerine_acilir(dizin):
    """Zip (13.12.2026): içindeki her belge ayrı temizlenir; iç içe zip bir kat açılır; gizli ve __MACOSX atlanır."""
    ic = io.BytesIO()
    with zipfile.ZipFile(ic, "w") as z:
        z.writestr("ek.txt", f"İç zip eki. T.C. Kimlik No {TC['tablo']}.")
        derin = io.BytesIO()
        with zipfile.ZipFile(derin, "w") as z2:
            z2.writestr("cok-derin.txt", "üçüncü kat")
        z.writestr("derin.zip", derin.getvalue())
    paket = dizin["kaynak"] / "Arsiv.zip"
    with zipfile.ZipFile(paket, "w") as z:
        z.writestr(f"Belgeler/{KISI} dilekce.txt", f"Dilekçe. İlgili kişi {KISI}, T.C. Kimlik No {TC['govde']}.")
        z.writestr("Belgeler/liste.txt", f"Liste. Başvuru sahibi T.C. Kimlik No {TC['ust']}, {EPOSTA}.")
        z.writestr("Belgeler/program.xyz", b"bilinmeyen tur")
        z.writestr("__MACOSX/Belgeler/._liste.txt", b"x")
        z.writestr("Belgeler/.gizli.txt", f"T.C. Kimlik No {TC['kutu']}")
        z.writestr("Belgeler/", b"")
        z.writestr("ic.zip", ic.getvalue())
    acilan = m.dosyalari_ac([str(paket)])
    adlar = [Path(a).name for a in acilan]
    assert len(adlar) == 5 and all(a.startswith("Arsiv__") for a in adlar), adlar
    assert not any("MACOSX" in a or "gizli" in a or "cok-derin" in a for a in adlar)
    assert any(a.endswith("_derin.zip") for a in adlar)                   # ikinci kat açılmaz, zip olarak kalır
    sonuc = {Path(a).suffix: calistir(a, dizin) for a in acilan if not a.endswith("dilekce.txt")}
    r, c = calistir(next(a for a in acilan if a.endswith("dilekce.txt")), dizin)
    assert r["durum"] == "tamam", r
    ciktilar = c + [x for a in acilan if a.endswith(("liste.txt", "_ek.txt")) for x in calistir(a, dizin)[1]]
    toplam = sizinti_yok(ciktilar, ["govde", "ust", "tablo"])
    assert "TAŞDEMİR" not in toplam
    assert not any("TAŞDEMİR" in x.name or "dilekce" in x.name for x in ciktilar)   # temiz kopya adı anonim
    assert sonuc[".xyz"][0]["durum"] == "red"
    assert sonuc[".zip"][0]["durum"] == "red" and "zip" in " ".join(sonuc[".zip"][0]["sebep"])
    assert paket.exists()
    m._eyp_gecici_sil()
    assert not any(Path(a).exists() for a in acilan)


def test_zip_parolali_bozuk_ve_eski_kodlama(dizin):
    paket = dizin["kaynak"] / "parolali.zip"
    with zipfile.ZipFile(paket, "w") as z:
        z.writestr("a.txt", "x")
    ham = bytearray(paket.read_bytes())
    for imza in (b"PK\x03\x04", b"PK\x01\x02"):                         # şifreli bayrağı (bit 0) elle konur
        i = ham.find(imza)
        ham[i + (6 if imza == b"PK\x03\x04" else 8)] |= 1
    paket.write_bytes(bytes(ham))
    assert m.dosyalari_ac([str(paket)]) == [str(paket)]
    assert calistir(paket, dizin)[0]["durum"] == "red"
    bozuk = dizin["kaynak"] / "bozuk.zip"
    bozuk.write_bytes(b"zip degil")
    assert m.dosyalari_ac([str(bozuk)]) == [str(bozuk)] and calistir(bozuk, dizin)[0]["durum"] == "red"
    bos = dizin["kaynak"] / "bos.zip"
    zipfile.ZipFile(bos, "w").close()
    assert m.dosyalari_ac([str(bos)]) == [str(bos)]
    i = zipfile.ZipInfo("x")
    i.filename, i.flag_bits = "Belgeler/Dilekçe Ğ.txt".encode("cp857").decode("cp437"), 0   # Windows'ta sıkıştırılmış ad
    assert m._zip_ic_ad(i) == "Dilekçe Ğ.txt"
    i.filename, i.flag_bits = "Belgeler\\Dilekçe.txt", 0x800
    assert m._zip_ic_ad(i) == "Dilekçe.txt"
    assert m.dosyalari_ac([str(dizin["kaynak"])])                           # klasörde zip de toplanır
    m._eyp_gecici_sil()


def test_base64_tasinan_belgeler(dizin):
    """14.12.2026: JSON, satır kırılmalı ya da kaçışlı metin içinde base64 ile taşınan belge çözülüp maskelenir;
    sayfadaki veri adresli resim, bozuk öbek ve iç içe zip doğru ele alınır. İçerik uydurmadır."""
    import base64
    import json
    tc, ad = "10000000146", "Hüseyin TAŞDEMİR"
    def zip_bayt(dosyalar):
        t = io.BytesIO()
        with zipfile.ZipFile(t, "w") as z:
            for k, v in dosyalar.items():
                z.writestr(k, v)
        return t.getvalue()
    belge = zip_bayt({"[Content_Types].xml": "<Types/>",
                      "word/document.xml": '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                      f"<w:body><w:p><w:r><w:t>Dilekçe. İlgili kişi {ad}, T.C. Kimlik No {tc}.</w:t></w:r></w:p></w:body></w:document>"})
    kod = base64.b64encode(belge).decode()
    k = dizin["kaynak"]
    (k / "paket.json").write_text(json.dumps([{"ad": "a.docx", "b64": kod}, {"ad": "b.docx", "b64": kod}]), encoding="utf-8")
    acilan = m.b64_ac(k / "paket.json")
    assert len(acilan) == 2 and all(Path(a).suffix == ".docx" for a in acilan)
    assert all(Path(a).read_bytes() == belge for a in acilan)
    (k / "sarili.txt").write_text(base64.encodebytes(belge).decode(), encoding="utf-8")
    (k / "kacis.json").write_text('{"b64": "' + kod.replace("/", "\\/") + '"}', encoding="utf-8")
    for ad_ in ("sarili.txt", "kacis.json"):
        a = m.b64_ac(k / ad_)
        assert len(a) == 1 and Path(a[0]).read_bytes() == belge, ad_
    png = base64.b64encode(b"\x89PNG\r\n\x1a\n" + bytes(400)).decode()
    (k / "sayfa.html").write_text(f'<img src="data:image/png;base64,{png}">', encoding="utf-8")
    assert m.b64_ac(k / "sayfa.html") == []
    (k / "bozuk.json").write_text('{"b64": "UEsDBA' + "A" * 300 + '"}', encoding="utf-8")   # zip imzalı, içi boş
    bozuk = m.b64_ac(k / "bozuk.json")
    assert len(bozuk) == 1 and calistir(Path(bozuk[0]), dizin)[0]["durum"] == "red"           # sessizce düşmez
    ic = zip_bayt({"ic/dilekce.txt": f"T.C. Kimlik No {tc}", "ic/ek.txt": "Ek."})
    (k / "arsiv.json").write_text(json.dumps({"b64": base64.b64encode(ic).decode()}), encoding="utf-8")
    a = m.b64_ac(k / "arsiv.json")
    assert sorted(Path(x).suffix for x in a) == [".txt", ".txt"]             # base64 içindeki zip de açılır
    for x in m.b64_ac(k / "paket.json"):
        sonuc = m.isle(Path(x), cikis=dizin["gelen"] / Path(x).stem)
        govde = "".join(m.onizleme_metni(c) for c in sonuc["cikti"])
        assert tc not in govde and "TAŞDEMİR" not in govde
    m._eyp_gecici_sil()


def test_yasaklilik_sorgu_ciktisi_kimlik_belgesi_sayilmaz():
    # 01.12.2026: yasaklılık sorgusu "pasaport" alan adı ve TC taşır, kimlik belgesi değildir; TC yine maskelenir
    sorgu = ("Yasaklılık Sorgulama Sonucu\nT.C. Kimlik No / Vergi Kimlik No: 10000000146\nPasaport No:\n"
             "Sorgu Tarihi: 01.12.2026\nSonuç: Yasaklı kaydı bulunmamaktadır.")
    assert not any(k == "kimlik belgesi" for k, _, _ in K.kirmizi_sebepleri(sorgu))
    assert K.siniflandir(sorgu)["sinif"] == "SARI"
    assert "10000000146" not in m.metin_maskele(sorgu)["metin"]
    # aynı alanları taşıyan kısa kimlik kartı metni KIRMIZI kalır
    kart = "TÜRKİYE CUMHURİYETİ KİMLİK KARTI\nT.C. Kimlik No: 10000000146\nPasaport ile birlikte"
    assert any(k == "kimlik belgesi" for k, _, _ in K.kirmizi_sebepleri(kart))


def test_matbu_sozlesme_ve_isg_gorev_tanimi_m6_sayilmaz():
    # 03.12.2026: tip sözleşmenin fesih hükmü ve OSGB şartnamesindeki görev tanımı kimsenin verisini taşımaz
    def kirmizi(s):
        return [k for k, _, _ in K.kirmizi_sebepleri(s)]
    imza = "\nYüklenici: Örnek Ltd. Şti. Yetkili: Ahmet Kaya, Tel: 0532 000 00 00\n"
    assert not kirmizi(imza + "Madde 17- Yüklenicinin ölümü, iflası, ağır hastalığı, tutukluluğu veya mahkûmiyeti "
                              "hâlinde sözleşme feshedilir.")
    assert not kirmizi("YÜKLENİCİNİN ÖLÜMÜ, İFLASI, AĞIR HASTALIĞI, TUTUKLULUĞU VEYA MAHKUMİYETİ")
    # kişi hakkında bitmiş olay KIRMIZI kalır
    assert kirmizi("Yüklenici şirket ortağının mahkûmiyeti bulunmaktadır.")
    assert kirmizi("Ahmet Kaya tutuklanmıştır.")
    isg = ("İş sağlığı ve güvenliği hizmeti 6331 sayılı Kanun kapsamında OSGB tarafından verilir. İşyeri hekimi ve "
           "iş güvenliği uzmanı görevlendirilir. Risk değerlendirmesi yapılır.\n")
    for c in ("Çalışanların sağlık raporları işyeri hekimince saklanır; tıbbi kayıtlar gizlidir.",
              "Meslek hastalığı şüphesi bulunan çalışanlar tedavi görmek üzere sevk edilir.",
              "İşe giriş muayenesinde çalışanların kan grubu belirlenir ve sağlık raporu düzenlenir."):
        assert not kirmizi(imza + isg + c), c
    # ad + tanı/rapor ve bildirim kipi KIRMIZI kalır; İSG dışı metin değişmez
    assert kirmizi(isg + "Adı Soyadı: Mehmet Demir, sağlık raporu: kronik hastalık.")
    assert kirmizi(isg + "Mehmet Demir diyabet hastasıdır.")
    assert kirmizi("Personelin sağlık raporu ekte sunulmuştur.")


def test_bos_alan_ve_cumle_deger_sayilmaz():
    assert not [b for b in K.bulgular("Adresi    :  \nTelefonu") if b[2] == "ADRES"]
    assert not [b for b in K.bulgular("doğum yeri ve tarihini belirten liste") if b[2] == "DOĞUM"]
    assert not [b for b in K.bulgular("ticaret sicil numarası (şirket sözleşmesi)") if b[2] == "SİCİL"]
    assert [b[3] for b in K.bulgular("Sicil No: A-1234")] == ["A-1234"]


def test_word_tablo_degeri_etiketiyle_maskelenir(tmp_path):
    import docx
    doc = docx.Document()
    t = doc.add_table(rows=0, cols=2)
    for a, b in [("Doğum Tarihi", "12.03.1985"), ("Anne Adı", "Fatma"), ("Adı Soyadı", "Berfin Aslantürk"),
                 ("Ev Telefonu", "0312 111 22 33"), ("Proje Adı", "Sivrihisar Sulaması")]:
        r = t.add_row().cells
        r[0].text, r[1].text = a, b
    doc.add_paragraph("Doğum Tarihi")
    doc.add_paragraph("14.05.1990")
    f = tmp_path / "form.docx"
    doc.save(f)
    (tmp_path / "o").mkdir()
    r = m.isle(f, cikis=tmp_path / "o")
    assert r["durum"] == "tamam"
    icerik = tum_icerik(Path(r["cikti"][0]))
    for gizli in ("12.03.1985", "Fatma", "Aslantürk", "111 22 33", "14.05.1990"):
        assert gizli not in icerik, gizli
    assert "Sivrihisar Sulaması" in icerik


# --- 01.11.2026 ikinci tur: indirilen boş formlar uydurma veriyle dolduruldu, sızan değer arandı
def test_ayri_ad_hucreleri_ve_birlesik_dogum_etiketi(tmp_path):
    import docx
    doc = docx.Document()
    t = doc.add_table(rows=0, cols=2)
    for a, b in [("Soyadı", "Aslantürk"), ("Adı", "Berfin"), ("Doğum Tarihi ve Yeri", "12.03.1985"),
                 ("Doğum Yeri ve Tarihi", "Seyitgazi"), ("Doğum Tarihi (Date of Birth)", "14.05.1990"), ("Surname *", "Karaçay"),
                 ("Proje Adı", "Sivrihisar Sulaması")]:
        r = t.add_row().cells
        r[0].text, r[1].text = a, b
    f = tmp_path / "form.docx"
    doc.save(f)
    (tmp_path / "o").mkdir()
    r = m.isle(f, cikis=tmp_path / "o")
    icerik = tum_icerik(Path(r["cikti"][0]))
    for gizli in ("Aslantürk", "Berfin", "12.03.1985", "Seyitgazi", "14.05.1990", "Karaçay"):
        assert gizli not in icerik, gizli
    assert "Sivrihisar Sulaması" in icerik


def test_kisisel_veri_tasiyan_mevzuat_istisna_disi():
    maddeler = "\n".join(f"MADDE {i} – Disiplin kurulu kararı ve sağlık kurulu raporu istenir." for i in range(1, 7))
    assert K.siniflandir(maddeler)["sinif"] == "YEŞİL"
    assert K.siniflandir(maddeler + "\nEK-1 Adı Soyadı: Berfin Aslantürk\nCep Telefonu: 0532 418 27 63")["sinif"] == "KIRMIZI"


def test_etiketli_ad_alt_satir_ve_sonraki_etiket_deger_sayilmaz():
    for metin in ("Adı Soyadı :\n Görevi ve Unvanı :", "Adı Soyadı: Görevi ve Unvanı :"):
        assert K.etiketli_ad_araliklari(metin) == []
    assert not [b for b in K.bulgular("doğum yeri ve tarihini belirten liste") if b[2] == "DOĞUM"]
    assert [b[3] for b in K.bulgular("Doğum Yeri ve Tarihi: Seyitgazi 12.03.1985") if b[2] == "DOĞUM"] == ["Seyitgazi 12.03.1985"]


def test_kaymis_gruplu_iban_ve_tani_sozcugu():
    import olcum
    duz = olcum.IB[1]                                   # algoritmaya uygun uydurma IBAN
    kaymis = duz[:2] + " " + " ".join(duz[i:i + 4] for i in range(2, 26, 4))
    assert [b[2] for b in K.bulgular("IBAN No: " + kaymis)] == ["IBAN"]
    assert not [b for b in K.bulgular("Sayı: TR 1234 5678 9012 3456 7890 1234") if b[2] == "IBAN"]
    # sistem analizi şemasındaki "Teşhis" sağlık verisi değildir; "Teşhis: …" ise sağlık alanıdır
    assert not K.kirmizi_sebepleri("Tesbit Belirti Nedenler Gereksinimler Teşhis Proje taslağı")
    assert K.kirmizi_sebepleri("Teşhis: hipertansiyon")


def test_ihale_dokumani_kosul_sozcukleriyle_kirmizi_sayilmaz():
    # 01.11.2026: ihale dokümanı tutar ve kontrol için işlenebilmeli; şartname koşulları KIRMIZI değildir
    ihale = ("İhale Kayıt Numarası (İKN): 2026/123456\nİstekliler teklif mektubu ile geçici teminat sunar.\n"
             "Yüklenici, adli sicil belgesi ve sağlık raporu ile soruşturma bulunmadığına dair belge verir.\n"
             "Yaklaşık maliyet 850.000,00 TL'dir. DOĞUM YERİ- İL")
    assert K.ihale_metni_mi(ihale)
    assert K.siniflandir(ihale)["sinif"] != "KIRMIZI"
    assert K.siniflandir("HİZMETE ÖZEL\n" + ihale)["sinif"] == "KIRMIZI"            # damga yine KIRMIZI
    assert K.siniflandir(ihale + "\nDoğum Tarihi: 12.03.1985")["sinif"] == "KIRMIZI"  # doldurulmuş form
    assert K.siniflandir(ihale + f"\nT.C. Kimlik No: {olcum_tc()}")["sinif"] == "KIRMIZI"
    assert not K.ihale_metni_mi("Teklif alınacaktır. Sözleşme imzalandı.")          # tek-iki işaret yetmez


def olcum_tc():
    import olcum
    return olcum.TC[0]


def test_ocr_bozuk_tc_etiket_yaninda_silinir():
    """OCR numaranın başını harfe çevirince TC örüntüsü tutmaz; etiket yanındaki değer yine silinir (04.11.2026 vakası)."""
    mk = m.Maskeleyici(adlar=True, kurum_kalsin=True)
    cikti = mk.metin("TC KimlikNo Xyz12345678\nDüzenleme Tarihi 21.10.2026", ocr=True)
    assert "12345678" not in cikti and "21.10.2026" in cikti
    assert "12345678" in mk.metin("TC KimlikNo Xyz12345678")      # OCR dışı metinde kural çalışmaz


def test_ad_ve_disiplin_birlesiminde_kurum_personeli_adi_da_gider(monkeypatch):
    # Ödeme açıklaması vakası (05.11.2026): kurum istisnası adı bırakıyor, 13 haneli numara TC algoritmasına takılmıyordu
    monkeypatch.setattr(m.K, "kurum_kisisi_mi", lambda *a: True)
    mk = m.Maskeleyici(adlar=True, kurum_kalsin=True)
    c = mk.metin("1234567890123 Kimlik Numaralı Ayşe YILMAZTEPE a ait disiplin suçu nedeniyle kesilen ceza")
    assert "1234567890123" not in c and "YILMAZTEPE" not in c and "disiplin" in c
    yalin = "Ayşe YILMAZTEPE toplantıya katıldı."
    assert "Ayşe YILMAZTEPE" in m.Maskeleyici(adlar=True, kurum_kalsin=True).metin(yalin)   # birleşim yoksa istisna sürer
    assert "YILMAZTEPE" not in mk.metin(yalin)      # aynı belgede birleşimle maskelenen ad öteki paragrafta da gider


def test_kimlik_no_etiketi_tc_disi_numarayi_maskeler_tutari_birakmaz():
    mk = m.Maskeleyici()
    assert "123456789012" not in mk.metin("Kimlik No: 123456789012")
    assert "5.339,26" in mk.metin("Kesinti 5.339,26 TL")


@pytest.mark.parametrize("ocr", [False, True])
@pytest.mark.parametrize("metin", [
    "T.C. No: 123 456 78901", "T.C. NO : 123 456 789 01", "TC Kimlik No: 12345 678901", "T.C.No:123.456.78901",
    "T.C. No: 123-456-78901 Tel", "TCKN 123 456 78901", "T.C. No: 123 456 78901 4563217890", "T.C. Kimlik No: 1 2 3 4 5 6 7 8 9 0 1",
    "Vergi Kimlik No: 123 456 78901"])
def test_etiketli_gruplu_numara_hane_denetimi_tutmasa_da_silinir(metin, ocr):
    """25.11.2026: taranmış formda etiketli, boşluklu, hane denetimi tutmayan numara maskesiz geçmişti."""
    assert not K.tc_gecerli("12345678901")
    for mk in (m.Maskeleyici(), m.Maskeleyici(adlar=True, kurum_kalsin=True, vkn_kalsin=True, firma_kalsin=True, kuyruk=True)):
        c = mk.satirli(metin, ocr=ocr)
        assert "456" not in c.split("4563217890")[0] and "345" not in c and "1 2 3" not in c, c


@pytest.mark.parametrize("metin", ["T.C. No: 123 456 7890", "KKV.D.T.C. No 123 456 78901", "KKVD.T.C. No: 123 456 78901", "KKVDT.C. No: 123 456 78901", "T.C.No: 12345 67890", "T.C. No: l23 456 78901"])
def test_ocr_kaybi_olan_etiketli_numara_silinir(metin):
    c = m.Maskeleyici().satirli(metin, ocr=True)
    assert "456" not in c and "12345" not in c, c


@pytest.mark.parametrize("ocr", [False, True])
@pytest.mark.parametrize("metin,kalan", [
    ("T.C. Sağlık Bakanlığı 123 456 78901 sayılı", "123 456 78901"), ("Fatura No: 123 456 78901", "123 456 78901"),
    ("Vergi Dairesi ve T.C. No: Yok 2026 yılı 45 adet", "2026"), ("İhale kayıt no 2026/123 456 78901", "78901")])
def test_gruplu_numara_kurali_fazla_silmez(metin, kalan, ocr):
    mk = m.Maskeleyici(adlar=True, kurum_kalsin=True, vkn_kalsin=True, firma_kalsin=True, kuyruk=True)
    assert kalan in mk.satirli(metin, ocr=ocr)


def test_vkn_ve_ardindan_gelen_rakam_tc_sayilmaz():
    mk = m.Maskeleyici(adlar=True, kurum_kalsin=True, vkn_kalsin=True, firma_kalsin=True, kuyruk=True)
    assert "987 654 3210" in mk.satirli("Vergi Kimlik No: 987 654 3210 1 adet")


def test_ters_taranmis_sayfa_duz_okunur_veri_maskelenir(tmp_path):
    # Servis raporu vakası (05.11.2026): ters sayfa ilk okumada "güvenilir" geçiyor, numara tanınmıyordu
    import olcum
    import ornek_uret
    img = ornek_uret.goruntu(["Başkanlığımız için yapılan bakım hizmeti tutanağıdır.", "Bu belge ile ilgili işlem yapılmıştır.",
                              f"T.C. Kimlik No: {olcum.TC[0]}", "Fatura tarihi ve tutarı aşağıda gösterilmiştir."])
    y = tmp_path / "ters.png"
    img.rotate(180, expand=True).save(y)
    ocr = m.gorsel_oku(y)["sayfalar"][0]["ocr"]
    assert olcum.TC[0] in "".join(ocr.split())
    assert olcum.TC[0] not in m.Maskeleyici().metin(ocr, ocr=True)


def test_yon_supheli_yogunluga_bakar():
    assert m.K.ocr_yon_supheli("xqz wvb " * 30 + "ve bu")
    assert not m.K.ocr_yon_supheli("bu belge ile ilgili ve için olan işlem " * 5)
    assert not m.K.ocr_yon_supheli("kısa metin")


# ------------------------------------------------------------------ bozulma sınaması (08.11.2026; uydurma veri)
def _iban_uydurma(hesap):
    bban = "00061" + "0" + hesap
    ham = f"TR{98 - int(bban + '292700') % 97:02d}{bban}"
    return " ".join(ham[i:i + 4] for i in range(0, len(ham), 4))


BOZ_FORM = {"ad": ("Gülsüm", "AKSOYLU"), "tc": tc("298765431"), "iban": _iban_uydurma("0098765432109876"),
            "gsm": "0505 777 14 20"}


def _bozulma_formu():
    """Uydurma veriyle doldurulmuş A4 başvuru formu (200 dpi taramaya denk)."""
    img = Image.new("RGB", (1654, 2338), "white")
    c = ImageDraw.Draw(img)
    f = ImageFont.truetype(FONT, 36)
    c.text((520, 160), "PROJE BAŞVURU FORMU", font=ImageFont.truetype(FONT, 46), fill="black")
    for i, s in enumerate(["Başvuru sahibine ait bilgiler aşağıda gösterilmiştir.", "Adı Soyadı: " + " ".join(BOZ_FORM["ad"]),
                           "T.C. Kimlik No: " + BOZ_FORM["tc"], "Cep Telefonu: " + BOZ_FORM["gsm"], "IBAN: " + BOZ_FORM["iban"],
                           "Başvuru konusu küçük ölçekli sulama projesi desteğidir.",
                           "Bu belge ile ilgili işlem idare tarafından yapılacaktır.", "Tarih: 15.10.2026"]):
        c.text((160, 330 + i * 80), s, font=f, fill="black")
    return img


def _golge(img):
    import numpy as np
    a = np.asarray(img.convert("RGB")).astype(np.float32)
    return Image.fromarray(np.clip(a * np.linspace(1.0, 0.35, a.shape[1])[None, :, None]
                                   * np.linspace(1.0, 0.75, a.shape[0])[:, None, None], 0, 255).astype(np.uint8))


def _egik(a):
    return lambda i: i.rotate(a, expand=True, resample=Image.BICUBIC, fillcolor="white")


@pytest.mark.parametrize("aci", [3, -3, 8, -8, 0])
def test_egiklik_acisi_bulunur(aci):
    img = _egik(aci)(_bozulma_formu()).convert("L")
    assert abs(m.egiklik_acisi(img) + aci) <= 0.5
    assert abs(m.egiklik_acisi(_bozulma_formu().rotate(90, expand=True).convert("L"))) <= 0.5   # yan sayfa eğik sayılmaz


def test_aydinlatma_duzeltme_golgeyi_giderir():
    import numpy as np
    img = _golge(_bozulma_formu()).convert("L")
    z = np.asarray(m.aydinlatma_duzelt(img))[1900, [100, 800, 1600]]          # yazısız satırda zemin
    assert z.min() >= 240


def test_ocr_telefon_hanesi_bozulsa_da_silinir():
    """8° eğik ve karanlık formda OCR "0505 /77 14 20" okudu, GSM örüntüsü tutmadı (08.11.2026)."""
    mk = m.Maskeleyici()
    for t in ("Cep Telefonu: 0505 /77 14 20", "Tel: 0532 4l8 27 63", "Telefon No: 5O5 777 14 20"):
        assert "[CEP#" in mk.metin(t, ocr=True), t
    # 0.18.0: etiketli sabit hat da silinir (ev telefonu olabilir; kurum santrali fazla maske olarak kabul edildi)
    assert "0312 215 10 00" not in mk.metin("Telefon: 0312 215 10 00", ocr=True)
    assert "0312 215 10 00" in mk.metin("Dosya no 0312 215 10 00", ocr=True)       # etiketsiz sabit hat kalır
    assert "/77 14 20" in mk.metin("Cep Telefonu: 0505 /77 14 20")                # OCR dışı metinde kural çalışmaz


@pytest.mark.parametrize("bozma", ["egik+8", "egik-8+karanlik", "golge", "gurultu", "jpeg25", "yarim+bulanik"])
def test_bozulmus_form_okunur_veri_sizmaz(tmp_path, bozma):
    """Eğik, karanlık, gölgeli, gürültülü, sıkıştırılmış ya da düşük çözünürlüklü taramada uydurma TC, IBAN, telefon ve ad
    maskelenir; okunamazsa temiz kopya hiç çıkmaz (sızıntı yok)."""
    import numpy as np
    from PIL import ImageEnhance, ImageFilter
    img = _bozulma_formu()
    img = {"egik+8": _egik(8), "golge": _golge,
           "egik-8+karanlik": lambda i: ImageEnhance.Brightness(_egik(-8)(i)).enhance(0.5),
           "gurultu": lambda i: Image.fromarray(np.clip(np.asarray(i).astype(np.float32) + np.random.default_rng(7).normal(
               0, 25, (i.height, i.width, 3)), 0, 255).astype(np.uint8)),
           "jpeg25": lambda i: i,
           "yarim+bulanik": lambda i: i.resize((827, 1169), Image.LANCZOS).filter(ImageFilter.GaussianBlur(1))}[bozma](img)
    k = tmp_path / ("f.jpg" if bozma == "jpeg25" else "f.png")
    img.save(k, **({"quality": 25} if bozma == "jpeg25" else {}))
    r = m.isle(k, cikis=tmp_path / "temiz")
    assert r["durum"] == "tamam", r                         # bu bozulmalar okunabilir düzeydedir
    cikti = "\n".join(Path(c).read_text(encoding="utf-8") for c in r["cikti"])
    rakam = "".join(re.findall(r"\d", cikti))
    assert BOZ_FORM["tc"][:9] not in rakam and re.sub(r"\D", "", BOZ_FORM["iban"])[2:20] not in rakam
    assert "7771420" not in rakam and "0505" not in cikti
    assert not any(K.katla(p) in K.katla(cikti) for p in BOZ_FORM["ad"])


def _cikti_sizmaz(r):
    cikti = "\n".join(Path(c).read_text(encoding="utf-8") for c in r["cikti"])
    rakam = "".join(re.findall(r"\d", cikti))
    assert BOZ_FORM["tc"][:9] not in rakam and re.sub(r"\D", "", BOZ_FORM["iban"])[2:20] not in rakam
    assert "7771420" not in rakam and "0505" not in cikti
    assert not any(K.katla(p) in K.katla(cikti) for p in BOZ_FORM["ad"])


def test_ayna_goruntu_duzeltilerek_okunur(tmp_path):
    """Ayna (ön kamerayla çekilmiş) görüntü 08.11.2026 ikinci turdan beri yön sınamasında ayna adayıyla bulunup düzeltilir;
    okuma gerçek okumadır, veri maskelenir, çıkış kapısından geçer. (İlk turda okunamadı sayılıyordu.)"""
    from PIL import ImageOps
    k = tmp_path / "ayna.png"
    ImageOps.mirror(_bozulma_formu()).save(k)
    r = m.isle(k, cikis=tmp_path / "temiz")
    assert r["durum"] == "tamam", r
    _cikti_sizmaz(r)


def _telefon_cekimi(img, yamuk=0.12, el=False, isik=1.0, gurultu=0.0, tohum=3):
    """Uydurma formu ahşap masaya yamuk (perspektif) konmuş, telefonla çekilmiş gibi gösterir; el gölgesi, düşük ışık."""
    import cv2
    import numpy as np
    rng = np.random.default_rng(tohum)
    W, H = 2400, 3200
    yy, xx = np.mgrid[0:H, 0:W]
    damar = np.sin(yy / 9.0 + 3 * np.sin(xx / 140.0)) * 18 + rng.normal(0, 6, (H, W))
    zemin = np.stack([120 + damar, 80 + damar * 0.8, 45 + damar * 0.5], -1)
    d = np.asarray(img.convert("RGB"))
    h, w = d.shape[:2]
    s = 0.62 * min(W / w, H / h)
    kose = np.array([[-w / 2, -h / 2], [w / 2, -h / 2], [w / 2, h / 2], [-w / 2, h / 2]]) * s
    kose[0:2, 0] *= 1 - yamuk
    kose += rng.uniform(-yamuk, yamuk, (4, 2)) * [w * s * 0.25, h * s * 0.25] + [W / 2, H / 2]
    M = cv2.getPerspectiveTransform(np.float32([[0, 0], [w, 0], [w, h], [0, h]]), np.float32(kose))
    belge = cv2.warpPerspective(d, M, (W, H), flags=cv2.INTER_AREA).astype(np.float32) * 0.97
    maske = cv2.warpPerspective(np.full((h, w), 255, np.uint8), M, (W, H))
    a = np.where(maske[..., None] > 0, belge, zemin)
    if el:
        g = np.ones((H, W), np.float32)
        cv2.ellipse(g, (int(W * 0.35), int(H * 0.30)), (int(W * 0.35), int(H * 0.12)), 25, 0, 360, 0.45, -1)
        a *= cv2.GaussianBlur(g, (0, 0), 60)[..., None]
    a = a * isik + (rng.normal(0, gurultu, a.shape) if gurultu else 0)
    return Image.fromarray(np.clip(a, 0, 255).astype(np.uint8))


@pytest.mark.parametrize("bozma", ["yamuk", "el_golgesi", "karanlik_gurultulu", "yan", "whatsapp"])
def test_telefon_fotografi_perspektif_duzeltilir(tmp_path, bozma):
    """Masada yamuk çekilmiş belge: kenarı bulunur, perspektif düzeltilir, arka plan atılır; veri sızmaz (08.11.2026)."""
    img = {"yamuk": lambda: _telefon_cekimi(_bozulma_formu(), yamuk=0.18),
           "el_golgesi": lambda: _telefon_cekimi(_bozulma_formu(), el=True),
           "karanlik_gurultulu": lambda: _telefon_cekimi(_bozulma_formu(), isik=0.45, gurultu=14),
           "yan": lambda: _telefon_cekimi(_bozulma_formu()).rotate(90, expand=True),
           "whatsapp": lambda: _telefon_cekimi(_bozulma_formu()).resize((900, 1200), Image.LANCZOS)}[bozma]()
    k = tmp_path / "tel.jpg"
    img.save(k, quality=60 if bozma == "whatsapp" else 85)
    r = m.isle(k, cikis=tmp_path / "temiz")
    assert r["durum"] == "tamam", r
    _cikti_sizmaz(r)


def test_belge_kirp_tablo_cercevesini_kirpmaz():
    """Taranmış sayfadaki büyük tablo çerçevesi kâğıt kenarı sanılmaz: dışında yazı satırı varsa kırpılmaz (başlık ya da
    gizlilik damgası dışarıda kalıp sınıflandırmadan kaçmasın)."""
    img = _bozulma_formu()
    c = ImageDraw.Draw(img)
    c.rectangle((120, 300, 1540, 1000), outline="black", width=6)
    c.text((700, 2200), "GİZLİ", font=ImageFont.truetype(FONT, 40), fill="black")
    g = img.convert("L")
    assert m.belge_kirp(g) is g
    assert m.belge_kirp(_telefon_cekimi(_bozulma_formu()).convert("L")).size != (2400, 3200)


def test_yazisiz_gorsel_ayri_sonuc_temiz_sayilmaz(tmp_path):
    """Yazısız saha fotoğrafı (gökyüzü, tarla, yüz ya da plaka olabilir) okunamayan belgeden ayrı "yazisiz" sonucu alır,
    temiz kopya ÜRETİLMEZ ve kullanıcıya görseli elle kontrol etmesi söylenir."""
    import numpy as np
    rng = np.random.default_rng(5)
    H, W = 1200, 1600
    yy, xx = np.mgrid[0:H, 0:W]
    gok = np.stack([90 + yy * 0.05, 140 + yy * 0.04, 220 - yy * 0.02], -1)
    tarla = np.stack([70 + rng.normal(0, 25, (H, W)), 120 + rng.normal(0, 30, (H, W)), 40 + rng.normal(0, 15, (H, W))], -1)
    a = np.where((yy > 500 + 40 * np.sin(xx / 200))[..., None], tarla, gok)
    k = tmp_path / "saha.jpg"
    Image.fromarray(np.clip(a, 0, 255).astype(np.uint8)).save(k, quality=85)
    r = m.isle(k, cikis=tmp_path / "temiz")
    assert r["durum"] == "yazisiz" and not r["cikti"] and not any((tmp_path / "temiz").glob("*")), r
    assert "elle kontrol" in r["sebep"][0]


def test_bos_gorsel_temiz_sayilmaz(tmp_path):
    """Tümüyle boş (düz renk) tek görsel boş metinle "tamam" geçmez; yazısız sayılır, dosya yazılmaz."""
    k = tmp_path / "bos.jpg"
    Image.new("RGB", (1200, 900), (250, 250, 248)).save(k)
    r = m.isle(k, cikis=tmp_path / "temiz")
    assert r["durum"] == "yazisiz" and not r["cikti"], r


def test_bulanik_belge_yazisiz_sayilmaz(tmp_path):
    """Satır bulunamayan ama zemini kâğıt olan bulanık belge fotoğrafı "yazısız" değil "okunamadı"dır (red)."""
    from PIL import ImageFilter
    k = tmp_path / "bulanik.jpg"
    resim("T.C. Kimlik No: " + TC["foto"], (1240, 400)).resize((150, 48)).resize((1240, 400)).filter(
        ImageFilter.GaussianBlur(6)).save(k, quality=60)
    r = m.isle(k, cikis=tmp_path / "temiz")
    assert r["durum"] == "red" and not r["cikti"], r


def test_gurultu_olculur_ve_giderilir():
    import numpy as np
    temiz = _bozulma_formu().convert("L")
    kirli = Image.fromarray(np.clip(np.asarray(temiz, dtype=np.float32)
                                    + np.random.default_rng(1).normal(0, 25, (temiz.height, temiz.width)), 0, 255).astype(np.uint8))
    assert m.gurultu_duzeyi(temiz) < 8 <= m.gurultu_duzeyi(kirli)
    assert m.gurultu_duzeyi(m.gurultu_gider(kirli, m.gurultu_duzeyi(kirli))) < 8


def test_yazi_olcumu_satir_yonunu_ve_harf_boyunu_bulur():
    g = _bozulma_formu().convert("L")
    o = m.yazi_olcumu(g)
    assert o["eksen"] == "yatay" and o["yatay"] >= m.YAZI_ESIK and 18 <= o["harf"] <= 40
    o = m.yazi_olcumu(g.rotate(90, expand=True))
    assert o["eksen"] == "dikey"


def test_duz_sayfa_hizli_okunur():
    """Tipik taranmış sayfa tek yön şeridi ve tek sayfa okumasıyla biter (hız hedefi: sayfa başına 10 sn altı)."""
    import time
    t = time.perf_counter()
    o = m.goruntu_oku(_bozulma_formu())
    assert o["metin"] and o["deneme"] <= 3 and time.perf_counter() - t < 30, o["deneme"]


@pytest.mark.parametrize("metin, beklenen", [
    ("Başvuruyu RecepDOĞANAY imzaladı", ["RecepDOĞANAY"]), ("AyşeYıldırım geldi", ["AyşeYıldırım"]),
    ("ProjeADI", []), ("EskişehirVALİLİĞİ", []), ("KemalPAŞA", []), ("YouTube PowerPoint", []),
])
def test_bitisik_ad_soyad(metin, beklenen):
    """OCR'ın boşluğu yuttuğu ad soyad ("RecepDOĞANAY") kişi sayılır; yer/kurum birleşimi sayılmaz."""
    assert [metin[b:e] for b, e in K.ad_araliklari(metin)] == beklenen


def test_iyilestirme_yon_supheli_ve_kirinti_okumayi_secmez(monkeypatch):
    """Ayna gerçek sayfada bir yön "güvenilir" ama yön şüpheli okunuyordu; silik fotoğraftan 3 sözcüklük kırıntı oranla
    güvenilir geçiyordu (08.11.2026). İkisi de seçilmez, sayfa okunamadı kapısına düşer."""
    for okuma in ("xqzv wvbk " * 30 + "ve bu ile", "Geni ede bü"):
        assert m.K.ocr_guvenilir(okuma)
        monkeypatch.setattr(m, "_ocr_goruntu", lambda g, o=okuma, **_: o)
        assert m.ocr_iyilestir(_piksel(resim("x", (400, 200)))) is None


def _cok_sayfali_pdf(yol, *sayfalar):
    """Tek sayfalık PDF'leri (pdf_olustur argümanları) birleştirir."""
    import pypdfium2 as pdfium
    parcalar = []
    for i, kw in enumerate(sayfalar):
        p = yol.with_name(f"_parca{i}.pdf")
        pdf_olustur(p, **kw)
        parcalar.append(pdfium.PdfDocument(str(p)))
    d = pdfium.PdfDocument.new()
    for p in parcalar:
        d.import_pages(p)
    d.save(str(yol))
    for p in [d, *parcalar]:
        p.close()


def _bulanik_sayfa():
    from PIL import ImageFilter
    return resim("T.C. Kimlik No: " + TC["foto"], (1240, 400)).resize((150, 48)).resize((1240, 400)).filter(
        ImageFilter.GaussianBlur(6))


def test_cok_sayfali_pdfte_okunamayan_sayfa_metne_alinmaz(dizin):
    """Çok sayfalı belgede okunamayan sayfa belgenin tamamını durdurmaz: o sayfanın metni çıktıya HİÇ girmez, yerine
    bilgi notu yazılır, durum "kismi" olur (09.11.2026: başvuru PDF'lerinin fotoğraf ve çizim sayfaları)."""
    k = dizin["kaynak"] / "basvuru.pdf"
    _cok_sayfali_pdf(k, {"metinler": [(60, 90, "Başvuru dilekçesi. T.C. Kimlik No: " + TC["pdf_metin"], 14)]},
                     {"gorseller": [((40, 40, 560, 220), _bulanik_sayfa())]})
    r, ciktilar = calistir(k, dizin)
    assert r["durum"] == "kismi", r
    assert r["eksik"] and "sayfa 2" in r["eksik"][0]
    metin = sizinti_yok(ciktilar, ["pdf_metin", "foto"])
    assert "[SAYFA 2:" in metin and "Başvuru dilekçesi" in metin
    assert r["sayim"]["TC"] >= 1


def test_tek_sayfasi_okunamayan_pdf_kismi_olmaz(dizin):
    """Okunan sayfa yoksa kısmi kopya da yoktur: tek sayfalık okunamayan PDF eskisi gibi reddedilir."""
    k = dizin["kaynak"] / "tek.pdf"
    pdf_olustur(k, gorseller=[((40, 40, 560, 220), _bulanik_sayfa())])
    r, ciktilar = calistir(k, dizin)
    assert r["durum"] in ("red", "yazisiz") and not ciktilar, r


def test_kirmizi_belge_kismi_yoldan_gecmez(dizin):
    """Okunan sayfada KIRMIZI içerik varsa okunamayan sayfa olsa da belge KIRMIZI'dır, kısmi kopya üretilmez."""
    k = dizin["kaynak"] / "rapor.pdf"
    _cok_sayfali_pdf(k, {"metinler": [(60, 90, "SAĞLIK KURULU RAPORU", 14), (60, 120, "Tanı: (örnek)", 12)]},
                     {"gorseller": [((40, 40, 560, 220), _bulanik_sayfa())]})
    r, ciktilar = calistir(k, dizin)
    assert r["durum"] == "kirmizi" and not ciktilar, r


# Düzgün sayfalar yan taranmış sayfayı gizlemez (11.12.2026). Okuma kalitesi belgenin birleşik metniyle ölçülürse iki
# düzgün sayfa ölçüyü tutturur, yan taranmış üçüncü sayfanın anlamsız okuması "güvenilir" sayılıp çıktıya girer ve o
# sayfadaki kişisel veri tanınmadan geçer. Programda kapı sayfa bazındadır; bu sınama öyle kalmasını korur.
_YAZI_SAYFASI = ["Bu yazı kurum ve kuruluşların yıllık izlem çalışması için bu birim tarafından hazırlanmıştır.",
                 "Yönetmelikte yer alan parasal tutarlar her yıl yeniden değerleme oranı esas alınarak artırılır.",
                 "Güncellenen tutarlar Bakanlıkça duyurulur ve takip eden yılın başından itibaren uygulanır.",
                 "Bu itibarla söz konusu tutarlar ekte belirtildiği şekilde güncellenmiştir.",
                 "Bilgilerini ve gereğini rica ederim."] * 3
_TUTARLAR = ("16.041.386", "48.124.160")
_TUTAR_SAYFASI = ["PARASAL TUTARLAR LİSTESİ",
                  f"Mal ve hizmet alımları için güncellenen tutar {_TUTARLAR[0]} Türk Lirası",
                  f"Yapım işleri için güncellenen tutar {_TUTARLAR[1]} Türk Lirası",
                  f"Listeyi hazırlayan personelin adı soyadı: {KISI}", "T.C. Kimlik No: " + TC["pdf_resim"],
                  "Bu liste kurum ve kuruluşların bilgisi için bu birim tarafından hazırlanmıştır."]


def _taranmis_pdf_yonlu(yol, sayfalar):
    """sayfalar: [(satırlar, açı), …]. Her sayfa A4 görüntüsüdür (150 DPI, metin katmanı yok); açı sayfanın taranma
    yönüdür (90 ve 270 yan, 180 baş aşağı)."""
    yazi = ImageFont.truetype(FONT, 24)
    goruntuler = []
    for satirlar, aci in sayfalar:
        img = Image.new("RGB", (1240, 1754), "white")
        ciz = ImageDraw.Draw(img)
        for i, s in enumerate(satirlar):
            ciz.text((90, 140 + 44 * i), s, fill="black", font=yazi)
        goruntuler.append(img.rotate(aci, expand=True) if aci else img)
    goruntuler[0].save(yol, "PDF", resolution=150, save_all=True, append_images=goruntuler[1:])


@pytest.mark.parametrize("aci", [90, 270, 180])
def test_duzgun_sayfalar_yan_taranmis_sayfayi_gizlemez(dizin, aci):
    """İki düzgün sayfa + yan ya da baş aşağı taranmış tutar sayfası: sayfa ya doğru okunur (tutarlar çıktıda, ad ve TC
    maskeli) ya da açıkça okunamayan sayfa olarak bildirilir; anlamsız okuma çıktıya girmez."""
    k = dizin["kaynak"] / "yazi.pdf"
    _taranmis_pdf_yonlu(k, [(_YAZI_SAYFASI, 0), (_YAZI_SAYFASI, 0), (_TUTAR_SAYFASI, aci)])
    r, ciktilar = calistir(k, dizin)
    assert r["durum"] in ("tamam", "kismi"), r
    metin = sizinti_yok(ciktilar, ["pdf_resim"])
    assert "TAŞDEMİR" not in metin and "yeniden değerleme" in metin
    if r["durum"] == "tamam":
        assert all(t in metin for t in _TUTARLAR), "yan sayfa okundu sayıldı ama tutarlar çıktıda yok"
        assert r["sayim"]["TC"] >= 1
    else:
        assert "sayfa 3" in r["eksik"][0] and "[SAYFA 3:" in metin
        assert not any(t in metin for t in _TUTARLAR)


@pytest.mark.parametrize("adres, kalir", [
    ("SATINALMA@ORNEKTICARET.COM.TR", False),       # gerçek kişi işletmesinin kendi alan adı olabilir
    ("muhasebe@gmail.com", False), ("info@ornekticaret.com", False), ("noreply@ornekentegrator.com.tr", False),
    ("bilgi@baskakurum.gov.tr", True), ("evrak@baskakurum.bel.tr", True), ("BASVURU@BASKAKURUM.EDU.TR", True),
    ("ali.ornek@baskakurum.gov.tr", False)])        # kamu alanında kişi adresi rol adresi değildir
def test_rol_adresi_yalniz_kamu_alaninda_acik_kalir(adres, kalir):
    """Birim (rol) adresi yalnız kamu alan adında maskelenmez (11.12.2026: gerçek kişi satıcılı e-faturada satıcı
    bloğundaki büyük harfli, özel alan adlı adres açık kalmıştı; alan adından tüzel kişi ile gerçek kişi ayrılamaz)."""
    fatura = (f"{KISI}\nAdres: Örnek Mah. Deneme Sok. No: 4 Çankaya / ANKARA\nE-Posta: {adres}\n"
              f"TCKN: {TC['govde']}\nSAYIN\nÖRNEK KURUM BAŞKANLIĞI\n")
    bulunan = [d for _, _, t, d in K.bulgular(fatura) if t == "E-POSTA"]
    assert bulunan == ([] if kalir else [adres])
    cikti = m.Maskeleyici(adlar=True, kurum_kalsin=True, vkn_kalsin=True, firma_kalsin=True, kuyruk=True).satirli(
        fatura, ocr=False)
    assert (adres in cikti) == kalir and TC["govde"] not in cikti


def test_ayar_dosyasi_personel_listesi_ve_kurum_eposta(tmp_path, monkeypatch):
    """Kuruma özel bilgi programda değil ayar dosyasındadır (09.11.2026, açık kaynak hazırlığı): Excel personel listesi
    ("Adı Soyadı" + "Unvan"), unvan sayımı ve maskelenmeyen kurum e-posta alanı ayardan okunur."""
    import json
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Sıra", "Adı Soyadı", "Unvan"])
    ws.append([1, "Nurten AKYÜREKLİ", "Mühendis"])
    ws.append([2, "Kerem Tolga ÖRNEKTAŞ", "Mühendis"])
    ws.append([3, "Saliha DEMİRKOL", "Hukuk Müşaviri"])
    wb.save(tmp_path / "personel.xlsx")
    (tmp_path / "ayarlar.json").write_text(json.dumps({"personel_listesi": "personel.xlsx",
                                                       "kurum_eposta_alanlari": ["kurum.gov.tr"]}), encoding="utf-8")
    onbellek = (K.ayarlar, K._personel, K._master, K._kurum_kisileri, K._unvan_sayilari)
    monkeypatch.setattr(K, "AYAR_KLASORU", tmp_path)
    monkeypatch.setattr(K, "AYAR_DOSYASI", tmp_path / "ayarlar.json")
    for f in onbellek:
        f.cache_clear()
    try:
        assert len(K._kurum_kisileri()) == 3
        metin = "Kerem Tolga ÖRNEKTAŞ toplantıya katıldı."
        assert K.kurum_kisisi_mi(metin, 0, len("Kerem Tolga ÖRNEKTAŞ"))
        assert K._unvan_sayilari() == {"muhendis": 2, "hukuk musaviri": 1}
        eposta = [d for _, _, t, d in K.bulgular("a.b@kurum.gov.tr ve c.d@alt.kurum.gov.tr ve e.f@baska.gov.tr")
                  if t == "E-POSTA"]
        assert eposta == ["e.f@baska.gov.tr"]
        # 01.12.2026: personel adı maskelenen belgede (SARI, gelen kutusu) ad.soyad@kurum adresi de gider, rol adresi kalır
        yazi = "Bilgi için e-posta:kerem.ornektas@kurum.gov.tr Kep:kurum@hs01.kep.tr ve bilgi@kurum.gov.tr adresi."
        sari = m.Maskeleyici(adlar=True, kurum_kalsin=False).satirli(yazi)
        assert "kerem.ornektas@kurum.gov.tr" not in sari and "bilgi@kurum.gov.tr" in sari
        assert "kerem.ornektas@kurum.gov.tr" in m.Maskeleyici(adlar=True, kurum_kalsin=True).satirli(yazi)
    finally:
        monkeypatch.undo()
        for f in onbellek:
            f.cache_clear()


# --- Hukuk belgesi ayarı (29.11.2026): usul sözcüğü durdurmaz, m.6 içerik ve kişi hakkındaki mahkûmiyet durdurur
_HUKUK_USUL = [
    "SULH CEZA HAKİMLİĞİNE\nŞüpheli hakkında soruşturma başlatılmasını ve kamu davası açılmasını talep ederim.",
    "BAROSU BAŞKANLIĞINA\nAvukat hakkında disiplin cezası verilmesi için disiplin kurulu önüne getirilmesini isterim.",
    "ASLİYE HUKUK MAHKEMESİNE\nTanık beyanı ve nüfus kayıt örneği ekte sunulmuştur. İsim değişikliğine karar verilsin.",
    "AĞIR CEZA MAHKEMESİNE\nİddianame kabul edilmiş, ceza davası sürmektedir. Sanık müdafii sıfatıyla beyanımızdır.",
    "NOTERLİĞİNE\nAZİLNAME\nVekil Av. Ahmet YILMAZ'ı azlettim. Kimlik kartı seri no ve soyadı bilgisi ektedir.",
]
_HUKUK_DURDURAN = [
    ("sağlık verisi", "MAHKEMESİNE\nDavalı psikiyatri tedavisi görmektedir, sağlık raporu ektedir."),
    ("ceza/güvenlik tedbiri", "MAHKEMESİNE\nDavalı 2019 yılında hırsızlıktan mahkûm edilmiştir."),
    ("ceza/güvenlik tedbiri", "MAHKEMESİNE\nMüvekkil hâlen cezaevinde bulunmaktadır."),
    ("sendika üyeliği", "MAHKEMESİNE\nDavacı Tes-İş üyesidir ve sendika aidat kesintisi yapılmaktadır."),
    ("nüfus kaydı", "NÜFUS KAYIT ÖRNEĞİ\nCilt No: 12 Hane No: 34 Birey Sıra No: 5"),
    ("gizlilik dereceli evrak", "GİZLİ\nMAHKEMESİNE\nDilekçe metni."),
]


@pytest.mark.parametrize("metin", _HUKUK_USUL)
def test_hukuk_ayari_usul_sozcugu_durdurmaz(metin):
    assert K.kirmizi_sebepleri(metin, hukuk=False), "olağan ayarda durdurmalı"
    assert not K.kirmizi_sebepleri(metin, hukuk=True)


@pytest.mark.parametrize("kategori,metin", _HUKUK_DURDURAN)
def test_hukuk_ayari_ozel_nitelikli_durdurur(kategori, metin):
    assert any(k == kategori for k, _, _ in K.kirmizi_sebepleri(metin, hukuk=True))


def test_hukuk_ayari_varsayilan_kapali_ve_dikkat_notu(monkeypatch):
    metin = _HUKUK_USUL[0]
    assert not K.hukuk_ayari()
    assert K.siniflandir(metin)["sinif"] == "KIRMIZI"
    assert not K.hukuk_notlari(metin)
    monkeypatch.setattr(K, "hukuk_ayari", lambda: True)
    assert K.siniflandir(metin)["sinif"] != "KIRMIZI"
    notlar = K.hukuk_notlari(metin)
    assert [k for k, _, _ in notlar] == ["hukuk ayarı: disiplin/soruşturma"]
    assert "anonim değildir" in notlar[0][1]
    assert any(k.startswith("hukuk ayarı") for k, _, _ in K.uyarilar(metin))


# --- İmza bloğu ve tarihî adlı kişi (30.11.2026, taranmış izlem formu sızıntısı; uydurma adlar) ---
@pytest.mark.parametrize("metin, sizmamali, kalmali", [
    ("Denetimci Denetimci Kurum Yetkilisi\nSerap Kuv B Hüsevn & Mehmet Akif GÜNDOĞAR\nSGK 3 no Şube Müdürü",
     ["Serap", "Hüsevn", "GÜNDOĞAR"], ["Denetimci", "Kurum Yetkilisi", "Şube Müdürü"]),
    ("Adı Soyadı / İmza\nRecai Tokmakçıoğlu\nMuhasebe Şefi", ["Recai", "Tokmakçıoğlu"], ["Muhasebe Şefi"]),
    ("Kurum Yetkilisi\n\nKemal ÖZBAKIR", ["ÖZBAKIR"], ["Kurum Yetkilisi"]),
    # OCR başlığı bozar ("Yekkilisi"); ilk addan sonraki sözlük sözcüğü soyaddır ("Kuvvetli"), hitap değildir ("Hanım")
    ("Denetimci Denetimci Kurum Yekkilisi\nSerap Kuvvetli Hüsevn Karadumn\nŞube Müdürü",
     ["Serap", "Kuvvetli", "Hüsevn", "Karadumn"], ["Denetimci", "Şube Müdürü"]),
    ("Teslim Eden Yetkili\nAyşe Hanım", ["Ayşe"], ["Hanım"]),
])
def test_ocr_imza_blogu_bozuk_ad_maskelenir(metin, sizmamali, kalmali):
    cikti = m.Maskeleyici(adlar=True).metin(metin, ocr=True)
    assert not [x for x in sizmamali if x in cikti], cikti
    assert all(x in cikti for x in kalmali), cikti


def test_imza_basligi_yalniz_etiket_satiri():
    assert K.imza_basligi_mi("Denetimci Denetimci Kurum Yetkilisi")
    assert K.imza_basligi_mi("Adı Soyadı / İmza")
    assert not K.imza_basligi_mi("Kurum yetkilisi toplantıya katıldı")
    assert not K.imza_basligi_mi("Kurum Ziyaret")         # güçlü rol sözcüğü yok
    assert K.imza_basligi_mi("Denetimci Kurum Yekkilisi")  # OCR'da tek harf bozulması (6+ harfli sözcükte)
    assert not K.imza_basligi_mi("Kurum Yetkilisi Ali")    # kısa sözcükte hoşgörü yok, ad başlık sayılmaz


@pytest.mark.parametrize("metin, sizmamali, kalmali", [
    ("Şube Müdürü Zeynep Köprü ile Serkan KÖPRÜ katıldı.", ["Köprü", "KÖPRÜ"], ["Şube Müdürü"]),
    ("Ayten CAMİ ve Murat PAŞA dilekçe verdi.", ["CAMİ", "PAŞA"], []),
    ("Galata Köprüsü, Enver Paşa, Kadir Bey Camii ve Zeynep Köprü Caddesi.", [],
     ["Galata Köprüsü", "Enver Paşa", "Kadir Bey Camii", "Zeynep Köprü Caddesi"]),
    ("KAZIM PAŞA ANMA PROGRAMI DÜZENLENECEKTİR", [], ["KAZIM PAŞA"]),   # tümü büyük harfli başlıkta unvan
    # küçük harfli "Paşa" yalnız etiket ya da hitaptan sonra soyad
    ("Adı Soyadı: Murat Paşa · Sayın Hakan Paşa · Enver Paşa · Murat Paşa Mahallesi", ["Murat Paşa ·", "Hakan"],
     ["Enver Paşa", "Murat Paşa Mahallesi"]),
])
def test_soyadi_kurum_soneki_olan_kisi(metin, sizmamali, kalmali):
    cikti = m.Maskeleyici(adlar=True).metin(metin)
    assert not [x for x in sizmamali if x in cikti], cikti
    assert all(x in cikti for x in kalmali), cikti


@pytest.mark.parametrize("metin, sizmamali, kalmali", [
    # kısaltılmış soyad ve baş harfli soyad (cümle sonu noktası dâhil); bölüm başlığı ve A.Ş. kalır
    ("Hazırlayan Murat Ö., kontrol eden Ayşe K. · teslim alan Y. Karasu, imza N. Erdem.", ["Murat", "Ayşe", "Karasu", "Erdem"],
     []),
    ("I. Dünya Savaşı · B. Amaç · Deniz A.Ş. ile", [], ["I. Dünya", "B. Amaç", "Deniz A.Ş."]),
    # virgülle ters yazım, Gürcü soyadı, akrabalık hitabı
    ("KARŞI TARAF: KAYA, Mehrnet · Nodar Abashidze vasi · Emine Anne soruyor", ["Mehrnet", "Abashidze", "Emine"], []),
    ("ANKARA, Çankaya", [], ["ANKARA, Çankaya"]),
    ("Üyeler Ali KAYA, Veli DEMİR, Ayşe KOÇ", ["KAYA", "Veli", "KOÇ"], ["], ["]),   # liste ayrı ayrı maskelenir
    # XML alanı ve aynı satırda ardışık alan etiketi; sonraki alanın etiketi adın parçası olmaz
    ("<kisi><ad>Lusine</ad><soyad>Sarkisyan</soyad></kisi>", ["Lusine", "Sarkisyan"], []),
    ("Ad: Umut Soyad: Bilgin Sınıf: 5-C", ["Umut", "Bilgin"], ["Sınıf: 5-C"]),
    ("<urun><ad>Deniz Suyu Arıtma</ad></urun>", [], ["Deniz Suyu Arıtma"]),
    ("Hasta: Ayten Kocabaş Yaş: 45", ["Ayten", "Kocabaş"], ["Yaş: 45"]),
])
def test_kor_kume_ad_yazimlari(metin, sizmamali, kalmali):
    """30.11.2026 kör küme (kor8) ve kor7'de kaçan ad yazımları."""
    cikti = m.Maskeleyici(adlar=True).metin(metin)
    assert not [x for x in sizmamali if x in cikti], cikti
    assert all(x in cikti for x in kalmali), cikti


def test_imza_bolumu_maskesiz_kalirsa_uyari(dizin):
    """Taranmış sayfada imza başlığı var, hiçbir ad maskelenmediyse program uyarır; ad maskelendiyse uyarmaz."""
    import ornek_uret
    for ad, satirlar, uyarmali in [
        ("bos.pdf", ["İZLEM FORMU", "Ziyaret tarihi 12.11.2026", "Denetimci        Kurum Yetkilisi", "", ""], True),
        ("dolu.pdf", ["İZLEM FORMU", "Ziyaret tarihi 12.11.2026", "Denetimci        Kurum Yetkilisi",
                      "Recai Tokmakçıoğlu        Serap Kuvvetli"], False)]:
        k = dizin["kaynak"] / ad
        pdf_olustur(k, gorseller=[((0, 0, 595, 842), ornek_uret.goruntu(satirlar, boyut=(1240, 1754)))])
        r = m.isle(k, cikis=dizin["gelen"], kuru=True)
        var = any("imza bölümü" in u for u in r["uyari"])
        assert var == uyarmali, (ad, r["uyari"], r["sayim"])


def test_tarihi_ad_tasiyan_yasayan_kisi():
    cikti = m.Maskeleyici(adlar=True).metin("Şube Müdürü Mehmet Akif GÜNDOĞAR toplantıya katıldı. "
                                            "Mehmet Akif Ersoy Üniversitesi ve Fatih Sultan Mehmet Köprüsü.")
    assert "GÜNDOĞAR" not in cikti
    assert "Mehmet Akif Ersoy Üniversitesi" in cikti and "Fatih Sultan Mehmet Köprüsü" in cikti

def _komut(*arg):
    return subprocess.run([sys.executable, str(PROG / "tarama.py"), *arg], capture_output=True, text=True,
                          encoding="utf-8", errors="replace", timeout=120, stdin=subprocess.DEVNULL)


def test_yardim_pencere_acmadan_kullanimi_yazar():
    for secenek in ("--help", "-h", "--yardim"):
        r = _komut(secenek)
        assert r.returncode == 0
        assert "--konsol" in r.stdout and "--metin" in r.stdout and "--surum" in r.stdout


def test_bilinmeyen_secenek_pencere_acmaz_kod_2():
    r = _komut("--boyle-secenek-yok")
    assert r.returncode == 2
    assert "Bilinmeyen seçenek" in r.stderr and "--konsol" in r.stderr and not r.stdout.strip()


def test_surum_kurulum_eksigini_donus_koduyla_bildirir():
    from belge import kurulum_eksigi
    r = _komut("--surum")
    assert m.SURUM in r.stdout
    assert r.returncode == (1 if kurulum_eksigi() else 0)


_EXCEL_ANA = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
_EXCEL_TUR = {".xlsm": "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
              ".xltx": "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
              ".xltm": "application/vnd.ms-excel.template.macroEnabled.main+xml"}


def _excel_turevi(hedef: Path, makro: bool = False) -> Path:
    """Uydurma kişi listesi taşıyan Excel kitabını hedefin uzantısına göre (makrolu kitap, şablon, makrolu şablon)
    içerik türü değiştirilerek üretir; makro istenirse sahte bir makro kabı eklenir."""
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Adı Soyadı", "T.C. Kimlik No", "Tutar"])
    ws.append([KISI, TC["govde"], 1250])
    duz = hedef.with_name(hedef.stem + "_duz.xlsx")
    wb.save(duz)
    with zipfile.ZipFile(duz) as g, zipfile.ZipFile(hedef, "w", zipfile.ZIP_DEFLATED) as c:
        for n in g.namelist():
            v = g.read(n)
            if n == "[Content_Types].xml":
                v = v.replace(_EXCEL_ANA.encode(), _EXCEL_TUR[hedef.suffix].encode())
                if makro:
                    v = v.replace(b"</Types>", b'<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>')
            if makro and n == "xl/_rels/workbook.xml.rels":
                v = v.replace(b"</Relationships>", b'<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/'
                                                   b'2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>')
            c.writestr(n, v)
        if makro:
            c.writestr("xl/vbaProject.bin", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 504)
    duz.unlink()
    return hedef


@pytest.mark.parametrize("ad,makro", [("liste.xlsm", True), ("sablon.xltx", False), ("sablon.xltm", True)])
def test_excel_sablonu_ve_makrolu_kitap(dizin, ad, makro):
    """08.12.2026: Excel şablonu (.xltx, .xltm) ve makrolu kitap sıradan Excel gibi maskelenir; çıktı her zaman makrosuz
    .xlsx olur, makro kabı çıktıya geçmez."""
    r, c = calistir(_excel_turevi(dizin["kaynak"] / ad, makro), dizin)
    assert r["durum"] == "tamam", r
    assert [x.suffix for x in c] == [".xlsx"]
    sizinti_yok(c, ["govde"])
    with zipfile.ZipFile(c[0]) as z:
        assert not any("vbaProject" in n for n in z.namelist())
        assert _EXCEL_ANA.encode() in z.read("[Content_Types].xml")


def test_ikili_excel_reddedilir(dizin):
    """.xlsb (ikili Excel) okunamaz: uzantısı değiştirilmiş olsa da reddedilir, ileti ne yapılacağını söyler."""
    y = _excel_turevi(dizin["kaynak"] / "liste.xlsm").rename(dizin["kaynak"] / "liste.xlsb")
    r, c = calistir(y, dizin)
    assert r["durum"] == "red" and not c
    assert ".xlsx" in r["sebep"][0] and ".xlsb" in r["sebep"][0]


def test_eyp_paketinde_makrolu_excel_ve_sablon_acilir(dizin):
    """e-Yazışma paketinin eki makrolu Excel ya da Excel şablonu ise paketten çıkarılır ve maskelenir (önce ek sessizce
    atlanıyor, paketten yalnız üst yazı çıkıyordu)."""
    paket = dizin["kaynak"] / "Evrak.eyp"
    with zipfile.ZipFile(paket, "w") as z:
        z.writestr("UstYazi/ustyazi.txt", "Üst yazı. Ekte liste sunulmuştur.")
        for sira, (ad, makro) in enumerate([("liste.xlsm", True), ("sablon.xltx", False), ("sablon.xltm", True)], 1):
            z.write(_excel_turevi(dizin["kaynak"] / ad, makro), f"Ekler/ek{sira}{Path(ad).suffix}")
    acilan = m.dosyalari_ac([str(paket)])
    assert [Path(a).suffix for a in acilan] == [".txt", ".xlsm", ".xltx", ".xltm"]
    for a in acilan[1:]:
        r, c = calistir(a, dizin)
        assert r["durum"] == "tamam", r
        sizinti_yok(c, ["govde"])
    m._eyp_gecici_sil()
