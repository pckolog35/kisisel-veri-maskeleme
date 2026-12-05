"""
Kişisel Veri Maskeleme: açık sınırların kapatılması (6. tur)
- Kaynak: bu dosyada üretilen uydurma belgeler ve cümleler; gerçek kişi verisi yoktur
- Çıktı: pytest sonucu; yazım yalnız tmp_path altında
- Neden: 12.11.2026 sınır turu. Önceki sürümün "yapmaz" listesindeki kalemler uydurma belgeyle yeniden üretildi ve
  kapatıldı: (1) PDF metin katmanındaki kişi listesinde örüntüsü olmayan sütunlar (baba adı, sicil) çıktıda kalıyordu.
  (2) Word, sunum ve Excel'e gömülü görsel hiç okunmuyor, belge "tamam" çıkıyordu. (3) İçerik denetimine sarılı tablo
  satırı ve hücresi, özel XML sarmalı, denklem, şema, grafik ve Excel metin kutusu okunmuyordu. (4) Çıkış kapısı yalnız
  örüntülü numaraya bakıyor, maskeden geçmemiş ad ve adresi geçiriyordu. (5) Kurum personeliyle aynı adı taşıyan dış
  kişi (adaş) açık kalıyordu. (6) Sözlük dışı ad rol bağlamında ("Sorumlu: …") tanınmıyordu. (7) Çoğu sayfası
  okunamayan belge "kısmi" kopya veriyordu. (8) Alan adı çözümleme ağ engelinin dışındaydı. (9) Bir yerde bağlamla
  tanınan ad, aynı belgede bağlamsız geçtiği yerde açık kalıyordu (belge içi ad yayılımı; sözlükte de bulunan soyad
  yalnız kesme işaretli ya da büyük harfli yazımda). (10) Tam adı belgede geçen kişinin ön adı tek başına yazıldığında
  ("Rojda toplantıya katıldı") açık kalıyordu; tam adı hiç geçmeyen ön ad için uyarı yoktu. (11) Gündelik sözcük olan
  ad ve soyad ("Kaya", "Deniz", "Kurt") cümle içinde büyük harfle yazıldığında da açık kalıyordu; iki sözcüğü de
  sözlükte bulunan ad ("Sayın Barış Çelik") hiç tanınmıyordu. (12) mevzuat metinlerinde sürüm kıyası, yayılımın
  uydurma örneklerde görünmeyen yanlışlarını gösterdi: ünlü uyumuna girmeyen ek ("İSKENDERUN"), kişi etiketinin kişi
  olmayan değeri ("İş Önlüğü", firma adı), çekimli sözcükten sonraki büyük harfli kısaltma ("ECE"), satır sonuna
  bölünmüş öbek ("Adalet" ve alt satırda "Bakanlığı"), büyük-küçük karışık öbek ("Eylem plam"). (13) 102 gerçek
  belgede koşu, (1)'deki PDF tablo kuralının fazladan sildiğini gösterdi: iki yana yaslı cümle ve etiket satırı tablo
  başlığı sayılıyor, kişi tablosu bitmeyip ardındaki bütçe tablosunu ve sayfa altlığını sütunlarına oturtuyor, filigran
  binen ve satırlara bölünmüş kişi satırı siliniyor, "Yararlanıcı Sayısı" ad sütunu sayılıyordu.

Son güncelleme: 2026-11-13
"""
import html
import io
import os
import re
import socket
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest

KOK = Path(__file__).resolve().parents[2]
_ACIK = Path(__file__).resolve().parents[1]
PROG = _ACIK if (_ACIK / "tarama.py").is_file() else KOK / "tools" / "kvkk-tarama"
os.environ["KVKK_TARAMA_AYAR"] = str(Path(__file__).resolve().parent / "veri" / "kvkk-tarama-ayar")
sys.path.insert(0, str(PROG))
AG_ISLEVLERI = ("socket", "create_connection", "getaddrinfo", "gethostbyname", "gethostbyname_ex", "gethostbyaddr",
                "getnameinfo", "create_server")
_soket = {a: getattr(socket, a) for a in AG_ISLEVLERI}
import reportlab.lib.utils  # noqa: E402,F401  (ağ kapanmadan önce yüklenir)
import kurallar as K  # noqa: E402
import ornek_uret as O  # noqa: E402
import tarama as T  # noqa: E402
for _a, _f in _soket.items():      # pytest süreci etkilenmesin; ağ engeli alt süreçte sınanır
    setattr(socket, _a, _f)
import openpyxl  # noqa: E402
from docx import Document  # noqa: E402
from docx.shared import Cm  # noqa: E402
from PIL import Image, ImageDraw, ImageFilter, ImageFont  # noqa: E402

TEL10 = ["5324445566", "5331112233", "5359998877"]          # başında 0 yok
SICIL = ["48213", "51907", "60341"]
LISTE = [["Sıra", "Adı Soyadı", "Görevi", "Telefon"], ["1", "Rojda Berzani", "Şoför", "0532 444 55 66"],
         ["2", "Zerdeşt Ronahi", "Tekniker", "0533 111 22 33"]]
GORSEL_YAZISI = ["Başvuru sahibi: Rojda Berzani", "Baba adı: Hejar", "Telefon: 0532 444 55 66"]
GORSEL_GIZLI = ["berzani", "hejar", "4445566"]
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _sade(x):
    return re.sub(r"[\s.\-()\x00]+", "", re.sub(r"<[^>]+>", "", x)).lower()


def _cikti_metni(r) -> str:
    metin = ""
    for c in map(Path, r.get("cikti", [])):
        if c.suffix in (".txt", ".csv"):
            metin += c.read_text(encoding="utf-8")
        else:
            with zipfile.ZipFile(c) as z:
                metin += html.unescape(" ".join(z.read(n).decode("utf-8", "replace") for n in z.namelist()))
    return metin


def _sizan(r, gizli):
    m = _sade(_cikti_metni(r))
    return [g for g in gizli if _sade(g) in m]


def _kalan(r, kalmali):
    m = _sade(_cikti_metni(r))
    return [k for k in kalmali if _sade(k) in m]


def _yazi_gorseli(satirlar, bulanik=0, boyut=(1400, 500), punto=44):
    img = Image.new("RGB", boyut, "white")
    d = ImageDraw.Draw(img)
    f = ImageFont.truetype(O.FONT, punto)
    for i, s in enumerate(satirlar):
        d.text((40, 40 + i * (punto + 24)), s, fill="black", font=f)
    return img.filter(ImageFilter.GaussianBlur(bulanik)) if bulanik else img


def _fotograf():
    """Yazısız görsel: renk geçişi ve iki şekil. Rastgele gürültü kullanılmaz (OCR gürültüde harf görebilir)."""
    img = Image.linear_gradient("L").resize((900, 600)).convert("RGB")
    d = ImageDraw.Draw(img)
    d.ellipse((150, 120, 420, 390), fill=(200, 90, 60))
    d.rectangle((520, 260, 800, 520), fill=(60, 120, 190))
    return img


def _png(img) -> bytes:
    b = io.BytesIO()
    img.save(b, format="PNG")
    return b.getvalue()


def _docx_yamala(yol, belge_xml=None, ek_parcalar=()):
    with zipfile.ZipFile(yol) as z:
        icerik = {n: z.read(n) for n in z.namelist()}
    if belge_xml:
        icerik["word/document.xml"] = belge_xml(icerik["word/document.xml"].decode("utf-8")).encode("utf-8")
    for ad, veri in ek_parcalar:
        icerik[ad] = veri if isinstance(veri, bytes) else veri.encode("utf-8")
    with zipfile.ZipFile(yol, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in icerik.items():
            z.writestr(n, v)


def _tablolu(yol, satirlar):
    doc = Document()
    doc.add_paragraph("Görevlendirilen personel aşağıdadır.")
    t = doc.add_table(rows=0, cols=len(satirlar[0]))
    for s in satirlar:
        for h, v in zip(t.add_row().cells, s):
            h.text = str(v)
    doc.save(yol)


def _gorselli_word(yol, gorsel, govde="Toplantı tutanağı ektedir. Görüşülen konular aşağıda sıralanmıştır."):
    doc = Document()
    if govde:
        doc.add_paragraph(govde)
    doc.add_picture(io.BytesIO(_png(gorsel)), width=Cm(14))
    doc.save(yol)


# ------------------------------------------------------------------ 1) PDF metin katmanında kişi listesi
def test_pdf_kisi_listesinde_oruntusuz_sutunlar_silinir(tmp_path):
    """Baba adı ve sicil numarasının örüntüsü yoktur; sütun başlığı gösterir. PDF'te sütunlar konumdan kurulur."""
    satirlar = [["Sıra", "Adı Soyadı", "Baba Adı", "Telefon", "Sicil No", "Görevi"],
                ["1", "Rojda Berzani", "Hejar", TEL10[0], SICIL[0], "Şoför"],
                ["2", "Zerdeşt Ronahi", "Mirza", TEL10[1], SICIL[1], "Tekniker"],
                ["3", "Fatma Kaya", "Bedirhan", TEL10[2], SICIL[2], "Memur"]]
    xs = [50, 90, 230, 320, 420, 500]
    metinler = [(50, 60, "Eğitime katılan personel listesi aşağıdadır.", 11)]
    for i, s in enumerate(satirlar):
        metinler += [(x, 100 + i * 22, h, 10) for x, h in zip(xs, s)]
    O.pdf_olustur(tmp_path / "liste.pdf", metinler=metinler)
    r = T.isle(tmp_path / "liste.pdf", tmp_path / "c")
    assert r["durum"] == "tamam", r
    assert not _sizan(r, ["hejar", "mirza", "bedirhan", "berzani", "ronahi", *TEL10, *SICIL])
    assert len(_kalan(r, ["Şoför", "Tekniker", "Memur", "Görevi"])) == 4      # kişisel olmayan sütun korunur


def test_pdf_form_duzeni_tablo_sanilmaz(tmp_path):
    """Etiket: değer satırları tablo değildir; değerler etiketiyle maskelenir, proje adı kalır."""
    O.pdf_olustur(tmp_path / "form.pdf", metinler=[
        (50, 60, "Başvuru Formu", 13), (50, 100, "Adı Soyadı: Fatma Kaya", 10), (50, 122, "Telefon: 0532 444 55 66", 10),
        (50, 144, "Proje Adı: Sulama kanalı onarımı", 10), (50, 166, "Açıklama: Kanalın 300 metrelik bölümü onarılacaktır.", 10)])
    r = T.isle(tmp_path / "form.pdf", tmp_path / "c")
    assert r["durum"] == "tamam", r
    assert not _sizan(r, ["fatma kaya", "4445566"])
    assert len(_kalan(r, ["Sulama kanalı onarımı", "300 metrelik"])) == 2


def test_duz_metin_listesinde_sutun_ayrilamazsa_satirin_kalani_silinir():
    """Sütun konumu bilinmeyen metinde (OCR, yapıştırma) başlık örüntüsüz kişisel sütun taşıyorsa addan sonrası silinir."""
    metin = ("Sıra Adı Soyadı Baba Adı Sicil No\n1 Rojda Berzani Hejar 48213\n2 Zerdeşt Ronahi Mirza 51907\n"
             "Liste iki kişiden oluşmaktadır.")
    c = T.Maskeleyici(adlar=True).satirli(metin)
    assert not [g for g in ("Berzani", "Ronahi", "Hejar", "Mirza", "48213", "51907") if g in c], c
    assert c.count("satırın kalanı silindi") == 2 and "Liste iki kişiden oluşmaktadır." in c


# ------------------------------------------------------------------ 2) gömülü görseller
def test_word_gorselindeki_yazi_okunur_ve_maskelenir(tmp_path):
    _gorselli_word(tmp_path / "net.docx", _yazi_gorseli(GORSEL_YAZISI))
    r = T.isle(tmp_path / "net.docx", tmp_path / "c")
    assert r["durum"] == "tamam", r
    assert not _sizan(r, GORSEL_GIZLI)
    assert _kalan(r, ["Başvuru sahibi"])           # görselin yazısı çıktıya alınmış, değerleri maskelenmiştir


def test_word_okunamayan_gorsel_kismi_bildirilir(tmp_path):
    """Bulanık görselin yazısı güvenilir okunamaz: görsel çıktıya girmez, belge "tamam" değil "kısmi" çıkar."""
    _gorselli_word(tmp_path / "bulanik.docx", _yazi_gorseli(GORSEL_YAZISI, bulanik=7))
    r = T.isle(tmp_path / "bulanik.docx", tmp_path / "c")
    assert r["durum"] == "kismi", r
    assert any("görsel" in e for e in r["eksik"])
    assert not _sizan(r, GORSEL_GIZLI) and _kalan(r, ["Toplantı tutanağı"])


def test_word_yazisiz_gorsel_bilgi_notu(tmp_path):
    _gorselli_word(tmp_path / "foto.docx", _fotograf(),
                   "Saha ziyaretinde çekilen fotoğraf aşağıdadır. Çalışmalar sürmektedir.")
    r = T.isle(tmp_path / "foto.docx", tmp_path / "c")
    assert r["durum"] == "tamam", r
    assert any("görsel" in u for u in r["uyari"])     # görselde kişi, plaka, yüz olabilir: kullanıcıya söylenir


def test_yalniz_gorsel_tasiyan_belge(tmp_path):
    """Gövdesi boş belge: görsel okunamıyorsa ret, yazısızsa "yazısız" (temiz kopya üretilmez)."""
    _gorselli_word(tmp_path / "a.docx", _yazi_gorseli(GORSEL_YAZISI, bulanik=7), govde="")
    _gorselli_word(tmp_path / "b.docx", _fotograf(), govde="")
    assert T.isle(tmp_path / "a.docx", tmp_path / "c")["durum"] == "red"
    assert T.isle(tmp_path / "b.docx", tmp_path / "c")["durum"] == "yazisiz"


def test_sunum_gorselindeki_yazi_maskelenir(tmp_path):
    from pptx import Presentation
    from pptx.util import Cm as PCm
    prs = Presentation()
    sl = prs.slides.add_slide(prs.slide_layouts[5])
    sl.shapes.title.text = "Proje ilerleme durumu"
    sl.shapes.add_picture(io.BytesIO(_png(_yazi_gorseli(GORSEL_YAZISI))), PCm(1), PCm(4), width=PCm(20))
    prs.save(tmp_path / "s.pptx")
    r = T.isle(tmp_path / "s.pptx", tmp_path / "c")
    assert r["durum"] == "tamam", r
    assert not _sizan(r, GORSEL_GIZLI) and _kalan(r, ["ilerleme"])


def test_excel_gorselindeki_yazi_maskelenir(tmp_path):
    from openpyxl.drawing.image import Image as XImg
    (tmp_path / "g.png").write_bytes(_png(_yazi_gorseli(GORSEL_YAZISI)))
    wb = openpyxl.Workbook()
    wb.active.append(["Kalem", "Tutar"])
    wb.active.append(["Kırtasiye", 1500])
    wb.active.add_image(XImg(str(tmp_path / "g.png")), "D2")
    wb.save(tmp_path / "e.xlsx")
    r = T.isle(tmp_path / "e.xlsx", tmp_path / "c")
    assert r["durum"] == "tamam", r
    assert not _sizan(r, GORSEL_GIZLI) and _kalan(r, ["Kırtasiye"])


def test_gomulu_dosya_acilmaz_ve_bildirilir(tmp_path):
    """Belgeye gömülü dosya (Excel tablosu, başka belge) açılmaz; içeriği çıktıya girmez ve eksik diye bildirilir."""
    b = io.BytesIO()
    wb = openpyxl.Workbook()
    wb.active.append(["Adı Soyadı", "Telefon"])
    wb.active.append(["Rojda Berzani", "0532 444 55 66"])
    wb.save(b)
    doc = Document()
    doc.add_paragraph("Liste ekteki tabloda verilmiştir. Bilgilerinize sunulur.")
    doc.save(tmp_path / "g.docx")
    _docx_yamala(tmp_path / "g.docx", ek_parcalar=[("word/embeddings/Microsoft_Excel_Sheet1.xlsx", b.getvalue())])
    r = T.isle(tmp_path / "g.docx", tmp_path / "c")
    assert r["durum"] == "kismi", r
    assert any("gömülü 1 dosya" in e for e in r["eksik"])
    assert not _sizan(r, ["berzani", "4445566"])


# ------------------------------------------------------------------ 3) atlanan yapılar
def _sdt_satir(x):
    trs = re.findall(r"<w:tr[ >].*?</w:tr>", x, flags=re.S)
    return x.replace(trs[2], "<w:sdt><w:sdtPr/><w:sdtContent>" + trs[2] + "</w:sdtContent></w:sdt>")


def _sdt_hucre(x):
    hedef = [t for t in re.findall(r"<w:tc>.*?</w:tc>", x, flags=re.S) if "Zerdeşt" in t][0]
    return x.replace(hedef, "<w:sdt><w:sdtPr/><w:sdtContent>" + hedef + "</w:sdtContent></w:sdt>")


def _sdt_ilk_hucre(x):
    for tr in re.findall(r"<w:tr[ >].*?</w:tr>", x, flags=re.S)[1:]:
        ilk = re.search(r"<w:tc>.*?</w:tc>", tr, flags=re.S).group(0)
        x = x.replace(tr, tr.replace(ilk, "<w:sdt><w:sdtPr/><w:sdtContent>" + ilk + "</w:sdtContent></w:sdt>", 1))
    return x


@pytest.mark.parametrize("ad,yama", [("satır", _sdt_satir), ("hücre", _sdt_hucre), ("ilk hücre", _sdt_ilk_hucre)])
def test_icerik_denetimine_sarili_tablo_okunur(tmp_path, ad, yama):
    """Form şablonlarında satır ya da hücre içerik denetimine (w:sdt) sarılıdır; sarılı bölüm okunur, sütun kaymaz."""
    _tablolu(tmp_path / "t.docx", LISTE)
    _docx_yamala(tmp_path / "t.docx", yama)
    r = T.isle(tmp_path / "t.docx", tmp_path / "c")
    assert r["durum"] == "tamam", r
    assert not _sizan(r, ["berzani", "ronahi", "4445566", "1112233"])
    assert len(_kalan(r, ["Tekniker", "Şoför"])) == 2


GIZLI_CUMLE = "Sorumlu: Zerdeşt Ronahi, Telefon: 0533 111 22 33, "


def test_ozel_xml_sarmalindaki_paragraf_okunur(tmp_path):
    doc = Document()
    doc.add_paragraph("Görev yazısı ektedir.")
    doc.add_paragraph("YERTUTUCU")
    doc.save(tmp_path / "x.docx")
    _docx_yamala(tmp_path / "x.docx", lambda x: re.sub(
        r"<w:p>(?:(?!<w:p>).)*?YERTUTUCU.*?</w:p>",
        '<w:customXml w:uri="urn:ornek" w:element="kisi"><w:p><w:r><w:t>' + GIZLI_CUMLE
        + 'dosya sırası = 7</w:t></w:r></w:p></w:customXml>', x, flags=re.S))
    r = T.isle(tmp_path / "x.docx", tmp_path / "c")
    assert r["durum"] == "tamam", r
    assert not _sizan(r, ["ronahi", "1112233"]) and _kalan(r, ["dosya sırası = 7"])


def test_denklem_icindeki_metin_okunur(tmp_path):
    doc = Document()
    doc.add_paragraph("Hesap yöntemi aşağıda gösterilmiştir. Katsayılar tabloda verilmiştir.")
    doc.add_paragraph("DENKLEMYERI")
    doc.save(tmp_path / "d.docx")
    m_ns = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    _docx_yamala(tmp_path / "d.docx", lambda x: x.replace(
        "<w:r><w:t>DENKLEMYERI</w:t></w:r>",
        f'<m:oMath xmlns:m="{m_ns}"><m:r><m:t>' + GIZLI_CUMLE + 'çarpan = 5</m:t></m:r></m:oMath>'))
    r = T.isle(tmp_path / "d.docx", tmp_path / "c")
    assert r["durum"] == "tamam", r
    assert not _sizan(r, ["ronahi", "1112233"]) and _kalan(r, ["çarpan = 5"])


def test_sema_ve_grafik_metni_okunur(tmp_path):
    """Şema (SmartArt) kutuları ve grafiğin kategori adları gövdede değil ayrı parçadadır; görüntüleri alınmaz, metinleri
    maskelenerek çıktının sonuna yazılır. Grafikte kategori sütunu kişi adı taşıyorsa sütun olarak maskelenir."""
    doc = Document()
    doc.add_paragraph("Teşkilat şeması ve dağılım grafiği aşağıdadır. Ayrıntı ekte sunulmuştur.")
    doc.save(tmp_path / "s.docx")
    sema = (f'<?xml version="1.0" encoding="UTF-8"?><dgm:dataModel '
            f'xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="{A_NS}"><dgm:ptLst>'
            f'<dgm:pt modelId="1"><dgm:t><a:bodyPr/><a:p><a:r><a:t>Proje sorumlusu: Rojda Berzani</a:t></a:r></a:p></dgm:t>'
            f'</dgm:pt><dgm:pt modelId="2"><dgm:t><a:bodyPr/><a:p><a:r><a:t>Saha ekibi</a:t></a:r></a:p></dgm:t></dgm:pt>'
            f'</dgm:ptLst></dgm:dataModel>')
    noktalar = "".join(f'<c:pt idx="{i}"><c:v>{ad}</c:v></c:pt>'
                       for i, ad in enumerate(["Fatma Kaya", "Ahmet Yılmaz", "Zerdeşt Ronahi"]))
    degerler = "".join(f'<c:pt idx="{i}"><c:v>{12 + i}</c:v></c:pt>' for i in range(3))
    grafik = ('<?xml version="1.0" encoding="UTF-8"?><c:chartSpace '
              'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:ser>'
              '<c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>Tamamlanan iş</c:v></c:pt></c:strCache></c:strRef></c:tx>'
              f'<c:cat><c:strRef><c:strCache>{noktalar}</c:strCache></c:strRef></c:cat>'
              f'<c:val><c:numRef><c:numCache>{degerler}</c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea>'
              '</c:chart></c:chartSpace>')
    _docx_yamala(tmp_path / "s.docx", ek_parcalar=[("word/diagrams/data1.xml", sema), ("word/charts/chart1.xml", grafik)])
    r = T.isle(tmp_path / "s.docx", tmp_path / "c")
    assert r["durum"] == "tamam", r
    assert not _sizan(r, ["berzani", "ronahi", "fatma kaya", "ahmet yılmaz"])
    assert len(_kalan(r, ["Saha ekibi", "Tamamlanan iş"])) == 2


def test_excel_metin_kutusu_okunur(tmp_path):
    wb = openpyxl.Workbook()
    wb.active.append(["Kalem", "Tutar"])
    wb.active.append(["Kırtasiye", 1500])
    wb.save(tmp_path / "k.xlsx")
    xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    cizim = (f'<?xml version="1.0" encoding="UTF-8"?><xdr:wsDr xmlns:xdr="{xdr}" xmlns:a="{A_NS}"><xdr:twoCellAnchor><xdr:sp>'
             f'<xdr:txBody><a:bodyPr/><a:p><a:r><a:t>Hazırlayan: Rojda Berzani, cep 0532 444 55 66</a:t></a:r></a:p><a:p><a:r>'
             f'<a:t>Onay bekliyor</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>')
    with zipfile.ZipFile(tmp_path / "k.xlsx", "a", zipfile.ZIP_DEFLATED) as z:
        z.writestr("xl/drawings/drawing1.xml", cizim)
    r = T.isle(tmp_path / "k.xlsx", tmp_path / "c")
    assert r["durum"] == "tamam", r
    assert not _sizan(r, ["berzani", "4445566"]) and len(_kalan(r, ["Kırtasiye", "Onay bekliyor"])) == 2


# ------------------------------------------------------------------ 4) bellekte sayfa görüntüsü
def test_metin_katmanli_sayfanin_goruntusu_bellekte_tutulmaz(tmp_path):
    O.pdf_olustur(tmp_path / "m.pdf", metinler=[(50, 80 + i * 16, f"Madde {i}: Bu satır yeterince uzun bir metin katmanı "
                                                 "taşır.", 10) for i in range(1, 30)])
    v = T.gorsel_oku(tmp_path / "m.pdf")
    assert all(p.get("pix") is None for p in v["sayfalar"])


# ------------------------------------------------------------------ 5) çıkış kapısının ikinci geçişi
KALINTI = [("ad", "Toplantıya Fatma Kaya ve Ahmet Yılmaz katıldı.", "KİŞİ"),
           ("rol bağlamında sözlük dışı ad", "Toplantıya yüklenici adına Zerdeşt Ronahi katıldı.", "KİŞİ"),
           ("adres", "Tebligat adresi: Lale Mahallesi Gül Sokak No: 12 Daire: 3 Odunpazarı", "ADRES"),
           ("sicil", "Sicil No: 48213 olan görevli izinlidir.", "SİCİL"),
           ("doğum", "Doğum Tarihi: 14.03.1991", "DOĞUM")]


@pytest.mark.parametrize("ad,metin,tur", KALINTI)
def test_cikis_kapisi_maskelenmemis_degeri_yakalar(tmp_path, ad, metin, tur):
    """Maskeden geçmeden çıktıya yazılmış bir parça (yeni bir üretici yolu, unutulmuş alan) kapıda durur."""
    y = tmp_path / "k.txt"
    y.write_text(metin, encoding="utf-8")
    sebep = T.cikis_kapisi(y, T.Maskeleyici(adlar=True))
    assert any(f"maskelenmemiş {tur}" in s for s in sebep), sebep
    assert T.cikis_kapisi(y) == []                 # maskeleyici verilmezse yalnız örüntülü numara ve KIRMIZI içerik aranır


@pytest.mark.parametrize("metin", [
    "Toplantıya [KİŞİ#1] ve [KİŞİ#2] katıldı. IBAN: [IBAN#1], cep [GSM silindi].",
    "[SAYFA 2: görüntüdeki yazı güvenilir okunamadı; bu sayfanın metni temiz kopyaya alınmadı]",
    "Sıra | Adı Soyadı | [silinen sütun: Baba Adı] | Görevi\n1 | [KİŞİ#1] | [silindi] | Şoför",
    "İletişim: [e-posta · ornek.gov.tr], [e-posta silindi]\n2 [KİŞİ#3] [satırın kalanı silindi: sütunlar ayrılamadı]",
    "Toplantı 14 Mart günü yapılacaktır. Gündem ektedir.",
])
def test_cikis_kapisi_maske_etiketini_deger_sanmaz(tmp_path, metin):
    y = tmp_path / "k.txt"
    y.write_text(metin, encoding="utf-8")
    assert T.cikis_kapisi(y, T.Maskeleyici(adlar=True)) == []


CUMLELER = [
    "Toplantıya Fatma Kaya, Ahmet Yılmaz ve Başkan Yardımcısı Selim Karaoğlu katıldı.",
    "Sayın Zerdeşt Ronahi, başvurunuz alınmıştır. Adres: Lale Mahallesi Gül Sokak No: 12 Daire: 3 Odunpazarı/Eskişehir",
    "Adı Soyadı: Rojda Berzani\nBaba Adı: Hejar\nDoğum Tarihi: 14.03.1991\nSicil No: 48213\nTelefon: 0532 444 55 66",
    "İletişim: fatma.kaya@gmail.com, selim.karaoglu@ornek.gov.tr; araç plakası 26 ABC 123",
    f"T.C. Kimlik No: {O.tc('567890124')} IBAN: {O.iban('00046', '0009876543210987')}",
    "Sıra Adı Soyadı Baba Adı Sicil No\n1 Rojda Berzani Hejar 48213\n2 Zerdeşt Ronahi Mirza 51907",
    "Şikâyetçi Selim Karaoğlu dilekçesinde yolun bozuk olduğunu belirtmiştir. Hazırlayan: Rojda Berzani",
]


@pytest.mark.parametrize("ayar", [dict(adlar=True), dict(adlar=True, kurum_kalsin=True), dict(adlar=True, kuyruk=True),
                                  dict(adlar=True, kurum_kalsin=True, vkn_kalsin=True, firma_kalsin=True)])
@pytest.mark.parametrize("cumle", CUMLELER)
def test_maskelenmis_metinde_kalinti_yoktur(cumle, ayar):
    """İkinci geçişin değişmezi: maskeleyicinin kendi çıktısı aynı ayarla yeniden tarandığında temizdir (yanlış alarm
    üretmez); açık bırakılan kurum personeli adı ve VKN kalıntı sayılmaz."""
    mk = T.Maskeleyici(**ayar)
    temiz = mk.satirli(cumle)
    assert [t for b in temiz.split("\n") for t in mk.kalinti(b)] == [], temiz
    sayac = dict(mk.sayac)
    mk.kalinti(cumle)                              # denetim, sayaçlara ve numaralara dokunmaz
    assert dict(mk.sayac) == sayac


def test_maskeyi_atlayan_uretici_yolu_kapida_durur(tmp_path, monkeypatch):
    """Uçtan uca: maskeleme adımı bozulursa (burada bilerek devre dışı) belge "tamam" çıkmaz, kapı reddeder."""
    y = tmp_path / "not.txt"
    y.write_text("Toplantıya Fatma Kaya ve Ahmet Yılmaz katıldı.\nTebligat adresi: Lale Mahallesi Gül Sokak No: 12 "
                 "Daire: 3 Odunpazarı\nGündem maddeleri görüşüldü.", encoding="utf-8")
    assert T.isle(y, tmp_path / "c1")["durum"] == "tamam"
    monkeypatch.setattr(T.Maskeleyici, "satirli", lambda self, s, ocr=False: s)
    r = T.isle(y, tmp_path / "c2")
    assert r["durum"] == "red" and any("maskelenmemiş" in s for s in r["sebep"]), r
    assert not list((tmp_path / "c2").glob("*")) or not r["cikti"]


def test_word_ciktisinda_maskelenmemis_paragraf_kapida_durur(tmp_path):
    doc = Document()
    doc.add_paragraph("Toplantıya [KİŞİ#1] katıldı.")
    doc.add_paragraph("Tutanağı Fatma Kaya imzaladı.")
    t = doc.add_table(rows=1, cols=2)
    t.rows[0].cells[0].text, t.rows[0].cells[1].text = "Doğum Tarihi", "14.03.1991"
    doc.save(tmp_path / "c.docx")
    sebep = T.cikis_kapisi(tmp_path / "c.docx", T.Maskeleyici(adlar=True))
    assert any("maskelenmemiş KİŞİ" in s for s in sebep), sebep
    doc = Document()
    doc.add_paragraph("Toplantıya [KİŞİ#1] katıldı. Gündem maddeleri görüşüldü.")
    doc.save(tmp_path / "t.docx")
    assert T.cikis_kapisi(tmp_path / "t.docx", T.Maskeleyici(adlar=True)) == []


def test_csv_ciktisi_hucre_hucre_denetlenir(tmp_path):
    y = tmp_path / "c.csv"
    y.write_text("Sıra;Görevi;Not\n1;Şoför;[KİŞİ#1] izinli\n2;Tekniker;Fatma Kaya izinli\n", encoding="utf-8")
    mk = T.Maskeleyici(adlar=True)
    mk.csv_ayrac = ";"
    assert any("maskelenmemiş KİŞİ" in s for s in T.cikis_kapisi(y, mk))
    y.write_text("Sıra;Görevi;Not\n1;Şoför;[KİŞİ#1] izinli\n", encoding="utf-8")
    assert T.cikis_kapisi(y, mk) == []


# ------------------------------------------------------------------ 6) adaş: kurum personeliyle aynı adı taşıyan dış kişi
DIS_BAGLAM = [
    "Yüklenici firma yetkilisi Selim Karaoğlu şantiyede hazır bulunmuştur. İşin yüzde kırkı tamamlanmıştır.",
    "Köy muhtarı Mehmet Ali Karakaya sulama kanalının onarılmasını talep etmiştir.",
    "Şikâyetçi Selim Karaoğlu dilekçesinde yolun bozuk olduğunu belirtmiştir.",
    "Örnek İnşaat Ltd. Şti. adına Selim Karaoğlu teklif vermiştir.",
    "Selim Karaoğlu isimli vatandaş dilekçe vermiştir.",
    "Arazi sahibi Mehmet Ali Karakaya kamulaştırma bedeline itiraz etmiştir.",
]
IC_BAGLAM = [
    "Toplantıya Başkan Yardımcısı Selim Karaoğlu başkanlık etmiştir. Gündem maddeleri görüşülmüştür.",
    "Harcama yetkilisi Selim Karaoğlu ödeme emrini imzalamıştır.",
    "Gerçekleştirme görevlisi Mehmet Ali Karakaya belgeyi düzenlemiştir.",
    "Koordinatör Zekeriya Cengiz Örnektaş toplantıyı yönetmiştir.",
]
SOYADLAR = ("karaoğlu", "karakaya", "örnektaş")


@pytest.mark.parametrize("metin", DIS_BAGLAM)
def test_adas_dis_rol_baglaminda_maskelenir(metin):
    """Ad kurum personeli listesinde olsa da bağlam dış kişiyi gösteriyorsa (muhtar, şikâyetçi, firma yetkilisi) maskelenir."""
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam" and not [s for s in SOYADLAR if s in r["metin"].lower()], r


@pytest.mark.parametrize("metin", IC_BAGLAM)
def test_kurum_personeli_adi_kalir_ve_adas_notu_dusulur(metin):
    """Kurum içi bağlamda ad açık kalır (YEŞİL belge); aynı adı taşıyan dış kişi olabileceği durdurmayan notla söylenir.
    Not kişinin adını taşımaz."""
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam" and [s for s in SOYADLAR if s in r["metin"].lower()], r
    notlar = [(k, d) for k, d, _ in r["dikkat"] if "kurum personeli" in k]
    assert len(notlar) == 1 and "adaş" in notlar[0][1]
    assert not [s for s in SOYADLAR if s in " ".join(map(str, r["dikkat"])).lower()]
    assert any("adaş" in satir for satir in T.rapor_satirlari(r))


def test_adas_notu_ad_acik_kalmadiysa_dusulmez():
    r = T.metin_maskele("Toplantıya Fatma Kaya katıldı. Gündem maddeleri görüşüldü.")
    assert not [k for k, _, _ in r["dikkat"] if "kurum personeli" in k]


# ------------------------------------------------------------------ 7) sözlük dışı ad için rol bağlamı
@pytest.mark.parametrize("metin,gizli", [
    ("Sorumlu: Zerdeşt Ronahi", "ronahi"), ("Hazırlayan Rojda Berzani", "berzani"),
    ("Proje sorumlusu: Rojda Berzani", "berzani"), ("Aracın şoförü Zerdeşt Ronahi görevlendirilmiştir.", "ronahi"),
    ("Kontrol eden: Zerdeşt Ronahi", "ronahi"), ("Teslim alan Rojda Berzani", "berzani"),
    ("Toplantıya yüklenici adına Zerdeşt Ronahi katıldı.", "ronahi"), ("Başvuran: Zerdeşt Ronahi", "ronahi"),
])
def test_rol_baglaminda_sozluk_disi_ad_maskelenir(metin, gizli):
    assert gizli not in T.Maskeleyici(adlar=True).metin(metin).lower()


@pytest.mark.parametrize("metin", [
    "Sorumlu: Mali Hizmetler Birimi", "Hazırlayan Strateji Geliştirme Birimi", "Sorumlu personel izin formunu doldurur.",
    "Koordinatör Yardımcısı toplantıya katılır.", "Yüklenici Eskişehir Organize Sanayi Bölgesinde faaliyet gösterir.",
    "Görevli Tepebaşı Kayak Merkezinde çalışır.", "Sorumlu: Çifteler Belediyesi",
    "Atışı idare eden görevli emir verinceye kadar atıcı cephane dağıtmaz.",
    "Personel Zati Demirbaş Tabanca Satışı esasları ayrıca belirlenir.",
    "Türk Silahlı Kuvvetleri personeli: Türk Silahlı Kuvvetleri kadrolarında görevli olanlar.",
])
def test_rol_sozcugu_kurum_yer_ve_kural_cumlesinde_ad_uretmez(metin):
    """Geniş rol listesi mevzuat ve yönerge metninde çok geçer; ardından gelen birim, yer ya da sözlük sözcüğü ad değildir."""
    assert T.Maskeleyici(adlar=True).metin(metin) == metin


def test_rol_sonrasi_unvan_ada_katilmaz():
    """"Başkan Yardımcısı Selim Karaoğlu": ad aralığı unvanla başlamaz; kurum personeli tanınır, unvan silinmez."""
    metin = "Toplantıya Başkan Yardımcısı Selim Karaoğlu başkanlık etmiştir."
    assert T.Maskeleyici(adlar=True, kurum_kalsin=True).metin(metin) == metin
    c = T.Maskeleyici(adlar=True).metin(metin)
    assert "Başkan Yardımcısı [KİŞİ#1]" in c and "Karaoğlu" not in c


# ------------------------------------------------------------------ 8) çoğu okunamayan belge
def _taranmis_pdf(yol, sayfalar):
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas
    c = canvas.Canvas(str(yol), pagesize=(595, 842))
    for g in sayfalar:
        c.drawImage(ImageReader(io.BytesIO(_png(g))), 30, 442, width=535, height=370, preserveAspectRatio=True)
        c.showPage()
    c.save()


def test_cogu_okunamayan_belge_kismi_kopya_vermez(tmp_path):
    """Okunamayan sayfa okunandan çoksa kısmi kopya belgenin küçük bir parçasıdır; tamamı sanılmasın diye üretilmez."""
    oku = _yazi_gorseli(["Toplantı tutanağı", "Gündem maddeleri görüşüldü.", "Karar alındı."])
    boz = _yazi_gorseli(["Katılımcı listesi ve iletişim", "bilgileri bu sayfadadır.", "Telefon numaraları ektedir."], bulanik=9)
    _taranmis_pdf(tmp_path / "cogu.pdf", [oku, boz, boz, boz])
    r = T.isle(tmp_path / "cogu.pdf", tmp_path / "c")
    assert r["durum"] == "red" and "belgenin çoğu okunamadı (3 sayfa okunamadı, 1 sayfa okundu)" in r["sebep"][0], r
    _taranmis_pdf(tmp_path / "azi.pdf", [oku, oku, oku, boz])
    r = T.isle(tmp_path / "azi.pdf", tmp_path / "c")
    assert r["durum"] == "kismi" and any("sayfa 4" in e for e in r["eksik"]), r


# ------------------------------------------------------------------ 9) binlik ayraçlı sayı notu
def _binlik_tc() -> tuple:
    for i in range(10 ** 5):
        a = f"{10000000000 + i * 7919:011d}"
        if K.tc_gecerli(a):
            return a, f"{a[:2]}.{a[2:5]}.{a[5:8]}.{a[8:]}"
    raise AssertionError("hane denetimini tutan sayı üretilemedi")


def test_tutar_sayilan_binlik_sayi_notla_bildirilir():
    """Tutar etiketi yanındaki binlik yazımlı 11 hane hane denetimini de tutuyorsa bırakılır ama kullanıcıya söylenir;
    not sayının kendisini taşımaz."""
    sade, binlik = _binlik_tc()
    r = T.metin_maskele(f"Sözleşme bedeli: {binlik} olarak belirlenmiştir. Ödeme üç taksitte yapılacaktır.")
    assert r["durum"] == "tamam" and binlik in r["metin"]
    notlar = [(k, d, b) for k, d, b in r["dikkat"] if "binlik" in k]
    assert len(notlar) == 1 and "elle silin" in notlar[0][1]
    assert sade not in str(notlar) and binlik not in str(notlar)


def test_binlik_notu_hane_denetimini_tutmayan_tutarda_dusulmez():
    r = T.metin_maskele("Sözleşme bedeli: 12.345.678.901 olarak belirlenmiştir. Ödeme üç taksitte yapılacaktır.")
    assert not [k for k, _, _ in r["dikkat"] if "binlik" in k]


# ------------------------------------------------------------------ 10) etiket kuyruğu
def test_maske_etiketi_varsayilan_olarak_son_haneleri_tasimaz():
    tc, iban = O.tc("567890124"), O.iban("00046", "0009876543210987").replace(" ", "")
    c = T.Maskeleyici(adlar=True).metin(f"T.C. Kimlik No: {tc} IBAN: {iban}")
    assert "…" not in c and tc[-2:] not in re.sub(r"#\d+", "", c) and iban[-4:] not in c
    assert "…" in T.Maskeleyici(adlar=True, kuyruk=True).metin(f"IBAN: {iban}")      # kurum içi denetim ayarı


# ------------------------------------------------------------------ 11) ağ engeli
def test_ag_islevlerinin_tamami_kapali():
    """Alan adı çözümleme de ağa çıkar (sorgunun kendisi veri taşıyabilir). Engel alt süreçte sınanır."""
    kod = ("import socket, sys\n"
           f"sys.path.insert(0, {str(PROG)!r})\n"
           "import tarama\n"
           f"for ad in {AG_ISLEVLERI!r}:\n"
           "    try:\n"
           "        getattr(socket, ad)('localhost')\n"
           "        print('ACIK', ad)\n"
           "    except OSError as h:\n"
           "        print('kapali' if 'Kişisel Veri Maskeleme' in str(h) else 'BASKA', ad)\n")
    ortam = dict(os.environ, PYTHONIOENCODING="utf-8")
    s = subprocess.run([sys.executable, "-c", kod], capture_output=True, text=True, encoding="utf-8", env=ortam, timeout=300)
    satirlar = s.stdout.split("\n")
    assert s.returncode == 0, s.stderr[-800:]
    assert [x for x in satirlar if x.startswith("kapali")] == [f"kapali {a}" for a in AG_ISLEVLERI], s.stdout


AG_MODULU = re.compile(r"^[ \t]*(?:import|from)[ \t]+(urllib\.request|urllib3|http\.client|http\.server|requests|httpx"
                       r"|aiohttp|ftplib|smtplib|poplib|imaplib|telnetlib|ssl|xmlrpc|socketserver|websocket|paramiko"
                       r"|asyncio)\b", re.M)


def test_program_kaynagi_ag_modulu_yuklemez():
    """Program dosyaları ağ kitaplığı içe aktarmaz (socket yalnız engel koymak için yüklenir)."""
    for ad in ("tarama.py", "kurallar.py", "belge.py"):
        kaynak = (PROG / ad).read_text(encoding="utf-8")
        assert not AG_MODULU.findall(kaynak), ad


# ------------------------------------------------------------------ 12) belge içi ad yayılımı
YAYILIM = [
    ("ileri", "Sorumlu: Zerdeşt Ronahi\nZerdeşt Ronahi toplantıya katıldı. Gündem maddeleri görüşüldü."),
    ("geri", "Zerdeşt Ronahi toplantıya katıldı. Gündem maddeleri görüşüldü.\nHazırlayan: Zerdeşt Ronahi"),
    ("kesme işaretli ek", "Adı Soyadı: Rojda Berzani\nRojda Berzani'nin başvurusu incelenmiştir."),
    ("kesme işaretsiz ek", "Sayın Zerdeşt Ronahi,\nZerdeşt Ronahinin başvurusu alınmıştır. Ronahiye bilgi verilmiştir."),
    ("tek soyad", "Adı Soyadı: Rojda Berzani\nBerzani ek süre istemiştir. Berzani'nin talebi uygun görülmüştür."),
    ("ters sıra", "Adı Soyadı: Rojda Berzani\nBerzani Rojda başvurusunu yenilemiştir. BERZANİ Rojda adına kayıt açılmıştır."),
    ("ilk ve son ad", "Adı Soyadı: Rojda Hejar Berzani\nRojda Berzani ek süre istemiştir."),
    ("küçük ve büyük harf", "Sorumlu: Zerdeşt Ronahi\nzerdeşt ronahi ve ZERDEŞT RONAHİ yazımları da vardır."),
    ("unvanlı", "Sayın Dr. Zerdeşt Ronahi,\nZerdeşt Ronahi adına düzenlenen belge ektedir."),
    ("iki kişi geriye", "Zerdeşt Ronahi ve Rojda Berzani toplantıya katıldı.\nBerzani söz aldı.\n"
                        "Adı Soyadı: Zerdeşt Ronahi\nAdı Soyadı: Rojda Berzani"),
]
YAYILIM_GIZLI = ("ronahi", "berzani", "zerdeşt", "rojda", "hejar")


@pytest.mark.parametrize("ad,metin", YAYILIM, ids=[a for a, _ in YAYILIM])
def test_baglamla_taninan_ad_belgenin_her_yerinde_maskelenir(ad, metin):
    """Ad bir yerde etiket, rol ya da hitapla tanındıysa aynı belgede bağlamsız geçtiği yerde de maskelenir. Ad sonda
    tanınıyorsa çıkış kapısı önceki yazımı kalıntı sayar ve metin adlar baştan bilinerek yeniden maskelenir."""
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam", r
    assert not [g for g in YAYILIM_GIZLI if g in r["metin"].lower()], r["metin"]


def test_yayilan_ad_ayni_kisi_numarasini_tasir():
    r = T.metin_maskele("Sorumlu: Zerdeşt Ronahi\nHazırlayan: Rojda Berzani\nBerzani ve Ronahi toplantıya katıldı.\n"
                        "Berzani Rojda'nın ve Zerdeşt Ronahinin imzaları tamdır.")
    assert r["durum"] == "tamam", r
    satirlar = r["metin"].splitlines()
    assert satirlar[2].startswith("[KİŞİ#2] ve [KİŞİ#1] ")
    # 0.27.0: kesmeli ad ayrı aralık olarak da tanınır; aynı kişinin iki etiketi yan yana gelebilir, numara aynıdır
    assert satirlar[3].replace("[KİŞİ#2] [KİŞİ#2]", "[KİŞİ#2]").startswith("[KİŞİ#2]'nın ve [KİŞİ#1] imzaları")
    assert "#3" not in r["metin"]


@pytest.mark.parametrize("metin,kalir", [
    ("Adı Soyadı: Zerdeşt Kaya\nKaya düşmesi sonucu yol kapanmıştır.", "Kaya düşmesi"),
    ("Sorumlu: Rojda Demir\nDemir fiyatları artmıştır.", "Demir fiyatları"),
    ("Sorumlu: Zerdeşt Ronahi\nRonahi Caddesi üzerindeki bina incelenmiştir.", "Ronahi Caddesi"),
    ("Sorumlu: Zerdeşt Ronahi\nRonahi Mahallesi muhtarlığı bilgilendirilmiştir.", "Ronahi Mahallesi"),
    ("Sorumlu: Deniz Yıldız\nGece deniz yıldız ışığında parlıyordu.", "deniz yıldız ışığında"),
    ("Sorumlu: Mali Hizmetler Birimi\nMali Hizmetler Birimi raporu hazırlar.", "Mali Hizmetler Birimi raporu"),
])
def test_yayilim_siradan_sozcugu_yer_ve_kurum_adini_silmez(metin, kalir):
    """Tek başına yayılan yalnız sözlükte olmayan soyaddır; "Kaya", "Demir" gibi sözcükler, yer adına bağlı kullanım
    ("… Caddesi") ve küçük harfle yazılmış sıradan sözcük öbeği maskelenmez."""
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam" and kalir in r["metin"], r


@pytest.mark.parametrize("deger,demet", [
    ("Rojda Berzani", ("rojda", "berzani")), ("Dr. Rojda Berzani", ("rojda", "berzani")),
    ("Müdür Yardımcısı", None), ("Eskişehir Valiliği", None), ("Çifteler Belediyesi", None), ("Berzani", None),
    ("", None), ("Mali Hizmetler Birimi", None),
])
def test_yayilim_demeti(deger, demet):
    assert K.yayilim_demeti(deger) == demet


def test_yayilim_tek_soyad_olcusu():
    assert K.yayilim_tek(("rojda", "berzani")) == "berzani"
    assert K.yayilim_tek(("ahmet", "yilmaz")) == "yilmaz"               # ad listesinde de bulunan soyad düz yayılır
    for demet in (("zerdest", "kaya"), ("rojda", "demir"), ("deniz", "yildiz"), ("ali", "can"), ("ali", "kurt"),
                  ("ayse", "kale"), ("zeynep", "sahin"), ("ali", "ramazan"), ("mehmet", "aydin")):
        assert K.yayilim_tek(demet) is None, demet                      # sıradan sözcük, ay ve il adı düz yayılmaz
    # ad yalnız genel kuralla (bağlamsız) tanındıysa soyad tek başına ancak soyad listesindeyse yayılır
    assert K.yayilim_tek(("ahmet", "karakaya"), False) == "karakaya"
    for demet in (("beyaz", "rusya"), ("zafer", "bayramidir"), ("celal", "bayar", "univer"), ("ahmet", "berzani")):
        assert K.yayilim_tek(demet, False) is None, demet


@pytest.mark.parametrize("metin,kalir", [
    ("Beyaz Rusya Cumhuriyeti ile anlaşma imzalanmıştır. Rusya Federasyonu ile görüşme sürmektedir.", "Rusya Federasyonu"),
    ("30 Ağustos günü Zafer Bayramıdır. 29 Ekim günü Cumhuriyet Bayramıdır.", "Cumhuriyet Bayramıdır"),
    ("ÖĞRETMEN ONLARIN İYİLİKLERİ İÇİN DERSLERE DAHA DİKKATLİ OLMALARINI SÖYLEDİ.", "İYİLİKLERİ İÇİN"),
])
def test_genel_kuralin_yanlis_alarmi_belgeye_yayilmaz(metin, kalir):
    """Mevzuat ölçümünde çıkan üç durum: genel kuralın ad sandığı öbek ("Beyaz Rusya", "Zafer Bayramıdır") tek sözcükle
    belgeye yayılmaz; soyad listesinde de bulunan işlev sözcüğü ("için") geniş rol bağlamında öbeği ad yapmaz."""
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam" and kalir in r["metin"], r


def test_genel_kuralla_taninan_adin_listedeki_soyadi_yayilir():
    """Ad bağlamsız tanındıysa ("Ahmet Karakaya toplantıya katıldı") soyad tek başına yalnız soyad listesindeyse
    maskelenir. Listede olmayan soyad ("Ahmet Berzani … Berzani söz aldı") bağlamla doğrulanmadıkça tek başına kalır:
    bilinen sınır, README'de yazılıdır."""
    r = T.metin_maskele("Ahmet Karakaya toplantıya katıldı. Karakaya söz aldı.")
    assert r["durum"] == "tamam" and "karakaya" not in r["metin"].lower(), r
    r = T.metin_maskele("Sayın Ahmet Berzani,\nBerzani söz aldı.")
    assert r["durum"] == "tamam" and "berzani" not in r["metin"].lower(), r


@pytest.mark.parametrize("metin,gizli,kalir", [
    ("Sayın Fatma Kaya,\nKaya'nın itirazı incelenmiştir. Kaya düşmesi riskine karşı önlem alınmıştır.",
     "Kaya'nın", "Kaya düşmesi"),
    ("Adı Soyadı: Ali DEMİR\nDEMİR savunmasını süresinde vermiştir. Demir fiyatları artmıştır.",
     "DEMİR savunmasını", "Demir fiyatları"),
    ("Fatma Yıldız toplantıya katıldı. Yıldız'ın önerisi kabul edildi. Yıldız sayısı beşe çıkarıldı.",
     "Yıldız'ın", "Yıldız sayısı"),
    ("Şikâyetçi: Hasan Can\nCan'a tebliğ edilmiştir. Can güvenliği için önlem alınmıştır.", "Can'a", "Can güvenliği"),
    ("Ahmet ÇELİK toplantıya katıldı. ÇELİK söz aldı. Çelik konstrüksiyon işleri sürmektedir.",
     "ÇELİK söz", "Çelik konstrüksiyon"),
    ("Adı Soyadı: Zeynep Şahin\nŞahin’in dilekçesi ektedir. Şahin kuşu koruma altındadır.", "Şahin’in", "Şahin kuşu"),
    ("Kaya'nın itirazı incelenmiştir.\nSaygılarımla.\nHazırlayan: Fatma Kaya", "Kaya'nın", "itirazı incelenmiştir"),
])
def test_siradan_sozcuk_olan_soyad_ozel_ad_yazimiyla_yayilir(metin, gizli, kalir):
    """En yaygın soyadların çoğu sözlük sözcüğüdür ("Kaya", "Demir", "Yıldız", "Can", "Çelik", "Şahin"); her yerde
    aranırsa "Kaya düşmesi" de silinir. Yalnız özel ad yazımıyla aranır: kesme işaretli ek ve ad büyük harfli soyadla
    yazıldıysa cümle içinde tümü büyük harfli yazım. Ad belgenin sonunda tanınıyorsa ikinci üretim geçişi maskeler."""
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam" and gizli not in r["metin"] and kalir in r["metin"], r


@pytest.mark.parametrize("metin,kalir", [
    ("Adı Soyadı: Ayşe Ekim\n29 Ekim'de tören yapılacaktır.", "29 Ekim'de"),                       # ay adı
    ("Adı Soyadı: Ali Demir\nDEMİR boru ve DEMİR ÇELİK ürünleri alınacaktır.", "DEMİR boru"),      # ad büyük harfle yazılmadı
    ("Adı Soyadı: Ali DEMİR\nDEMİR ÇELİK SANAYİ ürünleri alınacaktır.\nDEMİR BORU ALIMI", "DEMİR ÇELİK SANAYİ"),
    ("Adı Soyadı: Ali DEMİR\nDEMİR BORU ALIMI", "DEMİR BORU ALIMI"),                               # başlık satırı
    ("Beyaz Rusya Cumhuriyeti ile anlaşma imzalanmıştır. Rusya'nın tutumu değişmemiştir.", "Rusya'nın"),
    ("Mehmet Aydın başvurdu. Aydın ilinde toplantı yapıldı. Aydın'da hava sıcaktır.", "Aydın ilinde toplantı yapıldı. Aydın'da"),
    ("Sayın Ali Ordu,\nOrdu'da toplantı yapıldı. Ordu'nun talebi incelendi.", "Ordu'da toplantı yapıldı. Ordu'nun"),
    ("Sayın Rojda Berzani,\nBerzani köyünde toplantı yapıldı.", "Berzani köyünde"),
])
def test_ozel_ad_yazimi_olcusu_yanlis_alarm_uretmez(metin, kalir):
    """Ay ve gün adı, başlık satırı, büyük harfli öbek ("DEMİR ÇELİK"), bağlamsız tanınan yanlış alarmın son sözcüğü,
    il adıyla aynı soyad ("Aydın", "Ordu") ve "… köyünde / ilinde" bağlamındaki soyad tek başına maskelenmez."""
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam" and kalir in r["metin"], r


def test_ozel_ad_yazimi():
    def m(metin, soz):
        return re.search(re.escape(soz), metin)
    assert K.ozel_ad_yazimi("Kaya'nın itirazı", m("Kaya'nın itirazı", "Kaya"), False)
    assert K.ozel_ad_yazimi("Kaya’nın itirazı", m("Kaya’nın itirazı", "Kaya"), False)
    assert not K.ozel_ad_yazimi("Kaya düşmesi", m("Kaya düşmesi", "Kaya"), False)
    assert not K.ozel_ad_yazimi("Kaya", m("Kaya", "Kaya"), False)                       # metnin sonu
    assert not K.ozel_ad_yazimi("Kaya' ", m("Kaya' ", "Kaya"), False)                   # tırnak kapanışı
    assert K.ozel_ad_yazimi("Buna göre KAYA savunmasını vermiştir.", m("Buna göre KAYA savunmasını vermiştir.", "KAYA"), True)
    assert not K.ozel_ad_yazimi("KAYA DÜŞMESİ RİSKİ", m("KAYA DÜŞMESİ RİSKİ", "KAYA"), True)
    assert not K.ozel_ad_yazimi("özet\nKAYA\naçıklama", m("özet\nKAYA\naçıklama", "KAYA"), True)   # satırda tek başına
    assert not K.ozel_ad_yazimi("Buna göre DEMİR ÇELİK ürünleri", m("Buna göre DEMİR ÇELİK ürünleri", "DEMİR"), True)


def test_dis_kisi_olarak_gecen_adas_belgenin_her_yerinde_maskelenir():
    """Kurum personeliyle aynı adı taşıyan kişi belgede bir yerde dış kişi olarak tanındıysa, bağlamsız öteki yazımı
    kurum personeli sayılıp açık bırakılmaz."""
    r = T.metin_maskele("Köy muhtarı Mehmet Ali Karakaya talepte bulunmuştur. Gereği yapılacaktır.\n"
                        "Mehmet Ali Karakaya ayrıca dilekçe vermiştir.")
    assert r["durum"] == "tamam" and "karakaya" not in r["metin"].lower(), r


def test_yayilim_kapisi_kalintiyi_gorur():
    """Maskeleyici bir adı etiketlediyse aynı adın açık yazımı kalıntıdır; ad hiç tanınmadıysa kalıntı sayılmaz.
    Ad listede olmamalıdır (uydurma "Zorvan Kelterik"; 17.11.2026 geniş ad listesiyle eski uydurma ad listeye girdi)."""
    mk = T.Maskeleyici(adlar=True)
    assert mk.kalinti("Zorvan Kelterik toplantıya katıldı.") == []
    assert "kelterik" not in mk.metin("Sorumlu: Zorvan Kelterik").lower()
    assert mk.kalinti("Zorvan Kelterik toplantıya katıldı.") == ["KİŞİ"]
    assert mk.kalinti("Kelterik Caddesi üzerindeki bina incelenmiştir.") == []
    yeni = mk.yayilimli()
    assert "kelterik" not in yeni.metin("Zorvan Kelterik toplantıya katıldı.").lower() and yeni.yayilim is not mk.yayilim


def test_word_sondaki_tabloda_taninan_ad_govdede_de_maskelenir(tmp_path):
    """Ad gövdede bağlamsız, belgenin sonundaki tabloda "Adı Soyadı" sütununda: üretim adlar bilinerek yinelenir."""
    doc = Document()
    doc.add_paragraph("Zerdeşt Ronahi ile Rojda Berzani arazi incelemesine katılmıştır. Berzani tutanağı imzalamıştır.")
    doc.add_paragraph("İnceleme sonucunda sulama kanalının onarılmasına karar verilmiştir.")
    t = doc.add_table(rows=0, cols=3)
    for s in (["Sıra", "Adı Soyadı", "Görevi"], ["1", "Zerdeşt Ronahi", "Tekniker"], ["2", "Rojda Berzani", "Şoför"]):
        for h, v in zip(t.add_row().cells, s):
            h.text = v
    doc.save(tmp_path / "t.docx")
    r = T.isle(tmp_path / "t.docx", tmp_path / "c")
    assert r["durum"] == "tamam", r
    assert not _sizan(r, ["ronahi", "berzani", "zerdeşt", "rojda"])
    assert len(_kalan(r, ["sulama kanalının onarılmasına", "Tekniker", "Şoför"])) == 3


def test_excel_ad_sutunundaki_ad_aciklama_hucresinde_de_maskelenir(tmp_path):
    wb = openpyxl.Workbook()
    for s in (["Sıra", "Açıklama", "Adı Soyadı", "Görevi"],
              ["1", "Berzani ile aynı araçta görevlendirildi", "Zerdeşt Ronahi", "Tekniker"],
              ["2", "Zerdeşt Ronahi yerine görevlendirildi", "Rojda Berzani", "Şoför"]):
        wb.active.append(s)
    wb.save(tmp_path / "e.xlsx")
    r = T.isle(tmp_path / "e.xlsx", tmp_path / "c")
    assert r["durum"] == "tamam", r
    assert not _sizan(r, ["ronahi", "berzani"]) and len(_kalan(r, ["Tekniker", "Şoför", "aynı araçta"])) == 3


def test_metin_dosyasinda_sonda_taninan_ad(tmp_path):
    (tmp_path / "n.txt").write_text("Zerdeşt Ronahi toplantıya katıldı. Gündem maddeleri görüşüldü.\n"
                                    "Ronahi söz aldı.\nHazırlayan: Zerdeşt Ronahi\n", encoding="utf-8")
    r = T.isle(tmp_path / "n.txt", tmp_path / "c")
    assert r["durum"] == "tamam", r
    assert not _sizan(r, ["ronahi", "zerdeşt"]) and _kalan(r, ["Gündem maddeleri"])


# ---------------------------------------------------------------------------------------------------------------------
# 13. Ön ad yayılımı ve yalın ad notu
# ---------------------------------------------------------------------------------------------------------------------
@pytest.mark.parametrize("metin,gizli", [
    ("Adı Soyadı: Rojda Berzani\nRojda toplantıya katıldı. Rojda'nın önerisi kabul edildi.", ["Rojda", "Berzani"]),
    ("Sayın Fatma Kaya,\nFatma konuyu takip edecek. Fatma'nın raporu ektedir.", ["Fatma"]),
    ("Fatma Hanım onay verecek. Fatma dönüş yapacak.", ["Fatma"]),                       # tek sözcüklü ad, hitapla
    ("Ahmet dönüş yapacak.\nAhmet Bey ile görüşüldü.", ["Ahmet"]),                       # ad sonda tanınıyor
    ("Fatma Zehra Yılmaz başvurdu. Zehra dilekçesini geri çekti. Fatma'ya tebliğ edildi.", ["Fatma", "Zehra", "Yılmaz"]),
    ("Adı: Ayşe\nSoyadı: Kaya\nAyşe izne ayrıldı. Kaya'nın dilekçesi ektedir.", ["Ayşe", "Kaya'nın"]),
    ("Sayın Deniz Yılmaz,\nDeniz'in raporu ektedir.", ["Deniz"]),                        # sözlük sözcüğü ad, kesme işaretiyle
])
def test_on_ad_tek_basina_yazildiginda_da_maskelenir(metin, gizli):
    """Tam adı (ya da hitaplı adı) belgede geçen kişinin ön adı tek başına yazıldığında açık kalıyordu."""
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam" and not any(g in r["metin"] for g in gizli), r
    assert not any("tek başına" in d[0] for d in r["dikkat"]), r["dikkat"]


@pytest.mark.parametrize("metin,kalir", [
    ("Sayın Deniz Yılmaz,\nDeniz kıyısında toplantı yapıldı.", "Deniz kıyısında"),
    ("Sayın Fatih Yılmaz,\nFatih Projesi kapsamında tablet dağıtıldı. Fatih ilçesinde toplantı yapıldı. "
     "Fatih Sultan Mehmet Köprüsü kapatıldı.", "Fatih Projesi kapsamında tablet dağıtıldı. Fatih ilçesinde toplantı "
     "yapıldı. Fatih Sultan Mehmet Köprüsü"),
    ("Sayın Ramazan Kaya,\nRamazan ayında mesai saatleri değişir. Ramazan Bayramı tatili üç gündür.",
     "Ramazan ayında mesai saatleri değişir. Ramazan Bayramı"),
    ("Sayın Dicle Yılmaz,\nDicle Nehri taşmıştır. Dicle'nin suyu yükseldi.", "Dicle Nehri taşmıştır. Dicle'nin"),
    ("Sayın Elif Çınar,\nÇınar ilçesinde toplantı yapıldı. Elif Hastanesi ziyaret edildi.",
     "Çınar ilçesinde toplantı yapıldı. Elif Hastanesi"),
    ("Sayın Zafer Yılmaz,\nZafer Bayramı törenle kutlandı. Zafer kazanıldı.", "Zafer Bayramı törenle kutlandı. Zafer kazanıldı"),
])
def test_on_ad_yayilimi_yer_kurum_ve_takvim_sozcugunu_silmez(metin, kalir):
    """Ad listesinde de bulunan sözlük sözcüğü ("Deniz"), ilçe ve proje adı ("Fatih"), ay ve bayram ("Ramazan", "Zafer"),
    nehir ("Dicle"), ardından kurum ya da yer sözcüğü gelen ad ("Elif Hastanesi") tek başına maskelenmez."""
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam" and kalir in r["metin"], r


def test_on_ad_yayilimi_kurum_personelinin_adini_acmaz_kapamaz():
    """Dış kişi "Selim Berzani" geçen belgede kurum personeli "Selim KARAOĞLU" yine açık kalır; tek başına "Selim"
    hangi kişi olduğu bilinemediği için maskelenir."""
    mk = T.Maskeleyici(adlar=True, kurum_kalsin=True)
    cikti = mk.satirli("Sayın Selim Berzani,\nBaşkan Yardımcısı Selim KARAOĞLU toplantıyı açtı. Selim söz aldı.")
    assert "Selim KARAOĞLU toplantıyı açtı" in cikti and "Berzani" not in cikti and "Selim söz" not in cikti, cikti


@pytest.mark.parametrize("metin,gizli,kalir", [
    ("Sayın Fatma Kaya,\nDaha sonra Kaya söz aldı. Kaya düşmesi riski vardır.", "Kaya söz", "Kaya düşmesi"),
    ("Sayın Fatma Kaya,\nToplantıda Kaya söz aldı. Kaya düşmesi riski vardır.", "Kaya söz", "Kaya düşmesi"),
    ("Sayın Deniz Yılmaz,\nRaporu Deniz hazırlayacak. Deniz kıyısında toplantı yapıldı.", "Deniz hazırlayacak",
     "Deniz kıyısında"),
    ("Sayın Umut Demir,\nUmut verici gelişmeler oldu. Raporu Umut sunacak.", "Umut sunacak", "Umut verici"),
    ("Sayın Ali Kurt,\nKurt saldırısı sonucu üç koyun telef oldu. Dosyayı Kurt teslim aldı.", "Kurt teslim",
     "Kurt saldırısı"),
    ("Sayın Barış Çelik,\nDepoya 2 adet Çelik dolap alındı. Tutanağı Çelik imzaladı.", "Çelik imzaladı", "Çelik dolap"),
    ("Adı Soyadı: Zeynep Şahin\nŞahin’in dilekçesi ektedir. Şahin kuşu koruma altındadır.", "Şahin’in", "Şahin kuşu"),
])
def test_siradan_sozcuk_olan_ad_cumle_icinde_buyuk_harfle_maskelenir(metin, gizli, kalir):
    """Cins ad cümle içinde küçük harfle yazılır; cümle içinde (ya da cümlenin ikinci sözcüğü olarak) büyük harfle
    başlayan "Kaya", "Deniz", "Umut", "Kurt" belgede o adı taşıyan kişi varsa kişidir. Cümle başındaki yazım ("Kaya
    düşmesi", "Umut verici") ve ölçü biriminden sonraki kalem adı ("2 adet Çelik dolap") maskelenmez."""
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam" and gizli not in r["metin"] and kalir in r["metin"], r


@pytest.mark.parametrize("metin,kalir", [
    ("Sayın Deniz Yılmaz,\nBu yıl Deniz Kuvvetleri Komutanlığı ziyaret edildi. Kara, Deniz ve Hava unsurları katıldı.",
     "Deniz Kuvvetleri Komutanlığı ziyaret edildi. Kara, Deniz ve Hava"),
    ("Sayın Ayşe Kale,\nKale içinde restorasyon sürüyor. Bu yıl Kale Mahallesi ziyaret edildi. Eski Kale yolu kapandı.",
     "Kale içinde restorasyon sürüyor. Bu yıl Kale Mahallesi ziyaret edildi. Eski Kale yolu"),
    ("Sayın Barış Savaş,\nKütüphaneye Savaş ve Barış kitabı alındı.", "Savaş ve Barış kitabı"),
    ("Sayın Ali Çelik,\nYıllık Çelik Üretimi\nMutfak tezgâhı için çelik levha alındı.", "Yıllık Çelik Üretimi"),
])
def test_cumle_ici_olcusu_ozel_ad_obegini_ve_basligi_silmez(metin, kalir):
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam" and kalir in r["metin"], r


@pytest.mark.parametrize("metin,gizli", [
    ("Sayın Ali Kaya,\nAli raporu hazırladı.", "Ali"),                                   # ad anlamı baskın sözcük
    ("Sayın Emine Öztürk,\nEmine izne ayrıldı. Öztürk döndüğünde görüşülecek.", "Emine"),
    ("Sayın Ahmet Yılmaz,\nYılmaz söz aldı. Daha sonra Ahmet dönüş yaptı.", "Yılmaz"),   # ad listesindeki soyad
])
def test_ad_anlami_baskin_sozcuk_cumle_basinda_da_maskelenir(metin, gizli):
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam" and gizli not in r["metin"], r


@pytest.mark.parametrize("metin", [
    "Sayın Barış Çelik,\nToplantı yarın yapılacaktır.",
    "Sayın Güneş Kaya,\nToplantı yarın yapılacaktır.",
    "Şikâyetçi Barış Çelik ifadesinde olayı anlattı.",
    "Barış Çelik toplantıya katıldı.",
    "Yiğit Demir toplantıya katıldı.",
])
def test_iki_sozcugu_de_sozlukte_olan_ad_taninir(metin):
    """İkisi de sözlük sözcüğü olan ad ("Barış Çelik") ilk sözcük ad listesinde olmadığı için açık kalıyordu."""
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam" and ("[KİŞİ#1]" in r["metin"] or "[MÜŞTEKİ#1]" in r["metin"]), r
    assert not any(a in r["metin"] for a in ("Barış", "Çelik", "Güneş", "Kaya", "Yiğit", "Demir")), r


@pytest.mark.parametrize("metin", [
    "Sayın Vali Yardımcısı,\nToplantı yarın yapılacaktır.",
    "Sayın Genel Müdür,\nToplantı yarın yapılacaktır.",
    "Sayın Kurul Üyeleri,\nToplantı yarın yapılacaktır.",
    "Barış Pınarı Harekâtı bölgesinde çalışma yapıldı. Barış Gücü görev yaptı.",
    "Barış Antlaşması imzalandı. Barış Süreci başladı. Deniz Kartalı tatbikatı yapıldı.",
    "Sayın Adalet Demir,\nToplantıya Adalet ve Kalkınma Partisi temsilcisi katıldı.".split("\n", 1)[1],
    "Yerli üretici Demir Çelik fabrikalarına destek verildi.",
])
def test_hitap_ve_obek_kisi_adi_sayilmaz(metin):
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam" and "KİŞİ" not in r["metin"], r


def test_cumle_ici_ve_siradan_sozcuk_olcusu():
    def m(metin, soz):
        return re.search(re.escape(soz), metin)
    assert K.cumle_ici("Daha sonra Kaya söz aldı.", m("Daha sonra Kaya söz aldı.", "Kaya"))
    assert K.cumle_ici("Toplantıda Kaya söz aldı.", m("Toplantıda Kaya söz aldı.", "Kaya"))
    assert K.cumle_ici("Önce açılış yapıldı. Ardından Kaya söz aldı.", m("Önce açılış yapıldı. Ardından Kaya söz aldı.", "Kaya"))
    assert not K.cumle_ici("Kaya düşmesi riski vardır.", m("Kaya düşmesi riski vardır.", "Kaya"))          # cümle başı
    assert not K.cumle_ici("Riskler: Kaya düşmesi ve sel.", m("Riskler: Kaya düşmesi ve sel.", "Kaya"))     # iki nokta
    assert not K.cumle_ici("bu yıl Deniz Kuvvetleri", m("bu yıl Deniz Kuvvetleri", "Deniz"))                # özel ad öbeği
    assert not K.cumle_ici("2 adet Çelik dolap", m("2 adet Çelik dolap", "Çelik"))                          # ölçü birimi
    assert not K.cumle_ici("Savaş ve Barış kitabı", m("Savaş ve Barış kitabı", "Barış"))                    # başlık düzeni
    assert not K.cumle_ici("Eski Kale yolu kapandı.", m("Eski Kale yolu kapandı.", "Kale"))                 # yer adı
    assert not K.cumle_ici("Yıllık Çelik Üretimi", m("Yıllık Çelik Üretimi", "Çelik"))
    assert not K.cumle_ici("Fatma Kaya söz aldı.", m("Fatma Kaya söz aldı.", "Kaya"))                       # ad öbeği
    assert K.cumle_ici("Raporu Deniz hazırlayacak.", m("Raporu Deniz hazırlayacak.", "Deniz"))             # belge sözcüğü
    assert K.cumle_ici("Tutanağı Çelik imzaladı.", m("Tutanağı Çelik imzaladı.", "Çelik"))
    s = "Toplantıya Adalet ve Kalkınma Partisi temsilcisi katıldı."
    assert not K.cumle_ici(s, m(s, "Adalet"))                                                             # kurum adı
    s = "törene Güneş ve Rüzgâr Enerjisi Derneği katıldı."
    assert not K.cumle_ici(s, m(s, "Güneş"))
    assert K.siradan_sozcuk("kaya") and K.siradan_sozcuk("kurt") and K.siradan_sozcuk("umut") and K.siradan_sozcuk("sahin")
    assert not K.siradan_sozcuk("ali") and not K.siradan_sozcuk("emine") and not K.siradan_sozcuk("berzani")


def test_tam_adi_gecmeyen_on_ad_notla_bildirilir():
    """0.23.0: kesin ön ad ("Ayşe") tek başına da maskelenir; sıradan sözcük olan ad ("Umut") maskelenmez, program bunu
    durdurmayan notla bildirir. Not adın kendisini taşımaz."""
    r = T.metin_maskele("Toplantı notları: Ayşe raporu hazırlayacak, Mehmet ihaleyi takip edecek.")
    assert r["durum"] == "tamam" and "Ayşe" not in r["metin"] and "Mehmet" not in r["metin"], r
    # sıradan sözcük olan ad cümle içinde büyük harfle yazıldıysa nota girer
    r = T.metin_maskele("Toplantı notları: raporu Umut hazırlayacak, sunumu Deniz yapacak.")
    not_ = [d for d in r["dikkat"] if "tek başına" in d[0]]
    assert len(not_) == 1 and "2 ad" in not_[0][0], r["dikkat"]
    assert not any(a in " ".join(not_[0]).lower() for a in ("umut", "deniz")), not_


@pytest.mark.parametrize("metin", [
    "Ramazan Bayramı tatili üç gündür. Ramazan ayında mesai değişir.",
    "Yunus Emre Enstitüsü ile protokol yapıldı. Mustafa Kemal Atatürk anıldı.",
    "Fatih ilçesinde toplantı yapıldı. Elif Hastanesi ziyaret edildi. Dicle Nehri taşmıştır.",
    "Deniz kıyısında toplantı yapıldı. Barış ve huzur ortamı sağlandı. Umut verici gelişmeler oldu.",
    "Güler yüzlü hizmet esastır. Bahar aylarında bakım yapılır. Sevgi ve saygı çerçevesinde davranılır.",
    "Sayın Fatma Kaya,\nFatma konuyu takip edecek.",                                     # ad maskelendi, not gerekmez
    "Sayın Deniz Yılmaz,\nRaporu Deniz hazırlayacak.",
    "Sayın Umut Demir,\nRaporu Umut sunacak. Bu yıl Demir söz aldı.",
])
def test_yalin_ad_notu_yanlis_alarm_uretmez(metin):
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam" and not any("tek başına" in d[0] for d in r["dikkat"]), r


def test_yayilim_ilk_ve_yalin_olcusu():
    assert K.yayilim_ilk(("rojda", "berzani")) == [("rojda", False)]
    assert K.yayilim_ilk(("fatma", "zehra", "yilmaz")) == [("fatma", False), ("zehra", False)]
    assert K.yayilim_ilk(("deniz", "yilmaz")) == [("deniz", True)]                       # yalnız kesme işaretli yazımda
    assert K.yayilim_ilk(("ramazan", "kaya")) == [] and K.yayilim_ilk(("fatih", "yilmaz")) == []
    assert K.yayilim_ilk(("ali", "kaya")) == [("ali", False)]
    # bağlamsız tanınan ad: ilk sözcük yaygın ad, son sözcük ad ya da soyad listesinde olmalı
    assert K.yayilim_ilk(("ahmet", "karakaya"), guvenli=False) == [("ahmet", False)]
    assert K.yayilim_ilk(("celal", "bayar", "univer"), guvenli=False) == []
    assert K.yayilim_ilk(("beyaz", "rusya"), guvenli=False) == []
    assert K.yayilim_yalin("Ahmet Bey") == ("ahmet", False) and K.yayilim_yalin("Deniz Hanım") == ("deniz", True)
    assert K.yayilim_yalin("Ramazan Bey") is None and K.yayilim_yalin("Ahmet Kaya") is None


# --- mevzuat metinlerinde sürüm kıyası: uydurma örneklerin göstermediği yayılım yanlışları
@pytest.mark.parametrize("metin,gizli,kalir", [
    # hâl eki ünlü uyumuna girer: "İskender" adından "İskenderun" çıkmaz
    ("Raporu Sabri İSKENDER hazırladı.\nİSKENDERUN TEKNİK ÜNİVERSİTESİ REKTÖRLÜĞÜ\nİskenderun limanında çalışıldı.\n"
     "İskender'in görüşü alındı. İskendere tebliğ edildi.", ["İSKENDER ", "İskender'", "İskendere"],
     ["İSKENDERUN TEKNİK", "İskenderun limanında"]),
    # kişi etiketinin kişi olmayan değeri o satırda maskelenir, belgeye yayılmaz
    ("Personel\nİş Önlüğü\nKoruyucu malzeme listesi aşağıdadır.\nİş önlüğü yılda bir verilir. İş Önlüğü ve eldiven "
     "dağıtılır.", [], ["İş önlüğü yılda", "İş Önlüğü ve eldiven"]),
    ("BAŞVURU SAHİBİ:\nDurak Ulaşım Filo Hizmetleri Limited Şirketi,\nihalesine ilişkin olarak Durak Ulaşım Filo "
     "Hizmetleri Limited Şirketi’nin başvurusu incelendi.", [], ["olarak Durak Ulaşım Filo Hizmetleri Limited"]),
    # çekimli sözlük sözcüğü "Ad SOYAD" kalıbının adı olamaz
    ("BM/AEK Regülasyonlarından ECE R 10 aranır.\nAraçlar ECE R 10 onayı taşır.", [],
     ["Regülasyonlarından ECE R 10", "Araçlar ECE R 10"]),
    ("Hizmet Kolunda BAYINDIR MEMUR-SEN yetkilidir.\nBAYINDIR MEMUR-SEN temsilcisi katıldı.", [],
     ["Kolunda BAYINDIR", "BAYINDIR MEMUR-SEN temsilcisi"]),
    # satır sonuna bölünmüş özel ad öbeği cümle içi yazım sayılmaz
    ("Sayın Adalet Demir başvurdu.\nKarar otuz gün içinde Adalet\nBakanlığına bildirilir.", ["Adalet Demir"],
     ["içinde Adalet\nBakanlığına"]),
    ("Sendika temsilcisi Özgür Toplu imzaladı.\n4688 sayılı Kanunun Toplu\nSözleşme hükümleri uygulanır.",
     ["Özgür Toplu"], ["Kanunun Toplu\nSözleşme"]),
    # büyük harfle başlayıp küçük harfle süren öbek, sıradan sözcük taşıyan adla eşleşmez
    ("Komisyon üyesi Eylem Plam katıldı.\nEylem plam hazırlık çalışması sürüyor.", ["Eylem Plam"],
     ["Eylem plam hazırlık"]),
])
def test_olcumde_gorulen_yayilim_yanlisi(metin, gizli, kalir):
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam", r
    for g in gizli:
        assert g not in r["metin"], (g, r["metin"])
    for k in kalir:
        assert k in r["metin"], (k, r["metin"])


def test_satir_sonundaki_ad_alt_satir_kucuk_harfle_surerse_maskelenir():
    """Satır sonu boşluk gibi okunur: alt satır küçük harfle sürüyorsa satır sonundaki ad cümle içi yazımdır."""
    r = T.metin_maskele("Sayın Adalet Demir başvurdu.\nToplantıda söz alan Adalet\nitirazını yineledi.")
    assert r["durum"] == "tamam" and "söz alan Adalet" not in r["metin"], r
    r = T.metin_maskele("Sayın Deniz Yılmaz,\nraporu hazırlayan Deniz\n[imza]")                # alt satır maske etiketi
    assert r["durum"] == "tamam", r


def test_ek_uyumu_cekim_ve_demet_olcusu():
    assert K.ad_ekli("berzaninin", "berzani") and K.ad_ekli("yilmazdan", "yilmaz") and K.ad_ekli("ozturke", "ozturk")
    assert K.ad_ekli("kemale", "kemal") and K.ad_ekli("gunesin", "gunes") and K.ad_ekli("korkmazgil", "korkmaz")
    assert not K.ad_ekli("iskenderun", "iskender") and not K.ad_ekli("yilmazden", "yilmaz")
    assert not K.ad_ekli("ozturkin", "ozturk") and not K.ad_ekli("berzaninun", "berzani")
    assert K._cekimli("regulasyonlarindan") and K._cekimli("kolunda") and K._cekimli("araclari")
    assert not K._cekimli("toprak") and not K._cekimli("funda") and not K._cekimli("handan") and not K._cekimli("guler")
    assert K.yayilim_demeti("İş Önlüğü") is None and K.yayilim_demeti("Durak Ulaşım Filo Hizmetleri") is None
    assert K.yayilim_demeti("Güvenlik Görevlisi") is None
    assert K.yayilim_demeti("Rojda Berzani") == ("rojda", "berzani")
    assert K.yayilim_demeti("Ayşe Kalem") == ("ayse", "kalem")                           # tek sıradan sözcük soyad olabilir
    s = "Karar otuz gün içinde Adalet\nBakanlığına bildirilir."
    m = re.search("Adalet", s)
    assert not K.cumle_ici(s, m)
    assert not K.cumle_ici("içinde Adalet", re.search("Adalet", "içinde Adalet"), "Bakanlığına bildirilir.")
    assert not K.cumle_ici("içinde Adalet", re.search("Adalet", "içinde Adalet"), "[KURUM#1] bildirilir.")
    assert K.cumle_ici("söz alan Adalet", re.search("Adalet", "söz alan Adalet"), "itirazını yineledi.")
    assert K.cumle_ici("söz alan Adalet", re.search("Adalet", "söz alan Adalet"))        # alt satır bilinmiyor
    s = "iki yılda bir yapılan Toplu| \nSözleşme her yıl yapılır."                       # OCR'ın satır sonu çizgisi
    assert not K.cumle_ici(s, re.search("Toplu", s))


# ---------------------------------------------------------------------------------------------------------------------
# 14. PDF tablosu: belge ölçümünde görülen yanlışlar (tablo yalnız sütun türüne uyan satırlarla sürer)
# ---------------------------------------------------------------------------------------------------------------------
def _sayfa(satirlar):
    """Metin katmanı sayfasının iç gösterimi: her satır (x0, x1, metin) parçalarından oluşur."""
    return {"katman": "\n".join(" ".join(m for _, _, m in s) for s in satirlar), "parca": satirlar}


def _tablolu_metin(sayfalar):
    yer, mk = T._pdf_tablo_yapisi(sayfalar), T.Maskeleyici(adlar=True)
    metin = "\n".join(T._pdf_sayfa_metni(pi, p, yer, mk) if any(k[0] == pi for k in yer) else mk.satirli(p["katman"])
                      for pi, p in enumerate(sayfalar))
    return metin, mk.sayac, {k: v[0] for k, v in yer.items()}


def _satir(y, xs, hs, punto=7):
    return [(x, y, h, punto) for x, h in zip(xs, hs) if h]


def _yan_yana(parcalar, ara):
    x, p = 50, []
    for m in parcalar:
        p.append((x, x + 5 * len(m), m))
        x += 5 * len(m) + ara
    return p


TELB = ["+90 (532) 444 55 66", "+90 (533) 111 22 33"]
P_BAS = [(64, 96, "SIRA NO"), (124, 170, "AD SOYAD"), (236, 252, "ROL"), (330, 362, "UNVAN"), (392, 430, "TELEFON"),
         (486, 520, "E-POSTA")]


def _p_kisi(no, ad, rol, unvan, tel, eposta):
    return [(80, 84, no), (120, 120 + 5 * len(ad), ad), (230, 230 + 4 * len(rol), rol), (322, 322 + 4 * len(unvan), unvan),
            (375, 445, tel), (455, 531, eposta)]


P_S1 = _p_kisi("1", "Rojda BERZANİ", "Proje Yetkilisi", "İlçe Müdürü", TELB[0], "rojda@ornek.com")
P_S2 = _p_kisi("2", "Zerdeşt RONAHİ", "Giriş Yetkilisi", "Memur", TELB[1], "zerdest@ornek.com")
P_SON = [(60, 300, "Liste iki kişiden oluşmaktadır.")]
P_GIZLI = ("BERZANİ", "RONAHİ", "444 55", "111 22", "@ornek.com")


@pytest.mark.parametrize("parcalar", [
    ["yöneticilerine", "devredebilir.", "Bu", "durumda,", "ihale", "onay", "belgesinin"],     # iki yana yaslı cümle
    ["Adı Soyadı ve İmzaları", ":"],                                                         # etiket satırı
    ["Nihai Yararlanıcı Sayısı", "5 Kişi"],                                                  # etiket ve değeri
    ["sağlıklı", "ve", "kullanıcı", "dostu", "mekânlar"],
    ["Telefon:", "Faks:", "E-posta:"],
])
def test_pdf_cumle_ve_etiket_satiri_tablo_basligi_sayilmaz(parcalar):
    assert not T._baslik_adayi(_yan_yana(parcalar, 12))


@pytest.mark.parametrize("parcalar", [
    ["Sıra", "Adı Soyadı", "Baba Adı", "Telefon"], ["SIRA NO", "AD SOYAD", "UNVAN", "TELEFON", "E-POSTA"],
    ["ad", "soyad", "telefon"],                                  # küçük harfli ama çoğu kişisel veri başlığı
])
def test_pdf_kisi_listesi_basligi_taninir(parcalar):
    assert T._baslik_adayi(_yan_yana(parcalar, 30))


@pytest.mark.parametrize("baslik", ["Katılımcı Sayısı", "Nihai Yararlanıcı Sayısı", "Hak Sahibi Sayısı", "Yararlanıcı Kurum",
                                    "Katılımcı Kurum Sayısı", "Yetkili Kişi Sayısı", "Yararlanıcı Kuruluşu"])
def test_nicelik_ve_kurulus_basligi_ad_sutunu_degildir(baslik):
    assert K.excel_sutun_karari(baslik) is None


def test_kisi_basliklari_nicelik_kuralindan_etkilenmez():
    for b in ("Yararlanıcı", "Katılımcı Adı", "Yetkili Kişi", "Katılımcı (Kişi)", "Kurum Yetkilisi Adı", "Personel"):
        assert (K.excel_sutun_karari(b) or ("",))[0] == "kisi", b
    assert K.excel_sutun_karari("Çocuk Sayısı")[0] == "sil"                # aile bilgisi: nicelik de olsa silinir
    assert not T.sutun_kararlari([["Proje Adı", "İl", "Nihai Yararlanıcı Sayısı"], ["Sulama kanalı", "Muş", "120"],
                                  ["Kütüphane", "Van", "45"]])


def test_pdf_kisi_tablosu_ardindaki_butce_tablosuna_ve_sayfa_altligina_tasmaz(tmp_path):
    """Kişi tablosu son uyan satırda biter: ardından gelen bölüm başlığı, bütçe tablosu ve sayfa altlığı kişi tablosunun
    sütunlarına oturtulup silinmez (ilk hâlde tutarlar "[silindi]", kalem adları [KİŞİ] oluyordu)."""
    xs, bx = [68, 125, 236, 334, 420], [91, 221, 266, 307, 371, 456]
    m = [(50, 60, "İrtibat Listesi", 11)]
    m += _satir(90, [68, 156, 267, 355, 469], ["SIRA NO", "AD SOYAD", "UNVAN", "TELEFON", "E-POSTA"])
    m += _satir(110, xs, ["1", "Rojda BERZANİ", "Şube Müdürü", TELB[0], "rojda.berzani@ornek.com"])
    m += _satir(130, xs, ["2", "Zerdeşt RONAHİ", "Memur", TELB[1], "zerdest@ornek.com"])
    m += [(257, 170, "PROJE BÜTÇESİ", 11)]
    m += _satir(195, [121, 220, 257, 294, 353, 456],
                ["GİDERLER", "BİRİM", "MİKTAR", "BİRİM MALİYET", "TOPLAM MALİYET", "AÇIKLAMA"])
    m += _satir(215, bx, ["1.1 Duvar tadilatı", "Adet", "3", "15.000,00 TL", "45.000,00 TL", "Onarım"])
    m += _satir(235, bx, ["1.2 Elektrik tesisatı", "Adet", "1", "80.000,00 TL", "80.000,00 TL", "Yenileme"])
    m += _satir(255, bx, ["Çelik Dolap", "Adet", "4", "9.000,00 TL", "36.000,00 TL", "Arşiv"])
    m += _satir(800, [51, 292, 477], ["İçerik sistemce üretilmiştir", "3/9", "12.11.2026 - 10:30:45"])
    O.pdf_olustur(tmp_path / "butce.pdf", metinler=m)
    r = T.isle(tmp_path / "butce.pdf", tmp_path / "c")
    assert r["durum"] == "tamam", r
    assert not _sizan(r, ["berzani", "ronahi", "4445566", "1112233", "rojda.berzani@", "zerdest@"])
    kalmali = ["Şube Müdürü", "PROJE BÜTÇESİ", "TOPLAM MALİYET", "Duvar tadilatı", "45.000,00 TL", "80.000,00 TL",
               "Çelik Dolap", "36.000,00 TL", "İçerik sistemce üretilmiştir", "3/9"]
    assert len(_kalan(r, kalmali)) == len(kalmali), _kalan(r, kalmali)
    assert r["sayim"].get("KİŞİ") == 2 and not r["sayim"].get("silinen satır"), r["sayim"]


def test_pdf_cok_satirli_baslik_ve_satirlara_bolunmus_hucreler(tmp_path):
    """Başlık üç satıra, hücreler alt alta satırlara yayılmış (dar sütunlu başvuru çıktısı): başlık birleştirilir,
    bölünmüş telefonun ve e-postanın her parçası kendi sütununda silinir."""
    m = _satir(90, [64, 138, 262, 341], ["SIRA NO", "AD SOYAD", "ROL", "UNVA"])
    m += _satir(100, [348], ["N"]) + _satir(110, [387, 481], ["TELEFON", "E-POSTA"])
    m += _satir(130, [77, 113, 212], ["1", "ROJDA BERZANİ", "Proje Giriş Yetkilisi (Uygulayıcı"])
    m += _satir(142, [212, 339, 374], ["Kuruluş)", "Memur", "+90 (532) 444 55"])
    m += _satir(154, [374, 445], ["66", "rojda.berzani@ornek.com"])
    m += _satir(174, [76], ["2"]) + _satir(186, [113], ["ZERDEŞT"]) + _satir(198, [112], ["RONAHİ"])
    m += _satir(210, [212], ["Proje Onay Yetkilisi (Uygulayıcı"])
    m += _satir(222, [212, 339, 374], ["Kuruluş)", "Şef", "+90 (533) 111 22"])
    m += _satir(234, [374], ["33"]) + _satir(246, [445], ["zerdest.ronahi@ornek."]) + _satir(258, [445], ["com"])
    m += [(257, 300, "PROJE BÜTÇESİ", 11)]
    O.pdf_olustur(tmp_path / "bolunmus.pdf", metinler=m)
    r = T.isle(tmp_path / "bolunmus.pdf", tmp_path / "c")
    assert r["durum"] == "tamam", r
    assert not _sizan(r, ["berzani", "ronahi", "rojda", "zerdeşt", "444 55", "111 22", "ornek.com", "zerdest.ronahi"])
    kalmali = ["Proje Giriş Yetkilisi", "Proje Onay Yetkilisi", "Memur", "Şef", "PROJE BÜTÇESİ", "TELEFON"]
    assert len(_kalan(r, kalmali)) == len(kalmali), _kalan(r, kalmali)
    assert not r["sayim"].get("silinen satır"), r["sayim"]


def test_pdf_filigran_kisi_satirinin_ustune_binerse_satir_yine_sutunlara_oturur():
    """Filigran metin sırasında satırın son parçasıdır ve hücrelerin üstüne biner; ayrılmazsa satır sütunlara oturmaz
    (ilk hâlde bu satır "silindi" notuna dönüyordu). Filigran yazısı düz metin olarak çıktıda kalır."""
    filigranli = P_S1 + [(95, 459, "TASLAK BAŞVURUDUR")]
    metin, sayac, yer = _tablolu_metin([_sayfa([P_BAS, filigranli, P_S2, P_SON])])
    assert [yer.get((0, i)) for i in range(4)] == ["satir", "satir", "satir", None]
    assert not [g for g in P_GIZLI if g in metin], metin
    assert all(k in metin for k in ("TASLAK BAŞVURUDUR", "Proje Yetkilisi", "İlçe Müdürü", P_SON[0][2]))
    assert sayac["KİŞİ"] == 2 and sayac["silinen hücre"] == 4 and not sayac["silinen satır"]
    kalan, ust = T._ust_yazi_ayir(filigranli, [[a, b] for a, b, _ in P_BAS])
    assert ust == "TASLAK BAŞVURUDUR" and [m for _, _, m in kalan] == [m for _, _, m in P_S1]
    assert T._ust_yazi_ayir(P_S1)[1] == ""                                 # binen parça yoksa satıra dokunulmaz


def test_pdf_tek_parcaya_yapismis_satir_tablonun_icindeyse_silinir():
    """Sütun arası dar olduğunda satırın tamamı tek parça okunur ve sütunlara oturmaz. İki kişisel veri sütununa uzanan
    böyle bir satır tablonun içindeyse silinir (düz metne bırakılırsa baba adı sızar); tablonun ardındaysa düz metindir."""
    bas = [(50, 70, "Sıra"), (90, 140, "Adı Soyadı"), (230, 270, "Baba Adı"), (320, 350, "Görevi")]
    r1 = [(50, 55, "1"), (90, 150, "Rojda Berzani"), (230, 255, "Hejar"), (320, 345, "Şoför")]
    r3 = [(50, 55, "3"), (90, 140, "Fatma Kaya"), (230, 265, "Bedirhan"), (320, 345, "Memur")]
    son = [(50, 400, "Yukarıdaki liste eğitime katılan personeli göstermektedir.")]
    metin, sayac, yer = _tablolu_metin([_sayfa([bas, r1, [(50, 350, "2 Zerdeşt Ronahi Mirza Tekniker")], r3, son])])
    assert yer[(0, 2)] == "sil" and sayac["silinen satır"] == 1
    assert not [g for g in ("Berzani", "Ronahi", "Hejar", "Mirza", "Bedirhan") if g in metin], metin
    assert son[0][2] in metin and "Şoför" in metin and "Memur" in metin
    metin, sayac, yer = _tablolu_metin([_sayfa([bas, r1, r3, son])])
    assert (0, 3) not in yer and son[0][2] in metin and not sayac["silinen satır"]      # tablo son uyan satırda biter


def test_pdf_tablo_sayfa_degisiminde_surer():
    """İki sayfaya yayılan liste: üst bilgi ve yinelenen başlık tabloyu bölmez; ikinci sayfanın satırı da hücre hücre
    maskelenir. Araya giren çok parçalı sayfa altlığı silinmez, düz metin olarak kalır (0.15.0; önceden siliniyordu)."""
    alt = [(51, 150, "İçerik sistemce üretilmiştir"), (292, 305, "3/9"), (477, 540, "12.11.2026 - 10:30:45")]
    ust = [(200, 400, "ÖRNEK KURUM BAŞKANLIĞI")]
    for ikinci in ([ust, P_BAS, P_S2, P_SON], [ust, P_S2, P_SON]):
        metin, sayac, yer = _tablolu_metin([_sayfa([P_BAS, P_S1, alt]), _sayfa(ikinci)])
        assert yer[(1, len(ikinci) - 2)] == "satir" and (1, len(ikinci) - 1) not in yer, yer
        assert not [g for g in P_GIZLI if g in metin], metin
        assert sayac["KİŞİ"] == 2 and sayac["silinen hücre"] == 4
        assert "ÖRNEK KURUM BAŞKANLIĞI" in metin and P_SON[0][2] in metin
        assert yer.get((0, 2)) is None and "İçerik sistemce üretilmiştir" in metin and "3/9" in metin
        assert sayac["silinen satır"] == 0


# ---------------------------------------------------------------- 15) 0.15.0: cümle başı ad, sayfa altlığı ölçüsü
@pytest.mark.parametrize("metin, acik, kapali", [
    ("Toplantıya Sayın Fatma Kaya katıldı. Kaya söz aldı. Kaya düşmesi riski vardır.", ["Kaya düşmesi"], ["Kaya söz"]),
    ("Sayın Deniz Arslan katıldı.\nDeniz toplantıda görüşlerini belirtti. Deniz kıyısında yürüyüş yapıldı.",
     ["Deniz kıyısında"], ["Deniz toplantıda"]),
    ("Sayın Barış Demir katıldı. Barış görüşmeleri sürüyor. Demir fiyatları yükseldi.",
     ["Barış görüşmeleri", "Demir fiyatları"], []),
    ("Sayın Deniz Arslan katıldı. Deniz Kuvvetleri temsilcisi de katıldı.", ["Deniz Kuvvetleri"], []),
])
def test_cumle_basi_gundelik_ad(metin, acik, kapali):
    """Belgede tam adı geçen kişinin gündelik sözcük olan adı ya da soyadı, cümlenin ilk sözcüğü olarak kişi yüklemiyle
    ("söz aldı", "belirtti") geçtiğinde de maskelenir; kişi yüklemi yoksa cins ad sayılır."""
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam"
    for a in acik:
        assert a in r["metin"], (a, r["metin"])
    for k in kapali:
        assert k not in r["metin"], (k, r["metin"])


def test_cumle_basi_tam_adsiz_ad_acik():
    """Tam adı belgede hiç geçmeyen gündelik sözcük ad cümle başında açık kalır (yalın ad politikası)."""
    r = T.metin_maskele("Kaya söz aldı. Deniz görüşünü belirtti.")
    assert "Kaya söz aldı" in r["metin"] and "Deniz görüşünü" in r["metin"]


@pytest.mark.parametrize("parcalar, altlik", [
    (["İçerik sistemce üretilmiştir", "3/9", "12.11.2026 - 10:30:45"], True),
    (["Sayfa 2", "Örnek Kurum"], True),
    (["Bu belge 5070 sayılı Kanun uyarınca e-imza ile imzalanmıştır", "Doğrulama kodu: AB12"], True),
    (["Rojda Berzani", "Şoför", "Kat 3/9 daire"], False),
    (["Zerdeşt Ronahi", "Tekniker"], False),
])
def test_sayfa_altligi_olcusu(parcalar, altlik):
    assert T._sayfa_altligi(parcalar) is altlik


def test_pdf_sayfa_arasi_kisi_satiri_yine_silinir():
    """Sayfa sonunda sütunlara oturmayan çok parçalı KİŞİ satırı (altlık değil) silinmeye devam eder."""
    kacak = [(51, 120, "Rojda Berzani"), (300, 330, "Şoför"), (480, 540, "Ek görev")]
    metin, sayac, yer = _tablolu_metin([_sayfa([P_BAS, P_S1, kacak]), _sayfa([P_BAS, P_S2, P_SON])])
    assert yer.get((0, 2)) == "sil", yer
    assert "Rojda Berzani" not in metin


# ---------------------------------------------------------------- 16) 0.16.0: açık sınama seti (özel sektör belgeleri)
@pytest.mark.parametrize("metin, acik, kapali", [
    ("dün ayten bozkurtlu ile görüştüm, sevkiyat planı hazır.", ["sevkiyat planı"], ["bozkurtlu"]),
    ("bugün selim usulü ile hesap yapıldı.", ["selim usulü ile"], []),
    ("ayten teyze geldi.", ["teyze geldi"], ["ayten"]),     # 0.27.0: hitap sözcüğünden önceki küçük harfli ad
    ("mehmet akif ile ilgili sunum hazır.", ["mehmet akif"], []),
])
def test_kucuk_harfli_ad_kisi_baglaminda(metin, acik, kapali):
    """Küçük harfle yazılmış ad ve soyad, ardından "ile", "bey", "hanım" ya da kişi yüklemi gelirse maskelenir;
    sözlük sözcüğü taşıyan öbek ("usulü") ve kişi bağlamı olmayan yazım açık kalır. 0.27.0'dan beri "teyze" gibi
    hitap sözcüğü önündeki adı gösterir."""
    r = T.metin_maskele(metin)
    for a in acik:
        assert a in r["metin"], (a, r["metin"])
    for k in kapali:
        assert k not in r["metin"], (k, r["metin"])


@pytest.mark.parametrize("baslik, silinir", [
    ("Sicil", True), ("Sicil No", True), ("Personel No", True), ("Çalışan Numarası", True),
    ("Ticaret Sicil No", False), ("Sicil Dosyası", False), ("Personel Sayısı", False),
])
def test_yalin_sicil_basligi_sutunu_siler(baslik, silinir):
    """Yalın "Sicil" ve "Personel No" başlığı kişi tanımlayıcısıdır, sütun silinir; firma sicili ve sayı sütunu değil."""
    karar = K._sutun_karari(baslik)
    assert (karar is not None and karar[0] == "sil") is silinir, (baslik, karar)


@pytest.mark.parametrize("metin, acik", [
    ("Veri sorumlusu: Kuzey Ambalaj A.Ş., Organize Sanayi Bölgesi 3. Cadde No: 12 Kayseri", "3. Cadde No: 12"),
    ("Merkez: Teknopark İstanbul, Sanayi Mahallesi Teknopark Bulvarı No: 1/4A", "Teknopark Bulvarı No: 1/4A"),
])
def test_isletme_bolgesi_adresi_acik_kalir(metin, acik):
    """Organize sanayi, teknopark, sanayi sitesi adresi işletmenindir; etiketsiz adres örüntüsü bunu silmez."""
    r = T.metin_maskele(metin)
    assert acik in r["metin"], r["metin"]


def test_etiketli_adres_isletme_bolgesinde_de_maskelenir():
    """"Adres:" etiketli değer işletme bölgesinde olsa da maskelenir (kişinin iş adresi olabilir)."""
    r = T.metin_maskele("Adres: Organize Sanayi Bölgesi Lavanta Sokak No: 5 Merkez/Rize")
    assert "Lavanta Sokak No: 5" not in r["metin"], r["metin"]


# ---------------------------------------------------------------- 17) 0.16.1: internetten toplanan kamuya açık belgeler
_AYDINLATMA = ("KİŞİSEL VERİLERİN KORUNMASI AYDINLATMA METNİ\nVeri sorumlusu Örnek A.Ş. olarak 6698 sayılı Kanun uyarınca "
               "ilgili kişi verilerini işleme amaçları ve hukuki sebepleri açıklanır. Sağlık verileri, kan grubu ve ceza "
               "mahkumiyeti bilgileri işlenebilir. Yurt dışına aktarım yapılmaz.")


def test_aydinlatma_metni_kirmizi_sayilmaz():
    """Aydınlatma metni özel nitelikli veri kategorilerini yalnız sayar; kişisel veri taşımıyorsa KIRMIZI değildir."""
    assert K.bilgilendirme_metni_mi(_AYDINLATMA)
    assert K.siniflandir(_AYDINLATMA)["sinif"] != "KIRMIZI"


@pytest.mark.parametrize("ek", ["\nAdı Soyadı: Ahmet Yılmaz\nİmza", "\nKan grubu: A Rh+ Tel: 0532 111 22 33"])
def test_doldurulmus_aydinlatma_formu_kirmizi_kalir(ek):
    """Ad ya da kişisel veri taşıyan aydınlatma metni (imzalı açık rıza, doldurulmuş form) istisna dışıdır."""
    assert not K.bilgilendirme_metni_mi(_AYDINLATMA + ek)
    assert K.siniflandir(_AYDINLATMA + ek)["sinif"] == "KIRMIZI"


@pytest.mark.parametrize("metin, acik, kapali", [
    ("Ortağın Adı Soyadı\nNominal\nAhmet Yılmaz\n%\n", "Nominal", "Yılmaz"),
    ("Adı Soyadı: Nominal", "Nominal", None),
    ("Adı Soyadı\nKaya\n", None, "Kaya"),
    ("Adı Soyadı: Ahmet\nYILMAZ\n", None, "YILMAZ"),
])
def test_ad_etiketinde_tek_siradan_sozcuk(metin, acik, kapali):
    """Ad etiketinin değeri tek sözlük sözcüğüyse ve ad/soyad listesinde yoksa kişi adı değildir; soyadı olan sözcük maskelenir."""
    r = T.metin_maskele(metin)["metin"]
    if acik:
        assert acik in r, r
    if kapali:
        assert kapali not in r, r


# ---------------------------------------------------------------- 17) 0.17.1: tüzel kişi unvanı (17.11.2026)
@pytest.mark.parametrize("metin, acik, kapali", [
    ("Bu işi Zerdeşt Ronahi Madencilik San. ve Tic. A.Ş. yürütmektedir.", "Zerdeşt Ronahi", None),
    ("Teklifi Ayşe Korkmaz İnşaat Ltd. Şti. vermiştir.", "Ayşe Korkmaz", None),
    ("Teklifi Ayşe Korkmaz İnşaat Limited Şirketi vermiştir.", "Ayşe Korkmaz", None),
    ("Ayşe Korkmaz Kooperatifi üyeleri toplandı.", "Ayşe Korkmaz", None),
    ("Teklifi AYŞE KORKMAZ İNŞAAT TAAHHÜT A.Ş. vermiştir.", "AYŞE KORKMAZ", None),
    ("Yüklenici firma\nAYŞE KORKMAZ.YAT.SAN VE TİC. A.Ş.\n", "AYŞE KORKMAZ", None),
    ("Toplantıya Ayşe Korkmaz. ABC A.Ş. de katıldı.", None, "Korkmaz"),
    ("Teklifi Ayşe Korkmaz İnşaat vermiştir.", None, "Korkmaz"),
    ("Teklifi Ahmet Yılmaz ve Ortakları Kollektif Şirketi vermiştir.", None, "Yılmaz"),
    ("Yetkili: Ahmet Yılmaz Enerji A.Ş. adına imzalamıştır.", None, "Yılmaz"),
    ("Toplantıya Mehmet Demir katıldı. Ayrıca Mehmet Demir Gıda A.Ş. temsilcisi de vardı.", None, "Demir"),
    ("Toplantıya Mehmet Demir katıldı. Ayrıca ABC Gıda A.Ş. de vardı.", "ABC Gıda A.Ş.", "Demir"),
    ("Toplantıya Mehmet Demir katıldı ve ABC A.Ş. adına konuştu.", None, "Demir"),
    ("Toplantıya Mehmet Demir, ABC A.Ş. adına katıldı.", None, "Demir"),
    ("Ahmet Yılmaz\nABC Enerji A.Ş.", "ABC Enerji", "Yılmaz"),
])
def test_tuzel_kisi_unvanindaki_ad(metin, acik, kapali):
    """Anonim, limited şirket ve kooperatif unvanının başındaki ad tüzel kişinin adıdır, açık kalır (6698 m.3/1-d gerçek
    kişiyi korur). Şahıs firması, kollektif şirket, etiketli ad, belgenin başka yerinde kişi olarak geçen ad, küçük harfli
    fiil ya da cümle sonuyla unvandan ayrılan ad maskelenir."""
    r = T.metin_maskele(metin)["metin"]
    if acik:
        assert acik in r, r
    if kapali:
        assert kapali not in r, r


# ---------------------------------------------------------------- 18) 0.18.0: Word gizli biçimli metin (22.11.2026)
def _gizli_runlu(yol, gorunur_on, gizli, gorunur_son, oz="vanish"):
    """Paragrafa üç run yazar; ortadaki gizli biçimlidir (w:vanish / w:specVanish / w:webHidden)."""
    doc = Document()
    doc.add_paragraph("Başvuru dilekçesi ektedir. Gereğini arz ederim.")
    doc.add_paragraph("YER_TUTUCU")
    doc.save(yol)
    run = lambda t, g="": (f'<w:r>{g}<w:t xml:space="preserve">{t}</w:t></w:r>')
    gizli_r = run(gizli, f'<w:rPr><w:{oz}/></w:rPr>')
    _docx_yamala(yol, lambda x: re.sub(r"<w:r>(?:(?!<w:r>).)*?YER_TUTUCU.*?</w:r>",
                                       lambda _: run(gorunur_on) + gizli_r + run(gorunur_son), x, flags=re.S))


@pytest.mark.parametrize("oz", ["vanish", "specVanish", "webHidden"])
def test_word_gizli_harf_numarayi_bolmez(tmp_path, oz):
    """Görünür "Kimlik No: 626018" + gizli "Q" + görünür "15964": Word'de 11 haneli numara görünür; gizli harf
    temiz kopyaya alınmaz, numara bütün okunur ve maskelenir."""
    tc = "62601815964"                 # uydurma, sağlama hanesi geçer
    _gizli_runlu(tmp_path / "a.docx", f"Kimlik No: {tc[:6]}", "Q", tc[6:], oz)
    r = T.isle(tmp_path / "a.docx", tmp_path / "c")
    assert r["durum"] in ("tamam", "kismi"), r
    assert not _sizan(r, [tc, tc[:6], tc[6:]]), _cikti_metni(r)
    assert _kalan(r, ["Başvuru dilekçesi"])
    assert any("gizli biçimli" in u for u in r["uyari"]), r["uyari"]


def test_word_gizli_metin_ciktiya_girmez(tmp_path):
    _gizli_runlu(tmp_path / "b.docx", "Toplantı yapılmıştır. ", "Rojda Berzani 0532 444 55 66", " Sonuç olumludur.")
    r = T.isle(tmp_path / "b.docx", tmp_path / "c")
    assert not _sizan(r, ["Berzani", "4445566"]), _cikti_metni(r)
    assert _kalan(r, ["Toplantı yapılmıştır", "Sonuç olumludur"])


def test_word_gizli_ozelligi_kapali_ise_metin_gorunur(tmp_path):
    """w:vanish w:val="0" görünür metindir: çıktıya girer, bildirim yazılmaz."""
    doc = Document()
    doc.add_paragraph("YER_TUTUCU")
    doc.save(tmp_path / "c.docx")
    _docx_yamala(tmp_path / "c.docx", lambda x: x.replace(
        "<w:t>YER_TUTUCU</w:t>", '<w:rPr><w:vanish w:val="0"/></w:rPr><w:t>Rapor kurula sunulmuştur.</w:t>'))
    r = T.isle(tmp_path / "c.docx", tmp_path / "c")
    assert _kalan(r, ["Rapor kurula sunulmuştur"]), _cikti_metni(r)
    assert not any("gizli biçimli" in u for u in r["uyari"])


def _pdf_ciz(yol, ciz):
    """Tek sayfalık PDF; ciz(c, yaz) sayfaya özel yazıyı çizer. Üstte görünür bir paragraf vardır."""
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfgen import canvas
    if "Arial" not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont("Arial", O.FONT))
    c = canvas.Canvas(str(yol))
    c.setFont("Arial", 11)
    c.drawString(72, 760, "Toplantı tutanağıdır. Görüşülen konular aşağıdadır ve karara bağlanmıştır.")
    ciz(c, ImageReader)
    c.save()


def _bolunmus(c, _):
    t = c.beginText(72, 700)
    t.setFont("Arial", 11)
    t.textOut("Kimlik No: 626018")
    t.setTextRenderMode(3)
    t.textOut("Q")
    t.setTextRenderMode(0)
    t.textOut("15964")
    c.drawText(t)


def _beyaz(c, _):
    c.setFillColorRGB(1, 1, 1)
    c.drawString(72, 700, "Rojda Berzani 0532 444 55 66")
    c.setFillColorRGB(0, 0, 0)
    c.drawString(72, 680, "Sonuç olumludur.")


def _kutulu(c, _):
    c.drawString(72, 700, "Rojda Berzani 0532 444 55 66")
    c.rect(68, 694, 260, 16, fill=1)
    c.drawString(72, 680, "Sonuç olumludur.")


@pytest.mark.parametrize("ciz, gizli", [(_bolunmus, ["62601815964", "626018", "15964"]),
                                        (_beyaz, ["Berzani", "4445566"]), (_kutulu, ["Berzani", "4445566"])])
def test_pdf_gorunmeyen_yazi_ciktiya_girmez(tmp_path, ciz, gizli):
    """Görünmez kipli harf numarayı böler; beyaz zemine beyaz yazı ve kara kutuyla örtülen yazı metin katmanında durur.
    Görünmeyen harf temiz kopyaya alınmaz ve bildirilir; görünür metin korunur (22.11.2026 bağımsız denetim)."""
    _pdf_ciz(tmp_path / "a.pdf", ciz)
    r = T.isle(tmp_path / "a.pdf", tmp_path / "c")
    assert r["durum"] == "tamam", r
    assert not _sizan(r, gizli), _cikti_metni(r)
    assert _kalan(r, ["Toplantı tutanağıdır"])
    assert any("görünmeyen" in u for u in r["uyari"]), r["uyari"]


def test_pdf_gorunur_metin_ayiklanmaz(tmp_path):
    """Nokta, tire, dikey çizgi gibi kutusu mürekkeple dolan harf de görünür sayılır."""
    _pdf_ciz(tmp_path / "b.pdf", lambda c, _: c.drawString(72, 700, "Sonuç olumludur. Nokta, tire - ve çizgi | ile i l."))
    r = T.isle(tmp_path / "b.pdf", tmp_path / "c")
    assert _kalan(r, ["Sonuç olumludur. Nokta, tire - ve çizgi | ile i l."]), _cikti_metni(r)
    assert not any("görünmeyen" in u for u in r["uyari"])


def test_pdf_taranmis_sayfanin_ocr_katmani_korunur(tmp_path):
    """Taranmış sayfanın görünmez OCR katmanı resmin üstündedir: kutusu tek renk değildir, katman korunur."""
    def ciz(c, ImageReader):
        c.drawImage(ImageReader(_fotograf()), 60, 560, 480, 180)
        t = c.beginText(72, 700)
        t.setFont("Arial", 11)
        t.setTextRenderMode(3)
        t.textOut("Saha ziyareti yapılmış ve çalışmaların sürdüğü görülmüştür.")
        c.drawText(t)
    _pdf_ciz(tmp_path / "t.pdf", ciz)
    r = T.isle(tmp_path / "t.pdf", tmp_path / "c")
    assert _kalan(r, ["Saha ziyareti yapılmış"]), _cikti_metni(r)
    assert not any("görünmeyen" in u for u in r["uyari"])


def test_pdf_gomulu_ek_bildirilir(tmp_path):
    O.pdf_olustur(tmp_path / "e.pdf", metinler=[(50, 60, "Başvuru dilekçesi ve ekleri incelenmiştir.", 11)],
                  ekler=[("liste.txt", b"Rojda Berzani 0532 444 55 66")])
    r = T.isle(tmp_path / "e.pdf", tmp_path / "c")
    assert not _sizan(r, ["Berzani", "4445566"])
    assert any("gömülü 1 ek" in u for u in r["uyari"]), r["uyari"]


@pytest.mark.parametrize("baslik", ["İletişim Değeri", "Telefon Sayısı", "Adet", "Miktar"])
def test_excel_genel_baslik_telefonu_korumaz(tmp_path, baslik):
    """"Değer", "sayı", "adet", "miktar" tutar bildirmez: altındaki 10 haneli 5xx sayı cep telefonudur, maskelenir."""
    y = tmp_path / "a.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append(["Kişi", baslik])
    for i, t in enumerate(TEL10, 1):
        wb.active.append([f"kayıt {i}", int(t)])
    wb.save(y)
    r = T.isle(y, tmp_path / "c")
    assert not _sizan(r, TEL10), _cikti_metni(r)


def test_excel_tutar_basligi_altinda_numara_listesi(tmp_path):
    """"Tutar" başlığı altında yalnız 5xx xxx xx xx biçimli sayılar varsa sütun numara listesidir; gerçek tutar sütunu
    (başka büyüklükte sayı da taşıyan) korunur."""
    y = tmp_path / "b.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append(["Kayıt", "Tutar", "Ödenek Tutarı"])
    for i, t in enumerate(TEL10):
        wb.active.append([f"kayıt {i}", int(t), [5321234567, 1250000, 980000][i]])
    wb.save(y)
    r = T.isle(y, tmp_path / "c")
    assert not _sizan(r, TEL10), _cikti_metni(r)
    assert _kalan(r, ["5321234567", "1250000"]), _cikti_metni(r)


@pytest.mark.parametrize("metin", [
    "Personelimiz diyabet hastasıdır, bu nedenle mesai düzenlenmiştir.", "Kendisi geçen ay ameliyat olmuştur.",
    "Çalışan 3 gündür raporludur.", "Personel hamiledir, gece nöbetine yazılmayacaktır.", "Kendisi görme engellidir.",
    "İşçi yüzde 60 engellidir.", "Kendisi Eğitim-Bir-Sen Sendikası üyesidir.", "İşçi sendikalıdır.",
    "Personel Memur-Sen üyesidir.", "Hakkında verilen karar sonucu 2 yıl hapis cezasına çarptırılmıştır.",
    "Kendisi cezaevinden tahliye olmuştur.", "Başvuran Ezidi inancına mensuptur.", "Kendisi Alevidir.",
    "Başvuran Kürt kökenlidir.", "Personel başörtülü olarak görev yapmaktadır."])
def test_m6_kisi_bildirimi_kirmizi(metin):
    """Kişi hakkında sağlık, engellilik, sendika, ceza, din, köken ve kıyafet bildirimi özel nitelikli veridir (KVKK m.6/1)."""
    assert K.siniflandir(metin)["sinif"] == "KIRMIZI", metin


@pytest.mark.parametrize("metin", [
    "Görme engelli öğrencilere yönelik sesli kütüphane projesi desteklenmiştir.",
    "Başvuru formunda engelli olup olmadığı belirtilir.", "Sürüdeki inek şap hastasıdır, veteriner çağrılmıştır.",
    "Binanın tahliye edilmesi gerekmektedir.", "Kanser taraması kampanyası düzenlendi.",
    "Hamile personel gece nöbetine yazılmaz.", "Meclis üyesidir.", "Kilise Ermeni kökenli bir yapıdır.",
    "Bu fiil hapis cezası ile cezalandırılır.", "Toplantıya Türk-İş temsilcisi katıldı.", "Hayvansal kökenli gıda ürünleri",
    "Ameliyathane yenileme projesi tamamlandı."])
def test_m6_kural_ve_proje_cumlesi_kirmizi_degil(metin):
    """Kural cümlesi, proje anlatımı, hayvan ve yapı bağlamı kişi hakkında bildirim değildir."""
    assert K.siniflandir(metin)["sinif"] != "KIRMIZI", (metin, K.kirmizi_sebepleri(metin))


@pytest.mark.parametrize("metin, gizli", [
    ("Tel: 0312 231 45 67", "2314567"), ("Telefon: (0312) 231 45 67", "2314567"), ("Faks: 0312 231 45 68", "2314568"),
    ("İrtibat: 0212 555 12 34", "5551234"), ("Arayınız +90 312 231 45 67", "2314567"), ("Sabit hat 03122314567", "2314567"),
    ("T.C. Kimlik No: 626018\n15964", "62601815964"), ("Numara 6260181596a4 diye yazılmış", "626018159"),
    ("Posta kodu 06240", "06240"), ("Araç plakası 34-ABC-123 olarak kayıtlıdır.", "34ABC123"),
    ("MAC adresi 0011.2233.4455 cihazındır.", "001122334455"),
    ("IP adresi 2001:0db8:85a3:0000:0000:8a2e:0370:7334 kayıtlı", "8a2e"), ("Sunucu fe80::1ff:fe23:4567:890a adresinde", "4567"),
])
def test_kacan_bicimler_maskelenir(metin, gizli):
    """Sabit hat, satır sonuyla ya da harfle bölünmüş T.C., posta kodu, tireli plaka, Cisco MAC ve IPv6 (22.11.2026)."""
    r = T.metin_maskele(metin)["metin"]
    assert _sade(gizli) not in _sade(r), r


@pytest.mark.parametrize("metin", [
    "Saat 10:30:45 itibarıyla toplantı başladı.", "Karar no 2026.1234.5678 ile alınmıştır.", "Madde 12-A-3 uyarınca",
    "Ödenek tutarı 312 231 45 67 TL olarak belirlendi.", "Telefon görüşmesi 3 kez yapıldı.", "Kod a::b tanımı",
    "Toplam 25-AB-1234 numaralı dosya", "Teklif 2 adet ve 12a34 parça", "Ref: 2001:2002:2003 yılları",
    "Saat 08.30-17.30 arasında", "06-TR-2026 sayılı karar"])
def test_kacan_bicim_kurallari_fazla_silmez(metin):
    assert T.metin_maskele(metin)["metin"] == metin


def test_bozuk_ayar_dosyasi_belgeyi_durdurur(tmp_path, monkeypatch):
    """Ayar dosyası var ama JSON değilse belge işlenmez (sessizce varsayılana dönülmez)."""
    ayar = tmp_path / "ayarlar.json"
    ayar.write_text("{bozuk", encoding="utf-8")
    monkeypatch.setattr(K, "AYAR_DOSYASI", ayar)
    (tmp_path / "a.txt").write_text("Toplantı yapılmıştır.", encoding="utf-8")
    r = T.isle(tmp_path / "a.txt", tmp_path / "c")
    assert r["durum"] == "red" and "ayar dosyası bozuk" in r["sebep"][0], r
    assert T.metin_maskele("Toplantı yapılmıştır.")["durum"] == "red"


def test_okunamayan_ozel_terim_dosyasi_belgeyi_durdurur(tmp_path, monkeypatch):
    """Terim dosyasının yerinde klasör var (okunamaz): terimler sessizce düşmez, belge işlenmez."""
    (tmp_path / "ozel-terimler.txt").mkdir()
    monkeypatch.setattr(K, "OZEL_TERIMLER", tmp_path / "ozel-terimler.txt")
    (tmp_path / "a.txt").write_text("Toplantı yapılmıştır.", encoding="utf-8")
    r = T.isle(tmp_path / "a.txt", tmp_path / "c")
    assert r["durum"] == "red" and "özel terim dosyası okunamadı" in r["sebep"][0], r


def test_ansi_kayitli_ozel_terim_okunur(tmp_path, monkeypatch):
    """Not Defteri'nde ANSI (cp1254) kaydedilen liste Türkçe harfiyle okunur, terim maskelenir."""
    yol = tmp_path / "ozel-terimler.txt"
    yol.write_bytes("# açıklama\nÇiğdemli Projesi\n".encode("cp1254"))
    monkeypatch.setattr(K, "OZEL_TERIMLER", yol)
    assert K.ozel_terimler() == ["Çiğdemli Projesi"]
    assert "Çiğdemli" not in T.metin_maskele("Çiğdemli Projesi toplantısı yapılmıştır.")["metin"]


def test_onceki_calismadan_kalan_gecici_klasor_silinir(tmp_path, monkeypatch):
    monkeypatch.setattr(T.tempfile, "gettempdir", lambda: str(tmp_path))
    eski, yeni = tmp_path / "kvkk-tarama-eski", tmp_path / "kvkk-tarama-yeni"
    for p in (eski, yeni):
        p.mkdir()
        (p / "ara.txt").write_text("ara çıktı", encoding="utf-8")
    os.utime(eski, (1, 1))
    assert T.gecici_artiklari_temizle() == 1
    assert not eski.exists() and yeni.exists()
