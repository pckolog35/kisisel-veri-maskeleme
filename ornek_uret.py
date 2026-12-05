"""
Kişisel Veri Maskeleme programını denemek için ÖRNEK belgeler üretir (tamamı uydurma veri).

Çıktı: Masaüstü\\Kişisel Veri Maskeleme Örnekleri\\  (her çalıştırmada yeniden yazılır)
    python ornek_uret.py

Program asıl dosyaya dokunmaz, örnekler yerinde kalır; silinirse klasördeki
_YENIDEN_OLUSTUR.bat ile yeniden üretilir. TC ve IBAN algoritmaya uygun ama
hiçbir kişiye ait olmayan sayılardır; adlar uydurmadır (Başkan Yardımcısının adı kurum
personeli örneği olarak kullanılır).
"""
import io
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont

PROGRAM = Path(__file__).resolve()
HEDEF = Path.home() / "Desktop" / "Kişisel Veri Maskeleme Örnekleri"
# Türkçe harfli yazı tipi: Windows Arial, yoksa Linux/macOS'ta yaygın serbest yazı tipleri
FONT = next((str(f) for f in (Path(r"C:\Windows\Fonts\arial.ttf"), Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
                               Path("/Library/Fonts/Arial.ttf"), Path("/System/Library/Fonts/Supplemental/Arial.ttf"))
             if f.is_file()), r"C:\Windows\Fonts\arial.ttf")


def tc(ilk9: str) -> str:
    """Algoritmaya uygun 11 haneli sayı (uydurma)."""
    d = [int(c) for c in ilk9]
    on = ((sum(d[0::2]) * 7) - sum(d[1::2])) % 10
    return ilk9 + str(on) + str((sum(d) + on) % 10)


def iban(banka: str, hesap: str) -> str:
    """Mod-97 denetimine uyan TR IBAN (uydurma), 4'erli gruplu."""
    bban = banka + "0" + hesap
    kontrol = 98 - int(bban + "292700") % 97
    ham = f"TR{kontrol:02d}{bban}"
    return " ".join(ham[i:i + 4] for i in range(0, len(ham), 4))


A4 = (595.0, 842.0)


def pdf_olustur(yol: Path, metinler=(), gorseller=(), notlar=(), ekler=(), meta=None, boyut=A4):
    """Tek sayfalık PDF (reportlab + pypdfium2, ikisi de serbest lisanslı). Koordinatlar punto, sol ÜST köşe başlangıç.
    metinler: [(x, y, metin, punto)] · gorseller: [((x0, y0, x1, y1), PIL görüntüsü)] · notlar: [(x, y, metin)]
    ekler: [(ad, bayt)] · meta: {"author": …}"""
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfgen import canvas
    if "Arial" not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont("Arial", FONT))
    b = io.BytesIO()
    c = canvas.Canvas(b, pagesize=boyut)
    g, h = boyut
    for x, y, metin, punto in metinler:
        c.setFont("Arial", punto)
        c.drawString(x, h - y, metin)
    for (x0, y0, x1, y1), img in gorseller:
        c.drawImage(ImageReader(img.convert("RGB")), x0, h - y1, x1 - x0, y1 - y0)
    for x, y, metin in notlar:
        c.textAnnotation(metin, Rect=(x, h - y - 20, x + 20, h - y))
    for k, v in (meta or {}).items():
        getattr(c, "set" + k.capitalize())(v)
    c.showPage()
    c.save()
    veri = b.getvalue()
    if ekler:
        import pypdfium2 as pdfium
        d = pdfium.PdfDocument(veri)
        for ad, icerik in ekler:
            d.new_attachment(ad).set_data(icerik)
        b = io.BytesIO()
        d.save(b)
        d.close()
        veri = b.getvalue()
    Path(yol).write_bytes(veri)


def docx_yaz(yol: Path, paragraflar, ust=None):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    d = Document()
    for p in paragraflar:
        d.add_paragraph(p)
    if ust:
        h = d.sections[0].header.paragraphs[0]
        h.text = ust
        h.alignment = WD_ALIGN_PARAGRAPH.CENTER
        f = d.sections[0].footer.paragraphs[0]
        f.text = ust
        f.alignment = WD_ALIGN_PARAGRAPH.CENTER
    d.save(yol)


def goruntu(satirlar, boyut=(1240, 700)) -> Image.Image:
    img = Image.new("RGB", boyut, "white")
    ciz = ImageDraw.Draw(img)
    yazi = ImageFont.truetype(FONT, 34)
    for i, s in enumerate(satirlar):
        ciz.text((60, 60 + i * 70), s, fill="black", font=yazi)
    return img


def png_bayt(img) -> bytes:
    b = io.BytesIO()
    img.save(b, "PNG")
    return b.getvalue()


NASIL = """KİŞİSEL VERİ MASKELEME: NASIL KULLANILIR

1) BELGEYİ PROGRAMA VERMEK (üç yol, hangisi kolaysa)
   - Belgeyi açık Kişisel Veri Maskeleme penceresinin İÇİNE sürükleyip bırakın,
   - ya da masaüstündeki "Kişisel Veri Maskeleme" simgesinin ÜZERİNE bırakın,
   - ya da pencerede "Dosya seç…" düğmesiyle seçin.
   Birden fazla belge aynı anda verilebilir. Word (.docx), Excel (.xlsx), PowerPoint (.pptx),
   PDF, fotoğraf (.jpg/.png/.tif) ve .txt kabul edilir. Eski Excel (.xls) önce .xlsx kaydedilmelidir.

2) PENCEREDE NE GÖRÜRSÜNÜZ
   ✔ yeşil/turuncu satır : temiz kopya hazır, adı satırda yazar
   ⛔ kırmızı satır       : KIRMIZI belge; temiz kopya ÇIKMAZ, yapay zekâ aracına eklemeyin (sebep ve mevzuat dayanağı yazılır)
   ✖ mor satır           : temiz kopya çıkmadı (örneğin fotoğraf okunamadı); sebep yazılır

3) DOSYALAR NEREDE
   Asıl belge   : olduğu yerde kalır, programa dokunulmaz.
   Temiz kopya  : Masaüstü\\KVKK Temiz Belgeler\\  ("Temiz belgeleri aç" düğmesi bu klasörü açar)
                  adı "2026-10-31-001-word.docx" gibidir; asıl ad kişi adı taşıyabileceği için kullanılmaz.
                  Hangi kopyanın hangi belgeden geldiği penceredeki satırda yazar.
   PDF ve fotoğraftan yalnız maskeli METİN (.txt) çıkar; resim çıkmaz.

   Pencerede ayrıca:
   - "Deneme (dosya üretmez)…": belgede neyin maskeleneceğini önceden gösterir, dosya yazmaz.
   - "Özel terimler…": her belgede maskelenmesini istediğiniz terimleri (proje adı, kişi lakabı, köy adı)
     satır satır yazdığınız liste.
   - ⚠ satırları: adı maskeli belgede kişiyi yine de gösterebilecek unvan uyarısı (kurum küçük olduğu için).

4) YAPAY ZEKÂ ARACINA NASIL VERİLİR
   Asıl belgeyi değil, KVKK Temiz Belgeler klasöründeki temiz kopyayı sohbete ekleyin.

5) NE MASKELENİR
   - TC kimlik no, IBAN, cep telefonu, kişisel e-posta, adres, doğum tarihi, anne/baba adı, plaka
   - Kişi adları [KİŞİ#1] olur. Kurum personelinin adı (personel listesinde kayıtlı) KALIR;
     ancak bordro, özlük, izin ve personel listesi gibi belgelerde o da maskelenir.
   - Excel'de TC, IBAN, telefon, adres, sağlık, sendika gibi sütunların değerleri tamamen silinir.
   - Gizlilik damgalı (GİZLİ, HİZMETE ÖZEL, KİŞİYE ÖZEL), disiplin/soruşturma, adli sicil, mal bildirimi,
     sağlık raporu, sendika üyeliği içeren belge ve kimlik belgesinin kendisi için temiz kopya ÇIKMAZ.
   - Fotoğraftaki yazı güvenilir okunamazsa temiz kopya ÇIKMAZ: okunamayan şey temiz sayılmaz.

ÖRNEK BELGELER VE BEKLENEN SONUÇ (hepsi uydurma veri)
   01 toplantı daveti (Word)      → YEŞİL. Vatandaşın adı, telefonu, e-postası maskelenir; Selim KARAOĞLU ayarlardaki personel listesindeyse adı kalır.
   02 izin listesi (Excel)        → SARI. TC, IBAN, telefon ve Engel Oranı sütunları silinir, adlar [KİŞİ#n], unvan ve gün kalır.
   03 dilekçe (PDF, metinli)      → TC, IBAN, adres ve ad maskelenmiş metin (.txt) çıkar.
   04 kimlik fotokopisi (fotoğraf)→ KIRMIZI, temiz kopya çıkmaz (kimlik belgesinde maskeden sonra kullanılacak bir şey kalmaz).
   05 gizli yazı (Word)           → KIRMIZI (üst ve alt bilgide GİZLİ damgası).
   06 savunma istemi (Word)       → KIRMIZI (disiplin).
   07 sağlık raporu (taranmış PDF)→ KIRMIZI (OCR "sağlık kurulu raporu"nu yakalar).
   08 eğitim duyurusu (Word)      → YEŞİL. Başlıkta "GİZLİ" kelimesi geçer ama damga değildir, yanlış alarm yok.
   09 bulanık fotoğraf            → temiz kopya çıkmaz: yazı güvenilir okunamaz. Net tarayıp yeniden deneyin.
   10 makbuz fotoğrafı            → okunur, TC ve ad maskelenir; yalnız maskeli metin (.txt) çıkar.

Örnek belgeler yerinde kalır, istediğiniz kadar deneyebilirsiniz. Silinirse _YENIDEN_OLUSTUR.bat ile geri gelir.
"""


def uret(hedef: Path = HEDEF) -> list:
    hedef.mkdir(parents=True, exist_ok=True)
    t1, t2, t3, t4 = tc("312456789"), tc("298765431"), tc("401928374"), tc("275318642")
    i1, i2 = iban("00061", "0012345678901234"), iban("00010", "0098765432109876")
    olan = []

    p = hedef / "01-toplanti-daveti.docx"
    docx_yaz(p, ["ÖRNEK BELGE (uydurma veri)", "Konu: Sulama projeleri koordinasyon toplantısı",
                 "Toplantıya Başkan Yardımcısı Selim KARAOĞLU başkanlık edecektir.",
                 "Yüklenici firma temsilcisi Hüseyin TAŞDEMİR de katılacaktır. İletişim: 0532 418 27 63, "
                 "huseyin.tasdemir.ornek@gmail.com",
                 "Toplantı 05.11.2026 Perşembe saat 10.00'da Başkanlık toplantı salonunda yapılacaktır."])
    olan.append(p)

    import openpyxl
    p = hedef / "02-izin-listesi.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "İzin"
    ws.append(["Adı Soyadı", "T.C. Kimlik No", "IBAN", "Cep Telefonu", "Unvan", "İzin Gün", "Engel Oranı"])
    ws.append(["Ayşe YILDIRIM", t1, i1, "0533 914 27 11", "Mühendis", 10, "%40"])
    ws.append(["Murat KOÇAK", t2, i2, "0542 381 66 09", "Şoför", 5, ""])
    ws.append(["Fatma ERDEM", t3, "", "0505 172 90 34", "Uzman", 7, ""])
    for s, g in zip("ABCDEFG", (22, 16, 34, 16, 14, 10, 14)):
        ws.column_dimensions[s].width = g
    wb.save(p)
    olan.append(p)

    p = hedef / "03-dilekce.pdf"
    pdf_olustur(p, metinler=[(60, 80 + i * 26, satir, 12) for i, satir in enumerate(
        ["ÖRNEK BELGE (uydurma veri)", "", "ÖRNEK ULAŞIM İDARESİ BAŞKANLIĞINA", "",
         "Proje ödemesinin aşağıdaki hesabıma yapılmasını arz ederim.", "",
         "Adı Soyadı: Kemal ARSLANTAŞ", f"T.C. Kimlik No: {t4}", f"IBAN: {i1}",
         "Adres: Yenişehir Mah. Atatürk Cad. No: 12 Daire 3 Odunpazarı/Eskişehir",
         "Telefon: 0536 702 18 45"]) if satir])
    olan.append(p)

    p = hedef / "04-kimlik-fotokopisi.jpg"
    goruntu(["ÖRNEK (uydurma veri)", "T.C. KİMLİK KARTI", f"T.C. Kimlik No: {t2}", "Soyadı: KOÇAK",
             "Adı: Murat", "Doğum Tarihi: 14.03.1986"]).save(p, quality=92)
    olan.append(p)

    p = hedef / "05-gizli-yazi.docx"
    docx_yaz(p, ["ÖRNEK BELGE (uydurma veri)", "Sayı: E-00000000-000-000", "Konu: Bilgi",
                 "İlgi yazı kapsamında istenen bilgiler ekte sunulmuştur."], ust="GİZLİ")
    olan.append(p)

    p = hedef / "06-savunma-istemi.docx"
    docx_yaz(p, ["ÖRNEK BELGE (uydurma veri)", "Konu: Savunma istemi",
                 "Hakkınızda 657 sayılı Devlet Memurları Kanununun 125 inci maddesi uyarınca yürütülen disiplin "
                 "soruşturması kapsamında, yazının tebliğinden itibaren 7 gün içinde yazılı savunmanızı vermeniz "
                 "rica olunur."])
    olan.append(p)

    p = hedef / "07-saglik-raporu-taranmis.pdf"
    pdf_olustur(p, gorseller=[((0, 0) + A4, goruntu(
        ["ÖRNEK (uydurma veri)", "SAĞLIK KURULU RAPORU", "Adı Soyadı: Fatma ERDEM", f"T.C. Kimlik No: {t3}",
         "Tanı: (örnek)", "Karar: 10 gün istirahat"], (1240, 1754)))])
    olan.append(p)

    p = hedef / "08-egitim-duyurusu.docx"
    docx_yaz(p, ["ÖRNEK BELGE (uydurma veri)", "GİZLİ BİLGİLERİN KORUNMASI EĞİTİMİ",
                 "Bilgi güvenliği politikası kapsamında tüm personele yönelik eğitim 12.11.2026 tarihinde "
                 "saat 14.00'te yapılacaktır. Eğitimde gizlilik ilkesi ve parola güvenliği anlatılacaktır."])
    olan.append(p)

    p = hedef / "09-bulanik-fotograf.jpg"
    img = goruntu(["T.C. Kimlik No: " + t1, "Adı Soyadı: Ayşe YILDIRIM"], (1240, 400)).resize((150, 48))
    img.resize((1240, 400)).filter(ImageFilter.GaussianBlur(6)).rotate(9, fillcolor="white").save(p, quality=60)
    olan.append(p)

    p = hedef / "10-makbuz-fotografi.jpg"
    goruntu(["ÖRNEK (uydurma veri)", "TAHSİLAT MAKBUZU", "Ödeyen: Kemal ARSLANTAŞ", f"TCKN: {t4}",
             "Tutar: 1.250,00 TL", "Açıklama: şartname bedeli"]).save(p, quality=92)
    olan.append(p)

    (hedef / "_NASIL_KULLANILIR.txt").write_text(NASIL, encoding="utf-8")
    (hedef / "_YENIDEN_OLUSTUR.bat").write_text(
        f'@echo off\r\n"{Path(sys.executable)}" "{PROGRAM}"\r\necho Ornek belgeler yeniden olusturuldu.\r\npause\r\n',
        encoding="utf-8", newline="")
    return olan


if __name__ == "__main__":
    if sys.platform == "win32":
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    for y in uret():
        print("örnek:", y.name)
    print("klasör:", HEDEF)
