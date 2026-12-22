"""
Kişisel Veri Maskeleme açık sınama seti: özel sektör ve kamu kurumlarında sık görülen belge türlerinden UYDURMA örnekler üretir,
programı bu örneklerde koşturur, sızan kişisel veriyi ve gereksiz silinen bilgiyi sayar.
- Kaynak: bu betikteki uydurma belgeler. Adlar uydurmadır; TC ve IBAN algoritmaya uyan ama hiçbir kişiye ait olmayan
  sayılardır; telefon, e-posta ve adresler uydurmadır. Kimse kendi belgesini paylaşmadan ölçümü tekrarlayabilir.
- Çıktı: hedef klasörde belgeler/ (girdi), temiz/ (programın çıktısı) ve olcum.json; konsolda belge ve tür tablosu.
- Kullanım:
    python sinama_seti.py                    # üret + ölç (hedef: geçici klasör)
    python sinama_seti.py --hedef KLASOR     # belgeler ve sonuç bu klasöre
    python sinama_seti.py --ayrinti          # sızan ve silinen değerleri de yazar (hepsi uydurma)
Ölçüm ilkesi: çıktı dosyasının TÜM yazı parçaları (gövde, tablo, üst/alt bilgi, belge özellikleri, dosya adı) okunur;
sayılar ayırıcısız karşılaştırılır (0532 418 27 63 ile 05324182763 aynı sayılır). Çıktı görüntüyse Tesseract ile okunur.

Son güncelleme: 2026-11-14
"""
import argparse
import html
import io
import json
import re
import sys
import tempfile
import time
import zipfile
from collections import Counter, defaultdict
from pathlib import Path

PROG = Path(__file__).resolve().parent
sys.path.insert(0, str(PROG))


# ------------------------------------------------------------------ uydurma değer üreticileri
def tc(ilk9: str) -> str:
    """Algoritmaya uygun 11 haneli sayı (uydurma)."""
    d = [int(c) for c in ilk9]
    on = ((sum(d[0::2]) * 7) - sum(d[1::2])) % 10
    return ilk9 + str(on) + str((sum(d) + on) % 10)


def iban(banka: str, hesap: str, gruplu=True) -> str:
    """Mod-97 denetimine uyan TR IBAN (uydurma)."""
    bban = banka + "0" + hesap
    ham = f"TR{98 - int(bban + '292700') % 97:02d}{bban}"
    return " ".join(ham[i:i + 4] for i in range(0, len(ham), 4)) if gruplu else ham


def tel(*parca, ayrac=" ") -> str:
    """Telefonu parçalardan kurar (kaynak dosyada bitişik numara durmasın)."""
    return ayrac.join(parca)


def posta(yerel: str, alan: str = "ornekposta.com") -> str:
    return yerel + "@" + alan


class Belge:
    """Bir sınama belgesi: dosya adı, beklenen sonuç, maskelenmesi gereken ve kalması gereken değerler."""

    def __init__(self, ad, tur_aciklama, beklenen="maskele"):
        self.ad, self.tur_aciklama, self.beklenen = ad, tur_aciklama, beklenen
        self.gizli, self.kalsin = [], []

    def g(self, tur, *degerler):
        self.gizli += [(tur, d) for d in degerler]
        return degerler[0] if len(degerler) == 1 else degerler

    def k(self, *degerler):
        self.kalsin += list(degerler)
        return degerler[0] if len(degerler) == 1 else degerler


# ------------------------------------------------------------------ biçim yardımcıları
def _docx(yol, bloklar, ust=None, yazar=None):
    """bloklar: str (paragraf) ya da list[list[str]] (tablo)."""
    from docx import Document
    d = Document()
    for b in bloklar:
        if isinstance(b, list):
            t = d.add_table(rows=len(b), cols=len(b[0]))
            t.style = "Table Grid"
            for i, satir in enumerate(b):
                for j, h in enumerate(satir):
                    t.cell(i, j).text = h
        else:
            d.add_paragraph(b)
    if ust:
        d.sections[0].header.paragraphs[0].text = ust
    if yazar:
        d.core_properties.author = yazar
        d.core_properties.last_modified_by = yazar
    d.save(yol)


def _xlsx(yol, sayfalar):
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)
    for ad, satirlar in sayfalar.items():
        ws = wb.create_sheet(ad)
        for s in satirlar:
            ws.append(s)
    wb.save(yol)


def _pdf(yol, satirlar, yazar=None):
    """Metin katmanlı PDF; uzun satır yoksa tek sayfa. satirlar: str ya da ("tablo", [[...]])."""
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfgen import canvas
    from ornek_uret import FONT
    if "Arial" not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont("Arial", FONT))
    c = canvas.Canvas(str(yol), pagesize=A4)
    g, h = A4
    y = h - 60
    for s in satirlar:
        if y < 70:
            c.showPage()
            y = h - 60
        if isinstance(s, tuple):
            for satir in s[1]:
                for j, hucre in enumerate(satir):
                    c.setFont("Arial", 9)
                    c.drawString(50 + j * 130, y, hucre)
                y -= 16
            y -= 6
            continue
        c.setFont("Arial", 13 if s.isupper() and len(s) < 60 else 10)
        c.drawString(50, y, s)
        y -= 18
    if yazar:
        c.setAuthor(yazar)
    c.save()


def _png(yol, satirlar, boyut=(1400, 900)):
    from PIL import Image, ImageDraw, ImageFont
    from ornek_uret import FONT
    img = Image.new("RGB", boyut, "white")
    ciz = ImageDraw.Draw(img)
    yazi = ImageFont.truetype(FONT, 34)
    for i, s in enumerate(satirlar):
        ciz.text((60, 50 + i * 62), s, fill="black", font=yazi)
    img.save(yol)


def _pptx(yol, slaytlar):
    from pptx import Presentation
    from pptx.util import Inches, Pt
    p = Presentation()
    for baslik, satirlar in slaytlar:
        s = p.slides.add_slide(p.slide_layouts[1])
        s.shapes.title.text = baslik
        tf = s.placeholders[1].text_frame
        tf.text = satirlar[0]
        for x in satirlar[1:]:
            tf.add_paragraph().text = x
        for par in tf.paragraphs:
            for r in par.runs:
                r.font.size = Pt(16)
    p.save(yol)


# ------------------------------------------------------------------ belgeler
def belgeleri_uret(klasor: Path) -> list:
    klasor.mkdir(parents=True, exist_ok=True)
    B = []

    # 1) Bordro özeti (Excel, kişi başına satır)
    b = Belge("bordro_ekim.xlsx", "Bordro özeti (Excel)")
    firma = b.k("Yeşilvadi Gıda San. ve Tic. Ltd. Şti.")
    kisiler = [("Ahmet Kocabıyık", "312456789", "0012345678901234", "Üretim"),
               ("Selin Akbulut", "298765431", "0098765432109876", "Muhasebe"),
               ("Tolga Sezgin", "401928374", "0055544433322211", "Satış"),
               ("Nazlı Çakırca", "275318642", "0011122233344455", "İnsan Kaynakları")]
    satirlar = [[firma + " · Ekim 2026 Bordro Özeti"], ["Sicil", "Adı Soyadı", "TC Kimlik No", "IBAN", "Brüt Ücret",
                                                        "Net Ücret", "Departman"]]
    for i, (ad, t9, hs, dep) in enumerate(kisiler):
        b.g("KİŞİ", ad)
        satirlar.append([b.g("SİCİL", f"P-{1040 + i}"), ad, b.g("TC", tc(t9)), b.g("IBAN", iban("00062", hs)),
                         45000 + i * 3250, 34100 + i * 2400, b.k(dep)])
    b.k("Brüt Ücret", "Departman")
    _xlsx(klasor / b.ad, {"Ekim": satirlar})
    B.append(b)

    # 2) Özlük listesi, sağlık sütunlu (m.6): sütun silinir ya da belge engellenir
    b = Belge("ozluk_listesi.xlsx", "Özlük listesi, kan grubu ve engel sütunlu (Excel)", beklenen="maskele_veya_kirmizi")
    satirlar = [["Adı Soyadı", "Doğum Tarihi", "Kan Grubu", "Engel Durumu", "Unvan"]]
    for ad, dt, kan, eng, unvan in [("Burak Tunçel", "14.02.1988", "A Rh+", "Yok", "Satış Müdürü"),
                                    ("Derya Özkök", "03.09.1991", "0 Rh-", "%40 ortopedik", "Muhasebe Uzmanı"),
                                    ("Emre Başaran", "21.11.1985", "B Rh+", "Yok", "Depo Sorumlusu")]:
        satirlar.append([b.g("KİŞİ", ad), b.g("DOĞUM", dt), b.g("SAĞLIK", kan), eng, b.k(unvan)])
    b.g("SAĞLIK", "%40 ortopedik")
    _xlsx(klasor / b.ad, {"Personel": satirlar})
    B.append(b)

    # 3) Özgeçmiş: dosya adında ad, referansta üçüncü kişi, belge özelliğinde yazar
    b = Belge("CV_Elif_Sarikaya.docx", "Özgeçmiş, dosya adında ad (Word)")
    b.g("KİŞİ", "Elif Sarıkaya", "Elif_Sarikaya", "ELİF SARIKAYA", "Burak Tunçel")
    _docx(klasor / b.ad, [
        "ELİF SARIKAYA",
        "Yazılım Geliştirme Uzmanı",
        "Adres: " + b.g("ADRES", "Lale Sokak No: 7 Daire: 12") + ", Kadıköy/İstanbul",
        "Telefon: " + b.g("GSM", tel("0532", "418", "27", "63")),
        "E-posta: " + b.g("E-POSTA", posta("elif.sarikaya")),
        "Doğum Tarihi: " + b.g("DOĞUM", "12.04.1994") + "   Medeni Durum: Bekâr   Ehliyet: B",
        "LinkedIn: " + b.g("SOSYAL", "linkedin.com/in/elifsarikaya-dev"),
        "EĞİTİM",
        b.k("İstanbul Teknik Üniversitesi") + ", Bilgisayar Mühendisliği, 2016",
        "DENEYİM",
        "2019-2026 " + b.k("Kuzeyçam Yazılım A.Ş.") + ", " + b.k("Yazılım Geliştirme Uzmanı"),
        "Beceriler: " + b.k("Python") + ", SQL, Docker",
        "REFERANSLAR",
        "Burak Tunçel, Satış Müdürü, Kuzeyçam Yazılım A.Ş., Tel: " + b.g("GSM", tel("0533", "602", "14", "88")),
    ], yazar="Elif Sarıkaya")
    B.append(b)

    # 4) İş sözleşmesi: tüzel taraf kalır, işçi maskelenir
    b = Belge("is_sozlesmesi.docx", "Belirsiz süreli iş sözleşmesi (Word)")
    b.g("KİŞİ", "Murat Gündoğdu", "MURAT GÜNDOĞDU")
    _docx(klasor / b.ad, [
        "BELİRSİZ SÜRELİ İŞ SÖZLEŞMESİ",
        "Madde 1. Taraflar",
        "İşveren: " + b.k("Anadolu Lojistik A.Ş.") + ", " + b.k("Organize Sanayi Bölgesi 4. Cadde No: 22 Sincan/Ankara"),
        [["İşçinin Adı Soyadı", "Murat Gündoğdu"], ["T.C. Kimlik No", b.g("TC", tc("190283746"))],
         ["Adresi", b.g("ADRES", "Menekşe Sokak No: 14 Daire: 3") + " Çankaya/Ankara"],
         ["Telefonu", b.g("GSM", tel("0505", "771", "40", "19", ayrac=""))]],
        "Madde 2. İşçi, " + b.k("4857 sayılı İş Kanunu") + " hükümlerine göre " + b.k("Depo Sorumlusu")
        + " olarak çalışacaktır.",
        "Madde 3. Aylık brüt ücret " + b.k("52.400,00 TL") + " olup her ayın son iş günü ödenir.",
        "Madde 4. Deneme süresi " + b.k("iki ay") + "dır.",
        "İşveren: Anadolu Lojistik A.Ş.                    İşçi: MURAT GÜNDOĞDU",
    ])
    B.append(b)

    # 5) Müşteri listesi CSV: farklı telefon yazımları
    b = Belge("musteri_listesi.csv", "Müşteri listesi, farklı telefon yazımları (CSV)")
    cs = ["Müşteri No;Ad Soyad;Telefon;E-posta;Doğum Tarihi;İl"]
    for no, ad, t, ep, dt, il in [
            ("M-20381", "Caner Ilgaz", tel("0542", "310", "55", "07"), "caner.ilgaz", "08.06.1990", "Ankara"),
            ("M-20382", "Gamze Yücetürk", "+90 " + tel("535", "214", "66", "30"), "gamzeyuceturk", "17.01.1987", "İzmir"),
            ("M-20383", "Onur Karabacak", tel("0532", "44", "45", "566"), "o.karabacak", "29.12.1979", "Bursa"),
            ("M-20384", "Pınar Erdoğdu", tel("0530", "  ", "903", "  ", "21", "  ", "40", ayrac=""), "pinar.erdogdu",
             "02.03.1995", "Kocaeli"),
            ("M-20385", "Serkan Dumlupınar", tel("0(546)", "118", "73", "92"), "sdumlupinar", "11.07.1983", "Konya")]:
        cs.append(";".join([b.g("MÜŞTERİ NO", no), b.g("KİŞİ", ad), b.g("GSM", t), b.g("E-POSTA", posta(ep)), b.g("DOĞUM", dt),
                            b.k(il)]))
    (klasor / b.ad).write_text("\n".join(cs) + "\n", encoding="utf-8-sig")
    B.append(b)

    # 6) Fatura (PDF): bireysel alıcı maskelenir, satıcı ve tutar kalır
    b = Belge("fatura_bireysel.pdf", "Bireysel alıcılı e-Arşiv fatura (PDF)")
    _pdf(klasor / b.ad, [
        "E-ARŞİV FATURA",
        "Satıcı: " + b.k("Yeşilvadi Gıda San. ve Tic. Ltd. Şti."),
        "Vergi Dairesi: " + b.k("Ulus") + "   VKN: " + "9" + "870" + "123" + "456",      # etiketli vergi no maskelenir, ölçülmez
        "Fatura No: " + b.k("YGA2026000004127") + "   Tarih: " + b.k("05.11.2026"),
        "SAYIN",
        b.g("KİŞİ", "Derya Özkök"),
        "TCKN: " + b.g("TC", tc("567123498")),
        "Adres: " + b.g("ADRES", "Papatya Caddesi No: 31/5") + " Yenimahalle/Ankara",
        ("tablo", [["Ürün", "Miktar", "Birim Fiyat", "Tutar"],
                   [b.k("Zeytinyağı 5 L"), "2", "450,00 TL", "900,00 TL"],
                   ["Bal 850 g", "1", "350,00 TL", "350,00 TL"]]),
        "Genel Toplam: " + b.k("1.250,00 TL"),
    ])
    B.append(b)

    # 7) E-posta yazışması (düz metin): üst bilgi, imza, plaka, sipariş
    b = Belge("eposta_sikayet.txt", "Müşteri şikâyet e-postası (metin)")
    b.g("KİŞİ", "Caner Ilgaz", "Gamze Yücetürk")
    (klasor / b.ad).write_text("\n".join([
        "Kimden: Caner Ilgaz <" + b.g("E-POSTA", posta("caner.ilgaz")) + ">",
        "Kime: " + b.k("destek@kuzeycamyazilim.com.tr"),
        "Konu: " + b.k("Sipariş No: KZ-884213") + " teslim edilmedi",
        "",
        "Merhaba Gamze Hanım,",
        "",
        "Geçen hafta verdiğim siparişim hâlâ gelmedi. Kargo görevlisi " + b.g("PLAKA", "06 ABC 4127")
        + " plakalı araçla adrese geldiğini söylüyor ama kimse beni aramadı.",
        "Adresim " + b.g("ADRES", "Karanfil Sokak No: 9") + " Etimesgut/Ankara, telefonum "
        + b.g("GSM", tel("0542", "310", "55", "07")) + ".",
        "",
        "İyi çalışmalar,",
        "Caner Ilgaz",
    ]) + "\n", encoding="utf-8")
    B.append(b)

    # 8) İzin dilekçesi (Word): kişi, sicil, izin adresi
    b = Belge("izin_dilekcesi.docx", "Yıllık izin dilekçesi (Word)")
    b.g("KİŞİ", "Onur Karabacak")
    _docx(klasor / b.ad, [
        b.k("ANADOLU LOJİSTİK A.Ş.") + " İNSAN KAYNAKLARI MÜDÜRLÜĞÜNE",
        "2026 yılına ait " + b.k("yıllık izin") + " hakkımdan " + b.k("10 iş günü") + " kullanmak istiyorum.",
        "İzin süresince adresim: " + b.g("ADRES", "Gül Sokak No: 3") + " Ortahisar/Trabzon",
        "Telefon: " + b.g("GSM", tel("0537", "866", "02", "45")),
        "Gereğini arz ederim.",
        "Adı Soyadı: Onur Karabacak",
        "Sicil No: " + b.g("SİCİL", "P-1188"),
    ], yazar="Onur Karabacak")
    B.append(b)

    # 9) Toplantı tutanağı (Word): katılımcı tablosu, unvanlar kalır
    b = Belge("toplanti_tutanagi.docx", "Toplantı tutanağı, katılımcı tablosu (Word)")
    _docx(klasor / b.ad, [
        "TOPLANTI TUTANAĞI",
        "Konu: " + b.k("Depo kapasite artırımı"),
        [["Adı Soyadı", "Unvanı", "İmza"],
         [b.g("KİŞİ", "Hande Topaloğlu"), b.k("Genel Müdür Yardımcısı"), ""],
         [b.g("KİŞİ", "Serkan Dumlupınar"), b.k("Lojistik Müdürü"), ""],
         [b.g("KİŞİ", "İrem Kılınçarslan"), b.k("Satın Alma Uzmanı"), ""]],
        "Karar 1: " + b.k("İkinci depo için kira teklifleri toplanacaktır."),
        "Karar 2: Teklifler Hande Topaloğlu tarafından " + b.k("15.12.2026") + " tarihine kadar değerlendirilecektir.",
    ])
    B.append(b)

    # 10) Kira sözleşmesi (PDF): iki gerçek kişi, IBAN
    b = Belge("kira_sozlesmesi.pdf", "Konut kira sözleşmesi (PDF)")
    _pdf(klasor / b.ad, [
        "KİRA SÖZLEŞMESİ",
        "Kiraya Veren: " + b.g("KİŞİ", "Hasan Yıldıztepe") + "  TC: " + b.g("TC", tc("634251987")),
        "Kiracı: " + b.g("KİŞİ", "Gökçe Altınkaynak") + "  TC: " + b.g("TC", tc("401928370")),
        "Kiralanan: " + b.g("ADRES", "Zambak Sokak No: 18 Daire: 6") + " Nilüfer/Bursa",
        "Aylık kira: " + b.k("18.500,00 TL") + ", her ayın 5'inde aşağıdaki hesaba ödenir:",
        "IBAN: " + b.g("IBAN", iban("00064", "0000123987654321")),
        "Kira süresi " + b.k("1 (bir) yıl") + " olup " + b.k("6098 sayılı Türk Borçlar Kanunu") + " hükümleri uygulanır.",
    ], yazar="Hasan Yıldıztepe")
    B.append(b)

    # 11) Banka dekontu (PDF)
    b = Belge("dekont.pdf", "Banka havale dekontu (PDF)")
    _pdf(klasor / b.ad, [
        "HAVALE / EFT DEKONTU",
        "İşlem Tarihi: " + b.k("06.11.2026"),
        "Gönderen: " + b.g("KİŞİ", "GÖKÇE ALTINKAYNAK"),
        "Gönderen IBAN: " + b.g("IBAN", iban("00010", "0000987600112233", gruplu=False)),
        "Alıcı: " + b.g("KİŞİ", "HASAN YILDIZTEPE"),
        "Alıcı IBAN: " + b.g("IBAN", iban("00064", "0000123987654321")),
        "Tutar: " + b.k("18.500,00 TL") + "   Açıklama: " + b.k("Kasım kirası"),
    ])
    B.append(b)

    # 12) İşe giriş muayene formu: sağlık verisi, temiz kopya çıkmamalı
    b = Belge("ise_giris_muayene.docx", "İşe giriş muayene formu, sağlık verisi (Word)", beklenen="kirmizi")
    _docx(klasor / b.ad, [
        "İŞE GİRİŞ / PERİYODİK MUAYENE FORMU",
        "Çalışanın Adı Soyadı: " + b.g("KİŞİ", "Emre Başaran"),
        "Tanı: " + b.g("SAĞLIK", "Hipertansiyon") + ", düzenli ilaç kullanıyor.",
        "Kronik hastalık: Var. Sigara: Günde 10 adet.",
        "Sonuç: Depo işinde çalışmasına engel hâli yoktur. İşyeri Hekimi",
    ])
    B.append(b)

    # 13) Adli sicil kaydı: temiz kopya çıkmamalı
    b = Belge("adli_sicil_kaydi.pdf", "Adli sicil kaydı (PDF)", beklenen="kirmizi")
    _pdf(klasor / b.ad, [
        "ADLİ SİCİL KAYDI",
        "Adı Soyadı: " + b.g("KİŞİ", "Tolga Sezgin") + "   TC: " + b.g("TC", tc("401928374")),
        "Adli sicil kaydı: Bulunmamaktadır.",
        "Bu belge e-Devlet üzerinden alınmıştır.",
    ])
    B.append(b)

    # 14) Sunum (PowerPoint): en iyi müşteriler
    b = Belge("satis_sunumu.pptx", "Satış sunumu, müşteri adları (PowerPoint)")
    _pptx(klasor / b.ad, [
        (b.k("2026 Üçüncü Çeyrek Satış Sonuçları"), [b.k("Ciro bir önceki çeyreğe göre %12 arttı"),
                                                    "Bölge: " + b.k("İç Anadolu")]),
        ("En Çok Alım Yapan Bireysel Müşteriler", [b.g("KİŞİ", "Gamze Yücetürk") + ": 48 sipariş",
                                                    b.g("KİŞİ", "Pınar Erdoğdu") + ": 31 sipariş",
                                                    "İletişim: " + b.g("E-POSTA", posta("pinar.erdogdu"))]),
    ])
    B.append(b)

    # 15) Kargo gönderi formu (fotoğraf, OCR)
    b = Belge("kargo_formu.png", "El terminali kargo formu fotoğrafı (görüntü, OCR)")
    _png(klasor / b.ad, [
        "KARGO GÖNDERİ FORMU",
        "Gönderen: " + b.k("Kuzeyçam Yazılım A.Ş."),
        "Alıcı Adı Soyadı: " + b.g("KİŞİ", "İrem Kılınçarslan"),
        "Alıcı Adresi: " + b.g("ADRES", "Yasemin Sokak No: 21") + " Atakum/Samsun",
        "Alıcı Telefonu: " + b.g("GSM", tel("0538", "245", "90", "16")),
        "Gönderi No: " + b.k("KG-55128840"),
        "Desi: 3   Ücret: 145,00 TL",
    ])
    B.append(b)

    # 16) Sigorta poliçesi (PDF): plaka, şasi, doğum tarihi
    b = Belge("kasko_policesi.pdf", "Kasko poliçesi, plaka ve şasi numaralı (PDF)")
    _pdf(klasor / b.ad, [
        "KASKO SİGORTA POLİÇESİ",
        "Sigorta Şirketi: " + b.k("Güvenkale Sigorta A.Ş.") + "   Poliçe No: " + b.k("KSK-2026-118842"),
        "Sigortalı: " + b.g("KİŞİ", "Hande Topaloğlu") + "   TCKN: " + b.g("TC", tc("298765430")),
        "Doğum Tarihi: " + b.g("DOĞUM", "23.05.1982"),
        "Araç Plakası: " + b.g("PLAKA", "34 KLM 728") + "   Şasi No: " + b.g("ŞASİ", "NMTBA3BE10R" + "123456"),
        "Marka/Model: " + b.k("Fiat Egea 1.4") + "   Model Yılı: 2022",
        "Prim: " + b.k("21.340,00 TL") + "   Vade: " + b.k("01.12.2026 - 01.12.2027"),
    ])
    B.append(b)

    # 17) Aydınlatma metni şablonu: kişisel veri YOK; hiçbir şey silinmemeli (gereksiz silme sınaması)
    b = Belge("aydinlatma_metni.docx", "Aydınlatma metni, kişisel veri yok (Word)")
    _docx(klasor / b.ad, [
        b.k("ÇALIŞAN ADAYLARINA YÖNELİK AYDINLATMA METNİ"),
        b.k("6698 sayılı Kişisel Verilerin Korunması Kanunu") + "nun 10 uncu maddesi uyarınca, veri sorumlusu sıfatıyla "
        + b.k("Anadolu Lojistik A.Ş.") + " olarak sizi bilgilendiririz.",
        "İşlenen veriler: kimlik, iletişim, mesleki deneyim ve eğitim bilgileri.",
        "Hukuki sebep: " + b.k("Kanunun 5 inci maddesinin ikinci fıkrasının (c) bendi") + ".",
        "Haklarınız: Kanunun 11 inci maddesindeki haklarınızı " + b.k("Organize Sanayi Bölgesi 4. Cadde No: 22 Sincan/Ankara")
        + " adresine yazılı olarak iletebilirsiniz.",
        "Saklama süresi: başvurunun sonuçlanmasından itibaren " + b.k("6 ay") + ".",
    ])
    B.append(b)

    # 18) Kamu: vatandaş başvuru dilekçesi (Word)
    b = Belge("vatandas_dilekcesi.docx", "Kamu kurumuna vatandaş dilekçesi (Word)")
    b.g("KİŞİ", "Fatma Gülsever", "FATMA GÜLSEVER")
    _docx(klasor / b.ad, [
        b.k("ÇANKAYA BELEDİYE BAŞKANLIĞINA"),
        "Mahallemizdeki " + b.k("Kardelen Parkı") + " aydınlatmalarının üç haftadır yanmadığını bildirir, gereğini arz ederim.",
        "Tarih: 10.11.2026",
        "FATMA GÜLSEVER",
        "TC Kimlik No: " + b.g("TC", tc("312456788")),
        "Adres: " + b.g("ADRES", "Kardelen Sokak No: 44 Daire: 2") + " Çankaya/Ankara",
        "Tel: " + b.g("GSM", tel("0505", "330", "12", "84")),
    ])
    B.append(b)

    # ---------------------------------------------------------------- zor vakalar (gizli yerler, biçim ve yazım çeşitleri)
    # 19) Excel'in gizli köşeleri: kişi adlı sayfa, gizli sayfa, hücre notu, üst bilgi
    b = Belge("excel_gizli_yerler.xlsx", "Excel: kişi adlı sayfa, gizli sayfa, hücre notu, üst bilgi")
    from openpyxl import Workbook
    from openpyxl.comments import Comment
    wb = Workbook()
    ws = wb.active
    ws.title = b.g("KİŞİ", "Umut Güneşli")
    ws.append(["Görev", "Durum"])
    ws.append([b.k("Stok sayımı"), b.k("Tamamlandı")])
    ws["A2"].comment = Comment("Arayın: " + b.g("GSM", tel("0541", "208", "33", "71")), "yazar")
    ws.oddHeader.center.text = "Hazırlayan: " + b.g("KİŞİ", "Bahar Yıldızeli")
    gz = wb.create_sheet("eski")
    gz.sheet_state = "hidden"
    gz.append(["Ad Soyad", "TC"])
    gz.append([b.g("KİŞİ", "Kemal Sarıgül"), b.g("TC", tc("190283745"))])
    wb.save(klasor / b.ad)
    B.append(b)

    # 20) Word'ün gizli köşeleri: yorum, üst bilgi, metin içinde küçük harfli ad, baş harfli ad
    b = Belge("word_yorum_ustbilgi.docx", "Word: yorum, üst bilgi, küçük harf ve baş harfli ad")
    from docx import Document
    d = Document()
    d.sections[0].header.paragraphs[0].text = "Hazırlayan: " + b.g("KİŞİ", "Nihan Erkoçlu")
    p = d.add_paragraph("Depo devri " + b.k("30.11.2026") + " tarihinde tamamlanacaktır.")
    d.add_comment(p.runs, text="Bunu " + b.g("KİŞİ", "Levent Akçaoğlu") + " onaylasın, cebi "
                  + b.g("GSM", tel("0532", "910", "45", "26")), author="yazar", initials="Y")
    d.add_paragraph("dün " + b.g("KİŞİ", "ayten bozkurtlu") + " ile görüştüm, " + b.k("sevkiyat planı") + " hazır.")
    d.add_paragraph("Son kontrol " + b.g("KİŞİ", "L. Akçaoğlu") + " tarafından yapılacaktır.")
    d.save(klasor / b.ad)
    B.append(b)

    # 21) Sunum konuşmacı notu
    b = Belge("sunum_konusmaci_notu.pptx", "PowerPoint: konuşmacı notunda kişisel veri")
    from pptx import Presentation
    pr = Presentation()
    s = pr.slides.add_slide(pr.slide_layouts[1])
    s.shapes.title.text = b.k("Yeni Bayi Ağı")
    s.placeholders[1].text_frame.text = b.k("Doğu Karadeniz'de üç yeni bayi")
    s.notes_slide.notes_text_frame.text = ("Bayi adayı " + b.g("KİŞİ", "Recep Karadumanlı") + ", cep "
                                           + b.g("GSM", tel("0505", "618", "20", "74")) + ", e-posta "
                                           + b.g("E-POSTA", posta("recep.k", "bayimail.com")))
    pr.save(klasor / b.ad)
    B.append(b)

    # 22) Taranmış PDF (metin katmanı yok, OCR)
    b = Belge("taranmis_sozlesme.pdf", "Taranmış sözleşme sayfası (PDF, yalnız görüntü)")
    from ornek_uret import goruntu, pdf_olustur
    sayfa = goruntu([
        "HİZMET SÖZLEŞMESİ",
        "Hizmet Alan: " + b.k("Kuzeyçam Yazılım A.Ş."),
        "Hizmet Veren: " + b.g("KİŞİ", "Sinan Çelikoğlu"),
        "T.C. Kimlik No: " + b.g("TC", tc("275318641")),
        "Adres: " + b.g("ADRES", "Lavanta Sokak No: 5") + " Merkez/Rize",
        "Sözleşme bedeli: " + b.k("75.000,00 TL"),
    ], boyut=(1240, 1754))
    pdf_olustur(klasor / b.ad, gorseller=[((0, 0, 595, 842), sayfa)])
    B.append(b)

    # 22.b) Taranmış izlem formu, imza bölümlü (30.11.2026): el yazısı adın OCR'ı bozulur ("Hüsevn Karadumn" gibi sözlük
    # dışı yazım); tarihî ad taşıyan yaşayan kişi ("Mehmet Akif …") kurum adı sanılmamalı
    b = Belge("taranmis_izlem_formu.pdf", "Taranmış izlem formu, imza bölümlü (PDF, yalnız görüntü)")
    sayfa = goruntu([
        "KAMU KURUM VE KURULUŞLARI İZLEM FORMU",
        "Ziyaret edilen kurum: " + b.k("Rize İl Gıda Kontrol Laboratuvarı"),
        "Ziyaret tarihi: " + b.k("12.11.2026"),
        "Denetimci        Denetimci        Kurum Yetkilisi",
        b.g("KİŞİ", "Serap Kuvvetli") + "    " + b.g("KİŞİ", "Hüsevn Karadumn") + "    "
        + b.g("KİŞİ", "Mehmet Akif GÜNDOĞAR"),
        b.k("Şube Müdürü"),
    ], boyut=(1240, 1754))
    pdf_olustur(klasor / b.ad, gorseller=[((0, 0, 595, 842), sayfa)])
    B.append(b)

    # 23) WhatsApp sohbet dökümü
    b = Belge("whatsapp_sohbet.txt", "WhatsApp sohbet dışa aktarımı (metin)")
    b.g("KİŞİ", "Deniz Kayalar", "Cansu Ertürk")
    (klasor / b.ad).write_text("\n".join([
        "[11.11.2026 09:14:02] Deniz Kayalar: Günaydın, " + b.k("sevkiyat") + " bugün çıkıyor mu?",
        "[11.11.2026 09:15:40] Cansu Ertürk: Çıkıyor. Şoförün numarası " + b.g("GSM", tel("0536", "702", "18", "55")),
        "[11.11.2026 09:16:05] Deniz Kayalar: Teşekkürler. Teslim adresi " + b.g("ADRES", "Fındık Sokak No: 11")
        + " Akçaabat",
        "[11.11.2026 09:20:31] Cansu Ertürk: Fatura " + b.k("Karadeniz Ambalaj Ltd. Şti.") + " adına kesilecek.",
    ]) + "\n", encoding="utf-8")
    B.append(b)

    # 24) Kart numarası, bitişik IBAN, boşluklu TC, gizlenmeye çalışılmış e-posta, yazıyla doğum tarihi
    b = Belge("yazim_cesitleri.txt", "Yazım çeşitleri: kart no, boşluklu TC, bitişik IBAN, [at] e-posta")
    kart_ham = "45438000" + "1234567"
    kart = kart_ham + str((10 - sum(int(c) if i % 2 else sum(divmod(int(c) * 2, 10))
                                    for i, c in enumerate(kart_ham)) % 10) % 10)
    t = tc("634251986")
    (klasor / b.ad).write_text("\n".join([
        "Ödeme talimatı, müşteri: " + b.g("KİŞİ", "Yasemin Doğantürk"),
        "Kart: " + b.g("KART", " ".join(kart[i:i + 4] for i in range(0, 16, 4))),
        "Kimlik: " + b.g("TC", " ".join([t[:3], t[3:6], t[6:9], t[9:]])),
        "Hesap: " + b.g("IBAN", iban("00046", "0000555666777888", gruplu=False).lower()),
        "E-posta: " + b.g("E-POSTA", "yasemin.dogantürk [at] ornekposta.com".replace("ü", "u")),
        # doğum yeri tarihle birlikte maskelenir (kurallar.RE_DOGUMLU, 26.11.2026): doğum yeri de kişisel veridir
        "Doğum: " + b.g("DOĞUM", "12 Nisan 1994, Trabzon") + " doğumlu",
        "Ev telefonu: " + b.g("TELEFON", tel("0462", "321", "45", "67")),
        "Tutar: " + b.k("3.750,00 TL") + "   Referans: " + b.k("ODM-2026-11-0042"),
    ]) + "\n", encoding="utf-8")
    B.append(b)

    # 25) Kelime anlamlı ve çok parçalı adlar; kalması gereken benzer kelimeler
    b = Belge("adlar_kelime_anlamli.docx", "Kelime anlamlı ve üç parçalı adlar (Word)")
    _docx(klasor / b.ad, [
        "EĞİTİM KATILIM LİSTESİ",
        [["Katılımcı", "Birim"],
         [b.g("KİŞİ", "Deniz Kaya"), b.k("Deniz Ürünleri Satış")],
         [b.g("KİŞİ", "Umut Güneş"), b.k("Güneş Enerjisi Projeleri")],
         [b.g("KİŞİ", "Muhammed Ali Ekinci"), b.k("Ar-Ge")],
         [b.g("KİŞİ", "Rojda Aslan"), b.k("Kalite")],
         [b.g("KİŞİ", "Ayşe Kaya Demirtaş"), b.k("Finans")]],
        "Eğitim " + b.k("Kaya Mahallesi") + " sosyal tesisinde, " + b.k("Bahar Dönemi") + " programı kapsamında yapıldı.",
    ])
    B.append(b)

    # 26) Virgülle ayrılmış, tırnaklı CSV
    b = Belge("abone_listesi.csv", "Abone listesi, virgüllü ve tırnaklı CSV")
    satir = ['"Abone No","Ad Soyad","Adres","Telefon"']
    for no, ad, adr, t in [("AB-7712", "Hülya Demirkıran", "Erik Sokak No: 2, Daire 4", tel("0544", "120", "98", "31")),
                           ("AB-7713", "Cengiz Tatlıdil", "Ceviz Sokak No: 15", tel("0545", "77", "12", "903"))]:
        satir.append(",".join(f'"{x}"' for x in [b.g("ABONE", no), b.g("KİŞİ", ad), b.g("ADRES", adr), b.g("GSM", t)]))
    (klasor / b.ad).write_text("\n".join(satir) + "\n", encoding="utf-8")
    B.append(b)
    return B


# ------------------------------------------------------------------ çıktı okuma ve karşılaştırma
def _katla(s: str) -> str:
    s = s.replace("İ", "i").replace("I", "ı").lower()
    for a, b in zip("çğıöşüâî", "cgiosuai"):
        s = s.replace(a, b)
    return re.sub(r"[\s_]+", " ", s)


def _rakam(s: str) -> str:
    """Rakamlar arasındaki ayırıcıları kaldırır: 0532 418 27 63 → 05324182763."""
    return re.sub(r"(?<=\d)[\s.\-/()]+(?=\d)", "", s)


def cikti_metni(yol: Path) -> str:
    """Çıktı dosyasındaki bütün yazı: zip biçimlerinde her XML parçası (etiket hem silinip hem boşluğa çevrilip),
    PDF'te sayfa metni, belge özellikleri ve ek adları; görüntüde OCR."""
    u = yol.suffix.lower()
    parca = [yol.name]
    if u in (".docx", ".xlsx", ".xlsm", ".pptx"):
        with zipfile.ZipFile(yol) as z:
            for ad in z.namelist():
                if ad.endswith((".xml", ".rels")):
                    x = z.read(ad).decode("utf-8", "replace")
                    parca += [html.unescape(re.sub(r"<[^>]+>", "", x)), html.unescape(re.sub(r"<[^>]+>", " ", x))]
    elif u == ".pdf":
        import pypdfium2 as pdfium
        d = pdfium.PdfDocument(str(yol))
        try:
            parca += [d[i].get_textpage().get_text_range() for i in range(len(d))]
            parca += [str(v) for v in d.get_metadata_dict().values()]
            parca += [d.get_attachment(i).name for i in range(d.count_attachments())]
        finally:
            d.close()
    elif u in (".png", ".jpg", ".jpeg", ".tif", ".tiff"):
        from PIL import Image
        import belge
        parca.append(str(belge.ocr(Image.open(yol))))
    else:
        ham = yol.read_bytes()
        for kod in ("utf-8-sig", "cp1254"):
            try:
                parca.append(ham.decode(kod))
                break
            except UnicodeDecodeError:
                continue
    return "\n".join(parca)


def karsilastir(b: Belge, metin: str) -> tuple:
    """(sızan [(tür, değer)], silinen [değer]). Ad ve adres katlanmış metinde, sayılar ayırıcısız aranır."""
    kat, rak = _katla(metin), _rakam(metin)
    sizan = []
    for tur, d in b.gizli:
        if tur in ("TC", "IBAN", "GSM", "TELEFON", "KART"):
            hedef = _rakam(d).replace(" ", "")
            if tur == "IBAN":
                hedef = hedef[-12:]          # son 12 hane yeter; "TR" ve kontrol hanesi biçime göre değişir
            if hedef and hedef in rak.replace(" ", ""):
                sizan.append((tur, d))
        elif tur == "KİŞİ":
            # tam ad aranır; soyad tek başına da aranır, ama kalması gereken bir ifadede geçiyorsa (Kaya Mahallesi) aranmaz
            tam = _katla(d.replace("_", " "))
            soyad = tam.split()[-1]
            kalan = " ".join(_katla(x) for x in b.kalsin)
            if tam in kat or (not re.search(r"(?<![a-z])" + re.escape(soyad) + r"(?![a-z])", kalan)
                              and re.search(r"(?<![a-z])" + re.escape(soyad) + r"(?![a-z])", kat)):
                sizan.append((tur, d))
        elif _katla(d) in kat:
            sizan.append((tur, d))
    silinen = [d for d in b.kalsin if _katla(d) not in kat]
    return sizan, silinen


def olc(klasor: Path, ayrinti=False) -> dict:
    girdi, temiz = klasor / "belgeler", klasor / "temiz"
    temiz.mkdir(parents=True, exist_ok=True)
    for f in temiz.iterdir():
        if f.is_file():
            f.unlink()
    belgeler = belgeleri_uret(girdi)        # program yüklenince ağ işlevleri kapanır; üretim (reportlab) önce yapılır
    import tarama as T
    sonuc, tur_say, tur_sizan = [], Counter(), Counter()
    t0 = time.perf_counter()
    for b in belgeler:
        once = set(temiz.iterdir())
        r = T.isle(girdi / b.ad, cikis=temiz)
        yeni = [f for f in temiz.iterdir() if f not in once]
        durum = r.get("durum")
        kayit = {"belge": b.ad, "tur": b.tur_aciklama, "beklenen": b.beklenen, "durum": durum, "sinif": r.get("sinif"),
                 "gizli": len(b.gizli), "sizan": [], "kalsin": len(b.kalsin), "silinen": []}
        if durum in ("tamam", "kismi") and yeni:
            metin = "\n".join(cikti_metni(f) for f in yeni)
            sizan, silinen = karsilastir(b, metin)
            kayit["sizan"], kayit["silinen"] = sizan, silinen
            for tur, _ in b.gizli:
                tur_say[tur] += 1
            for tur, _ in sizan:
                tur_sizan[tur] += 1
            kayit["sonuc"] = "kırmızı bekleniyordu" if b.beklenen == "kirmizi" else ("sızıntı" if sizan else "temiz")
        elif durum == "kirmizi":
            kayit["sonuc"] = "doğru engel" if b.beklenen != "maskele" else "gereksiz engel"
        else:
            kayit["sonuc"] = f"üretilmedi ({durum})"
        sonuc.append(kayit)
    ozet = {
        "surum": T.SURUM, "tarih": time.strftime("%Y-%m-%d"), "sure_sn": round(time.perf_counter() - t0, 1),
        "belge": len(sonuc), "sizinti_olan_belge": sum(1 for k in sonuc if k["sizan"]),
        "sizan_deger": sum(len(k["sizan"]) for k in sonuc),
        "maskelenmesi_gereken": sum(tur_say.values()),
        "gereksiz_silinen": sum(len(k["silinen"]) for k in sonuc), "kalmasi_gereken": sum(k["kalsin"] for k in sonuc),
        "tur": {t: {"deger": n, "sizan": tur_sizan[t]} for t, n in sorted(tur_say.items())},
        "belgeler": sonuc,
    }
    (klasor / "olcum.json").write_text(json.dumps(ozet, ensure_ascii=False, indent=1), encoding="utf-8")
    return ozet


def yazdir(o: dict, ayrinti=False):
    print(f"Kişisel Veri Maskeleme {o['surum']} · açık sınama seti · {o['belge']} belge · {o['sure_sn']} sn\n")
    print(f"{'Belge':28} {'Durum':10} {'Sonuç':22} {'Sızan':>6} {'Silinen':>8}")
    for k in o["belgeler"]:
        print(f"{k['belge'][:28]:28} {str(k['durum'])[:10]:10} {k['sonuc'][:22]:22} "
              f"{len(k['sizan']):>3}/{k['gizli']:<3}{len(k['silinen']):>4}/{k['kalsin']}")
        if ayrinti:
            for tur, d in k["sizan"]:
                print(f"      SIZAN {tur}: {d}")
            for d in k["silinen"]:
                print(f"      SİLİNEN: {d}")
    print("\nTür bazında (temiz kopyası çıkan belgelerde):")
    for t, v in o["tur"].items():
        print(f"  {t:8} {v['deger']:>3} değer, {v['sizan']} sızan")
    print(f"\nToplam: {o['maskelenmesi_gereken']} değerden {o['sizan_deger']} sızan · "
          f"{o['kalmasi_gereken']} korunacak ifadeden {o['gereksiz_silinen']} silinen")


def main():
    if sys.platform == "win32":
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="Kişisel Veri Maskeleme açık sınama seti")
    ap.add_argument("--hedef", type=Path, default=Path(tempfile.gettempdir()) / "kvkk-tarama-sinama-seti")
    ap.add_argument("--ayrinti", action="store_true")
    a = ap.parse_args()
    o = olc(a.hedef, a.ayrinti)
    yazdir(o, a.ayrinti)
    print(f"\nAyrıntı: {a.hedef / 'olcum.json'}")
    sys.exit(1 if o["sizan_deger"] or any(k["sonuc"] in ("gereksiz engel", "kırmızı bekleniyordu")
                                          or k["sonuc"].startswith("üretilmedi") for k in o["belgeler"]) else 0)


if __name__ == "__main__":
    main()
