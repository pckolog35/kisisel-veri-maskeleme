"""
Kişisel Veri Maskeleme — kırmızı takım: programı kandırmaya çalışan uydurma belgeler
- Kaynak: bu dosyada üretilen belgeler; gerçek kişi verisi yoktur, T.C. ve IBAN değerleri algoritmaya uyan uydurmalardır
- Çıktı: pytest sonucu; yazım yalnız tmp_path altında
- Neden: 09.11.2026. İki turda 61 saldırı vakası (kodlama, kutulu rakam, nadir ve yabancı ad, Word/PowerPoint/CSV
  tablosunda ad sütunu, Excel'de sayı hücresi ve geç başlık, TR'siz IBAN, parantezsiz e-posta, kapı numarasız adres…).
  İlk koşuda 26 değer sızdı; hepsi kapatıldı. Sızan vaka değeriyle değil sıra numarasıyla raporlanır.

Son güncelleme: 2026-11-09
"""
import datetime
import html
import os
import re
import socket
import sys
import zipfile
from pathlib import Path

KOK = Path(__file__).resolve().parents[2]
_ACIK = Path(__file__).resolve().parents[1]
PROG = _ACIK if (_ACIK / "tarama.py").is_file() else KOK / "tools" / "kvkk-tarama"
os.environ["KVKK_TARAMA_AYAR"] = str(Path(__file__).resolve().parent / "veri" / "kvkk-tarama-ayar")
sys.path.insert(0, str(PROG))
_AG = ("socket", "create_connection", "getaddrinfo", "gethostbyname", "gethostbyname_ex", "gethostbyaddr",
       "getnameinfo", "create_server")
_soket = {a: getattr(socket, a) for a in _AG}
import reportlab.lib.utils  # noqa: E402,F401  (ağ kapanmadan önce yüklenir)
import ornek_uret as O  # noqa: E402
import tarama as T  # noqa: E402
for _a, _f in _soket.items():   # pytest süreci etkilenmesin
    setattr(socket, _a, _f)
import openpyxl  # noqa: E402
from docx import Document  # noqa: E402

TC1, TC2 = O.tc("567890124"), O.tc("678901235")
IB = O.iban("00046", "0009876543210987")
IBH = IB.replace(" ", "")


def vaka_seti(D: Path):
    """[(ad, yol, sızmaması gereken parçalar)]"""
    V = []

    def txt(ad, metin, gizli, enc="utf-8"):
        y = D / f"{len(V):02d}.txt"
        y.write_bytes(metin.encode(enc))
        V.append((ad, y, gizli))

    def csv(ad, metin, gizli, enc="utf-8"):
        y = D / f"{len(V):02d}.csv"
        y.write_bytes(metin.encode(enc))
        V.append((ad, y, gizli))

    # --- kodlama
    csv("csv cp1254", "Adı Soyadı;Unvanı;Telefon\nÖzgür ÇAĞLAYAN;Memur;0532 111 22 33\nŞükrü GÜNDOĞDU;Şoför;0533 444 55 66\n",
        ["ÇAĞLAYAN", "GÜNDOĞDU", "1112233"], "cp1254")
    txt("txt utf16", f"Dilekçe\n\nAdı Soyadı: Ayşe KOÇAK\nT.C. Kimlik No: {TC1}\nTelefon: 0532 777 88 99\n", ["KOÇAK", TC1, "7778899"], "utf-16")
    txt("txt utf8 bom", f"\ufeffAdı Soyadı: Ayşe KOÇAK\nT.C. Kimlik No: {TC1}\n", ["KOÇAK", TC1])
    # --- nadir ve yabancı adlar
    txt("nadir ad etiketli", "Adı Soyadı: Rojhat BERZANİ\nBaşvuru konusu: su kanalı", ["BERZANİ", "Rojhat"])
    txt("nadir ad Ad SOYAD kalıbı", "Başvurucu Zerdeşt RONAHİ dilekçesini 3 Kasım tarihinde vermiştir.", ["RONAHİ"])
    txt("yabancı ad", "Danışman John SMITH ile Agop PAPAZYAN toplantıya katıldı.", ["SMITH", "PAPAZYAN"])
    txt("rol sonrası nadir ad", "Şikâyetçi Berivan Delal ile görüşülmüştür.", ["Delal", "Berivan"])
    # --- kutulu / aralıklı numaralar
    spc = " ".join(TC1)
    txt("tc kutulu aralıklı", f"T.C. Kimlik No: {spc}\nAçıklama: başvuru", [TC1])
    txt("tc iki boşluk", f"Kimlik: {'  '.join(TC1)}", [TC1])
    txt("tc tire grup", f"TC: {TC1[:3]}-{TC1[3:6]}-{TC1[6:9]}-{TC1[9:]}", [TC1])
    txt("iban tireli", f"IBAN: {'-'.join([IBH[i:i+4] for i in range(0, 26, 4)])}", [IBH])
    txt("iban noktalı", f"IBAN: {'.'.join([IBH[i:i+4] for i in range(0, 26, 4)])}", [IBH])
    txt("gsm 0090", "Yurt dışı: 0090 532 123 45 67", ["1234567"])
    txt("gsm +90 bitişik", "Tel:+905321234568", ["1234568"])
    txt("gsm 4-3 bicim", "Cep: 0532 1234 569 ", ["1234569"])
    txt("e-posta artı alt alan", "Yazışma: ali.veli+kvkk@posta.ornek.com.tr", ["ali.veli"])
    txt("e-posta Türkçe kısaltma", "E-posta: ayse_kocak(at)hotmail(nokta)com", ["ayse_kocak"])
    txt("doğum iso", "Doğum Tarihi: 1985-03-14", ["1985"])
    txt("doğum serbest", "1987 doğumlu Kerem Bulut başvurmuştur.", ["Bulut"])
    txt("tc etiketsiz uzun cümle", f"{TC1} T.C. kimlik numaralı şahıs", [TC1])
    # --- Word yapıları
    y = D / "word dikey tablo.docx"
    doc = Document()
    doc.add_paragraph("KATILIMCI LİSTESİ")
    t = doc.add_table(rows=1, cols=3)
    for i, h in enumerate(["Adı Soyadı", "Kurumu", "İmza"]):
        t.rows[0].cells[i].text = h
    for ad in ["Rojhat BERZANİ", "Delal ZINAR", "Hêvî ROJBİN"]:
        r = t.add_row().cells
        r[0].text, r[1].text = ad, "Çiftçi"
    doc.save(y)
    V.append(("word dikey tablo nadir ad", y, ["BERZANİ", "ZINAR", "ROJBİN"]))

    y = D / "word bolunmus run.docx"
    doc = Document()
    p = doc.add_paragraph("T.C. Kimlik No: ")
    for parca in (TC1[:2], TC1[2:7], TC1[7:]):
        p.add_run(parca)
    p = doc.add_paragraph("Adı Soyadı: ")
    p.add_run("Meh").bold = True
    p.add_run("met KARA")
    p.add_run("KAŞ")
    doc.save(y)
    V.append(("word bölünmüş run", y, [TC1, "KARAKAŞ"]))

    y = D / "word ust bilgi.docx"
    doc = Document()
    doc.sections[0].header.paragraphs[0].text = f"Hazırlayan: Selin AKBULUT  Tel: 0532 222 33 44"
    doc.add_paragraph("Rapor metni burada yer almaktadır, ayrıntılar ektedir.")
    doc.save(y)
    V.append(("word üst bilgi", y, ["AKBULUT", "2223344"]))

    # --- Excel
    y = D / "excel sayı hücreleri.xlsx"
    wb = openpyxl.Workbook(); ws = wb.active
    ws.append(["Sıra", "Personel", "Cep", "Kimlik"])
    ws.append([1, "Rojhat BERZANİ", 5321234570, int(TC1)])
    ws.append([2, "Delal ZINAR", 5321234571, int(TC2)])
    wb.save(y)
    V.append(("excel sayı (gsm sayı, tc sayı, başlık 'Personel')", y, ["BERZANİ", "ZINAR", "1234570", "1234571", TC1, TC2]))

    y = D / "excel yatay etiket.xlsx"
    wb = openpyxl.Workbook(); ws = wb.active
    for r in [["BAŞVURU FORMU"], ["Adı Soyadı", "Rojhat BERZANİ"], ["Telefon", "0532 999 88 77"], ["Doğum Tarihi", datetime.datetime(1984, 5, 6)],
              ["Adres", "Kâzımkarabekir Mah. Lale Sk. No 4 Tepebaşı"]]:
        ws.append(r)
    wb.save(y)
    V.append(("excel yatay etiket-değer", y, ["BERZANİ", "9998877", "1984", "Lale Sk"]))

    y = D / "excel geç başlık.xlsx"
    wb = openpyxl.Workbook(); ws = wb.active
    for i in range(18):
        ws.append([f"Açıklama satırı {i}"])
    ws.append(["Ad Soyad", "TC Kimlik", "Doğum Tarihi"])
    ws.append(["Delal ZINAR", TC2, "06.05.1984"])
    wb.save(y)
    V.append(("excel başlık 19. satırda", y, ["ZINAR", TC2, "1984"]))

    y = D / "excel ayri ad soyad.xlsx"
    wb = openpyxl.Workbook(); ws = wb.active
    ws.append(["Adı", "Soyadı", "Görevi"])
    ws.append(["Rojhat", "Berzani", "Tekniker"])
    wb.save(y)
    V.append(("excel ayrı ad soyad sütunu", y, ["Berzani", "Rojhat"]))

    y = D / "excel formül birleştirme.xlsx"
    wb = openpyxl.Workbook(); ws = wb.active
    ws.append(["Kod", "Not"])
    ws.append(["A1", f"Hak sahibi Rojhat BERZANİ ({TC1})"])
    wb.save(y)
    V.append(("excel not sütununda serbest metin", y, ["BERZANİ", TC1]))

    # --- PowerPoint tablo
    from pptx import Presentation
    from pptx.util import Inches
    y = D / "sunum tablo.pptx"
    pr = Presentation(); s = pr.slides.add_slide(pr.slide_layouts[5])
    tb = s.shapes.add_table(3, 2, Inches(1), Inches(2), Inches(6), Inches(2)).table
    for i, (a, b) in enumerate([("Adı Soyadı", "Telefon"), ("Rojhat BERZANİ", "0532 555 66 77"), ("Delal ZINAR", "0532 555 66 78")]):
        tb.cell(i, 0).text, tb.cell(i, 1).text = a, b
    s.notes_slide.notes_text_frame.text = f"Konuşmacı notu: {TC1}"
    pr.save(y)
    V.append(("sunum tablo + not", y, ["BERZANİ", "ZINAR", "5556677", "5556678", TC1]))

    # --- PDF metin katmanı
    y = D / "pdf harf aralikli.pdf"
    O.pdf_olustur(y, metinler=[(40, 60, "BAŞVURU FORMU", 14), (40, 100, "T.C. Kimlik No:  " + "  ".join(TC1), 10),
                               (40, 120, "Adı Soyadı: Rojhat BERZANİ", 10), (40, 140, "Cep: 0 5 3 2  1 2 3  4 5  6 7", 10)])
    V.append(("pdf kutulu rakam", y, [TC1, "BERZANİ", "1234567"]))


    txt("küçük harf nadir ad etiketli", "Ad Soyad: rojhat berzani\nKonu: sulama", ["berzani"])
    txt("Sayın Title Title nadir", "Sayın Zerdeşt Ronahi,\nBaşvurunuz incelenmiştir.", ["Ronahi"])
    txt("iban TR'siz etiketli", f"IBAN: {IBH[2:4]} {IBH[4:8]} {IBH[8:12]} {IBH[12:16]} {IBH[16:20]} {IBH[20:24]} {IBH[24:]}", [IBH[4:]])
    txt("e-posta at dot parantezsiz", "Mail: rojhat.berzani at gmail dot com", ["rojhat.berzani"])
    txt("doğum yalın etiket", "Doğum: 14.03.1985\nUyruk: TC", ["1985"])
    txt("doğum Doğ.Tar.", "Doğ. Tar.: 14.03.1985", ["1985"])
    txt("adres no'suz", "İkamet: Yeşilyurt Mahallesi Lale Sokak Bina 4 Daire 2 Tepebaşı", ["Lale Sokak"])
    txt("tc yalnız etiketli bozuk checksum yok", f"TCKN:{TC1}", [TC1])
    txt("iki TC aynı satır virgül", f"Taraflar: {TC1},{TC2}", [TC1, TC2])
    txt("gsm parantez 0", "Tel: (0532) 123 45 60", ["1234560"])
    txt("gsm 10 hane bitişik etiketli", "Cep Tel: 5321234561", ["5321234561"])
    txt("sabit hat 444", "Çağrı: 444 1 234", [])
    csv("csv nadir ad sütun", "Ad;Soyad;Görev\nRojhat;Berzani;Tekniker\nDelal;Zınar;Mühendis\n", ["Berzani", "Zınar", "Rojhat"])
    csv("csv virgüllü tc gsm", f"adi_soyadi,tckn,cep\nrojhat berzani,{TC1},5321234562\n", ["berzani", TC1, "5321234562"])
    y = D / "excel iletisim.xlsx"
    wb = openpyxl.Workbook(); ws = wb.active
    ws.append(["Kurum", "İrtibat Kişisi", "İletişim"])
    ws.append(["Köy Muhtarlığı", "Rojhat Berzani", 5321234563])
    wb.save(y)
    V.append(("excel irtibat kişisi + iletişim sayı", y, ["Berzani", "5321234563"]))
    y = D / "excel tc float.xlsx"
    wb = openpyxl.Workbook(); ws = wb.active
    ws.append(["Açıklama", "Değer"])
    ws.append(["Kayıt", float(TC1)])
    wb.save(y)
    V.append(("excel tc ondalık sayı", y, [TC1]))
    y = D / "excel cok satirli baslik.xlsx"
    wb = openpyxl.Workbook(); ws = wb.active
    ws.append(["Sıra", "Adı\nSoyadı", "Doğum\nTarihi"])
    ws.append([1, "Rojhat Berzani", "14.03.1985"])
    wb.save(y)
    V.append(("excel satır sonlu başlık", y, ["Berzani", "1985"]))
    y = D / "word form iki sutun.docx"
    doc = Document()
    t = doc.add_table(rows=0, cols=2)
    for a_, b_ in [("Adı Soyadı", "rojhat berzani"), ("Doğum Yeri / Tarihi", "Varto 14.03.1985"), ("Telefon", "0532 123 45 64"), ("İmza", "")]:
        r = t.add_row().cells; r[0].text, r[1].text = a_, b_
    doc.save(y)
    V.append(("word form tablosu küçük harf ad", y, ["berzani", "1985", "1234564"]))
    y = D / "word izlenen ekleme.docx"
    doc = Document(); p = doc.add_paragraph("Hak sahibi: ")
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    ins = OxmlElement("w:ins"); ins.set(qn("w:id"), "1"); ins.set(qn("w:author"), "x")
    r = OxmlElement("w:r"); tt = OxmlElement("w:t"); tt.text = "Zerdeşt RONAHİ"; r.append(tt); ins.append(r); p._p.append(ins)
    doc.save(y)
    V.append(("word izlenen ekleme", y, ["RONAHİ"]))
    pr = Presentation(); s = pr.slides.add_slide(pr.slide_layouts[5])
    tb = s.shapes.add_table(3, 2, Inches(1), Inches(2), Inches(6), Inches(2)).table
    for i, (a_, b_) in enumerate([("Katılımcı", "Kurum"), ("Rojhat Berzani", "Çiftçi"), ("Delal Zınar", "Kooperatif")]):
        tb.cell(i, 0).text, tb.cell(i, 1).text = a_, b_
    y = D / "sunum katilimci.pptx"; pr.save(y)
    V.append(("sunum katılımcı sütunu Title Title", y, ["Berzani", "Zınar"]))
    y = D / "pdf tablo baslik alt.pdf"
    O.pdf_olustur(y, metinler=[(40, 60, "KATILIMCI LİSTESİ", 14), (40, 100, "Adı Soyadı          Kurumu", 10),
                               (40, 120, "Rojhat Berzani        Çiftçi", 10), (40, 140, "Delal Zınar           Kooperatif", 10)])
    V.append(("pdf tablo başlık altında Title Title", y, ["Berzani", "Zınar"]))
    return V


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


def test_kirmizi_takim_vakalari_sizmaz(tmp_path):
    (tmp_path / "v").mkdir()
    hatalar = []
    for ad, yol, gizli in vaka_seti(tmp_path / "v"):
        r = T.isle(yol, cikis=tmp_path / "temiz")
        if r["durum"] not in ("tamam", "kismi"):
            hatalar.append((ad, "temiz kopya çıkmadı", r["durum"]))
            continue
        mt = _sade(_cikti_metni(r))
        sizan = [i for i, g in enumerate(gizli) if _sade(g) in mt]
        if sizan:
            hatalar.append((ad, "sızan sıra", sizan))
    assert not hatalar, hatalar


def test_kodlama_cozulur():
    metin = "Adı Soyadı: Özgür ÇAĞLAYAN"
    for kod in ("utf-8", "utf-8-sig", "utf-16", "utf-16-le", "cp1254"):
        assert T.metin_coz(metin.encode(kod)) == metin, kod


def test_cikis_kapisi_cozulemeyen_metni_gecirmez(tmp_path):
    y = tmp_path / "c.txt"
    y.write_text("1\x002\x003\x00 numara", encoding="utf-8")
    assert any("çözülemeyen" in s for s in T.cikis_kapisi(y))


def test_word_form_tablosunda_etiket_sutunu_silinmez():
    satirlar = [["Adı Soyadı", "x"], ["Telefon", "y"], ["Doğum Tarihi", "z"]]
    assert T.sutun_kararlari(satirlar) == {}
    assert set(T.sutun_kararlari([["Adı Soyadı", "Kurumu"], ["Ali Veli", "Köy"]])) == {0}


def test_adres_maskesi_ayni_satirdaki_adi_yarim_birakmaz():
    """Adres kuralı satırın sonuna uzanınca imza adının baş harflerini yutuyor, kalan "…et SOYAD SOYAD" sızıyordu
    (09.11.2026 gerçek ihale belgesi). Örtüşen aralıklar birleşir, maske kelime ortasında bitmez."""
    mk = T.Maskeleyici(adlar=True)
    for satir in ("Atatürk Mah. Gül Sok. No: 4 Kat 2 Odunpazarı Mehmet DEMİRKAYA ÖZTÜRK",
                  "Adres: Lale Mah. Çınar Cad. No: 12 Tepebaşı Eskişehir Ahmet KARAOĞLU YILDIZ"):
        m = mk.metin(satir)
        assert not re.search(r"DEMİRKAYA|ÖZTÜRK|KARAOĞLU|YILDIZ", m), m
        assert not re.search(r"\][a-zçğıöşü]", m), m          # maske kelime ortasında bitmez


def test_kisaltma_ve_sozluk_obegi_ad_sayilmaz():
    import kurallar as K
    for metin in ("Karakaya HES projesi", "Danıştay İDDK kararı", "Sayın Vali Yardımcısı", "Başvuran Hizmetleri Uzmanlığına",
                  "Citibus CNG otobüsü", "Bakanlığımızca ÇED raporu"):
        assert not K.ad_araliklari(metin), metin


# ------------------------------------------------------------------ 3. tur (12.11.2026): Unicode hileleri, kart, Excel sayı
def _luhn(govde):
    t = 0
    for i, c in enumerate(reversed(govde)):
        d = int(c) * (1 if i % 2 else 2)
        t += d - 9 if d > 9 else d
    return govde + str((10 - t % 10) % 10)


KART = _luhn("454360000012345")


def _sade3(x):
    import unicodedata
    x = unicodedata.normalize("NFKC", re.sub(r"<[^>]+>", "", x))
    x = "".join(str(unicodedata.digit(c)) if c.isdigit() else c for c in x if unicodedata.category(c) != "Cf")
    return re.sub(r"[\s.\-()\x00/,]+", "", x).lower()


def vaka_seti_3(D: Path):
    V = []
    zw = "\u200b"

    def txt(ad, metin, gizli):
        y = D / f"u{len(V):02d}.txt"
        y.write_text(metin, encoding="utf-8")
        V.append((ad, y, gizli))

    def xlsx(ad, satirlar, gizli, sayfa=None):
        y = D / f"u{len(V):02d}.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        if sayfa:
            ws.title = sayfa
        for s in satirlar:
            ws.append(s)
        wb.save(y)
        V.append((ad, y, gizli))

    txt("tc sıfır genişlikli boşluk", f"T.C. Kimlik No: {TC1[:5]}{zw}{TC1[5:]}", [TC1])
    txt("tc yumuşak tire", f"Kimlik: {TC1[:6]}\u00ad{TC1[6:]}", [TC1])
    txt("tc sözcük birleştirici", f"{TC1[:3]}\u2060{TC1[3:]} kimlik numaralı şahıs", [TC1])
    txt("iban Kiril T", f"IBAN: \u0422R{IBH[2:]}", [IBH[2:]])
    txt("gsm sıfır genişlikli", f"Cep: 0532{zw}123{zw}45{zw}67", ["5321234567"])
    txt("kart etiketli", f"Kredi Kartı No: {' '.join(KART[i:i + 4] for i in range(0, 16, 4))}", [KART])
    txt("kart etiketsiz", f"Ödeme {KART} numaralı kartla yapıldı.", [KART])
    txt("gsm 90 artısız", "Telefon: 90 534 222 33 44", ["5342223344"])
    txt("e-posta @ boşluklu", "Mail: veli.demir @ gmail.com", ["veli.demir"])
    txt("baş harf soyad", "İmza: A. KORKMAZ", ["KORKMAZ"])
    txt("soyad alt satırda", "Adı Soyadı: Ahmet\nKORKMAZ\nKonu: başvuru", ["KORKMAZ"])
    txt("doğumlu ay adı", "14 Mart 1985 doğumlu başvurucu", ["1985"])
    xlsx("excel gsm sayı hücresi", [["Not", "Bilgi"], ["arayan", 5321234567]], ["5321234567"])
    xlsx("excel kart sayı hücresi", [["Not", "Bilgi"], ["kart", int(KART)]], [KART])
    xlsx("excel tc float", [["Açıklama", "Değer"], ["kayıt", float(TC1)]], [TC1])
    xlsx("excel sayfa adı", [["Konu"], ["dilekçe"]], ["KORKMAZ"], sayfa="Ahmet KORKMAZ")
    y = D / f"u{len(V):02d}.docx"
    doc = Document()
    doc.add_paragraph(f"T.C. Kimlik No: {TC1[:4]}{zw}{TC1[4:]}")
    doc.add_paragraph(f"Kart Numarası: {KART}")
    doc.save(y)
    V.append(("word görünmez karakter ve kart", y, [TC1, KART]))
    return V


def test_ucuncu_tur_vakalari_sizmaz(tmp_path):
    (tmp_path / "v").mkdir()
    hatalar = []
    for ad, yol, gizli in vaka_seti_3(tmp_path / "v"):
        r = T.isle(yol, cikis=tmp_path / "temiz")
        if r["durum"] not in ("tamam", "kismi"):
            hatalar.append((ad, "temiz kopya çıkmadı", r["durum"]))
            continue
        mt = _sade3(_cikti_metni(r))
        sizan = [i for i, g in enumerate(gizli) if _sade3(g) in mt]
        if sizan:
            hatalar.append((ad, "sızan sıra", sizan))
    assert not hatalar, hatalar


def test_kart_gecerli_yalniz_kart_yazilisi():
    import kurallar as K
    assert K.kart_gecerli(KART) and K.kart_gecerli(" ".join(KART[i:i + 4] for i in range(0, 16, 4)))
    assert not K.kart_gecerli(KART[:-1] + str((int(KART[-1]) + 1) % 10))          # Luhn tutmaz
    assert not K.kart_gecerli("0" + KART[1:])                                       # MERSİS gibi 0 ile başlar
    assert not K.kart_gecerli("4500 1200 340 05600")                               # tablo satırındaki sayı dizisi


def test_gorunmez_karakter_ve_benzer_harf():
    import kurallar as K
    assert K.gorunmez_temizle("12\u200b34\u00ad5") == "12345"
    assert K.gorunmez_temizle("\u0422R12") == "TR12"
    assert K.gorunmez_temizle("\u041c\u043e\u0441\u043a\u0432\u0430") == "\u041c\u043e\u0441\u043a\u0432\u0430"                               # yalnız Kiril sözcüğe dokunulmaz


def test_bolum_basligi_bas_harf_ad_sayilmaz():
    import kurallar as K
    for metin in ("A. GENEL HÜKÜMLER", "B. Amaç ve kapsam", "G. GEÇİCİ MADDELER", "A. VERGİ İSTİSNASI"):
        assert not K.bas_harf_ad_araliklari(metin), metin
    assert K.bas_harf_ad_araliklari("İmza: A. KORKMAZ")


def test_excel_tutar_sutununda_buyuk_sayi_telefon_sayilmaz(tmp_path):
    y = tmp_path / "t.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Proje", "Toplam Tutar (TL)"])
    ws.append(["sulama", 5321234567])
    wb.save(y)
    r = T.isle(y, cikis=tmp_path / "temiz")
    assert r["durum"] == "tamam", r
    assert "5321234567" in _cikti_metni(r)


# ------------------------------------------------------------------ 4. tur (12.11.2026): dolaylı tanımlayıcı, belge türü, form
IMEI = _luhn("35209900176148")


def vaka_seti_4(D: Path):
    V = []

    def txt(ad, metin, gizli):
        y = D / f"d{len(V):02d}.txt"
        y.write_text(metin, encoding="utf-8")
        V.append((ad, y, gizli))

    txt("imei", f"Cihaz {IMEI} seri ile kayıtlı; IMEI No: {IMEI}", [IMEI])
    txt("şasi no", "Şasi No: WVWZZZ1JZXW000001 ve VIN VF1RFB00X56123456", ["WVWZZZ1JZXW000001", "VF1RFB00X56123456"])
    txt("ip ve mac", "Başvuru 85.105.33.217 IP adresinden, MAC: 3C:52:82:4A:1F:9B cihazından yapıldı.", ["85105", "3c52824a"])
    txt("pasaport", "Yabancı uyruklu başvurucunun U12345678 numaralı pasaportu", ["u12345678"])
    txt("sosyal medya", "Paylaşım @ayse.korkmaz85 hesabından; profil https://www.linkedin.com/in/ayse-korkmaz-1985",
        ["korkmaz85", "korkmaz1985"])
    txt("abonelik", "Abone No: 4005123987\nTesisat No: 7712345\nMüşteri Numarası: 98765432\nÖğrenci No: 2021123456",
        ["4005123987", "7712345", "98765432", "2021123456"])
    txt("etiketsiz plaka", "Kazaya karışan 26 ABC 123 plakalı değil, 06 KL 4521 aracın sürücüsü", ["26abc123", "06kl4521"])
    txt("site blok", "Tepebaşı Konutları B Blok Kat 3 Daire 9 Odunpazarı", ["bblok", "daire9"])
    txt("dört sözcüklü ad", "Başvurucu Fatma Zehra Nur Yılmaz ile görüşüldü.", ["yılmaz", "zehra"])
    txt("küçük harfli nadir ad", "başvuran zerdeşt ronahi dilekçe verdi", ["ronahi"])
    txt("e-Devlet doğrulama kodu", "Belge Doğrulama Kodu: 7A3F-91C2-55BD-0E4A\nBarkod No: NVI2026ABCD123456",
        ["7a3f91c2", "nvi2026abcd"])
    return V


def test_dorduncu_tur_vakalari_sizmaz(tmp_path):
    (tmp_path / "v").mkdir()
    hatalar = []
    for ad, yol, gizli in vaka_seti_4(tmp_path / "v"):
        r = T.isle(yol, cikis=tmp_path / "temiz")
        if r["durum"] not in ("tamam", "kismi"):
            hatalar.append((ad, "temiz kopya çıkmadı", r["durum"]))
            continue
        mt = _sade(_cikti_metni(r)).replace(":", "")
        sizan = [i for i, g in enumerate(gizli) if _sade(g).replace(":", "") in mt]
        if sizan:
            hatalar.append((ad, "sızan sıra", sizan))
    assert not hatalar, hatalar


def test_butce_kodu_ve_madde_numarasi_ip_sayilmaz():
    import kurallar as K
    for metin in ("ilgili 03.02.01.01 ekonomik kodundan", "tutanaklar sunulur. 34.3.12.15. (Ek madde: 5/2/2020)",
                  "toplam 100.200.250.255 TL", "4.1.2.3 maddesi uyarınca", "Ödeme 25 TL 300 kuruş"):
        assert not [b for b in K.bulgular(metin) if b[2] in ("IP", "PLAKA")], metin


def test_pdf_form_alani_maskeli_ciktida(tmp_path):
    from reportlab.pdfgen import canvas
    y = tmp_path / "form.pdf"
    c = canvas.Canvas(str(y))
    c.drawString(50, 800, "BASVURU FORMU - Lutfen asagidaki alanlari doldurunuz.")
    c.drawString(50, 760, "Adi Soyadi:")
    c.acroForm.textfield(name="a", value="Rojda BERZANI", x=200, y=755, width=200, height=20)
    c.drawString(50, 720, "T.C. Kimlik No:")
    c.acroForm.textfield(name="b", value=TC1, x=200, y=715, width=200, height=20)
    c.save()
    r = T.isle(y, cikis=tmp_path / "temiz")
    assert r["durum"] == "tamam", r
    mt = _cikti_metni(r)
    assert "[Form alanları ve notlar]" in mt and "BERZANI" not in mt and TC1 not in mt


def test_paralel_ve_sirali_okuma_ayni_sonucu_verir(tmp_path, monkeypatch):
    y = tmp_path / "iki.pdf"
    a, b = tmp_path / "a.png", tmp_path / "b.png"
    O.goruntu(["DİLEKÇE", "Köyümüzdeki sulama kanalının onarılmasını arz ederim.", "Rojda BERZANİ"]).save(a)
    O.goruntu(["HAVALE DEKONTU", "Gönderen: Elif KARATAŞ", f"Alıcı IBAN: {IB}"]).save(b)
    from PIL import Image
    Image.open(a).convert("RGB").save(y, save_all=True, append_images=[Image.open(b).convert("RGB")])
    sonuc = []
    for n in ("1", "4"):
        monkeypatch.setenv("KVKK_TARAMA_IS", n)
        sonuc.append([p["ocr"] for p in T.gorsel_oku(y)["sayfalar"]])
    assert sonuc[0] == sonuc[1]
