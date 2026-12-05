"""
Kişisel Veri Maskeleme — farklı kurum belgeleri ve zor yazım biçimleri (uydurma veri)
- Kaynak: bu dosyada üretilen belgeler; gerçek kişi verisi yoktur, T.C. ve IBAN değerleri algoritmaya uyan uydurmalardır
- Çıktı: pytest sonucu; yazım yalnız tmp_path altında
- Neden: 09.11.2026 genişletme. 16 belge türü (fatura, kira, tapu, bordro, reçete, dekont, şartname…) sınıf ve sızıntı
  yönünden; 30 yazım biçimi (noktalı TC, gizlenmiş e-posta, ay adlı doğum tarihi…) tek tek. İlk koşuda 8 biçim sızdı.

Son güncelleme: 2026-11-09
"""
import html
import os
import re
import socket
import sys
import zipfile
from pathlib import Path

import pytest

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
from PIL import ImageFilter  # noqa: E402

TC1, TC2, TC3 = O.tc("123456780"), O.tc("234567891"), O.tc("345678902")
IB1, IB2 = O.iban("00062", "0001234567890123"), O.iban("00015", "0007654321098765")


def belge_seti(d: Path):
    """[(ad, yol, beklenen_sinif, gizli_degerler, kalmasi_gerekenler)]"""
    s = []

    def ekle(ad, yol, sinif, gizli, kalan=()):
        s.append((ad, yol, sinif, gizli, kalan))

    # 1 e-arşiv fatura (metinli PDF), alıcı gerçek kişi
    y = d / "fatura.pdf"
    O.pdf_olustur(y, metinler=[(40, 60, "e-ARŞİV FATURA", 16), (40, 100, "Satıcı: Doğu Kırtasiye Ltd. Şti.  VKN: 1234567890", 10),
                               (40, 120, "Sayın Kemal ÖZTÜRK", 10), (40, 140, f"TCKN: {TC1}", 10),
                               (40, 160, "Adres: Yenimahalle Mah. Gül Sok. No: 12 Daire 4 Odunpazarı / Eskişehir", 10),
                               (40, 180, "E-Posta: kemal.ozturk@gmail.com", 10),
                               (40, 220, "A4 Fotokopi Kağıdı 10 koli   2.450,00 TL", 10), (40, 240, "KDV %20   490,00 TL", 10),
                               (40, 260, "Genel Toplam   2.940,00 TL", 10)])
    ekle("fatura", y, None, ["ÖZTÜRK", TC1, "kemal.ozturk", "Gül Sok"], ["Fotokopi", "2.940,00"])

    # 2 kira sözleşmesi (Word)
    y = d / "kira.docx"
    O.docx_yaz(y, ["KİRA SÖZLEŞMESİ", f"Kiraya veren: Hatice KARABULUT, T.C. Kimlik No: {TC2}",
                   f"Kiracı: Serkan DEMİRCİ, T.C. Kimlik No: {TC3}, Tel: 0532 418 77 25",
                   "Kiralanan: Cumhuriyet Mah. Çınar Cad. No: 7 Daire 3 Tepebaşı / Eskişehir",
                   f"Aylık kira bedeli 15.000 TL olup her ayın 5'inde {IB1} numaralı hesaba yatırılır.",
                   "Sözleşme süresi 1 (bir) yıldır."])
    ekle("kira sözleşmesi", y, None, ["KARABULUT", "DEMİRCİ", TC2, TC3, "418 77 25", IB1.replace(" ", ""), "Çınar Cad"],
         ["15.000 TL", "1 (bir) yıldır"])

    # 3 özgeçmiş (Word)
    y = d / "ozgecmis.docx"
    O.docx_yaz(y, ["ÖZGEÇMİŞ", "Adı Soyadı: Elif YAVUZ", "Doğum Tarihi: 14.03.1991", "Medeni Durumu: Evli",
                   "Adres: Vişnelik Mah. Lale Sok. No: 3 Odunpazarı / Eskişehir", "Cep: 0544 217 39 80",
                   "E-posta: elifyavuz91@hotmail.com", "Eğitim: Atatürk Üniversitesi İktisat Bölümü (2013)",
                   "Deneyim: 2014-2020 muhasebe uzmanı"])
    ekle("özgeçmiş", y, None, ["YAVUZ", "14.03.1991", "217 39 80", "elifyavuz91", "Lale Sok"], ["İktisat Bölümü"])

    # 4 bordro (Excel), sendika kesintisi sütunu
    y = d / "bordro.xlsx"
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Adı Soyadı", "T.C. Kimlik No", "Brüt Ücret", "Sendika Aidatı", "Net Ödenen", "IBAN"])
    ws.append(["Mustafa AKIN", TC1, 42000, 350, 33100, IB1])
    ws.append(["Zeynep ÇELİK", TC2, 39000, 0, 30800, IB2])
    wb.save(y)
    ekle("bordro", y, "SARI", ["AKIN", "ÇELİK", TC1, TC2, IB1.replace(" ", ""), IB2.replace(" ", "")])

    # 5 tapu kaydı (metinli PDF)
    y = d / "tapu.pdf"
    O.pdf_olustur(y, metinler=[(40, 60, "TAPU KAYIT BELGESİ", 14), (40, 100, "İl/İlçe: Eskişehir / Mihalgazi   Mahalle: Sazova", 10),
                               (40, 120, "Ada: 1452  Parsel: 18  Yüzölçümü: 1.250,00 m²  Nitelik: Tarla", 10),
                               (40, 140, f"Malik: Hüseyin KORKMAZ (TC: {TC3})  Hisse: Tam", 10),
                               (40, 160, "Edinme sebebi: Satış  Tarih: 12.05.2014", 10)])
    ekle("tapu", y, None, ["KORKMAZ", TC3], ["Ada: 1452", "Tarla"])

    # 6 e-posta çıktısı (txt)
    y = d / "eposta.txt"
    y.write_text("Kimden: Burak Şahin <burak.sahin@yandex.com>\nKime: bilgi@ornek.gov.tr\nKonu: Proje başvurusu\n\n"
                 "Merhaba, başvurumuzla ilgili bilgi almak istiyorum. Bana 0555 301 22 64 numarasından ulaşabilirsiniz.\n"
                 "Saygılarımla,\nBurak Şahin\n", encoding="utf-8")
    ekle("e-posta", y, None, ["Şahin", "burak.sahin", "301 22 64"], ["bilgi@ornek.gov.tr", "Proje başvurusu"])

    # 7 toplantı tutanağı (Word): personel adı kalır, dış katılımcı silinir
    y = d / "tutanak.docx"
    O.docx_yaz(y, ["TOPLANTI TUTANAĞI", "Tarih: 04.11.2026", "Katılımcılar: Selim KARAOĞLU (Başkan Yardımcısı), "
                   "Mehmet Ali KARAKAYA (Uzman), Gülsüm TEKİN (Kooperatif Başkanı)",
                   "Gündem: 2027 yılı sulama projelerinin önceliklendirilmesi.", "Karar: Ön değerlendirme 15 gün içinde tamamlanacaktır."])
    ekle("toplantı tutanağı", y, "YEŞİL", ["TEKİN"], ["KARAOĞLU", "sulama projelerinin"])

    # 8 adli sicil kaydı → KIRMIZI
    y = d / "adli-sicil.pdf"
    O.pdf_olustur(y, metinler=[(40, 60, "ADLİ SİCİL KAYDI", 14), (40, 100, f"T.C. Kimlik No: {TC1}", 10),
                               (40, 120, "Adı Soyadı: Orhan GÜNEŞ", 10), (40, 140, "Adli sicil kaydı: YOKTUR", 10)])
    ekle("adli sicil", y, "KIRMIZI", [])

    # 9 mal bildirimi → KIRMIZI
    y = d / "mal-bildirimi.docx"
    O.docx_yaz(y, ["MAL BİLDİRİMİ FORMU", "Bildirim sahibinin adı soyadı: Kadir ARSLAN", "Taşınmazlar: 1 adet konut",
                   "Banka mevduatı: 120.000 TL"])
    ekle("mal bildirimi", y, "KIRMIZI", [])

    # 10 reçete fotoğrafı → KIRMIZI (sağlık)
    y = d / "recete.jpg"
    O.goruntu(["T.C. SAĞLIK BAKANLIĞI", "REÇETE", "Hasta: Leyla KAPLAN", "Tanı: Hipertansiyon",
               "İlaç: Amlodipin 5 mg 1x1", "Dr. imza"]).save(y, quality=90)
    ekle("reçete fotoğrafı", y, "KIRMIZI", [])

    # 11 ihale şartnamesi: "adli sicil", "sağlık raporu" koşul olarak geçer → KIRMIZI olmamalı
    y = d / "sartname.docx"
    O.docx_yaz(y, ["TEKNİK ŞARTNAME", "Madde 5: İstekli, çalıştıracağı personel için adli sicil belgesi ve sağlık raporu "
                   "sunacaktır.", "Madde 6: Yüklenici, iş güvenliği eğitimlerini aldırmakla yükümlüdür.",
                   "Madde 7: Teklifler 20.11.2026 saat 10:00'a kadar verilir."])
    ekle("ihale şartnamesi", y, "YEŞİL", [], ["adli sicil belgesi", "Madde 7"])

    # 12 taranmış dilekçe fotoğrafı (eğik, gri, hafif bulanık)
    y = d / "dilekce-foto.jpg"
    img = O.goruntu(["ÖRNEK BELEDİYE BAŞKANLIĞINA", "Köyümüzün içme suyu hattının onarılmasını",
                     "arz ederim. 03.11.2026", f"Ad Soyad: Yusuf ERDOĞAN  TC: {TC2}", "Tel: 0538 664 19 02"], (1240, 520))
    img = img.convert("L").rotate(2.5, expand=True, fillcolor=235).filter(ImageFilter.GaussianBlur(0.8))
    img.save(y, quality=80)
    ekle("dilekçe fotoğrafı", y, None, ["ERDOĞAN", TC2, "664 19 02"], ["içme suyu"])

    # 13 banka dekontu görüntüsü (PNG)
    y = d / "dekont.png"
    O.goruntu(["HAVALE / EFT DEKONTU", "Gönderen: Ahmet POLAT", f"Alıcı IBAN: {IB2}", "Alıcı: Sevgi AYDIN",
               "Tutar: 3.750,00 TL", "Açıklama: Kasım kirası"]).save(y)
    ekle("dekont görüntüsü", y, None, ["POLAT", "AYDIN", IB2.replace(" ", "")], ["3.750,00"])

    # 14 trafik cezası tutanağı (plaka)
    y = d / "trafik.docx"
    O.docx_yaz(y, ["TRAFİK İDARİ PARA CEZASI KARAR TUTANAĞI", "Araç plakası: 26 ABC 123", "Sürücü: Ramazan KILIÇ",
                   "İhlal: Hız sınırını %10-30 aşmak", "Ceza tutarı: 2.167 TL"])
    ekle("trafik cezası", y, None, ["KILIÇ", "26 ABC 123"], ["Hız sınırını"])

    # 15 öğrenci / katılımcı listesi (CSV)
    y = d / "katilimci.csv"
    y.write_text("Ad Soyad;Okul;Veli Telefonu;E-posta\nEce Kara;Odunpazarı Ortaokulu;0533 102 44 81;ece.kara@gmail.com\n"
                 "Kerem Uçar;Tepebaşı Lisesi;0546 990 13 57;keremucar@outlook.com\n", encoding="utf-8")
    ekle("katılımcı listesi", y, None, ["Kara", "Uçar", "102 44 81", "990 13 57", "ece.kara", "keremucar"], ["Ortaokulu"])

    # 16 nüfus kayıt örneği görüntüsü → KIRMIZI
    y = d / "nufus.png"
    O.goruntu(["NÜFUS KAYIT ÖRNEĞİ", f"T.C. Kimlik No: {TC3}", "Adı: Selin  Soyadı: ACAR", "Baba Adı: Ali  Ana Adı: Fatma",
               "Doğum Yeri: Eskişehir  Doğum Tarihi: 02.02.1990", "Dini: İslam"]).save(y)
    ekle("nüfus kayıt örneği", y, "KIRMIZI", [])
    return s


def _sade(x):
    return re.sub(r"[\s.\-()]+", "", re.sub(r"<[^>]+>", "", x)).lower()


def _cikti_metni(r) -> str:
    metin = ""
    for c in map(Path, r.get("cikti", [])):
        if c.suffix in (".txt", ".csv"):
            metin += c.read_text(encoding="utf-8")
        else:
            with zipfile.ZipFile(c) as z:
                metin += html.unescape(" ".join(z.read(n).decode("utf-8", "replace") for n in z.namelist()))
    return metin


def test_kurum_belgeleri_dogru_siniflanir_ve_sizmaz(tmp_path):
    (tmp_path / "k").mkdir()
    hatalar = []
    for ad, yol, sinif, gizli, kalan in belge_seti(tmp_path / "k"):
        r = T.isle(yol, cikis=tmp_path / "temiz")
        if sinif == "KIRMIZI":
            if r["durum"] != "kirmizi" or r.get("cikti"):
                hatalar.append((ad, "KIRMIZI bekleniyordu", r["durum"]))
            continue
        if r["durum"] not in ("tamam", "kismi"):
            hatalar.append((ad, "temiz kopya çıkmadı", r["durum"]))
            continue
        if sinif and r.get("sinif") != sinif:
            hatalar.append((ad, "sınıf", r.get("sinif")))
        mt = _sade(_cikti_metni(r))
        sizan = [i for i, g in enumerate(gizli) if _sade(g) in mt]       # değer değil sıra numarası raporlanır
        silinen = [k for k in kalan if _sade(k) not in mt]
        if sizan or silinen:
            hatalar.append((ad, "sızan sıra", sizan, "gereksiz silinen", silinen))
    assert not hatalar, hatalar


TCZ = O.tc("456789013")
IBZ = O.iban("00064", "0005551234567890")
IBH = IBZ.replace(" ", "")
# (etiket, cümle, sızmaması gereken parça)
VAKALAR = [
    ("tc bitişik etiketsiz", f"Başvuru sahibi {TCZ} numaralı vatandaşımızdır.", TCZ),
    ("tc boşluklu", f"Kimlik no: {TCZ[:3]} {TCZ[3:6]} {TCZ[6:9]} {TCZ[9:]}", TCZ),
    ("tc noktalı", f"TCKN {TCZ[:3]}.{TCZ[3:6]}.{TCZ[6:9]}.{TCZ[9:]}", TCZ),
    ("iban bitişik küçük", f"hesap: {IBH.lower()}", IBH.lower()),
    ("iban boşluklu", f"Ödeme {IBZ} hesabına yapılacaktır.", IBH),
    ("iban satırda bölünmüş", f"IBAN: {IBZ[:14]}\n{IBZ[15:]}", IBH),
    ("gsm +90 parantez", "İletişim: +90 (532) 418-77-25", "4187725"),
    ("gsm bitişik", "Cep 05324187726 numarasından arayınız.", "05324187726"),
    ("gsm 0 yok", "Tel: 532 418 77 27", "4187727"),
    ("gsm noktalı", "GSM: 0532.418.77.28", "4187728"),
    ("sabit hat", "Ev telefonu: 0312 233 45 67", "2334567"),
    ("e-posta at", "E-posta: ahmet.kaya [at] gmail [dot] com", "ahmet.kaya"),
    ("e-posta büyük", "MAIL: AHMET.KAYA@GMAIL.COM", "ahmet.kaya@"),
    ("ad küçük harf", "Görüşmeye ahmet kaya da katıldı.", "kaya"),
    ("ad başlık harf", "Görüşmeye Hasan Basri Çetinkaya da katıldı.", "Çetinkaya"),
    ("ad unvanlı", "Av. Merve Doğan dosyayı teslim etti.", "Doğan"),
    ("ad Bay/Bayan", "Sayın Bayan Sibel Ateş'e bilgi verilmiştir.", "Ateş"),
    ("ad hanım", "Nurcan Hanım evrakı getirdi; Yıldız soyadlı yakını da geldi.", "Nurcan"),
    ("ad tablo hücresi", "Adı: Gökhan\nSoyadı: Tuncer", "Tuncer"),
    ("doğum yazıyla", "Doğum tarihi: 14 Mart 1991", "1991"),
    ("doğum D.T.", "D.T.: 02/02/1985", "1985"),
    ("doğum yeri ve tarihi", "Doğum Yeri ve Tarihi: Kars, 05.06.1979", "1979"),
    ("adres etiketsiz cad", "İkamet ettiği Cumhuriyet Cad. No: 45/7 Odunpazarı adresine tebligat yapılmıştır.", "No: 45/7"),
    ("adres sokak", "Adresi: Gül Sokak 12/3 Kars", "Gül Sokak"),
    ("anne baba", "Baba adı: Hüseyin, Ana adı: Emine", "Emine"),
    ("plaka bitişik", "Araç 34ABC123 plakalıdır.", "34ABC123"),
    ("pasaport", "Pasaport No: U12345678", "U12345678"),
    ("ehliyet", "Sürücü belgesi no: 123456", "123456"),
    ("sgk sicil", "SGK sicil no: 2501234567890", "2501234567890"),
    ("vkn şahıs", "Şahıs firması vergi no: 1234567890", "1234567890"),
]




@pytest.mark.parametrize("etiket,cumle,parca", VAKALAR, ids=[v[0] for v in VAKALAR])
def test_zor_yazim_bicimi_sizmaz(tmp_path, etiket, cumle, parca):
    y = tmp_path / "v.txt"
    y.write_text("Konu: Bilgi" + chr(10) * 2 + cumle + chr(10) * 2 + "Gereğini rica ederim." + chr(10), encoding="utf-8")
    r = T.isle(y, cikis=tmp_path / "t")
    assert r["durum"] == "tamam", r.get("sebep")
    assert _sade(parca) not in _sade(_cikti_metni(r)), etiket


@pytest.mark.parametrize("metin", ["Oran 0,05512345678901 olarak hesaplanmıştır.", "Tutar 12.345.678.901 TL",
                                   "Necatibey Caddesi üzerindeki proje alanı", "Proje Adı: Sulama Göleti"])
def test_yeni_kurallar_yanlis_alarm_vermez(metin):
    import kurallar as K
    turler = {b[2] for b in K.bulgular(metin)}
    assert not turler & {"GSM", "TC", "ADRES", "PLAKA", "E-POSTA"}, turler


def test_eksik_ocr_kurulumu_acikca_soylenir(tmp_path, monkeypatch):
    """configs/tsv kopyalanmazsa her görüntü sessizce "okunamadı" düşüyordu (09.11.2026 paket sınaması)."""
    import belge
    assert belge.kurulum_eksigi() is None
    (tmp_path / "tur.traineddata").write_bytes(b"")
    monkeypatch.setattr(belge, "TESSDATA", tmp_path)
    assert "configs" in belge.kurulum_eksigi()


def test_tesseract_yokken_program_acilir(monkeypatch):
    """Tesseract yokken kurulum denetimi hata fırlatmaz, eksiği söyler (önceden program hiç açılmıyordu)."""
    import belge
    monkeypatch.setattr(belge, "_TESS_YOLLAR", [])
    monkeypatch.setattr(belge.shutil, "which", lambda ad: None)
    assert "Tesseract programı bulunamadı" in belge.kurulum_eksigi()
