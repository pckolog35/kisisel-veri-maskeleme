"""
Kişisel Veri Maskeleme: zor taranmış evrakta bozuk okunan değer (0.26.1, 27.11.2026)
- Kaynak: program (uydurma metin; gerçek belge yok; TC ve IBAN algoritmaya uyan uydurma sayılar)
- Çıktı: pytest
- Kullanım: python -m pytest sinamalar/test_kvkk_tarama_zor_evrak.py -q
- Neden: 27.11.2026 zor evrak denemesinde (küçük, bulanık, perspektifli, renkli zeminli fotoğraf) Tesseract'ın bozuk
  okuduğu IBAN, telefon ve tablo satırı maskeden kaçtı. Metinler denemenin gerçek OCR çıktısından alındı.
Son güncelleme: 2026-11-27
"""
import os
import re
import sys
from pathlib import Path

import pytest

BURA = Path(__file__).resolve().parent
PROG = BURA.parent if (BURA.parent / "tarama.py").is_file() else BURA.parents[1] / "tools" / "kvkk-tarama"
os.environ.setdefault("KVKK_TARAMA_AYAR", str(BURA / "veri" / "kvkk-tarama-ayar"))
sys.path.insert(0, str(PROG))
import kurallar as K  # noqa: E402
import tarama as T  # noqa: E402


def _rakam(s):
    return re.sub(r"\D", "", s)


@pytest.mark.parametrize("satir", [
    "IBAN; TRE 4165 9099 3977 1263 7080 27",          # TR69 → "TRE", noktalı virgül ayracı
    "IBAN: TRS 4165 9099 3977 1263 7080 27",
    "IBAN TR$9 4165 9099 3977 1263 7080 27",
])
def test_bozuk_okunan_etiketli_iban(satir):
    cikti = T.Maskeleyici().satirli(satir, ocr=True)
    assert "41659099" not in _rakam(cikti) and "IBAN#" in cikti, cikti


@pytest.mark.parametrize("satir", [
    "T.C Kimlik No: 37634834480 Telefon: 0 ($55) 509 80 75",
    "Telefon: (5$5) 509 80 75",
    "Cep Tel: 0 (532) 4l8 27 63",
])
def test_bozuk_okunan_etiketli_telefon(satir):
    cikti = T.Maskeleyici().satirli(satir, ocr=True)
    assert "5098075" not in _rakam(cikti) and "4182763" not in _rakam(cikti.replace("l", "1")), cikti


def test_tablo_cizgisi_yapismis_ad_ve_harfli_kimlik():
    metin = ("[Ads Soyadı [rc Kimlik Açıklama\n"
             "İHüseyin KILIÇ Tozor3s19446 Hak sahibi\n"
             "|Ayşe ÇAKIR 4s8l2093715 Vekil\n")
    cikti = T.Maskeleyici().satirli(metin, ocr=True)
    assert "KILIÇ" not in cikti and "ÇAKIR" not in cikti and "Hüseyin" not in cikti, cikti
    assert "19446" not in cikti and "2093715" not in cikti, cikti


def test_cerceve_temizligi_dar_kalir():
    # bilinmeyen sözcüğün başındaki İ/I düşmez; kapanan köşeli ayraç ve etiketler korunur
    assert K.ocr_cerceve_temizle("İMüdürlüğü [KİŞİ#1] [ek] Ilgaz") == "İMüdürlüğü [KİŞİ#1] [ek] Ilgaz"
    assert K.ocr_cerceve_temizle("|Hüseyin ve İHüseyin") == "Hüseyin ve Hüseyin"
    assert K.ocr_cerceve_temizle("") == ""


def test_metin_katmaninda_ocr_kurali_calismaz():
    # aynı satır OCR değilse (PDF metin katmanı) çerçeve temizliği ve OCR ad başlığı uygulanmaz
    metin = "Ads Soyadı Kimlik\nİHüseyin Deneme 12345 Hak sahibi\n"
    assert "satırın kalanı silindi" not in T.Maskeleyici().satirli(metin, ocr=False)


@pytest.mark.parametrize("satir", [
    "E-posta : huseyin.gunes63(«",              # "@gmail.com" parlamada okunmadı
    "E-posta : mustafadogan?2Dgmail.com",       # el yazısına yakın yazı tipi, "@" → "?2D"
    "E-posta : fatma.ozturk44©gmail.com",       # Comic yazı tipi, "@" → "©"
    "Bilgi için: ali.kaya12 ® gmail.com",       # etiketsiz, servis adına bitişik
])
def test_bozuk_okunan_eposta(satir):
    cikti = T.Maskeleyici().satirli(satir, ocr=True)
    assert "E-POSTA#" in cikti and not re.search(r"gunes|dogan|ozturk|kaya", cikti), cikti


def test_eposta_ocr_kurali_kurum_adresini_ve_bos_alani_korur():
    m = T.Maskeleyici()
    assert m.satirli("E-posta : bilgi@kurum.gov.tr", ocr=True) == "E-posta : bilgi@kurum.gov.tr"
    assert m.satirli("E-posta : -", ocr=True) == "E-posta : -"


def test_yuzde_isaretli_okunan_telefon():
    cikti = T.Maskeleyici().satirli("Cep Telefonu : 053% 317 3612", ocr=True)
    assert "3173612" not in _rakam(cikti), cikti
    assert "%5" in T.Maskeleyici().satirli("Faiz oranı %5 olarak uygulanır", ocr=True)
