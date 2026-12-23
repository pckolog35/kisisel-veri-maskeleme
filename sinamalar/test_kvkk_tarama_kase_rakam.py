"""Kaşe bloğundaki bozuk ad ve adres, malzeme adı yanlış alarmı, okunaksız fiyat ve tarih işareti (23.12.2026).
Bütün adlar ve değerler uydurmadır."""
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tools" / "kvkk-tarama"))
import kurallar as K   # noqa: E402
import tarama as T     # noqa: E402


def _m(metin, ocr=True):
    return T.Maskeleyici(adlar=True, kurum_kalsin=True, vkn_kalsin=True, firma_kalsin=True).satirli(metin, ocr=ocr)


@pytest.mark.parametrize("baslik", ["Ad – Soyad / Unvan (Kaşe)", "Adı Soyadı / Kaşe / İmza", "Kaşe ve İmza", "Ad - Soyad / Ticaret Unvanı"])
def test_kase_altinda_bozuk_ad(baslik):
    c = _m(f"{baslik}\nÖRNEK ELEKTRİK\nMhmt Yıldrm\n")
    assert "Mhmt" not in c and "Yıldrm" not in c and "ÖRNEK ELEKTRİK" in c


def test_kase_adresi_ve_vergi_dairesi():
    c = _m("Ad – Soyad / Unvan (Kaşe)\nÖRNEK ELEKTRİK\nHüsyin DEMRC\nÇamlıtepe Mh Cumhuryet Cd. Örnek İş Hanı\n"
           "Örnkent V.D. 1234567890\nTarih: 05/12/2026")
    assert "DEMRC" not in c and "Çamlıtepe" not in c and "Cumhuryet" not in c
    assert "Örnkent V.D. 1234567890" in c and "05/12/2026" in c


def test_kase_adresi_satirinda_vergi_no_kalir():
    c = _m("Kaşe ve İmza\nÇamlıtepe Mh Örnk Cd. Örnek İş Hanı Örnekli V.D. 1234567890")
    assert "Çamlıtepe" not in c and "1234567890" in c


@pytest.mark.parametrize("ek", ["Tel: 0212 111 22 33", "Güvenlik Görevlisi", "Elektrik Teknisyeni"])
def test_blokta_ad_yanindaki_sozcuk_adi_acmaz(ek):
    c = _m(f"Denetimci İmza\nMhmt Yıldrm {ek}")
    assert "Mhmt" not in c and "Yıldrm" not in c


def test_etiketin_yanindaki_bozuk_ad():
    assert "Mhmt" not in _m("Ad – Soyad / Unvan (Kaşe): Mhmt Yıldrm")


@pytest.mark.parametrize("ek", ["Şielded", "LSZH", "Nexans", "Reçber", "UTP Kablo", ""])
@pytest.mark.parametrize("on", ["CAT6 23 AWG 100 Saf", "23 AWG %100 Saf", "Som", "3x2,5 mm2"])
def test_malzeme_kisi_degil(on, ek):
    assert "[KİŞİ" not in _m(f"7 {on} Bakır {ek} 30 Metre\n8 {on} Bakır Kablo 5 Metre")


def test_malzeme_adli_kisi_maskelenir():
    c = _m("Teslim eden: Bakır Örnektaş\nSayın Ahmet Bakır,\nAdı Soyadı: Demir Yılmaz\n23 AWG 100 Saf Bakır Ahmet Yılmaz")
    assert not any(x in c for x in ("Örnektaş", "Ahmet", "Yılmaz")) and "Saf Bakır" in c


TABLO = "S.No Malzemenin Adı Miktar Birim Fiyatı Toplam Fiyat\n"


@pytest.mark.parametrize("satir", ["1 Kablo kanalı 30 Metre 7 SO A 2 SO", "2 Priz 5 Adet ITO qF}S.", "3 Anahtar 4 Adet 4 0 Bo A 050",
                                   "TOPLAM qF}S."])
def test_okunaksiz_fiyat_isaretlenir(satir):
    c = _m(TABLO + satir)
    assert satir in c and c.count(K.OKUNAKSIZ_RAKAM) == 1


@pytest.mark.parametrize("satir", ["1 Kablo kanalı 30 Metre 45,00 1.350,00", "2 Priz 5 Adet 120,50 TL 602,50 TL", "3 Anahtar 4 Adet",
                                   "4 Kablo 30 Metre ABB 45,00 1.350,00", "TOPLAM 1.952,50 TL", "Teklif 30 gün geçerlidir A B C1"])
def test_duzgun_ve_bos_fiyat_isaretlenmez(satir):
    assert "okunaksız" not in _m(TABLO + satir)


def test_fiyat_tablosu_disinda_isaret_yok():
    assert "okunaksız" not in _m("1 Kablo kanalı 30 Metre 7 SO A 2 SO")
    assert "okunaksız" not in _m(TABLO + "1 Priz 5 Adet ITO qF}S.", ocr=False)


@pytest.mark.parametrize("satir", ["Teslim tarihi 712.2026", "1512.2026", "AH (12026", "Tarih MYAN 0026", "TARİH 1371272026", "13/1272026 14:05"])
def test_belirsiz_tarih(satir):
    assert K.OKUNAKSIZ_TARIH in _m(satir)


@pytest.mark.parametrize("satir", ["Tarih: 07.12.2026", "Karar No: 712/2026", "Toplam 12026", "992.2026", "Örnekli V.D. 1371272026", "13/12/2026 14:05", "13.12.2026", "4571472026", "Sayı 0026", "2026 yılı", "1.712.202 TL",
                                   "Tarih ve sayı: 05.12.2026 / 12026"])
def test_gecerli_deger_belirsiz_sayilmaz(satir):
    assert "okunaksız" not in _m(satir)


def test_isaret_yinelenmez_ve_ozetlenir():
    c = K.okunaksiz_isaretle(TABLO + "1 Priz 5 Adet ITO qF}S.\nTarih 712.2026")
    assert K.okunaksiz_isaretle(c) == c
    assert K.okunaksiz_ozeti(c) == "1 satırda rakam ve 1 yerde tarih okunaksız" and K.okunaksiz_ozeti("temiz") == ""


@pytest.mark.parametrize("satir", ["GENEL TOPIAM 0.247%,50", "GENEL TOPLAM 0.247,50", "GENEL TOPLAM 6.24 7,50", "GENEL TOPLAM ©.24 7,50",
                                   "2 Sıvı sabun 8 ade 210,00 1.6%0,00"])
def test_el_yazisi_bozuk_tutar(satir):
    assert _m(TABLO + satir).endswith("[rakam okunaksız]")


@pytest.mark.parametrize("satir", ["3 Çöp torbası 40 adet 521,25 | 1.440,00", "2 Sıvı sabun 8 adet 21000 1.680,00", "4 Cam bezi 15 adet 88,90 1.233,50"])
def test_carpimi_tutmayan_satir(satir):
    c = _m(TABLO + satir)
    assert c.endswith("[miktar x fiyat tutmuyor]") and K.okunaksiz_isaretle(c) == c
    assert K.okunaksiz_ozeti(c) == "1 satırda miktar ile birim fiyatın çarpımı tutarı vermiyor"


@pytest.mark.parametrize("satir", ["1 Kablo 30 Metre 45,00 1.350,00", "1 Kablo 1.000 adet 1,25 1.250,00", "1 Kablo 3 adet 33,333 100,00",
                                   "1 Kablo 10 adet 100,00 1.200,00", "1 Kablo 12,5 m 10 TL 125 TL", "1 Kablo 5 adet 45.00 225.00",
                                   "1 Kablo 5 adet 45,00", "1 Kablo 5 adet", "GENEL TOPLAM 6.247,50"])
def test_carpimi_tutan_ya_da_eksik_satir(satir):
    assert "[" not in _m(TABLO + satir)
