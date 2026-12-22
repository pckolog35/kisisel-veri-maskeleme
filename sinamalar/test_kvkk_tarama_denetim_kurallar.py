"""
Kural dosyası denetiminde bulunan açıklar (22.12.2026)
- Her düzeltme için yakalanması gereken bir örnek, yanlış eşleme riski olan yerde bir karşı örnek. Bütün veriler uydurmadır.

Kullanım:
    python -m pytest sinamalar/test_kvkk_tarama_denetim_kurallar.py -q

Son güncelleme: 2026-12-22
"""
import json
import os
import subprocess
import sys
import time
from pathlib import Path

import pytest

_ACIK = Path(__file__).resolve().parents[1]                 # açık depo düzeni: sinamalar/ kökün altında
KLASOR = _ACIK if (_ACIK / "tarama.py").is_file() else _ACIK.parent / "tools" / "kvkk-tarama"
os.environ.setdefault("KVKK_TARAMA_AYAR", str(Path(__file__).resolve().parent / "veri" / "kvkk-tarama-ayar"))
sys.path.insert(0, str(KLASOR))
import kurallar as K  # noqa: E402

MEVZUAT = "\n".join(f"MADDE {i} – Bu maddede uygulamaya ilişkin genel usul ve esaslar düzenlenir." for i in range(1, 9)) + "\n"
IHALE = ("İhale dokümanı kapsamında istekli teklif mektubunu verir. Yüklenici sözleşme ve şartname hükümlerine uyar.\n"
         "İhale komisyonu yaklaşık maliyeti dikkate alır. Kesin teminat alınır.\n")


def _turler(metin, **k):
    return {b[2] for b in K.bulgular(metin, **k)}


def _acik(metin, deger):
    """Değer hiçbir bulgunun içinde kalmıyorsa açıktır."""
    i = metin.index(deger)
    return not any(b[0] <= i and i + len(deger) <= b[1] for b in K.bulgular(metin))


def _sinif(metin):
    return K.siniflandir(metin)["sinif"]


def _tc(govde="123456789"):
    h = [int(c) for c in govde]
    on = (sum(h[0::2]) * 7 - sum(h[1::2])) % 10
    return govde + str(on) + str((sum(h) + on) % 10)


# ---- 1) muaf metinde adı geçen kişi
@pytest.mark.parametrize("cumle", ["Ali Yılmaz diyabet hastasıdır.", "Ayşe Demir hakkında soruşturma yürütülmektedir.",
                                   "Personelimiz Mehmet Kaya sendika üyesidir.",
                                   "Toplantıya katılan ve uzun süredir izinli bulunan Ali Yılmaz\nadlı çalışanın sağlık raporu eklidir."])
@pytest.mark.parametrize("govde", [MEVZUAT, IHALE])
def test_muaf_metinde_kisi_ve_ozel_nitelikli_bilgi_durdurur(govde, cumle):
    assert _sinif(govde + cumle) == "KIRMIZI"


@pytest.mark.parametrize("cumle", ["Personele hastalık izni verilir.", "İstekliden adli sicil belgesi istenir.",
                                   "Hakkında disiplin soruşturması yürütülen memur görevden uzaklaştırılabilir.",
                                   "Sağlık raporu Atatürk Üniversitesi Araştırma Hastanesinden alınır."])
@pytest.mark.parametrize("govde", [MEVZUAT, IHALE])
def test_muaf_metinde_genel_kural_cumlesi_durdurmaz(govde, cumle):
    assert _sinif(govde + cumle) != "KIRMIZI"


def test_muaf_metinde_ad_baska_cumledeyse_durdurmaz():
    assert _sinif(IHALE + "İhale yetkilisi Ali Yılmaz onaylamıştır. İşe başlayacak personelden sağlık raporu istenir.") != "KIRMIZI"


# ---- 2) ve 14) sütun başlığı
@pytest.mark.parametrize("b", ["Ad-Soyad", "Adı/Soyadı", "Ad / Soyad", "Adı ve Soyadı", "Kişi", "AD.SOYAD"])
def test_ad_sutunu_ayracli_baslik(b):
    assert K.excel_sutun_karari(b)[0] == "kisi"


@pytest.mark.parametrize("b", ["Tel Örgü (m)", "Çocuk Parkı", "Engelli Rampası", "İlaçlama Alanı (ha)", "Sağlık Ocağı Sayısı",
                               "Kişi Sayısı", "Proje Adı", "Gelir/Gider"])
def test_insana_ait_olmayan_baslik_silinmez(b):
    assert K.excel_sutun_karari(b) is None


@pytest.mark.parametrize("b", ["Tel", "Çocuk Adı", "Engelli", "İlaç", "Sağlık Durumu", "Çocuk Parkı / Telefon", "T.C.", "D. Tarihi"])
def test_kisisel_baslik_silinmeye_devam_eder(b):
    assert K.excel_sutun_karari(b)[0] == "sil"


# ---- 3) eksik ya da boş ad listesi
@pytest.mark.parametrize("bos", [True, False])
def test_eksik_ad_listesi_durdurur(tmp_path, monkeypatch, bos):
    if bos:
        for ad in K._LISTELER:
            (tmp_path / ad).write_text("", encoding="utf-8")
    monkeypatch.setattr(K, "VERI", tmp_path)
    for f in (K._ad_listeleri, K._sozcuk_adlari, K._sozcukler, K._cok_yaygin_adlar):
        with pytest.raises(K.AyarHatasi):
            f.__wrapped__()
    assert "adlar.txt" in K.ayar_sorunu()


def test_listeler_yerindeyse_sorun_yok():
    assert K.liste_sorunu() is None


# ---- 4), 10) telefon ve kart ayraçları
@pytest.mark.parametrize("s", ["Tel.05321112233", "Tel,0532 111 22 33", "+90.532.111.22.33", "0532*111*22*33", "0.532.111.22.33",
                               "0532_111_22_33", "+905321112233"])
def test_telefon_ayraclari(s):
    assert "GSM" in _turler(s)


@pytest.mark.parametrize("s", ["Oran 0.5321112233 bulundu", "12.0532111223", "Tutar 1.053.211.122,33 TL"])
def test_ondalik_sayi_telefon_degildir(s):
    assert "GSM" not in _turler(s)


@pytest.mark.parametrize("s", ["4111.1111.1111.1111", "4111_1111_1111_1111", "4111/1111/1111/1111", "Kart No.4111 1111 1111 1111",
                               "4111 1111 1111 1111 123", "4111 1111 1111 1111 12/28"])
def test_kart_ayraclari(s):
    assert "KART" in _turler(s)


@pytest.mark.parametrize("s", ["4111.1111.1111.1112", "41.111.111.111.111.111", "1200 3400 560 7800"])
def test_kart_olmayan_dizi(s):
    assert "KART" not in _turler(s)


# ---- 5) doğum tarihi yazımları
@pytest.mark.parametrize("etiket,d", [("Doğum Tarihi", "12 / 03 / 1985"), ("Doğum Tarihi", "12-Mart-1985"), ("Doğum Tarihi", "12031985"),
                                      ("Doğum Tarihi", "19850312"), ("Doğum Tarihi", "1985"), ("Doğum Yılı", "1985"),
                                      ("D. Tarihi", "12 . 03 . 1985"), ("Doğum Tarihi", "12.03.85")])
def test_dogum_tarihi_yazimlari(etiket, d):
    assert not _acik(f"{etiket}: {d}", d)


@pytest.mark.parametrize("s", ["Doğum tarihi 2000 ve sonrası olanlar başvurabilir", "Doğum yılı 1990 yılından önce olanlar",
                               "Belge tarihi: 12031985", "Doğum: 2024 yılı istatistikleri"])
def test_dogum_kosul_cumlesi_deger_degildir(s):
    assert "DOĞUM" not in _turler(s)


# ---- 6) yabancı telefon
@pytest.mark.parametrize("s", ["Tel: +4915112345678", "Cep: 0044 7911 123456", "Telefon No: +49 1511 2345678", "WhatsApp: +994501234567"])
def test_etiketli_yabanci_telefon(s):
    assert "TELEFON" in _turler(s)


@pytest.mark.parametrize("s", ["Stok: 0044 7911 123456", "Tel: 0011"])
def test_yabanci_telefon_olmayan(s):
    assert "TELEFON" not in _turler(s)


# ---- 7) kutulu numara
def _coz(satirlar):
    return K.bolunmus_numaralar(satirlar)


def test_kutulu_numara_bos_hucreyle():
    satir = [x for h in _tc() for x in (h, "")]
    assert set(_coz([["T.C."] + satir])[0]) >= {1 + 2 * i for i in range(11)}


def test_kutulu_numara_alt_alta():
    assert set(_coz([[h] for h in _tc()])) == set(range(11))


def test_kutulu_numara_cok_satirli_formda():
    form = [["TC"] + list(_tc())] + [["Tarih"] + list("12031985")] * 3 + [["No"] + list("4455")] * 3
    assert 0 in _coz(form)
    assert len(_coz([["TC"] + list(_tc(g)) for g in ("123456789", "234567891", "345678912", "456789123", "567891234", "678912345")])) == 6


def test_anket_tablosu_numara_sayilmaz():
    anket = [list(_tc())] + [list(f"{(i * 7919 + 10000000000) % 90000000000 + 10000000000}") for i in range(1, 12)]
    assert not _coz(anket)
    assert not _coz([[1200], [345], [1500], [78]])


# ---- 8) denetim karakterleri
def test_denetim_karakteri_silinir_ya_da_boler():
    assert K.gorunmez_temizle("0532\x00111\x01 22 33") == "0532111 22 33"
    for c in "\x0b\x0c\x85\u2028\u2029":
        assert K.gorunmez_temizle(f"Ayşe{c}Demir") == "Ayşe\nDemir"
    assert K.gorunmez_temizle("a\tb\r\nc") == "a\tb\r\nc"


def test_benzer_harfler():
    assert len(K._BENZER_K) == len(K._BENZER_L)
    assert K.gorunmez_temizle("\u0406brah\u0406m \u0405elim \u0408ale") == "IbrahIm Selim Jale"


# ---- 9) gizlilik damgası
@pytest.mark.parametrize("s", ["G İ Z L İ", "Ç O K  G İ Z L İ", "GİZLİ 1/3", "ÇOK GİZLİ 12.12.2026", "T.C. GİZLİ", "- GİZLİ -",
                               "GİZLİ Sayfa 1/3", "H İ Z M E T E  Ö Z E L", "K İ Ş İ Y E  Ö Z E L", "Ö Z E L"])
def test_gizlilik_damgasi_yazimlari(s):
    assert _sinif("Yazı metni\n" + s + "\nDevamı") == "KIRMIZI"


@pytest.mark.parametrize("s", ["GİZLİ BİLGİLERİN KORUNMASI", "Bilgiler gizli tutulur.", "ÖZEL KALEM", "GİZLİLİK POLİTİKASI 1/3"])
def test_gizlilik_damgasi_olmayan(s):
    assert _sinif("Yazı metni\n" + s + "\nDevamı") != "KIRMIZI"


# ---- 11) IBAN ve plaka
def _iban(govde="0006100519786457841326"):
    return "TR%02d" % (98 - int(govde + "292700") % 97) + govde


def test_iban_alt_cizgi_ve_satir_sonu():
    i = _iban()
    g = [i[k:k + 4] for k in range(0, 26, 4)]
    assert "IBAN" in _turler("_".join(g))
    assert "IBAN" in _turler(i[:4] + " " + i[4:10] + "\n" + i[10:])


@pytest.mark.parametrize("s", ["Plaka 34.ABC.123", "araç,34 ABC 123,mavi", "araç.34 ABC 123"])
def test_plaka_yazimlari(s):
    assert "PLAKA" in _turler(s)


@pytest.mark.parametrize("s", ["Tutar 1,34 ABC 123", "Karar 06.TR.2026 sayılı"])
def test_plaka_olmayan(s):
    assert "PLAKA" not in _turler(s)


# ---- 12) ayar klasörü ve ayar türleri
def test_ev_dizini_olmadan_acilir(tmp_path):
    ortam = {k: v for k, v in os.environ.items() if k.upper() not in
             ("KVKK_TARAMA_AYAR", "APPDATA", "USERPROFILE", "HOMEPATH", "HOMEDRIVE", "HOME")}
    for ek in ({"APPDATA": ""}, {"APPDATA": str(tmp_path)}):
        r = subprocess.run([sys.executable, "-X", "utf8", "-c", "import kurallar as K; print(K.AYAR_KLASORU)"], cwd=KLASOR,
                           env={**ortam, **ek}, capture_output=True, text=True, encoding="utf-8")
        assert r.returncode == 0, r.stderr
        assert Path(r.stdout.strip()).is_absolute()


@pytest.mark.parametrize("deger,beklenen", [(None, ()), ([], ()), ("ornekkurum.gov.tr", ("ornekkurum.gov.tr",)), (["@a.gov.tr", None], ("a.gov.tr",))])
def test_kurum_alanlari_turleri(monkeypatch, deger, beklenen):
    monkeypatch.setattr(K, "ayarlar", lambda: {"kurum_eposta_alanlari": deger})
    assert K.kurum_alanlari() == beklenen


def test_kurum_alanlari_yanlis_tur_bildirilir(tmp_path, monkeypatch):
    y = tmp_path / "ayarlar.json"
    monkeypatch.setattr(K, "AYAR_DOSYASI", y)
    y.write_text(json.dumps({"kurum_eposta_alanlari": 5}), encoding="utf-8")
    assert "kurum_eposta_alanlari" in K.ayar_sorunu()
    y.write_text(json.dumps({"kurum_eposta_alanlari": None}), encoding="utf-8")
    assert K.ayar_sorunu() is None


# ---- 13) uzun boşluk dizisi
@pytest.mark.parametrize("w", ["sgk", "sicil", "Ahmet", "GİZLİ", "tel", "doğum tarihi"])
def test_uzun_bosluk_yavaslatmaz(w):
    K.bulgular("Ali"), K.ad_araliklari("Ali Yılmaz")          # listeler yüklensin
    metin = w + " " * 8000 + "a"
    t = time.perf_counter()
    K.bulgular(metin), K.kirmizi_sebepleri(metin)
    assert time.perf_counter() - t < 2


def test_sgk_ve_sicil_yine_bulunur():
    assert "SİCİL" in _turler("SGK sicil no: 1234567890123") and "SİCİL" in _turler("sicil : 123456")


# ---- 15) sosyal medya ve rol adresi
@pytest.mark.parametrize("s", ["netflix.com/title", "dropbox.com/klasor", "@Override", "@media screen"])
def test_hesap_olmayan(s):
    assert "HESAP" not in _turler(s)


@pytest.mark.parametrize("s", ["x.com/ornekkisi", "https://mobile.twitter.com/ornekkisi", "@ornekkisi", "@media_ornek", "@test.kisi"])
def test_hesap(s):
    assert "HESAP" in _turler(s)


def test_buyuk_harfli_rol_adresi():
    assert "E-POSTA" not in _turler("BİLGİ@ORNEKKURUM.GOV.TR")
    assert "E-POSTA" in _turler("AYSE.DEMIR@ORNEKKURUM.GOV.TR")


# ---- küçük ekler
def test_etiketli_vergi_no_saglama_tutmasa_da_silinir():
    assert not K.vkn_gecerli("1234567891")
    for s in ("Vergi No: 1234567891", "VKN (10 hane): 1234567891", "vergi_no=1234567891"):
        assert "VKN" in _turler(s), s
    assert "VKN" not in _turler("VKN bilgisi 1234567891") and "VKN" not in _turler("Kadıköy V.D. evrak 1234567891") and "VKN" not in _turler("Tutar 1234567891")


def test_koseli_at_isareti():
    assert "E-POSTA" in _turler("ornek.kisi[@]ornek.com")


def test_satir_sonunda_bolunmus_sozcuk():
    assert _sinif("DİSİPLİN SORUŞ-\nTURMASI RAPORU") == "KIRMIZI"
    assert _sinif("Personel SORUŞ-\r\n  TURMA dosyası") == "KIRMIZI"
    assert _sinif("- 2 -\nGİZLİ\nmetin") == "KIRMIZI"


@pytest.mark.parametrize("a", ["\x0b", "\x0c", "\x85", "\u2028", "\x07", "\x1f"])
def test_haneleri_ayiran_ayirici_silinir_iki_numara_birlesmez(a):
    tc = "62601815964"
    assert K.gorunmez_temizle(a.join(tc)) == tc
    ikili = K.gorunmez_temizle(tc + a + tc)
    assert tc + tc not in ikili and ikili.count(tc) == 2


def test_yonetmelik_kisaltmasi_kisi_adi_sayilmaz():
    assert _sinif(MEVZUAT + "Sürekli İşçi Alım Yön. ile Mal Bildirimi Yön. eklendi.\n") != "KIRMIZI"
    assert _sinif(MEVZUAT + "Ahmet Yön. mal bildirimi vermedi.\n") == "KIRMIZI"
