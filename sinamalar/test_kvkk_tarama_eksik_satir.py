"""
Taranmış sayfada atlanan satırın tamamlanması ve eksik okuma uyarısı (21.12.2026)
- Çizgili form ve sık yazılı sayfada otomatik bölümleme satır atlayabiliyor; kalan satırlar düzgün okunduğu için sayfa
  "okundu" sayılıyordu. Bütün veriler uydurmadır.

Kullanım:
    python -m pytest sinamalar/test_kvkk_tarama_eksik_satir.py -q

Son güncelleme: 2026-12-21
"""
import sys
from pathlib import Path

import pytest
from PIL import Image, ImageDraw

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tools" / "kvkk-tarama"))
import tarama as T  # noqa: E402

CUMLE = ["Belge tarihi ve sayısı aşağıda gösterilmiştir", "İşin miktarı ile ilgili bilgi bu satırda yer alır",
         "Ödeme için gerekli olan tutar ayrıca yazılmıştır", "Bu belge ile birlikte verilen ekler tamdır"]


def _okuma(satirlar, guven=95):
    """[(y, "sözcükler")] → konumlu OcrMetni; her harf 10 piksel."""
    soz, guv = [], []
    for no, (y, s, *x0) in enumerate(satirlar):
        x = x0[0] if x0 else 0
        for w in s.split():
            soz.append((x, y, x + 10 * len(w), y + 20, w, 1, no))
            guv.append(guven)
            x += 10 * len(w) + 10
    m = T.OcrMetni("".join(s[1] + "\n" for s in satirlar))
    m.sozcukler, m.sozcuk_guven = soz, guv
    return m


def test_gecis_birlestir_atlanan_satiri_yerine_koyar():
    a = _okuma([(0, "Belge Tarihi 01.02.2026"), (100, "Başkan Ayşe Örnek")])
    b = _okuma([(0, "Belge Tarihi 01.02.2026"), (50, "İşin miktarı 3 adet"), (100, "Başkan Ayşe Örnek")])
    for x, y in ((a, b), (b, a)):
        metin, _ = T.gecis_birlestir(x, y)
        assert metin.splitlines() == ["Belge Tarihi 01.02.2026", "İşin miktarı 3 adet", "Başkan Ayşe Örnek"]


def test_gecis_birlestir_iki_yonde_eksigi_tamamlar():
    # her iki okuma da ötekinin görmediği satır taşıyor: hiçbiri düşmez, etiket değerinden kopmaz
    a = _okuma([(0, "Ödenek tutarı 125.000,00 TL"), (50, "Üye"), (100, "Ortak satır burada")])
    b = _okuma([(50, "Üye Mehmet Deneme"), (100, "Ortak satır burada")])
    metin, eklenen = T.gecis_birlestir(a, b)
    assert metin.splitlines() == ["Ödenek tutarı 125.000,00 TL", "Üye Mehmet Deneme", "Ortak satır burada"]
    assert eklenen == 1


def test_gecis_birlestir_kirinti_ve_ayni_yazi_eklenmez():
    a = _okuma([(0, "Belge Tarihi 01.02.2026")])
    assert T.gecis_birlestir(a, _okuma([(0, "Belge Tarlhi 01.02.2026")])) == ("Belge Tarihi 01.02.2026\n", 0)
    b = _okuma([(0, "Belge Tarihi 01.02.2026"), (300, "ıIl rnj Jjk")])
    b.sozcuk_guven = [95, 95, 95, 20, 20, 20]                 # imza ve mühür kırıntısı: düşük güven
    metin, _ = T.gecis_birlestir(a, b)
    assert "rnj" not in metin


def _sayfa(n=4):
    """Satır kutuları _okuma ile aynı yerde duran koyu şeritli sayfa (yazı bölgesi ölçüsü için)."""
    g = Image.new("L", (700, 60 * n + 40), 255)
    c = ImageDraw.Draw(g)
    for i in range(n):
        x = 0
        for w in CUMLE[i].split():
            for h in range(len(w)):
                c.rectangle((x + 10 * h + 1, 60 * i + 2, x + 10 * h + 7, 60 * i + 18), outline=0, width=2)
            x += 10 * len(w) + 10
    return g


def test_atlanan_satir_ikinci_okumayla_tamamlanir(monkeypatch):
    hepsi = [(60 * i, s) for i, s in enumerate(CUMLE)]
    eksik, tam, cagri = _okuma([hepsi[0], hepsi[3]]), _okuma(hepsi), []
    monkeypatch.setattr(T, "_tess_ocr", lambda g, dpi, psm: cagri.append(psm) or tam)
    metin, eklenen, okuma, kapsam = T._eksik_satir_tamamla(eksik, _sayfa(), lambda: False)
    assert str(metin).splitlines() == CUMLE and eklenen >= 1 and kapsam >= T.YG_KAPSAMA
    assert cagri == [6] and okuma == 1                      # ilk ek okuma yettiyse üçüncüsü yapılmaz


def test_tam_okunan_sayfa_yeniden_okunmaz(monkeypatch):
    monkeypatch.setattr(T, "_tess_ocr", lambda *a, **k: pytest.fail("gereksiz okuma"))
    tam = _okuma([(60 * i, s) for i, s in enumerate(CUMLE)])
    assert T._eksik_satir_tamamla(tam, _sayfa(), lambda: False)[0] is tam


def test_guvensiz_ek_okuma_metne_girmez_ve_eksik_kalir(monkeypatch):
    eksik = _okuma([(0, CUMLE[0]), (180, CUMLE[3])])
    monkeypatch.setattr(T, "_tess_ocr", lambda g, dpi, psm: _okuma([(60, "ıIl ;: rn ~1 Jj .. lI| ii"), (120, "x| ;; q~ 1l")]))
    metin, eklenen, okuma, kapsam = T._eksik_satir_tamamla(eksik, _sayfa(), lambda: False)
    assert metin is eksik and eklenen == 0 and okuma == 2 and kapsam < T.YG_KAPSAMA


def test_ek_okuma_hatasi_eldeki_okumayi_atmaz(monkeypatch):
    def hata(*a, **k):
        raise T.OcrHatasi("uydurma hata")
    monkeypatch.setattr(T, "_tess_ocr", hata)
    eksik = _okuma([(0, CUMLE[0]), (180, CUMLE[3])])
    metin, _, _, kapsam = T._eksik_satir_tamamla(eksik, _sayfa(), lambda: False)
    assert metin is eksik and kapsam < T.YG_KAPSAMA


def test_sure_dolduysa_ek_okuma_yapilmaz(monkeypatch):
    monkeypatch.setattr(T, "_tess_ocr", lambda *a, **k: pytest.fail("süre dolmuştu"))
    kapsam = T._eksik_satir_tamamla(_okuma([(0, CUMLE[0])]), _sayfa(), lambda: True)[3]
    assert kapsam < T.YG_KAPSAMA


@pytest.mark.parametrize("oran, uyarir", [(0.60, True), (0.97, False)])
def test_eksik_okunan_sayfa_kullaniciya_bildirilir(tmp_path, monkeypatch, oran, uyarir):
    f = tmp_path / "tarama.png"
    Image.new("RGB", (900, 1200), "white").save(f)
    monkeypatch.setattr(T, "_bos_sayfa", lambda *a, **k: False)
    monkeypatch.setattr(T, "goruntu_oku", lambda img: {
        "metin": "\n".join(CUMLE), "kapsam": oran, "yazi": True, "belge": True, "deneme": 3, "adim": [], "kesildi": False,
        "satir": 4, "alan": 0.2, "kagit": 1.0, "sure": 0.1})
    r = T.isle(f, tmp_path / "cikti")
    assert any("bir bölümü okunamadı" in u for u in r["uyari"]) is uyarir


@pytest.mark.parametrize("etiket", ["Adı Soyadı : ", "Adı Soyadı ", "adı soyadı ", "Adi Soyad1 : "])
@pytest.mark.parametrize("ad", ["ZELKIF HORTAMAN", "MEHNET K0RKMAZ", "DENİZ TAŞ"])
def test_yan_yana_ad_alanlari_taranmis_sayfada_maskelenir(etiket, ad):
    # iki nokta okunmamış ya da ad bozuk okunmuş olsa da etiketin ardındaki ad açık kalmaz; adlar uydurmadır
    m = T.Maskeleyici(adlar=True).satirli(f"{etiket}{ad} {etiket}{ad}\nUnvanı mühendis Unvanı başkan\n", ocr=True)
    assert not [w for w in ad.split() if w in m] and "mühendis" in m


@pytest.mark.parametrize("satir", ["S.No Adı Soyadı Görevi İmzası", "Adı Soyadı Komisyon Üyesi İmza"])
def test_ad_etiketi_ardindaki_alan_adi_acik_kalir(satir):
    assert T.K.ocr_ad_etiketi_araliklari(satir) == []
