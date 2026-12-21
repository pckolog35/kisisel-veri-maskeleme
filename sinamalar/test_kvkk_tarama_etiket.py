"""
Kişisel Veri Maskeleme: numaralı ve rollü etiket, dosya numarası ayarı, UDF, önizlemede elle düzeltme (0.25.0, 25.11.2026)
- Kaynak: program (uydurma belge, geçici ayar klasörü) · Çıktı: pytest
- Kullanım: python -m pytest sinamalar/test_kvkk_tarama_etiket.py -q
Son güncelleme: 2026-11-25
"""
import base64
import io
import json
import os
import re
import sys
import zipfile
from pathlib import Path

import pytest

BURA = Path(__file__).resolve().parent
PROG = BURA.parent if (BURA.parent / "tarama.py").is_file() else BURA.parents[1] / "tools" / "kvkk-tarama"
os.environ["KVKK_TARAMA_AYAR"] = str(BURA / "veri" / "kvkk-tarama-ayar")
sys.path.insert(0, str(PROG))
import kurallar as K  # noqa: E402
import tarama as T  # noqa: E402


def iki(metin, **k):
    """Programın iki geçişi: roller ve adlar ilk geçişte öğrenilir."""
    mk = T.Maskeleyici(adlar=True, **k)
    mk.satirli(metin)
    mk = mk.yayilimli()
    m = mk.satirli(metin)
    assert not any(mk.kalinti(x) for x in m.split("\n")), m
    return m


# ------------------------------------------------------------------ numaralı etiket
def test_her_tur_numarali_ve_ayni_deger_ayni_numara():
    m = iki("Cep: 0532 111 22 33\nTel: +90 532 111 22 33\nCep: 0541 222 33 44\n"
            "Adres: Çınar Mah. Gül Sok. No: 7/3 Çankaya Ankara\nDoğum Tarihi: 12.03.1985\n")
    assert m.count("[CEP#1]") == 2 and m.count("[CEP#2]") == 1
    assert "[ADRES#1]" in m and "[ADRES#2]" not in m and "[DOĞUM#1]" in m and "[DOĞUM#2]" not in m
    assert "silindi" not in m


def test_eposta_numarali_ve_alan_adi():
    m = iki("Yazışma: bir.kisi@gmail.com, BIR.KISI@gmail.com, kisi@ozelalanadi.com.tr")
    assert m.count("[E-POSTA#1 · gmail.com]") == 2 and "[E-POSTA#2]" in m and "ozelalanadi" not in m


def test_saglik_ve_sifre_numarasiz():
    assert T.Maskeleyici().etiket("SAĞLIK", "A Rh+") == "[SAĞLIK silindi]"
    assert T.Maskeleyici().etiket("ŞİFRE", "abc") == "[ŞİFRE silindi]"


def test_numara_degerden_turemez_kuyruk_kapali():
    assert T.Maskeleyici().etiket("IBAN", "TR330006100519786457841326") == "[IBAN#1]"
    assert T.Maskeleyici(kuyruk=True).etiket("IBAN", "TR330006100519786457841326") == "[IBAN#1 …1326]"


@pytest.mark.parametrize("e", ["[KİŞİ#1]", "[DAVACI#2]", "[MÜŞTEKİ#1]", "[CEP#12]", "[E-POSTA#1]", "[E-POSTA#1 · gmail.com]",
                               "[IBAN#1 …1326]", "[ADRES#1]", "[DOSYA#3]", "[HÂKİM#1]", "[GSM silindi]", "[silindi]"])
def test_etiket_kapida_taninir(e):
    assert T._MASKE_ETIKETI.fullmatch(e)


@pytest.mark.parametrize("e", ["[AHMET#1]", "[YILMAZ#12]"])
def test_bilinmeyen_ad_etiket_sayilmaz(e):
    assert not T._MASKE_ETIKETI.fullmatch(e)


def test_etiketlerin_hepsi_bilinen_ad():
    for tur in K.MASKE_DAYANAK:
        if re.fullmatch(r"[A-ZÇĞİÖŞÜÂ-]+", tur) and tur not in T.Maskeleyici.NUMARASIZ:
            e = T.Maskeleyici().etiket(tur, "deneme 5321112233")
            assert T._MASKE_ETIKETI.fullmatch(e), (tur, e)


def test_ikinci_tarama_etiketi_bozmaz():
    m = iki("Davacı: Rojda Berzani\nAdres: Çınar Mah. Gül Sok. No: 7/3 Çankaya Ankara\nCep: 0532 111 22 33\n"
            "Doğum Tarihi: 12.03.1985\nPasaport no: U12345678\n")
    assert T.Maskeleyici(adlar=True, terimler=["kişi", "davacı", "adres"]).metin(m).count("[[") == 0


# ------------------------------------------------------------------ rol
@pytest.mark.parametrize("metin, beklenen", [
    ("Davacı Rojda Berzani geldi.", "Davacı [DAVACI#1] geldi."),
    ("DAVALI : Rojda BERZANİ", "DAVALI : [DAVALI#1]"),
    ("Davacı vekili Av. Suzan Kılıç söz aldı.", "Davacı vekili Av. [VEKİL#1] söz aldı."),
    ("Tanıklar Ali Kaya, Veli Şahin ve Hasan Öztürk dinlendi.", "Tanıklar [TANIK#1], [TANIK#2] ve [TANIK#3] dinlendi."),
    ("Bilirkişi Dr. Rojda Berzani rapor verdi.", "[BİLİRKİŞİ#1] rapor verdi."),
    ("Rojda Berzani (alacaklı) geldi.", "[ALACAKLI#1] (alacaklı) geldi."),
    ("Toplantıya katılan Rojda Berzani imzaladı.", "Toplantıya katılan [KİŞİ#1] imzaladı."),
    ("Tanık Rojda Berzani, Mehmet Yılmaz ile görüştü.", "[TANIK#1], [KİŞİ#1] ile görüştü."),
])
def test_rol_etiketi(metin, beklenen):
    assert beklenen in iki(metin)


def test_baskan_vekili_taraf_vekili_degildir():
    assert "VEKİL#" not in iki("Belediye Başkan Vekili Rojda Berzani katıldı.")


def test_rol_sonradan_ogrenilince_bastan_yazilir():
    m = T.metin_maskele("Rojda Berzani kiraya vermiştir.\nAlacaklı: Rojda Berzani\nBorçlu: Mehmet Yılmaz\n")
    assert m["durum"] == "tamam", m
    assert m["metin"].count("[ALACAKLI#1]") == 2 and "[BORÇLU#1]" in m["metin"] and "KİŞİ#" not in m["metin"]


def test_ayni_kisi_iki_rol_tek_etiket():
    m = iki("Alacaklı: Rojda Berzani\nKefil: Rojda Berzani\nKefil: Mehmet Yılmaz\n")
    assert m.count("[ALACAKLI#1]") == 2 and m.count("[KEFİL#1]") == 1


# ------------------------------------------------------------------ dosya numarası
DOSYALI = ("2024/123 Esas, 2025/9 Karar; E. 2020/1 K. 2021/5; Esas No: 2019/44; Soruşturma No: 2024/1234; "
           "3. İcra Dairesinin 2023/456 sayılı dosyası; 2022/8 E.")


def test_dosya_no_varsayilan_acik_kalir():
    assert T.Maskeleyici(adlar=True).metin(DOSYALI) == DOSYALI


def test_dosya_no_ayarla_maskelenir():
    m = T.Maskeleyici(adlar=True, dosya_no=True).metin(DOSYALI)
    assert not re.search(r"\d{4}/\d", m) and "[DOSYA#1] Esas" in m
    kalan = "4734 sayılı Kanun, 2026/7 sayılı Genelge, 2024/7 sayılı Tebliğ, 25/11/2026 tarihli yazı"
    assert T.Maskeleyici(adlar=True, dosya_no=True).metin(kalan) == kalan


# ------------------------------------------------------------------ UDF
def udf(yol, metin, ogeler, ek=None, on="", ad="content.xml"):
    with zipfile.ZipFile(yol, "w") as z:
        z.writestr(ad, on + f'<template format_id="1.7"><content><![CDATA[{metin}]]></content>'
                   f'<elements resolver="hvl-default">{ogeler}</elements></template>')
        for n, v in (ek or {}).items():
            z.writestr(n, v)
    return yol


def par(bas, uz):
    return f'<paragraph><content startOffset="{bas}" length="{uz}" /></paragraph>'


def docx_metni(yol):
    return T.onizleme_metni(yol)


def satirlar(*s):
    metin, oge, n = "", [], 0
    for x in s:
        u = len((x + "\n").encode("utf-16-le")) // 2
        metin, n, _ = metin + x + "\n", n + u, oge.append(par(n, u))
    return metin, oge


def test_udf_islenir(tmp_path):
    m, o = satirlar("DİLEKÇE 😀 örneği", "Alacaklı: Rojda Berzani", "Cep: 0532 111 22 33", "Kira bedelinin ödenmesi istenir.")
    r = T.isle(udf(tmp_path / "a.udf", m, "".join(o), {"sign.sgn": b"x"}), cikis=tmp_path / "c")
    assert r["durum"] == "tamam", r
    c = docx_metni(r["cikti"][0])
    assert "Alacaklı: [ALACAKLI#1]" in c and "[CEP#1]" in c and "Kira bedelinin ödenmesi" in c and "Rojda" not in c
    assert "😀 örneği" in c and any("imza" in u for u in r["uyari"])
    assert Path(r["cikti"][0]).suffix == ".docx" and "udf" in Path(r["cikti"][0]).name


def test_udf_tablo_ust_bilgi_ve_sahipsiz_metin(tmp_path):
    m, o = satirlar("Üst yazı", "Adı Soyadı", "Telefon", "Rojda Berzani", "0532 111 22 33", "Cep: 0541 222 33 44")
    tablo = (f'<table><row><cell>{o[1]}</cell><cell>{o[2]}</cell></row>'
             f'<row><cell>{o[3]}</cell><cell>{o[4]}</cell></row></table>')
    y = udf(tmp_path / "a.udf", m, f"<header>{o[0]}</header>" + tablo)       # son satırı hiçbir öğe göstermiyor
    v = T.udf_oku(y)
    assert v["bolumler"][0][1][0] == ("tablo", [["Adı Soyadı", "Telefon"], ["Rojda Berzani", "0532 111 22 33"]])
    assert v["bolumler"][1] == ("word/header1.xml", [("p", "Üst yazı")])
    r = T.isle(y, cikis=tmp_path / "c")
    assert r["durum"] == "tamam", r
    c = docx_metni(r["cikti"][0])
    assert "Rojda" not in c and "532 111" not in c and "541 222" not in c and "Üst yazı" in c and "[CEP#1]" in c


def test_udf_hatali_uzunluk_metin_dusurmez(tmp_path):
    y = udf(tmp_path / "a.udf", "Cep: 0532 111 22 33 notu\nSon satır\n", par(0, 9) + par(5000, 9) + par("x", 3))
    c = "\n".join(p for _, p in T.udf_oku(y)["bolumler"][0][1])
    assert "Son satır" in c and "notu" in c


def test_udf_kirmizi_damga(tmp_path):
    m, o = satirlar("GİZLİ", "Konu: deneme yazısı")
    assert T.isle(udf(tmp_path / "a.udf", m, "".join(o)), cikis=tmp_path / "c")["durum"] == "kirmizi"
    assert not list((tmp_path / "c").glob("*"))


@pytest.mark.parametrize("on", ['<!DOCTYPE t [<!ENTITY a "aaaa">]>', '<!DOCTYPE template SYSTEM "file:///c:/x">'])
def test_udf_doctype_islenmez(tmp_path, on):
    m, o = satirlar("metin burada")
    assert T.isle(udf(tmp_path / "a.udf", m, "".join(o), on=on), cikis=tmp_path / "c")["durum"] == "red"


@pytest.mark.parametrize("icerik", [b"", b"duz metin", b"PK\x03\x04bozuk"])
def test_udf_bozuk_dosya_reddedilir(tmp_path, icerik):
    (tmp_path / "a.udf").write_bytes(icerik)
    assert T.isle(tmp_path / "a.udf", cikis=tmp_path / "c")["durum"] == "red"


def test_udf_content_yoksa_ve_bossa_reddedilir(tmp_path):
    assert T.isle(udf(tmp_path / "a.udf", "x", "", ad="baska.xml"), cikis=tmp_path / "c")["durum"] == "red"
    assert T.isle(udf(tmp_path / "b.udf", "", ""), cikis=tmp_path / "c")["durum"] == "red"


def test_udf_sikistirma_bombasi(tmp_path):
    with zipfile.ZipFile(tmp_path / "a.udf", "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("content.xml", "<template><content>" + "a" * 250_000_000 + "</content></template>")
    r = T.isle(tmp_path / "a.udf", cikis=tmp_path / "c")
    assert r["durum"] == "red" and "işlenmedi" in r["sebep"][0]


def test_udf_gomulu_gorsel_okunur(tmp_path, monkeypatch):
    from PIL import Image
    b = io.BytesIO()
    Image.new("RGB", (40, 40), "white").save(b, "PNG")
    gorulen = []
    monkeypatch.setattr(T, "_gorsel_karari", lambda v, n: gorulen.append(v) or ("okundu", "Cep: 0532 111 22 33"))
    m, o = satirlar("Resimli yazı")
    v = T.udf_oku(udf(tmp_path / "a.udf", m, "".join(o)
                      + f'<paragraph><image imageData="{base64.b64encode(b.getvalue()).decode()}"/></paragraph>'))
    assert gorulen == [b.getvalue()] and "0532 111" in v["sinif_metni"]


def test_udf_klasorde_taranir():
    assert ".udf" in T.TURLER


# ------------------------------------------------------------------ önizlemede elle düzeltme
def _belge(tmp_path):
    y = tmp_path / "a.txt"
    y.write_text("Başvuru: Rojda Berzani ve Mehmet Yılmaz\nCep: 0532 111 22 33\nBuğday Vadisi işi sürüyor.\n", encoding="utf-8")
    return y


def test_elle_maskeleme_yalniz_o_belgede(tmp_path):
    y = _belge(tmp_path)
    r = T.isle(y, cikis=tmp_path / "c", duzelt={"terimler": ["Buğday Vadisi"]})
    assert r["durum"] == "tamam" and "[TERİM#1] işi" in T.onizleme_metni(r["cikti"][0])
    r = T.isle(y, cikis=tmp_path / "c", duzelt={})
    assert "Buğday Vadisi" in T.onizleme_metni(r["cikti"][0])


def test_maske_kaldirma(tmp_path):
    y = _belge(tmp_path)
    r = T.isle(y, cikis=tmp_path / "c", duzelt={})
    etiket = next(e for e, v in r["degerler"].items() if any("mehmet" in x for _, x in v))
    assert not any("CEP" in e for e in r["degerler"])
    r = T.isle(y, cikis=tmp_path / "c", duzelt={"acik": r["degerler"][etiket]})
    m = T.onizleme_metni(r["cikti"][0])
    assert r["durum"] == "tamam" and "Mehmet Yılmaz" in m and "Rojda" not in m and "0532" not in m


@pytest.mark.parametrize("tur, deger", [("GSM", "0532 111 22 33"), ("IBAN", "TR330006100519786457841326"),
                                        ("E-POSTA", "a.b@gmail.com"), ("SAĞLIK", "a"), ("TC", "10000000146")])
def test_kesin_numaralar_acilamaz(tur, deger):
    mk = T.Maskeleyici(adlar=True)
    mk.acik = {(tur, K.katla(re.sub(r"\s", "", deger)))}
    assert mk.etiket(tur, deger) != deger


def test_kirmizi_belge_elle_duzeltmeyle_gecmez(tmp_path):
    y = tmp_path / "a.txt"
    y.write_text("GİZLİ\nKonu: deneme\n", encoding="utf-8")
    assert T.isle(y, cikis=tmp_path / "c", duzelt={"acik": {("KİŞİ", "gizli")}})["durum"] == "kirmizi"


def test_eslesme_diske_yazilmaz(tmp_path, monkeypatch):
    monkeypatch.setattr(T, "GUNLUK", tmp_path / "gunluk.jsonl")
    y = _belge(tmp_path)
    r = T.isle(y, cikis=tmp_path / "c", duzelt={})
    T.gunluk_yaz(y, r)
    g = (tmp_path / "gunluk.jsonl").read_text(encoding="utf-8")
    assert g.strip() and "degerler" not in g and "rojda" not in g.lower()
    assert "degerler" not in T.isle(y, cikis=tmp_path / "c")


@pytest.mark.skipif(sys.platform != "win32", reason="pencere sınaması Windows içindir")
def test_pencerede_elle_duzeltme(tmp_path, monkeypatch):
    import tkinter as tk
    from tkinter import ttk
    monkeypatch.setattr(K, "AYAR_KLASORU", tmp_path)
    monkeypatch.setattr(K, "AYAR_DOSYASI", tmp_path / "ayarlar.json")
    monkeypatch.setattr(K, "OZEL_TERIMLER", tmp_path / "ozel-terimler.txt")
    monkeypatch.setattr(T, "TEMIZ", tmp_path / "temiz")
    monkeypatch.setattr(T, "GUNLUK", tmp_path / "gunluk.jsonl")
    for f in (K.ayarlar, K._personel, K._master, K._kurum_kisileri, K._unvan_sayilari):
        f.cache_clear()
    y, asil, hata, son = _belge(tmp_path), tk.Tk.mainloop, [], {}

    def hepsi(w):
        for c in w.winfo_children():
            yield c
            yield from hepsi(c)

    def onizleme(kok):
        ust = [x for x in kok.winfo_children() if isinstance(x, tk.Toplevel) and x.title().startswith("Temiz kopya")]
        return ust[-1] if ust else None

    def bas(w, yazi):
        next(x for x in hepsi(w) if isinstance(x, ttk.Button) and x.cget("text") == yazi).invoke()

    def kutu(p):
        return next(x for x in hepsi(p) if isinstance(x, tk.Text))

    def adim(kok, n=0, kalan=150):
        try:
            tablo = next(x for x in hepsi(kok) if isinstance(x, ttk.Treeview))
            p = onizleme(kok)
            hazir = (n == 0 and tablo.get_children() and "taranıyor" not in tablo.item(tablo.get_children()[0])["values"][1]) \
                or (n == 1 and p and "[TERİM#1]" in kutu(p).get("1.0", "end")) \
                or (n == 2 and p and "Mehmet" in kutu(p).get("1.0", "end"))
            if not hazir and kalan:
                kok.after(100, adim, kok, n, kalan - 1)
                return
            assert hazir, n
            if n == 0:
                bas(kok, "Önizle")
                p = onizleme(kok)
                k = kutu(p)
                i = k.search("uğday", "1.0")                 # kelimenin ortasından seçim: kelime sınırına genişler
                k.tag_add("sel", i, i + "+9c")
                bas(p, "Seçileni maskele")
            elif n == 1:
                k = kutu(p)
                i = k.search("[KİŞİ#2]", "1.0")
                k.tag_add("sel", i, i + "+8c")
                bas(p, "Maskeyi kaldır")
            else:
                son["metin"] = kutu(p).get("1.0", "end")
                kok.after(50, kok.destroy)
                return
            kok.after(100, adim, kok, n + 1)
        except Exception as e:
            hata.append(e)
            kok.after(50, kok.destroy)

    def kisa(self, n=0):
        self.after(200, adim, self)
        asil(self, n)
    monkeypatch.setattr(tk.Tk, "mainloop", kisa)
    T.pencere([str(y)])
    assert not hata, hata
    assert "Mehmet Yılmaz" in son["metin"] and "[TERİM#1] işi" in son["metin"] and "Rojda" not in son["metin"]
    assert len(list((tmp_path / "temiz").glob("*"))) == 1          # eski kopyanın yerine geçti
    assert not (tmp_path / "ozel-terimler.txt").exists()


def test_dosya_no_ayari_programda_gecerli(tmp_path, monkeypatch):
    monkeypatch.setattr(K, "AYAR_KLASORU", tmp_path)
    monkeypatch.setattr(K, "AYAR_DOSYASI", tmp_path / "ayarlar.json")
    (tmp_path / "ayarlar.json").write_text(json.dumps({"dosya_no": True}), encoding="utf-8")
    K.ayarlar.cache_clear()
    try:
        assert "[DOSYA#1]" in T.metin_maskele("Esas No: 2024/123 sayılı dava görüldü.")["metin"]
    finally:
        monkeypatch.undo()
        K.ayarlar.cache_clear()


@pytest.fixture(autouse=True, scope="module")
def _onbellek_temizle():
    """Geçici ayarla dolan önbellek sonraki sınama dosyasına taşınmaz (dosya sırası değişince ad listesi boş kalıyordu)."""
    yield
    for f in (K.ayarlar, K._personel, K._master, K._kurum_kisileri, K._unvan_sayilari):
        f.cache_clear()


def _ornek_belirtec():
    """Uydurma belirteç: gövdesi JSON olmayan üç parçalı biçim."""
    parca = [base64.urlsafe_b64encode(x).decode().rstrip("=") for x in (b'{"alg":"yok"}', b"uydurma-govde-1", b"uydurma-imza-22")]
    return ".".join(parca)


@pytest.mark.parametrize("metin, deger", [
    ("Bilgi için (505) 638-79-30 aranabilir.", "638-79-30"),
    ("müşterisinin VKN bilgisi 8428480805, dosyadadır", "8428480805"),
    ("eşi (212) 713-77-26 arandı", "713-77"),
    ("Kazaya karışan 17 M 75999 plakalı araç", "75999"),
    ("Oturum belirteci " + _ornek_belirtec() + " kullanıldı", _ornek_belirtec()[-12:]),
])
def test_acik_kume_bosluklari(metin, deger):
    """25.11.2026 açık sınama kümesi ölçümünde kaçan yazımlar."""
    assert deger not in T.Maskeleyici(adlar=True).metin(metin)


@pytest.mark.parametrize("metin, deger", [
    ("Şirket VKN (10 hane): 1234567890", "1234567890"),
    ("Kadıköy V.D. — 1234567890", "1234567890"),
    ("Vergi Dairesi / No: Kadıköy 1234567808", "1234567808"),
    ("Kadıköy Vergi Dairesi 1234567808", "1234567808"),
    ("Vergi Dairesi: Kadıköy, VKN 1234567808", "1234567808"),
])
def test_vkn_parantez_ve_vergi_dairesi(metin, deger):
    """29.11.2026: parantezli etiket ve vergi dairesi yazımında VKN açık kalıyordu."""
    assert deger not in T.Maskeleyici(adlar=True).metin(metin)


@pytest.mark.parametrize("metin", ["5018 s.K. m.48 vd. 1234567890 sayılı yazı",
                                   "Kadıköy V.D. — 1234567891", "Vergi Dairesi Müdürlüğüne 12.345.678,90 TL"])
def test_vkn_vergi_dairesi_fazla_silmez(metin):
    """Tek noktalı "vd." (ve devamı), denetim hanesi tutmayan sayı ve tutar silinmez."""
    assert T.Maskeleyici(adlar=True).metin(metin) == metin


@pytest.mark.parametrize("metin", ["(555) kalem 1.250,00 TL", "Sözleşme bedeli (500) 120 35,50 TL", "VKN bilgisi 1234567891", "(212) 713 adet"])
def test_acik_kume_fazla_silmez(metin):
    assert T.Maskeleyici(adlar=True).metin(metin) == metin


# ------------------------------------------------------------------ bağımsız inceleme bulguları (26.11.2026)
def _hepsini_ac(metin, yol, ek=".txt"):
    """Önizlemede her etiketin maskesi kaldırılırsa çıkan metin."""
    y = yol / ("b" + ek)
    y.write_text(metin, encoding="utf-8")
    r = T.isle(y, cikis=yol / "c", duzelt={})
    acik = set().union(*r["degerler"].values()) if r.get("degerler") else set()
    r = T.isle(y, cikis=yol / "c", duzelt={"acik": acik})
    return "\n".join(T.onizleme_metni(c) for c in r["cikti"])


@pytest.mark.parametrize("on", ["Adres: Çınar Mah. Gül Sok. No: 7/3 Çankaya Ankara ", "Anne adı: Fatma ", "https://x.com/",
                                "Instagram: @", "Doğum yeri ve tarihi: Ankara "])
@pytest.mark.parametrize("deger", ["10000000146", "0532 111 22 33", "0312 444 55 66", "ornek.kisi@gmail.com"])
def test_genis_maskenin_icindeki_numara_acilmaz(on, deger, tmp_path):
    c = _hepsini_ac("Konu\n" + on + deger + "\nSon satır\n", tmp_path)
    assert deger not in c and deger[-5:] not in c


def test_adresteki_pasaport_acilmaz(tmp_path):
    assert "U12345678" not in _hepsini_ac("Konu\nAdres: Çınar Mah. Gül Sok. No: 7/3 Ankara U12345678\nSon\n", tmp_path)


def test_yalin_adres_hala_acilabilir(tmp_path):
    assert "Gül Sok" in _hepsini_ac("Konu\nAdres: Çınar Mah. Gül Sok. No: 7/3 Çankaya/Ankara\nSon\n", tmp_path)


@pytest.mark.parametrize("metin", ["Instagram: @0532 111 22 33", "Anne adı: Fatma TR33 0006 1005 1978 6457 8413 26",
                                   "Doğum Tarihi: 1 11 1985", "Cep: 0312 5321112"])
def test_kesisen_ve_bosluklu_deger_maskelenir(metin):
    assert not re.search(r"\d{3}|\d \d", T.Maskeleyici(adlar=True).metin(metin))


@pytest.mark.parametrize("kayma", [-6, -3, -2, -1, 1, 2, 6, 9])
def test_udf_kaymis_duzen_deger_bolmez(kayma, tmp_path):
    s = ["Başvuru dilekçesi", "Alacaklı: Rojda Berzani", "Cep: 0532 111 22 33", "T.C. Kimlik No: 10000000146",
         "E-posta: rojda.b@gmail.com", "Son cümle burada biter"]
    m, oge, n = "\n".join(s) + "\n", [], 0
    for x in s:
        oge.append(par(max(0, n + kayma), len(x) + 1))
        n += len(x) + 1
    r = T.isle(udf(tmp_path / "a.udf", m, "".join(oge)), cikis=tmp_path / "c")
    c = docx_metni(r["cikti"][0]) if r["cikti"] else ""
    sade = re.sub(r"\s", "", c)
    assert not any(g in sade for g in ("0532111", "100000", "rojda.b", "Berz", "zani", "00146", "2233")), c
    assert r["durum"] == "red" or "Son cümle burada biter" in c


def test_udf_yarim_kosu_deger_bolmez(tmp_path):
    r = T.isle(udf(tmp_path / "a.udf", "Cep: 0532 111 22 33\nson\n", par(0, 13) + par(20, 4)), cikis=tmp_path / "c")
    assert "22 33" not in docx_metni(r["cikti"][0])


def test_udf_sisirme_reddedilir(tmp_path):
    m = "satır " * 2000 + "\n"
    assert T.isle(udf(tmp_path / "b.udf", m, par(0, len(m)) * 200), cikis=tmp_path / "c")["durum"] == "red"


def test_dosya_no_uzun_boslukta_takilmaz():
    import time
    t = time.process_time()
    K.dosya_no_araliklari("karar" + " " * 8000 + "x " + "esas" + " " * 4000 + "karar" + " " * 4000)
    assert time.process_time() - t < 3


def test_cok_farkli_deger_hizli():
    import time
    m, t = T.Maskeleyici(adlar=True), time.process_time()
    for i in range(20000):
        m.etiket("KİŞİ", "Uydurma%d Kişi" % i)
    assert time.process_time() - t < 4


@pytest.mark.parametrize("metin", ["2024/7 Karar sayılı Cumhurbaşkanı Kararı", "Bütçe 2024/2025 karar dönemi", "2024/12 e fatura"])
def test_dosya_no_fazla_silmez(metin):
    assert T.Maskeleyici(adlar=True, dosya_no=True).metin(metin) == metin


def test_hazir_etiketle_numara_karismaz(tmp_path):
    y = tmp_path / "b.txt"
    y.write_text("[KİŞİ#1] ile Sayın Rojda Berzani görüştü.\n", encoding="utf-8")
    c = T.onizleme_metni(T.isle(y, cikis=tmp_path / "c")["cikti"][0])
    assert "[KİŞİ#1]" in c and "[KİŞİ#2]" in c


def test_ulke_kodu_farkli_telefon_ayri_numara_alir():
    m = T.Maskeleyici(adlar=True).metin("Cep: +90 532 111 22 33\nCep: 0532 111 22 33\nTel: +49 532 111 22 33")
    assert m.count("[CEP#1]") == 2 and "111" not in m


def test_eposta_etiketine_ad_saklanamaz():
    assert "Rojda" not in T.Maskeleyici(adlar=True).metin("[E-POSTA#1 · Rojda.Berzani.0532.111.22.33]")
    d = T.Maskeleyici(adlar=True).metin("a.b@gmail.com, x.y@ankara.edu.tr")
    assert T.Maskeleyici(adlar=True).metin(d) == d


def test_unvan_kisaltmasi_kisi_sayilmaz():
    m = T.Maskeleyici(adlar=True).metin("Vekili: Av. Rojda Berzani")
    assert "Rojda" not in m and "#2]" not in m


def test_sayi_ve_tarih_hucresi_elle_maskelenir(tmp_path):
    import datetime
    import openpyxl
    wb = openpyxl.Workbook()
    for s in (["Kalem", "Kod", "Tarih"], ["Vida", 45871, datetime.datetime(2026, 3, 12)]):
        wb.active.append(s)
    wb.save(tmp_path / "x.xlsx")
    r = T.isle(tmp_path / "x.xlsx", cikis=tmp_path / "c", duzelt={"terimler": ["45871", "2026-03-12 00:00:00"]})
    assert r["durum"] == "tamam", r
    c = T.onizleme_metni(r["cikti"][0])
    assert "45871" not in c and "2026-03-12" not in c


@pytest.mark.skipif(sys.platform != "win32", reason="pencere sınaması Windows içindir")
def test_baska_belgenin_kopyasi_silinmez(tmp_path, monkeypatch):
    """A'nın kopyası elle silinip adı B'ye geçtiyse A'daki düzeltme B'nin kopyasını silmez; eski önizlemeler kapanır."""
    import tkinter as tk
    from tkinter import ttk
    monkeypatch.setattr(K, "AYAR_KLASORU", tmp_path)
    monkeypatch.setattr(K, "AYAR_DOSYASI", tmp_path / "ayarlar.json")
    monkeypatch.setattr(K, "OZEL_TERIMLER", tmp_path / "ozel-terimler.txt")
    monkeypatch.setattr(T, "TEMIZ", tmp_path / "temiz")
    monkeypatch.setattr(T, "GUNLUK", tmp_path / "gunluk.jsonl")
    a, b = tmp_path / "a.txt", tmp_path / "b.txt"
    a.write_text("Davacı Rojda Berzani ve davalı Mehmet Yılmaz\nBuğday işi\n", encoding="utf-8")
    b.write_text("Tanık Fatma Kaya\nİkinci belge\n", encoding="utf-8")
    asil, hata = tk.Tk.mainloop, []

    def hepsi(w):
        for c in w.winfo_children():
            yield c
            yield from hepsi(c)

    def ustler(kok):
        return [x for x in kok.winfo_children() if isinstance(x, tk.Toplevel) and x.title().startswith("Temiz kopya")]

    def bas(w, yazi):
        next(x for x in hepsi(w) if isinstance(x, ttk.Button) and x.cget("text") == yazi).invoke()

    def adim(kok, n=0, kalan=200):
        try:
            tablo = next(x for x in hepsi(kok) if isinstance(x, ttk.Treeview))
            sat = [str(tablo.item(i)["values"]) for i in tablo.get_children()]
            if n == 0:
                hazir = len(sat) == 2 and all("SARI" in s or "YEŞİL" in s for s in sat)
            else:
                hazir = any("[TERİM#1]" in p.read_text(encoding="utf-8") for p in (tmp_path / "temiz").glob("*"))
            if not hazir and kalan:
                kok.after(100, adim, kok, n, kalan - 1)
                return
            assert hazir, (n, sat)
            if n == 0:
                for _ in range(2):
                    tablo.selection_set(tablo.get_children()[0])
                    kok.update()
                    bas(kok, "Önizle")
                k1, k2 = sorted((tmp_path / "temiz").glob("*"))
                if "İkinci belge" in k1.read_text(encoding="utf-8"):
                    k1, k2 = k2, k1
                k1.unlink()
                os.replace(k2, k1)
                p = ustler(kok)[-1]
                k = next(x for x in hepsi(p) if isinstance(x, tk.Text))
                i = k.search("Buğday", "1.0")
                k.tag_add("sel", i, i + "+6c")
                bas(p, "Seçileni maskele")
                kok.after(300, adim, kok, 1)
                return
            kok.after(600, son, kok)
            return
        except Exception as e:
            hata.append(e)
        kok.after(50, kok.destroy)

    def son(kok):
        try:
            assert len(ustler(kok)) <= 1
        except Exception as e:
            hata.append(e)
        except AssertionError as e:
            hata.append(e)
        kok.after(50, kok.destroy)

    monkeypatch.setattr(tk.Tk, "mainloop", lambda self, n=0: (self.after(200, adim, self), asil(self, n)))
    for kalan in (2, 1, 0):
        try:
            T.pencere([str(a), str(b)])
            break
        except tk.TclError as e:            # GitHub sunucusunda Tk ara sıra init.tcl dosyasını okuyamıyor
            if "init.tcl" not in str(e) or not kalan:
                raise
    assert not hata, hata
    metinler = [p.read_text(encoding="utf-8") for p in (tmp_path / "temiz").glob("*")]
    assert any("İkinci belge" in m for m in metinler) and any("[TERİM#1]" in m for m in metinler)


@pytest.mark.parametrize("son", [b"\r\n", b"\n", b"\r"])
@pytest.mark.parametrize("ek", [".txt", ".csv"])
def test_satir_sonu_cogalmaz(son, ek, tmp_path):
    (tmp_path / ("a" + ek)).write_bytes(son.join("No;Konu|1;Davacı Rojda Berzani|2;Buğday".encode().split(b"|")))
    c = Path(T.isle(tmp_path / ("a" + ek), cikis=tmp_path / "c")["cikti"][0])
    assert b"\r\r" not in c.read_bytes() and len(c.read_text(encoding="utf-8").strip().split("\n")) == 3


def test_ocr_numaradan_sonraki_parantez_kalir():
    metin = "(TC Kimlik No: 12345678950) vekili"
    for a, b, tur, _ in K.bulgular(metin, ocr=True):
        assert metin[b - 1].isdigit(), metin[a:b]


# ------------------------------------------------------------------ gerçek UYAP belgesi denemesi (26.11.2026)
# Açık depolardaki 25 gerçek .udf ile denendi; çıkan kusurlar aşağıda uydurma verilerle sabitlendi.
def test_uyap_kimlik_satiri_maskelenir():
    m = T.Maskeleyici(adlar=True).metin("SANIK : ROJDA BERZANI, Hüseyin ve Fatma kızı, 01/01/1980 KONYA doğumlu,"
                                        " Mehmet Ali ve Zeynep oğlu, 12.03.1975 Kars / Sarıkamış doğumlu")
    for g in ("Hüseyin", "Fatma", "1980", "KONYA", "Zeynep", "Mehmet Ali", "1975", "Sarıkamış"):
        assert g not in m, (g, m)
    assert "doğumlu" in m and "kızı" in m


def test_anne_baba_kalibi_yer_adini_silmez():
    assert T.Maskeleyici(adlar=True).metin("Ankara ve İstanbul arası yol") == "Ankara ve İstanbul arası yol"


@pytest.mark.parametrize("metin", ["HAKİM\t: Rojda BERZANI 123456", "Hâkim 123456\n  e-imzalıdır", "KATİP : Ali VELİ 654321",
                                   "Katip 654321 ¸"])
def test_uyap_imza_sicili_maskelenir(metin):
    m = T.Maskeleyici(adlar=True).metin(metin)
    assert "123456" not in m and "654321" not in m and "[SİCİL#" in m


def test_sicil_kurali_sayili_karari_silmez():
    assert "12345 sayılı" in T.Maskeleyici(adlar=True).metin("Üye 12345 sayılı karar")


def test_udf_paragraf_ici_metin_okunur(tmp_path):
    """Bazı araçlar metni konum vermeden paragrafın kendi <content> öğesine yazar; reddedilmez, maskelenir."""
    y = tmp_path / "a.udf"
    with zipfile.ZipFile(y, "w") as z:
        z.writestr("content.xml", '<?xml version="1.0" encoding="UTF-8"?><template format_id="1.8"><properties/>'
                   '<elements><paragraph><content>Başvuru dilekçesi</content></paragraph>'
                   '<paragraph><content>Davacı Rojda Berzani, Cep: 0532 111 22 33</content></paragraph>'
                   '<paragraph><content>Son cümle</content></paragraph></elements></template>')
    r = T.isle(y, cikis=tmp_path / "c")
    assert r["durum"] == "tamam", r
    c = docx_metni(r["cikti"][0])
    assert "Rojda" not in c and "111 22" not in c and "Son cümle" in c and "Başvuru dilekçesi" in c


def test_elle_terim_degeri_kayitli_ama_acilmaz(tmp_path):
    y = tmp_path / "b.txt"
    y.write_text("Konu: Buğday alımı\nDavacı Rojda Berzani\n", encoding="utf-8")
    r = T.isle(y, cikis=tmp_path / "c", duzelt={"terimler": ["Buğday"]})
    assert any(t == "TERİM" for v in r["degerler"].values() for t, _ in v)
    acik = set().union(*r["degerler"].values())
    r = T.isle(y, cikis=tmp_path / "c", duzelt={"terimler": ["Buğday"], "acik": acik})
    assert "Buğday" not in T.onizleme_metni(r["cikti"][0])


def test_elle_eklenen_terim_geri_alinir(tmp_path, monkeypatch):
    """Önizlemede yanlışlıkla maskelenen terim [TERİM#1] etiketine tıklanıp 'Maskeyi kaldır' ile geri alınır."""
    import tkinter as tk
    from tkinter import ttk
    monkeypatch.setattr(T, "TEMIZ", tmp_path / "temiz")
    monkeypatch.setattr(T, "GUNLUK", tmp_path / "gunluk.jsonl")
    a = tmp_path / "a.txt"
    a.write_text("Davacı Rojda Berzani\nBuğday işi\n", encoding="utf-8")
    asil, hata, gorulen = tk.Tk.mainloop, [], []

    def hepsi(w):
        for c in w.winfo_children():
            yield c
            yield from hepsi(c)

    def kopya():
        return "".join(p.read_text(encoding="utf-8") for p in (tmp_path / "temiz").glob("*"))

    def ust(kok):
        return [x for x in kok.winfo_children() if isinstance(x, tk.Toplevel) and x.title().startswith("Temiz kopya")][-1]

    def bas(w, yazi):
        next(x for x in hepsi(w) if isinstance(x, ttk.Button) and x.cget("text") == yazi).invoke()

    def sec(p, aranan):
        k = next(x for x in hepsi(p) if isinstance(x, tk.Text))
        i = k.search(aranan, "1.0")
        k.tag_add("sel", i, f"{i}+{len(aranan)}c")

    def acik(kok, aranan):
        """Aranan metni gösteren önizleme açık mı? Dosya diske pencereden önce düşer; yalnız dosyaya bakmak yetmez."""
        return any(x.search(aranan, "1.0") for w in kok.winfo_children() if isinstance(w, tk.Toplevel)
                   and w.title().startswith("Temiz kopya") for x in hepsi(w) if isinstance(x, tk.Text))

    def adim(kok, n=0, kalan=200):
        try:
            tablo = next(x for x in hepsi(kok) if isinstance(x, ttk.Treeview))
            try:
                hazir = [lambda: len(tablo.get_children()) == 1 and "Buğday" in kopya(),
                         lambda: "[TERİM#1]" in kopya() and acik(kok, "[TERİM#1]"), lambda: "Buğday" in kopya()][n]()
                if hazir and n == 0:
                    tablo.selection_set(tablo.get_children()[0])
                    kok.update()
                    bas(kok, "Önizle")
                    hazir = acik(kok, "Buğday")             # sonuç pencereye henüz işlenmediyse önizleme açılmaz
            except (PermissionError, FileNotFoundError):    # kopya o an yazılıyor (Windows kilidi): hazır değil, yeniden bakılır
                hazir = False
            if not hazir and kalan:
                kok.after(100, adim, kok, n, kalan - 1)
                return
            assert hazir, n
            gorulen.append(n)
            if n == 0:
                sec(ust(kok), "Buğday")
                bas(ust(kok), "Seçileni maskele")
            elif n == 1:
                kok.update()
                sec(ust(kok), "[TERİM#1]")
                bas(ust(kok), "Maskeyi kaldır")
            else:
                kok.after(50, kok.destroy)
                return
            kok.after(300, adim, kok, n + 1)
            return
        except Exception as e:
            hata.append(e)
        kok.after(50, kok.destroy)

    for _ in range(3):      # GitHub sunucusunda Tk bazen init.tcl'i ilk denemede okuyamıyor
        try:
            monkeypatch.setattr(tk.Tk, "mainloop", lambda self, n=0: (self.after(200, adim, self), asil(self, n)))
            T.pencere([str(a)])
            break
        except tk.TclError as e:
            if "init.tcl" not in str(e):
                raise
    assert not hata, hata
    assert gorulen == [0, 1, 2]
    assert "Rojda" not in kopya()


@pytest.mark.parametrize("a,b", [("Çağla Şimşek", "Cagla Simsek"), ("Işıl Kılıç", "Isil Kilic"), ("IŞIL KILIÇ", "Işıl Kılıç")])
def test_turkce_harfsiz_yazim_ayni_numara(a, b):
    m = T.Maskeleyici(adlar=True).metin(f"Sayın {a} ile görüşüldü. Sayın {b} tekrar aradı. Sayın Rojda Berzani da geldi.")
    assert m.count("[KİŞİ#1]") == 2 and "[KİŞİ#2]" in m


@pytest.mark.parametrize("metin,kalan", [("Sayın Çağla ŞİMŞEK-YILDIZ geldi.", "YILDIZ"), ("Sayın Ayşe Kaya-Demir geldi.", "Demir")])
def test_tireli_cift_soyad_maskelenir(metin, kalan):
    assert kalan not in T.Maskeleyici(adlar=True).metin(metin)


def test_tireli_yer_adi_kalir():
    assert "-Ankara Şubesi" in T.Maskeleyici(adlar=True).metin("Sayın Ali Yılmaz-Ankara Şubesi")
