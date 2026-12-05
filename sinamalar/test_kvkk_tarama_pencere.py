"""
Kişisel Veri Maskeleme: ayar ekranı ve temiz kopya önizlemesi (0.22.0, 24.11.2026)
- Kaynak: program (uydurma belge, geçici ayar klasörü) · Çıktı: pytest
- Kullanım: python -m pytest sinamalar/test_kvkk_tarama_pencere.py -q
Son güncelleme: 2026-11-24
"""
import json
import os
import sys
from pathlib import Path

import pytest

BURA = Path(__file__).resolve().parent
PROG = BURA.parent if (BURA.parent / "tarama.py").is_file() else BURA.parents[1] / "tools" / "kvkk-tarama"
os.environ["KVKK_TARAMA_AYAR"] = str(BURA / "veri" / "kvkk-tarama-ayar")
sys.path.insert(0, str(PROG))
import kurallar as K  # noqa: E402
import tarama as T  # noqa: E402

ONBELLEK = (K.ayarlar, K._personel, K._master, K._kurum_kisileri, K._unvan_sayilari)


@pytest.fixture
def ayar(tmp_path, monkeypatch):
    monkeypatch.setattr(K, "AYAR_KLASORU", tmp_path)
    monkeypatch.setattr(K, "AYAR_DOSYASI", tmp_path / "ayarlar.json")
    monkeypatch.setattr(K, "OZEL_TERIMLER", tmp_path / "ozel-terimler.txt")
    monkeypatch.setattr(T, "TEMIZ", tmp_path / "temiz")
    monkeypatch.setattr(T, "GUNLUK", tmp_path / "gunluk.jsonl")
    for f in ONBELLEK:
        f.cache_clear()
    yield tmp_path
    monkeypatch.undo()
    for f in ONBELLEK:
        f.cache_clear()


def test_ayar_yazilir_ve_hemen_gecerlidir(ayar):
    metin = "Yazışma: a.b@kurum.gov.tr"
    assert [b for b in K.bulgular(metin) if b[2] == "E-POSTA"]
    K.ayar_yaz({"kurum_eposta_alanlari": ["kurum.gov.tr"], "temiz_klasor": str(ayar / "cikis"), "gunluk": False})
    assert not [b for b in K.bulgular(metin) if b[2] == "E-POSTA"]
    T.temiz_klasoru_yenile()
    assert T.TEMIZ == ayar / "cikis"
    K.ayar_yaz({"temiz_klasor": "", "gunluk": None})        # boş alan kaldırılır, ötekiler korunur
    assert json.loads((ayar / "ayarlar.json").read_text(encoding="utf-8")) == {"kurum_eposta_alanlari": ["kurum.gov.tr"]}
    assert not list(ayar.glob("*.yeni"))


def test_ekranda_olmayan_alan_korunur(ayar):
    (ayar / "ayarlar.json").write_text('{"baska": 1}', encoding="utf-8")
    K.ayar_yaz({"gunluk": False})
    assert json.loads((ayar / "ayarlar.json").read_text(encoding="utf-8")) == {"baska": 1, "gunluk": False}


def test_bozuk_ayarin_ustune_yazilmaz(ayar):
    (ayar / "ayarlar.json").write_text("{bozuk", encoding="utf-8")
    with pytest.raises(K.AyarHatasi):
        K.ayar_yaz({"gunluk": False})
    assert (ayar / "ayarlar.json").read_text(encoding="utf-8") == "{bozuk"


def test_personel_listesi_degisince_onbellek_yenilenir(ayar):
    (ayar / "liste.txt").write_text("Nurten AKYÜREKLİ\n", encoding="utf-8")
    assert not K._kurum_kisileri()
    K.ayar_yaz({"personel_listesi": "liste.txt"})
    assert len(K._kurum_kisileri()) == 1


def test_onizleme_metni_turleri(tmp_path):
    import docx
    import openpyxl
    b = docx.Document()
    b.add_paragraph("Birinci & satır")
    b.add_paragraph("[KİŞİ#1] geldi")
    t = b.add_table(1, 2)
    t.cell(0, 0).text, t.cell(0, 1).text = "sol", "sağ"
    b.sections[0].footer.paragraphs[0].text = "Altlık"
    b.save(tmp_path / "a.docx")
    m = T.onizleme_metni(tmp_path / "a.docx")
    assert "Birinci & satır\n[KİŞİ#1] geldi" in m and "sol" in m and "sağ" in m and "Altlık" in m and "<" not in m
    wb = openpyxl.Workbook()
    wb.active.append(["Ürün", 5, None])
    wb.save(tmp_path / "a.xlsx")
    assert "Ürün\t5" in T.onizleme_metni(tmp_path / "a.xlsx")
    (tmp_path / "a.txt").write_text("düz [GSM silindi]", encoding="utf-8")
    assert T.onizleme_metni(tmp_path / "a.txt") == "düz [GSM silindi]"


@pytest.mark.skipif(sys.platform != "win32", reason="pencere sınaması Windows içindir")
def test_pencere_onizleme_ve_ayar(ayar, monkeypatch):
    import tkinter as tk
    from tkinter import ttk
    belge = ayar / "ornek.txt"
    belge.write_text("Başvuru sahibi: Rojda Berzani\nTelefon: 0532 111 22 33\n", encoding="utf-8")
    asil, gorulen, hata = tk.Tk.mainloop, {}, []

    def hepsi(w):
        for c in w.winfo_children():
            yield c
            yield from hepsi(c)

    def dugme(w, yazi):
        return next(x for x in hepsi(w) if isinstance(x, ttk.Button) and x.cget("text") == yazi)

    def ust(kok, baslik):
        return next(x for x in kok.winfo_children() if isinstance(x, tk.Toplevel) and x.title().startswith(baslik))

    def surdur(kok, kalan=100):
        try:
            tablo = next(x for x in hepsi(kok) if isinstance(x, ttk.Treeview))
            satir = tablo.get_children()
            if kalan and not (satir and "taranıyor" not in tablo.item(satir[0])["values"][1]):
                kok.after(100, surdur, kok, kalan - 1)
                return
            dugme(kok, "Önizle").invoke()
            p = ust(kok, "Temiz kopya")
            kutu = next(x for x in hepsi(p) if isinstance(x, tk.Text))
            gorulen["metin"], gorulen["renkli"] = kutu.get("1.0", "end"), len(kutu.tag_ranges("maske")) // 2
            dugme(kok, "Ayarlar…").invoke()
            a = ust(kok, "Ayarlar")
            alanlar = [x for x in hepsi(a) if isinstance(x, ttk.Entry)]
            alanlar[0].insert(0, "goreli")
            dugme(a, "Kaydet").invoke()
            gorulen["ret"] = a.winfo_exists() and not (ayar / "ayarlar.json").exists()
            alanlar[0].delete(0, "end")
            alanlar[0].insert(0, str(ayar / "yeni"))
            alanlar[2].insert(0, "@Kurum.gov.tr, ornek.com")
            dugme(a, "Kaydet").invoke()
            gorulen["kapandi"] = not a.winfo_exists()
        except Exception as e:
            hata.append(e)
        kok.after(50, kok.destroy)

    def kisa(self, n=0):
        self.after(200, surdur, self)
        asil(self, n)
    monkeypatch.setattr(tk.Tk, "mainloop", kisa)
    for deneme in range(3):     # Tk ara sıra init.tcl'i ilk denemede okuyamıyor (yerelde ve GitHub sunucusunda görüldü)
        try:
            T.pencere([str(belge)])
            break
        except tk.TclError as e:
            if "init.tcl" not in str(e) and "Tcl wasn't installed" not in str(e) or deneme == 2:
                raise
    assert not hata, hata
    assert "Rojda" not in gorulen["metin"] and "[KİŞİ#1]" in gorulen["metin"] and gorulen["renkli"] == 2
    assert gorulen["ret"] and gorulen["kapandi"] and T.TEMIZ == ayar / "yeni"
    assert K.kurum_alanlari() == ("kurum.gov.tr", "ornek.com")
