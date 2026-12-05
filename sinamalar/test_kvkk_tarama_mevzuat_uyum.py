"""
Kişisel Veri Maskeleme — mevzuat uyumu ve tablo düzeni (5. tur)
- Kaynak: bu dosyada üretilen uydurma belgeler ve cümleler; gerçek kişi verisi yoktur
- Çıktı: pytest sonucu; yazım yalnız tmp_path altında
- Neden: 12.11.2026 baştan sona inceleme. (1) Excel formunda etiketli değerler sızıyor, ilk form satırı başlık sanılıyordu.
  (2) Özel nitelikli veri kuralı kanun lafzıyla karşılaştırıldı (6698 m.6/1): "mezhep" yazımı, din alanı, parti üyeliği,
  cinsel yaşam, güvenlik tedbiri kaçıyor; hayvan ırkı, yem reçetesi, istirahat odası gibi 12 tarım ve yapı cümlesi
  boş yere KIRMIZI çıkıyordu. (3) Maske türü başına dayanak, durdurmayan dikkat notu, klasör ve yerel günlük eklendi.

Son güncelleme: 2026-11-12
"""
import datetime
import html
import json
import os
import re
import socket
import sys
import unicodedata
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
import kurallar as K  # noqa: E402
import tarama as T  # noqa: E402
for _a, _f in _soket.items():   # pytest süreci etkilenmesin
    setattr(socket, _a, _f)
import openpyxl  # noqa: E402
from docx import Document  # noqa: E402

TEL = ["0532 444 55 66", "0533 111 22 33", "0535 999 88 77", "0536 123 45 67"]
LISTE = [["Sıra", "Adı Soyadı", "Görevi", "Telefon"], [1, "Rojda Berzani", "Şoför", TEL[0]],
         [2, "Zerdeşt Ronahi", "Tekniker", TEL[1]], [3, "Fatma Kaya", "Memur", TEL[2]]]
GIZ = ["berzani", "ronahi", "zerdeşt", "4445566", "1112233"]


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


def tablo_vakalari(D: Path):
    """[(ad, yol, sızmaması gerekenler, çıktıda kalması gerekenler)]"""
    V = []

    def xlsx(ad, satirlar, gizli, kalmali=()):
        y = D / f"{len(V):02d}.xlsx"
        wb = openpyxl.Workbook()
        for s in satirlar:
            wb.active.append(s)
        wb.save(y)
        V.append((ad, y, gizli, kalmali))

    def word(ad, satirlar, gizli, kalmali=()):
        y = D / f"{len(V):02d}.docx"
        d = Document()
        d.add_paragraph("Liste aşağıdadır.")
        t = d.add_table(rows=0, cols=max(len(s) for s in satirlar))
        for s in satirlar:
            h = t.add_row().cells
            for i, v in enumerate(s):
                h[i].text = str(v)
        d.save(y)
        V.append((ad, y, gizli, kalmali))

    def csv(ad, satirlar, gizli, kalmali=()):
        y = D / f"{len(V):02d}.csv"
        y.write_text("\n".join(";".join(str(v) for v in s) for s in satirlar), encoding="utf-8")
        V.append((ad, y, gizli, kalmali))

    for f in (xlsx, word, csv):
        f("başlıklı liste", LISTE, GIZ, ["görevi", "şoför", "tekniker"])
    # --- Excel formu: etiket solda ya da üstte, değer sağda ya da altta
    xlsx("form yatay", [["BAŞVURU FORMU", None], ["Adı Soyadı", "Fatma Kaya"], ["Anne Adı", "Hatice"], ["Baba Adı", "Hasan"],
                        ["Doğum Tarihi", datetime.datetime(1985, 3, 14)], ["Doğum Yeri", "Seyitgazi"], ["Telefon", TEL[0]],
                        ["Adres", "Kavak Mah. Lale Sok. No: 4 Odunpazarı"], ["Proje Konusu", "Sulama kanalı onarımı"]],
         ["kaya", "hatice", "hasan", "1985", "hınıs", "4445566", "lale sok"], ["sulama kanalı", "proje konusu", "anne adı"])
    xlsx("form dikey", [["Adı Soyadı"], ["Fatma Kaya"], ["Anne Adı"], ["Hatice"], ["Doğum Tarihi"],
                        [datetime.date(1985, 3, 14)], ["Konu"], ["Sulama"]], ["kaya", "hatice", "1985"], ["sulama", "konu"])
    xlsx("form dört sütun", [["Adı Soyadı", "Rojda Berzani", "Doğum Tarihi", datetime.datetime(1985, 3, 14)],
                             ["Anne Adı", "Xezal", "Telefon", TEL[0]],
                             ["Adres", "Kavak Mah. Lale Sok. No: 4 Odunpazarı", "Görevi", "Şoför"]],
         ["berzani", "xezal", "1985", "4445566", "lale sok"], ["şoför", "görevi"])
    xlsx("rol + adı etiketi", [["Not", "Değer"], ["Veli Adı", "Zerdeşt"], ["Öğrenci", "Rojda Berzani"]], ["zerdeşt", "berzani"])
    # --- başlık satırını bulma
    xlsx("başlık üstünde anahtar satırı", [["Kurum", "Örnek İdare"], *LISTE], GIZ, ["şoför", "kurum"])
    xlsx("sayfa başlığı + başlık", [["KATILIMCI LİSTESİ", "2026"], *LISTE], GIZ, ["şoför", "tekniker", "sıra"])
    xlsx("alt alta iki tablo", [*LISTE, [None, None, None, None], ["Sıra", "Adı Soyadı", "Kurumu", "Telefon"],
                                [1, "Berfin Azadi", "Belediye", TEL[3]], [2, "Hasan Demir", "Valilik", TEL[1]]],
         GIZ + ["azadi", "berfin", "1234567"], ["belediye", "şoför"])
    xlsx("tek sütunlu ad listesi", [["Adı Soyadı"], ["Rojda Berzani"], ["Zerdeşt Ronahi"], ["Berfin Azadi"]],
         ["berzani", "ronahi", "azadi"])
    xlsx("tarih hücreli doğum sütunu", [["Sıra", "Görev", "D. Tarihi"], [1, "Memur", datetime.datetime(1985, 3, 14)],
                                        [2, "Şoför", datetime.datetime(1990, 7, 5)]], ["1985", "1990"], ["memur", "şoför"])
    xlsx("özel nitelikli sütunlar",
         [["Adı Soyadı", "Sendika", "Kan Grubu", "Engel Durumu", "Dini", "Mezhebi", "Üye Olduğu Dernek"],
          ["Rojda Berzani", "Büro Memur-Sen", "A Rh+", "Yüzde 40", "İslam", "Şafii", "Avcılar Derneği"],
          ["Fatma Kaya", "Yok", "0 Rh-", "Yok", "İslam", "Hanefi", "Yok"]],
         ["berzani", "memur-sen", "rh+", "yüzde 40", "şafii", "hanefi", "avcılar", "islam"])
    # --- kişisel veri taşımayan tablo boş yere silinmez
    xlsx("iş listesi", [["Görev", "Birim", "Durum"], ["Telefon santrali bakımı", "Bina", "Devam"],
                        ["Adres levhası yenileme", "Bina", "Bitti"], ["Çatı onarımı", "Teknik", "Planlandı"]],
         [], ["santrali", "levhası", "çatı onarımı", "planlandı"])
    xlsx("hayvan kaydı", [["Küpe No", "Irkı", "Hastalık", "İlaç"], ["TR250001", "Simental", "Şap", "Aşı"],
                          ["TR250002", "Montofon", "Yok", "Yok"]], [], ["simental", "montofon", "şap"])
    xlsx("risk tablosu", [["Faaliyet", "Karşılaşılan Engeller", "Çözüm"], ["Kanal kazısı", "Kış şartları", "Takvim kaydırma"],
                          ["Boru döşeme", "Malzeme gecikmesi", "Stok"]], [], ["kış şartları", "malzeme gecikmesi"])
    xlsx("dernek listesi", [["Sıra", "Dernek Adı", "İl"], [1, "Kars Arıcılar Derneği", "Kars"],
                            [2, "Iğdır Kayısı Üreticileri Derneği", "Iğdır"]], [], ["arıcılar", "kayısı"])
    # --- ad sütunu: etikete benzeyen ad sütunu form yapmaz; başlıksız liste içeriğinden tanınır
    for f in (xlsx, word, csv):
        f("ad sütununda etikete benzeyen ad", [["Adı Soyadı", "Kurumu"], ["Ali Babacan", "Belediye"], ["Rojda Berzani", "Valilik"],
                                               ["Zerdeşt Ronahi", "Muhtarlık"], ["Veli Annak", "Kaymakamlık"]],
          ["berzani", "ronahi", "zerdeşt", "babacan", "annak"], ["belediye", "muhtarlık"])
        f("başlıksız ayrı ad soyad", [["Fatma", "Kaya", "Memur"], ["Hasan", "Demir", "Şoför"], ["Rojda", "Berzani", "İşçi"],
                                     ["Mehmet", "Ronahi", "İşçi"], ["Ayşe", "Yılmaz", "Memur"]],
          ["berzani", "ronahi", "rojda"], ["memur", "şoför"])
        f("başlıksız ad listesi", [["Fatma Kaya", TEL[0]], ["Hasan Demir", TEL[1]], ["Rojda Berzani", TEL[2]]],
          ["berzani", "4445566"])
    for f in (word, csv):
        f("form tablosu", [["Adı Soyadı", "Rojda Berzani"], ["Anne Adı", "Xezal"], ["Veli Adı", "Zerdeşt"],
                           ["Doğum Tarihi", "14.03.1985"], ["Görevi", "Şoför"]],
          ["berzani", "xezal", "zerdeşt", "1985"], ["şoför", "görevi"])
    return V


def test_tablo_duzeni_sizmaz_ve_bos_yere_silmez(tmp_path):
    (tmp_path / "v").mkdir()
    hatalar = []
    for ad, yol, gizli, kalmali in tablo_vakalari(tmp_path / "v"):
        r = T.isle(yol, cikis=tmp_path / "temiz")
        if r["durum"] not in ("tamam", "kismi"):
            hatalar.append((ad, yol.suffix, "temiz kopya çıkmadı", r["durum"]))
            continue
        mt = _sade(_cikti_metni(r))
        sizan = [i for i, g in enumerate(gizli) if _sade(g) in mt]
        kayip = [k for k in kalmali if _sade(k) not in mt]
        if sizan or kayip:
            hatalar.append((ad, yol.suffix, "sızan sıra", sizan, "kaybolan", kayip))
    assert not hatalar, hatalar


def test_baslik_satiri_basligi_maskelenmez():
    """"Adı Soyadı | Görevi | Telefon" başlık satırında "Görevi" soldaki ad etiketinin değeri sayılmamalı."""
    mk = T.Maskeleyici(adlar=True)
    kararlar = T.sutun_kararlari([[str(v) for v in s] for s in LISTE])
    assert T._tablo_hucresi(mk, kararlar, 0, 2, [str(v) for v in LISTE[0]]) == "Görevi"
    assert mk.etiketli("Adı Soyadı", "Telefon") == "Telefon"


def test_telefon_etiketi_yan_hucrede():
    """"Mobil Telefon | : | 5xx xxx xxxx" (28.11.2026 EBYS formu): başında 0 olmayan cep numarası yan hücredeki
    etiketle tanınır; etiketsiz 10 hane (VKN olabilir) ve telefon olmayan değer olduğu gibi kalır."""
    mk = T.Maskeleyici()
    for etiket in ("Mobil Telefon", "Telefon", "GSM", "Telefon No", "İş Telefonu", "Cep Tel:"):
        assert "4567" not in mk.etiketli(etiket, "532 123 4567"), etiket
        assert "4567" not in mk.etiketli(etiket, ": 5321234567"), etiket
    assert mk.etiketli("Mobil Telefon", "Ankara") == "Ankara"
    assert mk.etiketli("Fatura No", "5321234567") == "5321234567"
    satir = ["Mobil Telefon", ":", "532 123 45 67"]
    assert "45 67" not in T._tablo_hucresi(mk, T.sutun_kararlari([satir]), 0, 2, satir)
    assert "4567" not in mk.metin("Mobil Telefon | : | 532 123 4567")


# ------------------------------------------------------------------ özel nitelikli veri: kanun lafzı (6698 m.6/1)
DOLGU = " Proje kapsamında köy halkına eğitim verilecek, tesis belediyeye devredilecektir. Bütçe kalemleri ekte sunulmuştur."
KIRMIZI_DEGIL = [
    "Başvuru için 2 adet biyometrik fotoğraf ve diploma örneği istenir.",
    "Proje ile Simental ırkı 40 baş damızlık düve alınacak, yerli ırk sığırların ıslahı sağlanacaktır.",
    "Koyunlarda ırk özelliklerine göre Morkaraman ırkı tercih edilmiştir.",
    "Sürüde gebelik oranı yüzde 85 olup gebe düvelerin bakımı yapılacaktır.",
    "Hayvanlarda kronik hastalık görülmesi hâlinde veteriner hekim tedavi uygular; hasta hayvan tedavi görür.",
    "Meyve bahçesinde ilaç kullanımı zirai mücadele takvimine göre yapılır.",
    "Yem reçetesi ve rasyon hazırlama eğitimi verilecek, beton reçetesi laboratuvarda onaylanacaktır.",
    "Binada personel istirahat odası, mescit ve yemekhane bulunacaktır.",
    "Sığırlarda şap hastalığı teşhis edilmiş, hayvan sağlık raporu düzenlenmiştir.",
    "Teknik heyet raporu ve muayene kabul heyet raporu dosyaya eklenmiştir.",
    "Bilgi güvenliği tedbirleri kapsamında güvenlik tedbirleri alınmış, kamera sistemi kurulmuştur.",
    "Tohumların genetik çeşitliliği korunacak, bitki DNA analizi yaptırılacaktır.",
    "Parti numarası ve seri numarası fatura üzerinde yazılıdır; ikinci parti mal teslim edilmiştir.",
    "Kültür ırkı arı kolonileri ile arıcılık desteklenecek, arı hastalıkları için ilaç kullanılmayacaktır.",
    "Dini bayramlarda ve resmî tatillerde tesis kapalıdır; dini tesis onarımı proje kapsamı dışındadır.",
]
KIRMIZI_OLMALI = [
    ("Mezhep hanesi boş bırakılmıştır, mezhep bilgisi sorulmuştur.", "diğer özel nitelikli veri"),
    ("Dini: İslam", "diğer özel nitelikli veri"),
    ("İnancı: Alevi", "diğer özel nitelikli veri"),
    ("İlgilinin parti üyeliği bulunmakta olup siyasi partiye üye olduğu görülmüştür.", "diğer özel nitelikli veri"),
    ("Kişinin cinsel yönelimi ve cinsel yaşamı hakkında bilgi alınmıştır.", "diğer özel nitelikli veri"),
    ("Etnik kökeni ve ırkı sorulmuştur. Irkı: belirtilmemiş.", "diğer özel nitelikli veri"),
    ("Parmak izi kaydı ve yüz tanıma verisi personel kartına işlenmiştir.", "diğer özel nitelikli veri"),
    ("Hakkında güvenlik tedbirine hükmedilmiş olup denetim altındadır.", "ceza/güvenlik tedbiri"),
    ("Personele 5 gün istirahat raporu verilmiştir; istirahatli olduğu günler ekte.", "sağlık verisi"),
    ("Hastanın reçete numarası ve e-reçete bilgisi kayıtlıdır.", "sağlık verisi"),
    ("Kişi kronik hastalık nedeniyle tedavi görmekte ve düzenli ilaç kullanmaktadır.", "sağlık verisi"),
    ("Çalışanın gebelik raporu ve hamilelik izni talebi.", "sağlık verisi"),
]


@pytest.mark.parametrize("cumle", KIRMIZI_DEGIL)
def test_insana_ait_olmayan_baglam_kirmizi_degil(cumle):
    assert K.kirmizi_sebepleri(cumle + DOLGU) == [], cumle


@pytest.mark.parametrize("cumle,kategori", KIRMIZI_OLMALI)
def test_ozel_nitelikli_veri_kirmizi(cumle, kategori):
    assert kategori in [s[0] for s in K.kirmizi_sebepleri(cumle + DOLGU)], cumle


def test_kirmizi_sebebi_degerin_harfini_tasimaz():
    """Sebep satırında yalnız anahtar sözcük olur; "Dini: İslam" alanında değerin ilk harfi bile yazılmaz."""
    ifade = [s[2] for s in K.kirmizi_sebepleri("Dini: İslam" + DOLGU)][0]
    assert ifade.rstrip().endswith(":"), ifade


def test_m6_listesinin_her_turu_karsilanir():
    """6698 m.6/1'de sayılan her tür için en az bir işaret KIRMIZI verir (lafız 12.11.2026'da kanun metninden okundu)."""
    ornek = {
        "ırkı": "Irkı: belirtilmemiş", "etnik kökeni": "etnik kökeni sorulmuştur", "siyasi düşüncesi": "siyasi düşüncesi nedeniyle",
        "felsefi inancı": "felsefi inancı gereği", "dini": "dini inancı gereği", "mezhebi": "mezhebi kayıtlıdır",
        "diğer inançları": "İnancı: belirtilmiş", "kılık ve kıyafeti": "kılık ve kıyafeti nedeniyle uyarılmıştır",
        "dernek üyeliği": "dernek üyeliği bulunmaktadır", "vakıf üyeliği": "vakıf üyeliği bulunmaktadır",
        "sendika üyeliği": "sendika üyeliği bulunmaktadır", "sağlığı": "sağlık raporu ektedir",
        "cinsel hayatı": "cinsel hayatı hakkında", "ceza mahkûmiyeti": "mahkûmiyeti bulunmaktadır",
        "güvenlik tedbirleri": "hakkında güvenlik tedbiri uygulanmıştır", "biyometrik": "biyometrik veri alınmıştır",
        "genetik": "genetik veri saklanmıştır",
    }
    kacan = [tur for tur, cumle in ornek.items() if not K.kirmizi_sebepleri(cumle + "." + DOLGU)]
    assert not kacan, kacan


# ------------------------------------------------------------------ dayanaklı döküm, dikkat notu, klasör, günlük
def test_her_maske_turunun_dayanagi_var():
    turler = {t for t, _, _ in K.ETIKETLI_ALANLAR} | {"TC", "IBAN", "VKN", "PLAKA", "KİŞİ", "GSM", "E-POSTA", "KART", "ADRES",
                                                      "CİHAZ", "IP", "SOSYAL", "UNVAN", "TERİM", "silinen sütun",
                                                      "silinen hücre"}
    eksik = sorted(t for t in turler if t not in K.MASKE_DAYANAK)
    assert not eksik, eksik
    satirlar = T.rapor_satirlari({"sayim": {"KİŞİ": 3, "GSM": 1, "silinen sütun": 2}, "dikkat": []})
    assert satirlar[0].startswith("kişi adı: 3 yerde (KVKK m.3/1-d") and len(satirlar) == 3


def test_metindeki_her_maske_turu_dayanakli(tmp_path):
    y = tmp_path / "a.txt"
    y.write_text("Adı Soyadı: Fatma Kaya\nDoğum Tarihi: 14.03.1985\nAnne Adı: Hatice\nTelefon: 0532 444 55 66\n"
                 "Adres: Kavak Mah. Lale Sok. No: 4 Odunpazarı\nPlaka: 26 ABC 123\nSicil No: 4521\nIP: 192.168.1.24\n"
                 "Abone No: 1002003004\nE-posta: fatma.kaya@ornek.com\n", encoding="utf-8")
    r = T.isle(y, cikis=tmp_path / "temiz")
    assert r["durum"] == "tamam", r
    assert not [t for t in r["sayim"] if t not in K.MASKE_DAYANAK], r["sayim"]


def test_dikkat_notu_durdurmaz(tmp_path):
    assert [u[0] for u in K.uyarilar("Yaklaşık maliyet hesap cetveli ekte sunulmuştur.")] == ["ihale: yaklaşık maliyet"]
    assert K.uyarilar("Sulama kanalı projesi yaklaşık maliyet esas alınarak hazırlanır.") == []
    assert "hukuki süreç" in [u[0] for u in K.uyarilar("İcra dosya numarası bildirilmiş, haciz işlemi başlatılmıştır.")]
    y = tmp_path / "ym.txt"
    y.write_text("Yaklaşık maliyet hesap cetveli\nKalem: boru döşeme\nYaklaşık maliyet tutarı: 1.250.000 TL\n", encoding="utf-8")
    r = T.isle(y, cikis=tmp_path / "temiz")
    assert r["durum"] == "tamam" and r["dikkat"] and any(s.startswith("DİKKAT") for s in T.rapor_satirlari(r))


def test_klasor_icindeki_dosyalara_acilir(tmp_path):
    (tmp_path / "alt").mkdir()
    (tmp_path / ".gizli").mkdir()
    for ad in ("b.txt", "a.txt", "alt/c.csv", "resim.bmp", ".gizli/d.txt"):
        (tmp_path / ad).write_text("x", encoding="utf-8")
    acik = [Path(x).name for x in T.dosyalari_ac([str(tmp_path), "tek.pdf"])]
    assert acik == ["a.txt", "c.csv", "b.txt", "tek.pdf"] or sorted(acik[:3]) == ["a.txt", "b.txt", "c.csv"] and acik[3] == "tek.pdf"
    assert T.isle(tmp_path)["durum"] == "red"


def test_yerel_gunluk_dosya_adi_ve_icerik_tasimaz(tmp_path, monkeypatch):
    monkeypatch.setattr(T, "GUNLUK", tmp_path / "ayar" / "tarama-gunlugu.jsonl")
    y = tmp_path / "Rojda-Berzani-dilekce.txt"
    y.write_text("Adı Soyadı: Rojda Berzani\nTelefon: 0532 444 55 66\n", encoding="utf-8")
    r = T.isle(y, cikis=tmp_path / "temiz")
    T.gunluk_yaz(y, r)
    ham = T.GUNLUK.read_text(encoding="utf-8")
    kayit = json.loads(ham.splitlines()[0])
    assert kayit["durum"] == "tamam" and len(kayit["ozet"]) == 64 and kayit["sayim"]["KİŞİ"] == 1
    assert "berzani" not in ham.lower() and "rojda" not in ham.lower() and "4445566" not in _sade(ham)
    monkeypatch.setattr(K, "ayarlar", lambda: {"gunluk": False})
    T.gunluk_yaz(y, r)
    assert len(T.GUNLUK.read_text(encoding="utf-8").splitlines()) == 1


# ------------------------------------------------------------------ kaynak dosyada görünmez karakter olmaz
def test_kaynak_dosyalarda_gorunmez_karakter_yok():
    """Sıfır genişlikli boşluk, yön değiştiren karakter ve Kiril/Yunan benzeri harf kaynakta kaçış koduyla yazılır
    (\\u200b); düz hâli gözle görülmez, kod incelemesini ve güvenlik taramasını yanıltır."""
    sorunlu = []
    for d in [*PROG.glob("*.py"), *Path(__file__).resolve().parent.glob("test_kvkk_tarama*.py")]:
        for no, satir in enumerate(d.read_text(encoding="utf-8").split("\n"), 1):
            if any(unicodedata.category(c) in ("Cf", "Co", "Cn") or 0x0370 <= ord(c) <= 0x04FF
                   or ord(c) in (0x115F, 0x1160, 0x3164, 0xFFA0, 0x034F) for c in satir):
                sorunlu.append((d.name, no))
    assert not sorunlu, sorunlu


# ------------------------------------------------------------------ bağımsız denetim bulguları (12.11.2026, 27 bulgu)
def _tc(dokuz: str) -> str:
    import ornek_uret as O
    return O.tc(dokuz)


def test_gorunmez_ve_birlesen_karakter_kategorileri():
    """Biçim (Cf), denetim (Cc), birleşen işaret (Mn, Me) kategorisindeki her karakter haneler arasından atılır."""
    tc = _tc("567890124")
    mk = T.Maskeleyici(adlar=True)
    for kod in (0xFE0F, 0x0301, 0x0332, 0x007F, 0x0085, 0xFFF9, 0xE0020, 0x180B, 0x20DD, 0x200B):
        bozuk = chr(kod).join(tc)
        assert tc not in re.sub(r"\D", "", mk.metin(f"Numara {bozuk} kayıtlıdır.")), hex(kod)


def test_hucrelere_bolunmus_numara(tmp_path):
    tc = _tc("567890124")
    assert K.bolunmus_numaralar([["TC", *tc]]) == {0: set(range(1, 12))}
    assert K.bolunmus_numaralar([["Tel", "0", "532", "444", "55", "66"]]) == {0: {1, 2, 3, 4, 5}}
    anket = [[f"Katılımcı {i}", *[str((i * j) % 5 + 1) for j in range(1, 12)]] for i in range(1, 9)]
    assert K.bolunmus_numaralar(anket) == {}                    # veri tablosu (anket puanı) numara sayılmaz
    d = Document()
    t = d.add_table(rows=1, cols=12)
    for i, v in enumerate(["T.C.", *tc]):
        t.rows[0].cells[i].text = v
    d.save(tmp_path / "kutu.docx")
    wb = openpyxl.Workbook()
    wb.active.append(["T.C.", *[int(c) for c in tc]])
    wb.save(tmp_path / "kutu.xlsx")
    for ad in ("kutu.docx", "kutu.xlsx"):
        r = T.isle(tmp_path / ad, cikis=tmp_path / "temiz")
        assert r["durum"] == "tamam" and r["sayim"].get("bölünmüş numara") == 1, (ad, r)
        assert tc not in re.sub(r"\D", "", re.sub(r"<[^>]+>", "", _cikti_metni(r))), ad


def test_uc_sutunlu_form_ve_baslik_ustu_satir(tmp_path):
    form = [["Adı Soyadı", ":", "Rojda Berzani"], ["Baba Adı", ":", "Xelil"], ["Doğum Tarihi", ":", "14.03.1985"],
            ["Sicil No", "", "45821"], ["Görevi", ":", "Şoför"]]
    liste = [["PERSONEL LİSTESİ", "2026", "", ""], *[[str(v) for v in s] for s in LISTE]]
    for ad, satirlar, gizli, kalmali in (("form", form, ["berzani", "xelil", "1985", "45821"], ["şoför"]),
                                         ("liste", liste, GIZ, ["şoför", "tekniker"])):
        d = Document()
        t = d.add_table(rows=0, cols=len(satirlar[0]))
        for s in satirlar:
            h = t.add_row().cells
            for i, v in enumerate(s):
                h[i].text = v
        d.save(tmp_path / f"{ad}.docx")
        (tmp_path / f"{ad}.csv").write_text("\n".join(";".join(s) for s in satirlar), encoding="utf-8")
        wb = openpyxl.Workbook()
        for s in satirlar:
            wb.active.append(s)
        wb.save(tmp_path / f"{ad}.xlsx")
        for uz in ("docx", "csv", "xlsx"):
            r = T.isle(tmp_path / f"{ad}.{uz}", cikis=tmp_path / "temiz")
            assert r["durum"] == "tamam", (ad, uz, r)
            mt = _sade(_cikti_metni(r))
            assert not [g for g in gizli if _sade(g) in mt], (ad, uz)
            assert not [k for k in kalmali if _sade(k) not in mt], (ad, uz)


def test_excel_ozel_nitelikli_isaret_sutunda_degilse_kirmizi(tmp_path):
    """İşaret dosya adındaysa silinecek sütun yoktur: liste "kimlerin" o veriyle ilgili olduğunu yine gösterir."""
    def kitap(ad, baslik):
        wb = openpyxl.Workbook()
        for s in ([*baslik], ["Rojda Berzani", "Destek", "Büro Memur-Sen"][:len(baslik)],
                  ["Fatma Kaya", "Mali", "Yok"][:len(baslik)]):
            wb.active.append(s)
        wb.save(tmp_path / ad)
        return T.isle(tmp_path / ad, cikis=tmp_path / "temiz")
    assert kitap("sendika-uyeleri.xlsx", ["Adı Soyadı", "Birimi"])["durum"] == "kirmizi"
    r = kitap("liste.xlsx", ["Adı Soyadı", "Birimi", "Sendika"])
    assert r["durum"] == "tamam" and "memursen" not in _sade(_cikti_metni(r))


def test_ihale_istisnasi_kisiye_iliskin_tespiti_gecirmez():
    ihale = ("Hizmet alımı sözleşmesi kapsamında yüklenici firmanın teklif ettiği personele ilişkin idari şartname gereği "
             "yapılan inceleme sonucu aşağıdadır. ")
    kosul = ihale + "İsteklilerden adli sicil belgesi ve sağlık raporu istenir; sendika üyeliği şart değildir."
    tespit = ihale + "Berivan Delal hakkında disiplin soruşturması açılmış, sendika üyeliği bulunmakta olduğu görülmüştür."
    assert K.ihale_metni_mi(kosul) and not K.kirmizi_sebepleri(kosul)
    assert "kişiye ilişkin özel nitelikli tespit" in [s[0] for s in K.kirmizi_sebepleri(tespit)]


def test_filigran_ve_metin_kutusundaki_damga():
    filigran = '<w:r><w:pict><v:shape><v:textpath style="font-family:Calibri" string="GİZLİ"/></v:shape></w:pict></w:r>'
    assert K.kirmizi_sebepleri(T._xml_duz(filigran.encode("utf-8")))
    assert not K.kirmizi_sebepleri(T._xml_duz('<w:r><w:t>Bilgiler gizli tutulur.</w:t></w:r>'.encode("utf-8")))


def test_metin_kutusundaki_damga_belgeyi_durdurur(tmp_path):
    d = Document()
    d.add_paragraph("Yazı metni aşağıdadır.")
    d.save(tmp_path / "a.docx")
    kutu = ('<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox><w:txbxContent><w:p><w:r>'
            '<w:t>GİZLİ</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r><w:r><w:t>1905</w:t></w:r></w:p>')
    with zipfile.ZipFile(tmp_path / "a.docx") as z, zipfile.ZipFile(tmp_path / "b.docx", "w") as y:
        for n in z.namelist():
            veri = z.read(n)
            if n == "word/document.xml":
                veri = veri.decode("utf-8").replace("<w:sectPr", kutu + "<w:sectPr", 1).encode("utf-8")
            y.writestr(n, veri)
    assert T.isle(tmp_path / "b.docx", cikis=tmp_path / "temiz")["durum"] == "kirmizi"


def test_sunumda_paragraf_ici_satir_sonu(tmp_path):
    from pptx import Presentation
    from pptx.util import Inches
    tc1, tc2 = _tc("567890124"), _tc("678901235")
    pr = Presentation()
    s = pr.slides.add_slide(pr.slide_layouts[5])
    kutu = s.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(2)).text_frame
    kutu.text = "Numaralar"
    r = kutu.paragraphs[0].add_run()
    r.text = tc1
    kutu.paragraphs[0].add_line_break()
    kutu.paragraphs[0].add_run().text = tc2
    pr.save(tmp_path / "s.pptx")
    r = T.isle(tmp_path / "s.pptx", cikis=tmp_path / "temiz")
    rakam = re.sub(r"\D", "", re.sub(r"<[^>]+>", " ", _cikti_metni(r)).replace(" ", ""))
    assert r["durum"] == "tamam" and r["sayim"].get("TC") == 2 and tc1 not in rakam and tc2 not in rakam, r


@pytest.mark.parametrize("metin,tur", [
    ("Telefon No: 532 444 55 66", "GSM"), ("Telefonu: 532 444 55 66", "GSM"), ("Mobil: 532-444-55-66", "GSM"),
    ("Tel: 0532/444/55/66", "GSM"), ("TC No: 12345678901", "TC"), ("Kimlik Numarası: 12345678901", "TC"),
    ("D.T: 14.03.1985", "DOĞUM"), ("Kan Gr.: A Rh+", "SAĞLIK"), ("Nüfusa Kayıtlı Olduğu İl: Eskişehir", "DOĞUM"),
    ("IBAN: DE89 3704 0044 0532 0130 00", "IBAN"),
])
def test_gunluk_yazim_bicimleri(metin, tur):
    assert tur in [b[2] for b in K.bulgular(metin)], metin


def test_virgullu_binlik_tc_tutardan_ayrilir():
    tc = _tc("567890124")
    binlik = f"{tc[:2]},{tc[2:5]},{tc[5:8]},{tc[8:]}"
    assert "TC" in [b[2] for b in K.bulgular(f"Kayıt: {binlik}")]
    assert "TC" not in [b[2] for b in K.bulgular(f"Ödenek {binlik} TL")]


@pytest.mark.parametrize("baslik", ["Sicil No", "Plaka", "Abone No", "Kimlik Numarası", "Vergi No", "Hesap Numarası",
                                    "Mobil", "Kızlık Soyadı", "Kan Gr.", "Ana Adı", "Yakını", "Nüfusa Kayıtlı Olduğu Yer"])
def test_etiket_olan_baslik_sutun_basligidir(baslik):
    assert K.excel_sutun_karari(baslik), baslik


@pytest.mark.parametrize("baslik", ["Görevi", "Proje Adı", "Dernek Adı", "Karşılaşılan Engeller", "Birimi", "Açıklama"])
def test_kisisel_olmayan_baslik_silinmez(baslik):
    assert K.excel_sutun_karari(baslik) is None, baslik


def test_eposta_etiketi_kisisel_alan_adini_tasimaz():
    mk = T.Maskeleyici(adlar=True)
    assert "berzaniailesi" not in mk.metin("Yazışma: rojda@berzaniailesi.com adresine")
    assert "gmail.com" in mk.metin("Yazışma: rojda.b@gmail.com adresine")


def test_var_olan_temiz_kopyanin_ustune_yazilmaz(tmp_path):
    y = tmp_path / "a.txt"
    y.write_text("Sulama kanalı onarımı tamamlanmıştır.", encoding="utf-8")
    adlar = {Path(T.isle(y, cikis=tmp_path / "temiz")["cikti"][0]).name for _ in range(3)}
    assert len(adlar) == 3 and len(list((tmp_path / "temiz").iterdir())) == 3


def test_yapistirilan_metin_dosya_yazmadan_maskelenir(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    r = T.metin_maskele(f"Sayın yetkili,\nAdı Soyadı: Rojda Berzani\nTelefon No: {TEL[0]}\nSulama kanalının onarımını arz ederim.")
    assert r["durum"] == "tamam" and r["sayim"].get("KİŞİ") == 1 and r["sayim"].get("GSM") == 1
    assert "Berzani" not in r["metin"] and TEL[0][-5:] not in r["metin"] and "Sulama kanalının" in r["metin"]
    assert not list(tmp_path.iterdir())


def test_yapistirilan_kirmizi_metin_verilmez():
    r = T.metin_maskele("Rojda Berzani hakkında disiplin soruşturması açılmış, savunması istenmiştir.")
    assert r["durum"] == "kirmizi" and r["metin"] == "" and r["sebepler"]
    r = T.metin_maskele("Personele 5 gün istirahat raporu verilmiştir.")
    assert r["durum"] == "kirmizi" and r["metin"] == ""


def test_yapistirilan_metinde_gorunmez_karakterle_bolunmus_numara():
    gsm = TEL[1].replace(" ", "")
    r = T.metin_maskele("İrtibat: " + "\u200b".join(gsm) + " numaralı hat.")
    assert r["durum"] == "tamam" and gsm[-4:] not in r["metin"].replace("\u200b", "")


def test_metin_kipi_borudan_okur_dosya_yazmaz(tmp_path):
    import subprocess
    ortam = dict(os.environ)
    kos = lambda girdi: subprocess.run([sys.executable, str(PROG / "tarama.py"), "--metin"], input=girdi.encode("utf-8"),
                                       capture_output=True, env=ortam, cwd=tmp_path, timeout=120)
    r = kos(f"Adı Soyadı: Rojda Berzani\nTelefon: {TEL[2]}\nKanal onarımı yapılacaktır.")
    cikti = r.stdout.decode("utf-8")
    assert r.returncode == 0 and "Berzani" not in cikti and TEL[2][-5:] not in cikti and "Kanal onarımı" in cikti
    assert "KVKK m." in r.stderr.decode("utf-8")
    r = kos("Rojda Berzani hakkında disiplin soruşturması açılmıştır.")
    assert r.returncode == 1 and r.stdout == b"" and "Berzani" not in r.stderr.decode("utf-8")
    assert not [x for x in tmp_path.rglob("*") if x.is_file()]


# ------------------------------------------------------------------ veri satırı başlık sanılmaz (belge koşusu)
KESIF = [["YAKLAŞIK KEŞİF ÖZETİ"],
         ["Sıra No", "Poz No", "İşin Tanımı", "Ölçü", "Miktar", "Birim Fiyat", "Tutar"],
         [1, "15.120.1001", "Makine ile kazı yapılması", "M3", 120, 85.5, 10260],
         [2, "15.150.1003", "Beton dökülmesi", "M3", 40, 2450, 98000],
         [3, "23.014", "Nervürlü çelik", "TON", 3, 28500, 85500],
         [4, "ÖZEL-1", "Vana takılması", "AD", 6, 1250, 7500],
         [5, "25.116", "Çekvalf takılması", "AD", 2, 990, 1980],
         [6, "18.233", "Tuğla duvar örülmesi", "M2", 75, 410, 30750],
         [7, "ÖZEL-2", "Pano montajı", "AD", 1, 15000, 15000],
         [8, "ÖZEL-3", "Kablo çekilmesi", "MT", 300, 45, 13500],
         [9, "ÖZEL-4", "Boru döşenmesi", "MT", 80, 120, 9600]]


@pytest.mark.parametrize("ad,satirlar", [
    ("başlıklı keşif", KESIF),
    ("başlıksız keşif", KESIF[2:]),
    ("metin hücreli keşif", [[str(v) for v in r] for r in KESIF]),
    ("telefon kalemi", [["Sıra", "Malzeme", "Ölçü", "Miktar"], [1, "Kablo", "MT", 40], [2, "Telefon", "AD", 5],
                        [3, "Priz", "AD", 12], [4, "Kanal", "MT", 30], [5, "Anahtar", "AD", 9]]),
    ("yalnız metin liste", [["Malzeme", "Ölçü"], ["Çimento", "TON"], ["Kum", "M3"], ["Vida", "AD"], ["Boru", "MT"],
                            ["Dirsek", "AD"], ["Boya", "KG"]]),
])
def test_birim_hucresi_baslik_sanilmaz(tmp_path, ad, satirlar):
    """Keşif cetvelinde birim sütunundaki "AD" (adet) kişi adı başlığı değildir; birimler ve kalemler silinmez."""
    y = tmp_path / "kesif.xlsx"
    wb = openpyxl.Workbook()
    for r in satirlar:
        wb.active.append(r)
    wb.save(y)
    r = T.isle(y, cikis=tmp_path / "temiz")
    assert r["durum"] == "tamam", (ad, r["durum"])
    mt = _cikti_metni(r)
    assert "KİŞİ" not in mt and "TELEFON]" not in mt, (ad, dict(r.get("sayim", {})))
    for kalan in ("MT", "Boru" if ad == "yalnız metin liste" else "Kablo"):
        assert kalan in mt, (ad, kalan)


def test_yil_sutunlu_baslik_korunur(tmp_path):
    """Sayı taşıyan başlık satırı ("Adı Soyadı | 2024 | 2025") gövde sanılmaz; tanınmayan ad da maskelenir."""
    y = tmp_path / "yil.xlsx"
    wb = openpyxl.Workbook()
    for r in [["PERSONEL EĞİTİM SAATLERİ"], ["Adı Soyadı", 2024, 2025], ["Rojda Berzani", 12, 18],
              ["Zerdeşt Ronahi", 8, 22], ["Fatma Kaya", 15, 9]]:
        wb.active.append(r)
    wb.save(y)
    r = T.isle(y, cikis=tmp_path / "temiz")
    mt = _sade(_cikti_metni(r))
    assert not [g for g in ("berzani", "ronahi", "zerdeşt") if g in mt]


# ------------------------------------------------------------------ mevzuat ölçümü (389 metin): bütçe tutarı, kural cümlesi
def _binlik(dokuz: str, ayrac: str = ".") -> str:
    tc = _tc(dokuz)
    return ayrac.join([tc[:2], tc[2:5], tc[5:8], tc[8:]])


@pytest.mark.parametrize("kalip", [
    "Türkiye Büyük Millet Meclisi 9.412.345.000 {b} 1.250.300.000 345.678.000",
    "Cumhurbaşkanlığı\n9.412.345.000\n{b}\n1.250.300.000",
    "Sağlık Bakanlığı {b} 845.300.000 912.450.000",
    "Toplam ödenek: {b}",
    "Yılı bütçesi {b}",
    "T.C. Sağlık Bakanlığı {b} 9.412.345.000 1.250.300.000",
])
def test_butce_cetveli_tutari_tc_sayilmaz(kalip):
    """Bütçe cetvelindeki 11 haneli tutar hane denetimini rastlantıyla tutabilir; çevresindeki tutarlar onu ele verir."""
    assert "TC" not in [b[2] for b in K.bulgular(kalip.format(b=_binlik("567890124")))], kalip


@pytest.mark.parametrize("kalip", [
    "Kayıt: {b}",
    "T.C. Kimlik No: {b} Tutar 9.412.345.000",
    "Kimlik No {b} ödenen 1.250.300.000 ve 845.300.000",
    "{b} {c}",
    "Rojda Berzani {b} 45.000,00",
    "T.C.: {b} ödenen 9.412.345.000",
    "TCKN {b} 9.412.345.000 1.250.300.000",
])
def test_binlik_yazimli_tc_yine_silinir(kalip):
    """Etiketli numara, numara listesi ve küçük tutarın yanındaki numara T.C. sayılmaya devam eder."""
    metin = kalip.format(b=_binlik("567890124"), c=_binlik("678901235"))
    assert [b[2] for b in K.bulgular(metin)].count("TC") == (2 if "{c}" in kalip else 1), kalip


def _hatali_binlik(dokuz: str) -> str:
    """Hane denetimini tutmayan 11 hane (son hane bir artırılır), binlik yazımla."""
    tc = _tc(dokuz)
    tc = tc[:-1] + str((int(tc[-1]) + 1) % 10)
    return ".".join([tc[:2], tc[2:5], tc[5:8], tc[8:]])


def test_binlik_listede_hatali_numara_komsulari_tutar_yapmaz():
    """T.C. listesinde hatalı yazılmış tek numara komşularını tutar saydırmaz; hepsi 11 haneli bütçe satırı ise tutardır."""
    liste = f"{_binlik('567890124')} {_binlik('678901235')} {_hatali_binlik('789012346')}"
    assert [b[2] for b in K.bulgular(liste)].count("TC") == 2
    butce = (f"Kurum {_binlik('567890124')} {_hatali_binlik('678901235')} {_hatali_binlik('789012346')} "
             f"{_hatali_binlik('890123457')}")
    assert "TC" not in [b[2] for b in K.bulgular(butce)]


def _kanun(govde: str) -> str:
    return "\n".join(f"MADDE {i} – (1) Bu Kanunun uygulanmasına ilişkin usul ve esaslar yönetmelikle düzenlenir."
                      for i in range(1, 7)) + "\n" + govde


def test_butce_kanunu_mevzuat_istisnasinda_kalir():
    """Yanlış T.C. metni mevzuat istisnasından düşürüyor, "yüksek disiplin kurulu" sözü belgeyi KIRMIZI yapıyordu."""
    metin = _kanun("Yüksek disiplin kurulu üyelerine huzur hakkı ödenir. Mal bildirimi vermeyenler hakkında işlem yapılır.\n"
                   f"Türkiye Büyük Millet Meclisi 9.412.345.000 {_binlik('567890124')} 1.250.300.000 345.678.000")
    assert K.mevzuat_metni_mi(metin) and K.siniflandir(metin)["sinif"] != "KIRMIZI"


KURAL_CUMLESI = [
    "Kınama veya daha ağır disiplin cezası almış olanlar diğerlerinden kıdemsiz sayılırlar.",
    "Son altı ayda disiplin cezası almış olmamak şartı aranır.",
    "Gecikmeden üç defa disiplin cezası almış | 3 | olmak kaydıyla bir gündelik kesilir.",
    "Hakkında disiplin soruşturması açılan personele isnat edilen fiil bildirilir.",
    "Disiplin cezası verilebilmesi için memur hakkında soruşturma açılması zorunludur.",
    "Hakkında soruşturma açılmasına karar verilen kişi savunma yapar.",
    "Yüz kızartıcı bir suçtan hüküm giymiş olanlar ihaleye katılamaz.",
    "Kesin hüküm giymiş  olanların görevleri kendiliğinden sona erer.",
    "Engel oranı yüzde 40 ve üzeri olan engellilere ödeme yapılır.",
    "Engel oranı yüzde 40 - 69 arasında olan engelliler yararlanır.",
    "Yatan hastalar için hasta çıkış özeti (epikriz) ödeme belgesine bağlanır.",
    "Bu suçlardan mahkûmiyeti bulunanlar kurucu olamaz.",
    "Mahkûmiyeti bulunduğuna ilişkin iddialar incelenir.",
    "Adli sicil kaydında yüz kızartıcı suçlardan mahkûmiyeti bulunmamak şarttır.",
    "Disiplin cezası verilmişse süre yeniden başlar.",
    "Savunması istenen memur yedi gün içinde savunmasını verir.",
    "İstirahat raporu verilen personel izinli sayılır.",
    "Tedavi görmekte olan hastaların giderleri karşılanır.",
]
KISI_TESPITI = [
    "Berivan Delal hakkında disiplin soruşturması açılmış, sendika üyeliği bulunmakta olduğu görülmüştür.",
    "Personelin engel oranı yüzde 45 olarak belirlenmiştir.",
    "Çalışana kınama disiplin cezası verilmiştir.",
    "Adı geçen 2019 yılında hüküm giymiştir.",
    "Adli sicil kaydında mahkûmiyeti bulunmaktadır.",
    "Epikriz raporunda tanı belirtilmiştir.",
    "Hakkında soruşturma açılmasına karar verilmiştir.",
    "İşçi disiplin cezası aldı ve savunması istendi.",
    "Kendisine on gün istirahat raporu verilmiştir.",
    "Hâlen tedavi görmektedir.",
    "Sabıka kaydında iki ayrı mahkûmiyet görülmüştür.",
]


@pytest.mark.parametrize("cumle", KURAL_CUMLESI)
def test_kural_cumlesi_kisi_tespiti_sayilmaz(cumle):
    """Kanunun şart koyan cümlesi ("almış olanlar", "açılan", "bulunanlar") bir kişi hakkında tespit değildir."""
    metin = _kanun(cumle)
    assert K.mevzuat_metni_mi(metin) and not K.kirmizi_sebepleri(metin), cumle


@pytest.mark.parametrize("cumle", KISI_TESPITI)
def test_kisi_tespiti_mevzuat_istisnasini_dusurur(cumle):
    """Bitmiş bir olayı bildiren cümle mevzuat ve ihale metninde de belgeyi durdurur."""
    assert K._KISI_TESPITI.search(K.katla(cumle)) and K.kirmizi_sebepleri(_kanun(cumle)), cumle



OZEL_NITELIK_CUMLESI = [      # 6698 m.6/1, cümle içinde geçen yazımlar (0.24.0, 21. tur)
    "Kürt kökenli olduğunu beyan etmiştir.", "Örnek Partisi üyesidir.", "Personelin Müslüman olduğu kaydedilmiştir.",
    "Diğer inançları: agnostik", "Yeşil Derneği üyesidir.", "Çınar Vakfı üyesidir.", "Örnek-Sen üyesidir.",
    "20 haftalık hamile olduğunu bildirmiştir.", "Avuç içi damar izi kaydedildi.", "Genetik test sonucu: pozitif",
    "Ateisttir.", "Personel mahkûm edilmiştir.", "Kanser hastası olan Ayşe Demir izin istemiştir.", "Şeker hastası.",
    "Depresyon tanısı konuldu.", "HIV pozitif.", "Sendika: Memur-Sen", "CHP üyesidir.", "Derneğe üyedir.",
    "Engelli kadrosunda çalışmaktadır.", "Eşcinseldir.", "Alkol bağımlısıdır.", "Başörtülü personel",
]
OZEL_NITELIK_DEGIL = [
    "Sürüde 20 haftalık gebe düveler ayrı tutulacaktır.", "Bitki genetik analiz sonuçları rapora eklenmiştir.",
    "Damızlık boğalarda genetik hastalık görülmemiştir.", "Vakıf üyeleri toplantıya katılmıştır.",
    "Müslüman mezarlığı ve cami çevresi düzenlenecektir.", "Belediye, Sağlıklı Kentler Birliği üyesidir.",
    "Yapının iç duvarında mermer damar izi görülmüştür.", "Derneğin üyesi olan işletmeler desteklenir.",
    "Kanser hastalarına destek projesi yürütülmektedir.", "Depresyon tanısı konusunda eğitim düzenlenmiştir.",
    "HIV pozitif bireyler için bilgilendirme yapılacaktır.", "CHP üyesi vekiller komisyonda söz aldı.",
    "Engelli kadrosunda iki boş pozisyon vardır.", "Alkol bağımlılığıyla mücadele projesi uygulanacaktır.",
    "Kurum uluslararası derneğe üyedir.", "İdare yargılama giderine mahkûm edilmiştir.",
    "Sendika: ilgili tarafların katılımıyla toplantı yapılmıştır.",
]
_DEVAM = " Proje kapsamında köy halkına eğitim verilecek, tesis belediyeye devredilecektir." * 3


@pytest.mark.parametrize("cumle", OZEL_NITELIK_CUMLESI)
def test_ozel_nitelikli_cumle_durdurur(cumle):
    r = K.siniflandir("Ayşe Demir hakkında: " + cumle + _DEVAM)
    assert r["sinif"] == "KIRMIZI", cumle


@pytest.mark.parametrize("cumle", OZEL_NITELIK_DEGIL)
def test_insan_disi_ya_da_genel_cumle_durdurmaz(cumle):
    assert not K.kirmizi_sebepleri(cumle + _DEVAM), cumle


def test_gunluk_suresi_dolan_satir_silinir(tmp_path, monkeypatch):
    import tarama as T
    g = tmp_path / "g.jsonl"
    monkeypatch.setattr(T, "GUNLUK", g)
    satir = '{"zaman": "2020-01-01T00:00:00"}\n{"zaman": "2099-01-01T00:00:00"}\n'
    g.write_text(satir, encoding="utf-8")
    monkeypatch.setattr(K, "ayarlar", lambda: {"gunluk_gun": 0})
    T.gunluk_ayikla()
    assert g.read_text(encoding="utf-8") == satir
    monkeypatch.setattr(K, "ayarlar", lambda: {})
    T.gunluk_ayikla()
    assert "2020" not in g.read_text(encoding="utf-8") and "2099" in g.read_text(encoding="utf-8")


def test_uyari_cumlesi_programda_ve_sayfada():
    import tarama as T
    assert "Kurumu ile ilgisi yoktur" in T.UYARI and "uyumu sağlamaz" in T.UYARI
    sayfa = Path(K.__file__).with_name("README.md").read_text(encoding="utf-8")
    assert T.UYARI in sayfa[:300]


def test_konsol_hedef_klasoru_ajan_baglantisi(tmp_path):
    """Yerel ajan bağlantısı: temiz kopya verilen klasöre çıkar, ekrana asıl dosya adı ve içerik basılmaz."""
    import subprocess
    (tmp_path / "Rojda Berzani dilekce.txt").write_text(f"Adı Soyadı: Rojda Berzani\nTelefon: {TEL[2]}\nKanal onarımı.",
                                                        encoding="utf-8")
    (tmp_path / "Rojda Berzani not.txt").write_text("GİZLİ\nRojda Berzani hakkında not.", encoding="utf-8")
    kos = lambda *a: subprocess.run([sys.executable, str(PROG / "tarama.py"), "--konsol", *a], capture_output=True,
                                    env=dict(os.environ, KVKK_TARAMA_AYAR=str(tmp_path / "ayar")), cwd=tmp_path, timeout=120)
    r = kos("--rapor", "--hedef", "maskeli", "Rojda Berzani dilekce.txt")
    cikan = list((tmp_path / "maskeli").iterdir())
    assert r.returncode == 0 and len(cikan) == 1 and cikan[0].name.encode() in r.stdout
    metin = cikan[0].read_text(encoding="utf-8")
    assert "Berzani" not in metin and TEL[2][-5:] not in metin and "Kanal onarımı" in metin
    assert b"Berzani" not in r.stdout + r.stderr and TEL[2][-5:].encode() not in r.stdout + r.stderr
    r = kos("--hedef", "maskeli", "Rojda Berzani not.txt")
    assert r.returncode == 1 and b"Berzani" not in r.stdout + r.stderr and len(list((tmp_path / "maskeli").iterdir())) == 1
    assert kos("--hedef").returncode == 2
