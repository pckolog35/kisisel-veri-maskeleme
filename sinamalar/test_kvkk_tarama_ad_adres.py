"""
Kişisel Veri Maskeleme: yalnız ön ad, çizelge, yabancı ad ve adres bitişi (0.23.0, 24.11.2026)
- Kaynak: program (uydurma cümleler) · Çıktı: pytest
- Kullanım: python -m pytest sinamalar/test_kvkk_tarama_ad_adres.py -q
Son güncelleme: 2026-11-24
"""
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


def maske(metin):
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam", r
    return r["metin"]


@pytest.mark.parametrize("metin,silinecek", [
    ("Suzan Küçük dün geldi.", "Suzan Küçük"),                       # sözlük sözcüğü soyad
    ("Randevu: KÜÇÜK, Nilüfer saat 14.00", "KÜÇÜK, Nilüfer"),
    ("Bekir ile Rojda birlikte gidecek.", "Rojda"),
    ("Evrak hazır.\nSaygılar, Deniz", "Deniz"),
    ("[18:22] Cemile: yarın uğrarım", "Cemile"),
    ("12.03.2025 21:07 - Yıldız: geldim", "Yıldız"),
    ("ad;soyad;sehir\numut;küçük;Ankara", "küçük"),
    ("SOYADI: DEMİRCİ  ADI: NURAY  NO: 5", "DEMİRCİ"),
    ("Oturumu ayse.karaca hesabı açtı.", "ayse.karaca"),
    ("Oleksandr Kovalenko kursa yazıldı.", "Oleksandr Kovalenko"),
    ("Frau Annelise Vogelsang ile görüşüldü.", "Annelise Vogelsang"),
    ("Jørgen Lindqvist fuara katıldı.", "Jørgen Lindqvist"),
    ("Evîn Çiya adına yeni kayıt açıldı.", "Evîn Çiya"),
    ("Alıcı adresi Hasan Cad. 14/B Sivrihisar Eskişehir, kapıya bırakın", "Hasan Cad. 14/B"),
    ("Karaağıl Köyü Muhtarlık binası yanı Seyitgazi Eskişehir adresine gönderin", "Karaağıl"),
    ("Çınar Sitesi B Blok 12 adresinde oturuyor.", "Çınar Sitesi B Blok 12"),
])
def test_silinir(metin, silinecek):
    assert silinecek not in maske(metin)


@pytest.mark.parametrize("metin,kalan", [
    ("Ralph Lauren gömlek iade edildi.", "Ralph Lauren"),
    ("Der Spiegel dergisinin son sayısı geldi.", "Der Spiegel"),
    ("Barış Manço Kültür Merkezi'nde sergi açıldı.", "Barış Manço Kültür Merkezi"),
    ("Aziz Sancar Bilim Ödülü başvuruları uzatıldı.", "Aziz Sancar Bilim Ödülü"),
    ("Deniz kenarında umut dolu bir bahar günü.", "Deniz kenarında umut dolu bir bahar"),
    ("ad,fiyat,stok\nmasa,120,4\nsandalye,80,9", "masa,120,4"),
    ("Cumhuriyet Mahallesi Okul Sokak Kanalizasyon Yapım İşi", "Cumhuriyet Mahallesi Okul Sokak Kanalizasyon"),
    ("Adres: ____________ Tarih: __________", "____________"),
    ("Adres: Gül Sok. No:7 Daire:3 Kadıköy İstanbul Tutar: 120 TL", "Tutar: 120 TL"),
    ("Adresi: Barış Sk. 12/3 Melikgazi Kayseri. Fatura dönemi Mayıs.", "Fatura dönemi Mayıs"),
    ("Adres: Gül Mah. Çam Sk. No:3 Kadıköy/İstanbul. Kırılacak eşya.", "Kırılacak eşya"),
    ("Gül Mah. Çam Sk. No:6 Konak İzmir 05.07.2024 tarihinde ödendi.", "05.07.2024 tarihinde"),
    ("Suzan Er;Gül Mah. Çam Sk. No:2 Kadıköy/İstanbul;kapıda ödeme", "kapıda ödeme"),
    ("Mimar Sinan Güzel Sanatlar Üniversitesi ve Saray Köşk ve Kasır Gelirleri", "Saray Köşk ve Kasır Gelirleri"),
])
def test_kalir(metin, kalan):
    assert kalan in maske(metin)


def test_adres_kesilse_de_kalan_adres_parcasi_silinir():
    m = maske("Adres: Gül Sok. No:7. Yeni Mah. Daire:3 Kadıköy Tel: 0532 111 22 33")
    assert "Daire:3" not in m and "Kadıköy" not in m


@pytest.mark.parametrize("metin", [
    "MİMAR SİNAN GÜZEL SANATLAR ÜNİVERSİTESİ", "GAZİANTEP İSLAM BİLİM VE TEKNOLOJİ ÜNİVERSİTESİ", "İran İslam Cumhuriyeti",
    "Suriye Arap Cumhuriyeti", "Beyaz Rusya Cumhuriyeti", "Birleşik Arap Emirlikleri", "İbrahim Çeçen Üniversitesine",
    "Hoca Ahmet Yesevi Uluslararası Türk-Kazak Üniversitesi", "Refik Saydam Hıfzıssıhha Merkezi", "Zafer Bayramıdır.",
    "Adalet Uzmanlığına, Seçim Uzmanlığına", "Ulusal Bilgi Bankasına kayıtlı", "İpek Böceği Desteği"])
def test_ulke_universite_kavram_adi_kisi_degil(metin):
    assert K.ad_araliklari(metin) == []


@pytest.mark.parametrize("metin,ad", [
    ("Prof. Dr. Nihat İNANÇ Muş Alparslan Üniversitesi Rektörü", "Nihat İNANÇ"), ("İslam ERDİ Eşi", "İslam ERDİ"),
    ("Mimar Sinan Yılmaz geldi", "Sinan Yılmaz"), ("Ayşe Yılmaz Güzel Sanatlar Fakültesi öğrencisi", "Ayşe Yılmaz"),
    ("Dosyayı Ahmet Yılmaz Cumhuriyet Savcısına verdi", "Ahmet Yılmaz"), ("Ayşe Demir Üniversitede okuyor", "Ayşe Demir"),
    ("Ayşe Demir üniversite öğrencisidir", "Ayşe Demir"), ("Ahmet Yılmaz çiftlik sahibidir", "Ahmet Yılmaz")])
def test_kurum_kurali_kisiyi_acik_birakmaz(metin, ad):
    assert any(ad in metin[b:e] for b, e in K.ad_araliklari(metin))


def test_yinelenen_ilce_sutunu_ad_sutunu_degil():
    assert K.icerik_ad_sutunlari({4: ["POLATLI"] * 12 + ["BEYPAZARI"] * 6 + ["KALECİK"] * 3 + ["NALLIHAN"] * 2}) == {}
    assert K.icerik_ad_sutunlari({0: ["Mehmet", "Ayşe", "Mehmet", "Fatma", "Ali", "Mehmet"]}) == {0: "tek"}
