"""
Kişisel Veri Maskeleme: fazla silmeyi azaltma ve ad tanıma (0.20.0, Faz 3; 0.21.0, 16. tur)
- Kaynak: bu dosyada yazılan uydurma cümleler; gerçek kişi verisi yoktur
- Çıktı: pytest sonucu
- Neden: 22.11.2026 kalite incelemesi. (1) Cümle içindeki "hizmete özel araç", "kişiye özel eğitim", "ırk ayrımcılığı",
  "parmak izi okuyuculu kapı", "toprakta DNA analizi" belgeyi KIRMIZI yapıyordu. (2) Pasaport ve sürücü belgesi numarası
  ardındaki sözcüklerle, açık adres ardındaki fiille, site adresi önündeki etiketle birlikte siliniyordu. (3) Türbe,
  kümbet ve mahalle adındaki kişi adı maskeleniyordu. (4) "Yılmaz, Ahmet", "A. Kaya" ve Kürtçe yazımlı adlar
  ("Welat", "Xezal") açık kalıyordu.

Son güncelleme: 2026-11-23
"""
import os
import sys
from pathlib import Path

import pytest

KOK = Path(__file__).resolve().parents[2]
_ACIK = Path(__file__).resolve().parents[1]
PROG = _ACIK if (_ACIK / "tarama.py").is_file() else KOK / "tools" / "kvkk-tarama"
AYAR = Path(__file__).resolve().parent / "veri" / "kvkk-tarama-ayar"
os.environ["KVKK_TARAMA_AYAR"] = str(AYAR)
sys.path.insert(0, str(PROG))
import socket  # noqa: E402

AG_ISLEVLERI = ("socket", "create_connection", "getaddrinfo", "gethostbyname", "gethostbyname_ex", "gethostbyaddr",
                "getnameinfo", "create_server")
_soket = {a: getattr(socket, a) for a in AG_ISLEVLERI}
import reportlab.lib.utils  # noqa: E402,F401  (ağ kapanmadan önce yüklenir)
import kurallar as K  # noqa: E402
import tarama as T  # noqa: E402
for _a, _f in _soket.items():      # pytest süreci etkilenmesin
    setattr(socket, _a, _f)


def maskeli(m: str) -> str:
    return T.metin_maskele(m)["metin"]


@pytest.mark.parametrize("cumle", [
    "Hizmete özel araç tahsisi yapılmamıştır.",
    "Kişiye özel tasarlanmış eğitim modülü hazırlandı.",
    "Irk ayrımcılığına karşı ilke kararı alındı.",
    "Dil, din, ırk ayrımı gözetmeksizin herkese açıktır.",
    "Binaya parmak izi okuyuculu kapı takıldı.",
    "Yüz tanıma sistemi alımı yapılacak.",
    "Toprakta DNA analizi yapıldı.",
])
def test_cumle_ici_ifade_kirmizi_degil(cumle):
    assert K.siniflandir(cumle)["sinif"] != "KIRMIZI"


def test_cumle_ici_gizlilik_ifadesi_dikkat_notu():
    assert any(n[0] == "gizlilik ifadesi" for n in K.uyarilar("Hizmete özel araç tahsisi yapılmamıştır."))


@pytest.mark.parametrize("metin", [
    "HİZMETE ÖZEL\nKonu: personel durumu", "HIZMETE OZEL\nKonu", "- Hizmete Özel -\nKonu", "KİŞİYE ÖZEL\nSayın",
    "Bu yazı hizmete özeldir.", "GİZLİ\nKonu", "Personelin parmak izi kayıtları ektedir.", "Irkı: belirtilmemiş",
    "Toplantıda disiplin soruşturması açılmıştır.", "Personel diyabet hastasıdır.",
])
def test_damga_ve_kisi_verisi_kirmizi_kalir(metin):
    assert K.siniflandir(metin)["sinif"] == "KIRMIZI"


@pytest.mark.parametrize("girdi, beklenen", [
    ("Pasaport no U12345678 ile giriş yaptı.", "Pasaport no [KİMLİK#1] ile giriş yaptı."),
    ("Sürücü belgesi no: 123456 olan kişi gelmedi.", "Sürücü belgesi no: [KİMLİK#1] olan kişi gelmedi."),
    ("Atatürk Cad. No:45/7 Tepebaşı'de oturuyor.", "[ADRES#1] oturuyor."),
    ("Tebligat Kardelen Sitesi B Blok Kat 2 Daire 5 adresine yapılır.", "Tebligat [ADRES#1] adresine yapılır."),
    ("Başvurucu Kardelen Sitesi A Blok D: 3 adresinde ikamet eder.", "Başvurucu [ADRES#1] adresinde ikamet eder."),
])
def test_fazla_silme_yok(girdi, beklenen):
    assert maskeli(girdi) == beklenen


@pytest.mark.parametrize("girdi", [
    "Kimlik seri no A12 345678 teslim edildi.",
    "Cumhuriyet Mah. Gazi Sok. No:12 Odunpazarı/ESKİŞEHİR",
    "Lale Sitesi C Blok Daire 7",
])
def test_kimlik_ve_adres_degeri_yine_silinir(girdi):
    m = maskeli(girdi)
    assert ("[ADRES#1]" in m or "[KİMLİK#1]" in m) and "345678" not in m and "No:12" not in m and "Daire 7" not in m


@pytest.mark.parametrize("cumle", [
    "Mahmut Gazi köyünde çalışma yapıldı.", "Kadir Bey Mahallesi sakinleri toplandı.", "Emir Saltuk Kümbeti onarıldı.",
    "Abdurrahman Gazi Türbesi ziyaret edildi.", "Lala Mustafa Paşa Camii açıldı.",
])
def test_yer_adi_kisi_sayilmaz(cumle):
    assert maskeli(cumle) == cumle


@pytest.mark.parametrize("cumle, ad", [
    ("Yılmaz, Ahmet toplantıya katıldı.", "Ahmet"), ("Toplantıya A. Kaya katıldı.", "Kaya"),
    ("Toplantıya M. A. Kaya katıldı.", "Kaya"), ("Welat Aksoy başvurdu.", "Welat"), ("Xezal Doğan başvurdu.", "Xezal"),
])
def test_ad_tanima(cumle, ad):
    m = maskeli(cumle)
    assert ad not in m and "[KİŞİ#1]" in m


@pytest.mark.parametrize("cumle", ["A. Kaya Tuzu Üretimi", "B. Demir Çelik Sanayi", "Ahmet Bey Mahallesi Muhtarlığı"])
def test_baslik_ve_yer_adi_kisi_sayilmaz(cumle):
    assert "[KİŞİ" not in maskeli(cumle)


@pytest.mark.parametrize("cumle", [
    "Bölge illeri Hatay, Karaman, Mersin, Niğde ve Adana olarak belirlenmiştir.",
    "Konya, Karaman illerinde uygulanır.", "Çukurova, Dicle ve Fırat üniversiteleri katılır.",
    "Adıyaman, Adnan Menderes Üniversitesi ile işbirliği.", "Düzce, Ege ve Sakarya bölgeleri.",
    "Madde metni:\nB. Toprak mülkiyeti ve kullanımı\nC. Diğer",
])
def test_virgullu_liste_ve_satir_basi_baslik_kisi_sayilmaz(cumle):
    """Mevzuat ölçümünde (22.11.2026) 'Soyad, Ad' ve baş harf kuralının yakaladığı il, kurum listesi ve bölüm başlığı."""
    assert maskeli(cumle) == cumle


@pytest.mark.parametrize("girdi", [
    "Necatibey Cad. No: 110/A 06570 Yücetepe - ANKARA",
    "Cumhuriyet Mah. Atatürk Cad. No:12/B 26100 Odunpazarı/ESKİŞEHİR",
])
def test_adres_kuyrugu_bolu_ve_tire_ile_kesilmez(girdi):
    m = maskeli(girdi)
    assert m.endswith("[ADRES#1]") and "/A" not in m and "26100" not in m and "06570" not in m


def test_kurtce_harf_turkce_sozcugu_etkilemez():
    assert K._kurtce("ahmet", frozenset({"ahmet"})) == "ahmet"
    assert K._kurtce("welat", frozenset({"velat"})) == "velat"
    assert K._kurtce("wifi", frozenset({"velat"})) == "wifi"


@pytest.mark.parametrize("metin", ["Toplam tutar 5320000000 TL", "Hesap 5000000000"])
def test_etiketsiz_on_haneli_sayi_tutar_kalir(metin):
    """Etiketsiz 10 haneli 5'li sayı tutar ya da VKN olabilir; maskede de çıkış kapısında da GSM sayılmaz (Faz 3 kararı)."""
    assert maskeli(metin) == metin
    assert not [b for b in K.bulgular(metin) if b[2] == "GSM"]


def test_etiketli_cep_telefonu_silinir():
    assert maskeli("Cep 5321234567") == "Cep [CEP#1]"


# ---- 16. tur (0.21.0, 23.11.2026): ad alanı, kısa soyad, tek ad, sabit hat, şifre ve kart bilgisi. Örnekler uydurmadır.
@pytest.mark.parametrize("girdi, gizli", [
    ("Adı: Gülsüm, Soyadı: Tezcan, Görevi: hizmetli", ["Gülsüm", "Tezcan"]),
    ('{"isim": "Hatice", "soyisim": "Ertaş", "sehir": "Van"}', ["Hatice", "Ertaş"]),
    ("ADI=Cemile|SOYADI=Aktaş|BIRIM=3", ["Cemile", "Aktaş"]),
    ("Teklifi Nermin Öz ile Vedat Er imzaladı.", ["Nermin", "Vedat", "Öz ", "Er "]),
    ("Selma'ya iletin, evrak gelmedi.", ["Selma"]),
    ("Hülya abla dün aradı.", ["Hülya"]),
    ("Ben Nurten, geçen hafta başvurmuştum.", ["Nurten"]),
    ("Çağlar ile görüştük, Gonca'nın telefonu kapalı.", ["Çağlar", "Gonca"]),
    ("Ofis hattı 0446 223 11 20 cevap vermiyor.", ["223 11"]),
    ("Çağrı merkezi 0850 222 33 44 arandı.", ["222 33"]),
    ("Wifi şifresi: Dag.2031x", ["Dag.2031x"]),
    ('{"password": ' + '"Dag2031x!"}', ["Dag2031x"]),
    ("Kart 4111 1111 1111 1111 SKT 04/29 CVC 318", ["4111", "04/29", "318"]),
    ("Sunucu anahtarı ghp_abcdefghijklmnopqrstuvwxyz012345 sızdı", ["ghp_"]),
    ("postgres://rapor:" + "Gizli12x@vt.ornek.test/db", ["Gizli12x"]),
    ('{"dogum_tarihi": "1988-04-09"}', ["1988"]),
    ("Evimin koordinatı 39.9208, 41.2754, oraya gelin.", ["39.9208"]),
])
def test_16_tur_maskelenir(girdi, gizli):
    m = maskeli(girdi)
    assert m and not [g for g in gizli if g in m], m


@pytest.mark.parametrize("girdi", [
    "Proje Adı: Deniz Suyu Arıtma, Uygulayıcı: Valilik",
    '{"ad": "Bahar Temizliği Alımı", "tutar": "1200"}',
    "Dosya Adı: Rapor, Sayfa Adı: Özet",
    "Şifre: zorunlu alan. Parola değişikliği yapılmalıdır.",
    "Süt ürününün son kullanma tarihi 04/29 olarak yazıldı.",
    "Fatih'in İstanbul'u fethi; Van'a gidildi; Barış Pınarı sürüyor.",
    "Kadın beyanı esas alındı, Servet beyanı ve Ekim Sayım Beyanı istendi.",
    "Yıldırım Beyazıt Üniversitesi ile protokol yapıldı.",
    "Ad: Bilgi ve Belge Yönetimi Daire Başkanlığı",
    "Köprü koordinatı 39.9208, 41.2754 olarak projelendirildi.",
    "Güvenlik kodu 1234 olan kapı onarıldı.",
    "Ürün kodu 34AB1234 stokta, tertip 03.02.10.01.",
])
def test_16_tur_fazla_silmez(girdi):
    assert maskeli(girdi) == girdi
