"""
Kişisel Veri Maskeleme ölçüm seti: programın kişisel veriyi ne kadar yakaladığını ve neyi gereksiz yere sildiğini ölçer.
- Kaynak: aşağıdaki uydurma Türkçe cümleler (OpenMed değerlendirmesinden devralındı, 01.11.2026). [[TÜR:değer]] maskelenmesi
  gereken, {{değer}} kalması gereken ifadedir. TC ve IBAN algoritmaya uygun uydurma sayılardır.
- Çıktı: tür başına yakalama oranı, kalması gerekirken silinen ifadeler, kaçırılan değerler (hepsi uydurma).
- Kullanım: python olcum.py     (her geliştirmeden sonra; kaçırılan yeni bir durum buraya eklenir)

Son güncelleme: 2026-11-30, OCR'lı imza bloğu cümleleri
"""
import re
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import tarama as T  # noqa: E402  (ağ, program yüklenirken kapanır)


def _tc(ilk9: str) -> str:
    d = [int(c) for c in ilk9]
    on = ((sum(d[0::2]) * 7) - sum(d[1::2])) % 10
    return ilk9 + str(on) + str((sum(d) + on) % 10)


def _iban(hesap: str, bosluklu=True) -> str:
    bban = "00061" + "0" + hesap
    ham = f"TR{98 - int(bban + '292700') % 97:02d}{bban}"
    return " ".join(ham[i:i + 4] for i in range(0, len(ham), 4)) if bosluklu else ham


TC = [_tc(x) for x in ("312456789", "298765431", "401928374", "275318642", "190283746", "567123498", "634251987")]
IB = [_iban("0012345678901234"), _iban("0098765432109876", False), _iban("0055544433322211")]

SABLONLAR = [
    # --- kişi adı
    "Sayın [[KİŞİ:Hüseyin TAŞDEMİR]], başvurunuz {{Örnek Ulaşım İdaresi Başkanlığı}}na iletilmiştir.",
    "Başvuru sahibi [[KİŞİ:Ayşe Yıldırım]]'ın dosyası incelenmiştir.",
    "[[KİŞİ:AYŞE YILDIRIM]] adlı kişinin başvurusu reddedilmiştir.",
    "Toplantıya [[KİŞİ:ayşe yıldırım]] ve [[KİŞİ:mehmet kaya]] katıldı.",
    "Adı Soyadı: [[KİŞİ:Zeynep Karaçay]]",
    "Adı Soyadı: [[KİŞİ:HÜSEYİN TAŞDEMİR]] T.C. Kimlik No: [[TC:{TC0}]]",
    "T.C. Kimlik No: [[TC:{TC1}]] olan [[KİŞİ:Mustafa Öztürkmen]] hakkında işlem yapılmıştır.",
    "Şirket yetkilisi [[KİŞİ:İbrahim Yıldızhan]] ile görüşülmüştür.",
    "Sayın [[KİŞİ:Gülsüm Aksoylu]] Hanım, {{Küçük Ölçekli Sulama Projesi}} başvurunuz kabul edilmiştir.",
    "Sayın [[KİŞİ:Yusuf Ziya Alptekin]], dilekçeniz alınmıştır.",
    # OCR'ın boşluğu yuttuğu bitişik ad soyad (08.11.2026 fotoğraf sınaması)
    "Adı Soyadı: [[KİŞİ:NurtenKARABULUT]] başvuru sahibidir.",
    "Başvuruyu [[KİŞİ:RecepDOĞANAY]] imzalamıştır; {{ProjeADI}} ve {{EskişehirVALİLİĞİ}} bitişik okunmuştur.",
    "[[KİŞİ:Kadir Uğurlu]]'nun görevlendirilmesi uygun görülmüştür.",
    "Tebligat [[KİŞİ:Şükrü Ergenekon]]'a yapıldı.",
    "[[KİŞİ:Dilşat Karabıyık]] ile [[KİŞİ:Nurettin Aydınlıoğlu]] sözleşmeyi imzaladı.",
    "Başvuruyu yapan [[KİŞİ:Huseyin Tasdemir]] ve [[KİŞİ:Ayse Yildirim]] belgeleri teslim etti.",
    "ŞAHIS: [[KİŞİ:MEHMET ALİ KAYA]] | T.C. NO: [[TC:{TC2}]]",
    "[[KİŞİ:Fadime Çelikbaş]] ({{Başkan Yardımcısı}}) {{Eskişehir Valiliği}} ile görüştü.",
    "Dilekçe sahibi [[KİŞİ:İsmail ÇAKMAKÇI]] kararı kabul etmiştir.",
    "Adı Soyadı | Unvanı | Telefon\n[[KİŞİ:Recep Doğanay]] | Teknisyen | [[GSM:0533 211 40 96]]",
    "[[KİŞİ:Emine Şahinkaya]] | [[TC:{TC3}]] | [[IBAN:{IB0}]]",
    "Hakem heyeti üyesi [[KİŞİ:Hatice Tunçdemir]] raporu sundu.",
    # --- etiketli ad (01.11.2026: modelin yakalayıp kuralın kaçırdığı türden)
    "Ödeyen: [[KİŞİ:Berfin Aslantürk]]",
    "Davacı: [[KİŞİ:Rojda Kılıçarslan]] · Davalı: {{Örnek Ulaşım İdaresi Başkanlığı}}",
    "Teslim alan: [[KİŞİ:Yıldıray Çakıroğlu]]",
    "Ad Soyad: [[KİŞİ:berivan demirtaş]]",
    "Yüklenici temsilcisi: [[KİŞİ:Serdar Bozkurtlu]]",
    # --- adres
    "İkametgâh adresi: [[ADRES:Yenişehir Mah. Atatürk Cad. No: 12 Daire 3 Odunpazarı/Eskişehir]].",
    "[[ADRES:Cumhuriyet Mahallesi 45. Sokak No: 7 Merkez/Bingöl]] adresine tebligat yapılacaktır.",
    "Adres: [[ADRES:Bahçelievler Mah. Gazi Cad. No: 5/2 Tepebaşı/Eskişehir]]",
    "Adres: [[ADRES:Yıldızkent Mah. Fatih Sok. No: 18 Kat: 2 Daire: 4 Tuşba/Van]]",
    # --- telefon / e-posta
    "Tel: [[GSM:0532 418 27 63]] numaralı hattan arayınız.",
    "Cep: [[GSM:+90 542 903 11 58]]",
    "E-Posta:\nTel:\n[[GSM:5324182763]]\nVergi Dairesi: KOCATEPE",  # başında 0 yok, etiket alt satırda (otel faturası)
    "Telefon: [[GSM:542 903 11 58]]",
    # parantezli yazım (08.11.2026 PDF ölçümünde görülmüştü)
    "İletişim Bilgileri\n[[GSM:+90 (532) 418 27 63]]\n[[E-POSTA:ayse.yildirim@gmail.com]]",
    "Cep: [[GSM:0 (542) 903 11 58]]",
    "İrtibat: [[GSM:0505 777 14 20]], e-posta: [[E-POSTA:huseyin.tasdemir@example.com]]",
    "Bilgi için [[E-POSTA:ayse.yildirim@gmail.com]] adresine yazınız.",
    "Kurum posta adresimiz {{evrak@ornek.gov.tr}} olup başvurular buraya yapılır.",
    # --- IBAN / TC / doğum
    "IBAN: [[IBAN:{IB1}]]",
    "Ödeme [[IBAN:{IB2}]] hesabına yapılacaktır.",
    "Kimlik numarası [[TC:{TC5}]] olarak kayıtlıdır.",
    # etiketli, gruplu yazılmış, hane denetimi tutmayan numara (25.11.2026); yanındaki VKN kalır
    "T.C. No: [[TC:123 456 78901]] · Vergi Kimlik No: {{987 654 3210}} 1 adet",
    "Doğum tarihi: [[DOĞUM:12.03.1985]]",
    # --- yalnız çeldirici (kalmalı)
    "{{Eskişehir Valiliği}} yazısı ekte sunulmuştur.",
    "Konu {{Başkan Yardımcısı}} onayına sunulur.",
    "Toplam tutar {{1.250,00 TL}} olup KDV dahildir.",
    "Disiplin cezası {{657 sayılı Kanun m.125}} uyarınca verilir.",
    "{{Van}} ilinde 14 proje yürütülmektedir.",
    "{{Hakkâri}} ve {{Iğdır}} illeri bölge kapsamındadır.",
    "{{Kültür ve Turizm Bakanlığı}} ile protokol imzalanmıştır.",
    "{{Destek Hizmetleri Daire Başkanlığı}} görüşü alınmıştır.",
    "{{ESKİŞEHİR VALİLİĞİ}} İL ÖZEL İDARESİ tarafından yapılan ihale sonuçlandı.",
    "{{Strateji Geliştirme Daire Başkanlığı}} {{Konya}} ve {{Aksaray}} projelerini izlemektedir.",
    "Proje ADI: {{Sivrihisar Sulaması}} · Toplantı {{15 Ekim 2026}} tarihinde yapıldı.",
    "Teslim tarihi: {{01.12.2026}} · Ödeme: {{Peşin}}",
    "Yüklenici: {{Kuzey Yapı İnşaat Ltd. Şti.}}",
    # --- indirilen resmî boş formlardan (01.11.2026): sıradan sözcük öbeği ad sanılmasın, yaygın ad kaçmasın
    "{{Medeni Durumu}}: Evli · {{Hava Durumu}}: güneşli · {{Seviye Tespit Sınavı}} sonucu",
    "Bu Yönetmelik hükümlerini {{Adalet Bakanı}} yürütür. {{Adalet Bakanlığından}}:",
    "Üyeliği {{sona eren}} kişiler {{15 gün önce}} bildirilir; {{FAHRİ BAŞKONSOLOSLUK}} belgeleri.",
    "[[KİŞİ:Umut Kaya]], [[KİŞİ:Can Demir]] ve [[KİŞİ:Deniz Yıldız]] toplantıya katıldı.",
    "Doğum yeri ve tarihini belirten {{liste}} eklenir.",
    # --- ders sunumu ve ihale dokümanlarından (01.11.2026): başlık ve işletme adı ad sanılmasın
    "{{Bilgi Teorisi}} ve {{Ana Çizgiler}} · {{Yayla Teğet}} noktası · {{Temel Bilimlerin}} gelişimi",
    "Projenin Adı: Modern Süt {{Besi Çiftliği}} Kurulması · tarafsızlıkla ve {{sadık bir}} uzman olarak",
    # --- ödeme açıklaması (05.11.2026): etiket numaradan sonra, TC algoritması tutmayan numara, ad + disiplin
    "[[KİMLİK:1234567890123]] Kimlik Numaralı [[KİŞİ:Ayşe YILMAZTEPE]] a ait disiplin suçu nedeniyle kesilen ceza",
    # --- tarihî ad taşıyan yaşayan kişi (30.11.2026 taranmış izlem formu): öbek kurum adı sanılıp açık kalıyordu
    "Şube Müdürü [[KİŞİ:Mehmet Akif GÜNDOĞAR]] toplantıya katıldı.",
    "{{Mehmet Akif Ersoy Üniversitesi}} ve {{Fatih Sultan Mehmet Köprüsü}} temsilcileri geldi.",
    "Adı Soyadı: [[KİŞİ:Serkan ALPARSLAN]] · Başvuru sahibi [[KİŞİ:Alparslan Yılmaz]] dilekçe verdi.",
    "{{Gazi Mustafa Kemal Atatürk}} anıldı; {{Muş Alparslan Üniversitesi}} ve {{Yunus Emre Enstitüsü}} katıldı.",
    # soyadı kurum soneki olan kişi (30.11.2026): "Köprü", "Cami", büyük harfli "PAŞA" soyaddır; yer adı ve unvan kalır
    "Şube Müdürü [[KİŞİ:Zeynep Köprü]] ile [[KİŞİ:Serkan KÖPRÜ]] ve [[KİŞİ:Ayten CAMİ]] toplantıya katıldı.",
    "Sayın [[KİŞİ:Hakan Paşa]], dilekçeniz alındı.",
    "{{Kazım Karabekir Paşa}} anma programı düzenlendi.",
    "Başvuru sahibi [[KİŞİ:Murat PAŞA]] dilekçe verdi; {{Galata Köprüsü}}, {{Enver Paşa}} ve {{Kadir Bey Camii}} anıldı.",
    # --- OCR'lı imza bloğu ("OCR|" önekli cümle taranmış sayfa metni gibi ölçülür): el yazısı ad bozuk okunur
    "OCR|{{Denetimci Denetimci Kurum Yetkilisi}}\n[[KİŞİ:Serap Kuv B Hüsevn]] & [[KİŞİ:Mehmet Akif GÜNDOĞAR]]\n"
    "SGK 3 no {{Şube Müdürü}}",
    "OCR|{{Adı Soyadı / İmza}}\n[[KİŞİ:Recai Tokmakçıoğlu]]\n{{Muhasebe Şefi}}",
    "OCR|{{Hazırlayan Onaylayan}}\n[[KİŞİ:Z. Beldağ]] [[KİŞİ:Sinan Öztunç]]\n{{Uzman Daire Başkanı}}",
]


def hazirla():
    deger = {f"TC{i}": t for i, t in enumerate(TC)} | {f"IB{i}": t for i, t in enumerate(IB)}
    satirlar = []
    for sab in SABLONLAR:
        ocr = sab.startswith("OCR|")
        sab = sab.removeprefix("OCR|")
        for k, v in deger.items():
            sab = sab.replace("{" + k + "}", v)
        altin = re.findall(r"\[\[([^:\]]+):(.*?)\]\]", sab, re.S)
        celdirici = re.findall(r"\{\{(.*?)\}\}", sab, re.S)
        metin = re.sub(r"\{\{(.*?)\}\}", r"\1", re.sub(r"\[\[[^:\]]+:(.*?)\]\]", r"\1", sab, flags=re.S), flags=re.S)
        satirlar.append((metin, altin, celdirici, ocr))
    return satirlar


def olc(kurum_kalsin=True):
    """Her cümle programın YEŞİL belge maskesinden geçer (kurum personeli adı kalır, diğer adlar maskelenir)."""
    yakalanan, toplam, kacan, silinen_celdirici, celdirici_sayi = Counter(), Counter(), [], [], 0
    for metin, altin, celdirici, ocr in hazirla():
        mk = T.Maskeleyici(adlar=True, kurum_kalsin=kurum_kalsin)
        cikti = mk.metin(metin, ocr=ocr)
        for tur, d in altin:
            toplam[tur] += 1
            # değerin hiçbir 3+ harflik parçası çıktıda kalmamalı (yarım maskelenen ad yakalanmış sayılmaz).
            # Bilerek görünür bırakılan kısım sayılmaz: e-postanın alan adı, IBAN'ın son 4 hanesi, TC'nin son 2 hanesi.
            if tur in ("TC", "IBAN", "GSM"):
                rakam = re.sub(r"\D", "", d)
                kaldi = rakam[:-4] in re.sub(r"\D", "", cikti)
            else:
                d2 = d.partition("@")[0] if tur == "E-POSTA" else d
                kaldi = any(p in cikti for p in re.split(r"[\s/.:,|()]+", d2) if len(p) >= 3)
            if kaldi:
                kacan.append((tur, d))
            else:
                yakalanan[tur] += 1
        for c in celdirici:
            celdirici_sayi += 1
            if c not in cikti:
                silinen_celdirici.append(c)
    return {"yakalanan": yakalanan, "toplam": toplam, "kacan": kacan,
            "silinen_celdirici": silinen_celdirici, "celdirici_sayi": celdirici_sayi}


if __name__ == "__main__":
    if sys.platform == "win32":
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    s = olc()
    print("Tür       Yakalanan / toplam")
    for tur in sorted(s["toplam"]):
        print(f"{tur:9} {s['yakalanan'][tur]:3} / {s['toplam'][tur]:3}  (%{100 * s['yakalanan'][tur] // s['toplam'][tur]})")
    print(f"Kalması gereken ifade: {s['celdirici_sayi'] - len(s['silinen_celdirici'])} / {s['celdirici_sayi']} kaldı")
    for tur, d in s["kacan"]:
        print(f"  KAÇTI   {tur}: {d}")
    for c in s["silinen_celdirici"]:
        print(f"  SİLİNDİ {c}")
