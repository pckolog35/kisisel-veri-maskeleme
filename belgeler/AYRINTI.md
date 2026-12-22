# Ayrıntılı anlatım

Kısa tanıtım ve indirme: [README](../README.md) · Sınırlar: [BILINEN-SINIRLAR](BILINEN-SINIRLAR.md)

## Ne yapar

| Belge | Karar | Sonuç |
|---|---|---|
| **KIRMIZI**: gizlilik dereceli, disiplin ve soruşturma, adli sicil, mal bildirimi, nüfus kaydı, kimlik belgesi, sağlık ve diğer özel nitelikli veriler (KVKK m.6) | Gönderilmez | Program işaretini tanırsa temiz kopya üretilmez, sebebi pencerede yazılır |
| **SARI**: bordro, özlük, izin, kişi listesi | Maskelenir | Kişi adları dâhil kişisel veri silinir; Excel'de kişisel sütun tümüyle çıkarılır |
| **YEŞİL**: özel tür işareti bulunmadı (gönderilebilir demek değildir) | Maskelenir | Aynı silme kuralları uygulanır |

Silinenler: T.C. kimlik numarası (doğrulama haneli), IBAN, telefon, e-posta, ödeme kartı numarası, kişi adı, adres,
doğum tarihi, plaka, şasi ve motor numarası, IMEI, IP ve MAC adresi, pasaport numarası, sosyal medya hesabı ve
profil bağlantısı, abone/tesisat/müşteri/öğrenci numarası, e-Devlet belge doğrulama kodu ve barkodu, vergi numarası
(gerçek kişi), sicil numarası ile elle eklediğiniz özel terimler. Numarayı ya da adı
bölen görünmez karakterler (sıfır genişlikli boşluk, yumuşak tire) ve Latin harfin yerine konan benzer Kiril harfi
taramadan önce temizlenir. Word'deki gizli biçimli yazı, PDF'te beyaz, örtülü ya da saydam yazı ve PDF'e gömülü ek
dosyası temiz kopyaya alınmaz; pencerede sayısı bildirilir.

**Çıkış kapısı:** temiz kopya yazılmadan önce yeniden taranır. Tek bir kişisel veri izi kalırsa ya da görüntüdeki yazı
güvenilir okunamazsa **hiçbir dosya yazılmaz**. Kapı iki geçiş yapar: önce örüntülü numaralar ve gönderilmeyecek içerik
aranır, sonra yazılan metin aynı ayarla bir kez daha maskeleyiciden geçirilir; maskelenmemiş ad, adres, sicil ya da
doğum tarihi kalmışsa belge verilmez. Maske etiketleri (`[KİŞİ#1]`, `[silinen sütun: …]`) değer sayılmaz.

Desteklenen dosyalar: `.docx` `.xlsx` `.xlsm` `.xltx` `.xltm` `.pptx` `.pdf` `.udf` `.eyp` `.zip` `.jpg` `.png` `.tif` `.txt` `.csv`. Makrolu Excel ve Excel şablonu da açılır; temiz kopya her zaman makrosuz `.xlsx` olur. Eski (`.xls`) ve ikili (`.xlsb`) Excel açılmaz, Excel'de `.xlsx` olarak kaydedilmelidir. Zip'teki her dosya ayrı belge gibi işlenir; zip içindeki zip bir kat daha açılır, desteklenmeyen dosya türü bildirilir. Parolalı, bozuk ya da sınırı aşan zip açılmaz; Dosya Gezgini ile klasöre çıkarılıp klasör bırakılmalıdır. Yapay zekâ aracındaki `maskeli_oku` aracı, `.json` ya da `.txt` gibi bir dosyanın içinde base64 ile taşınan belgeleri (PDF, Word, Excel, sunum, zip, resim) de çözüp belge belge maskeler; kanca bu dosyaların doğrudan okunmasını durdurur ve base64 çözen komutu çalıştırmadan önce sorar. Kodu kendi içinde çözen bir betik dosyası kancaya görünmez. PDF ve fotoğraftan yalnız
maskeli **metin** (`.txt`) çıkar; görüntü hiçbir zaman dışarı verilmez, bu yüzden yüz, imza ve mühür de çıkmaz.
Doldurulmuş PDF form alanlarının cevapları ve PDF notları etiketiyle birlikte maskelenip metnin sonuna eklenir.
Word, sunum ve Excel'e gömülü görseller de okunur: görsel çıktıya alınmaz, yazısı okunabiliyorsa maskelenmiş metin
olarak eklenir. Yazısı güvenilir okunamayan görsel varsa belge "kısmi" çıkar ve eksik bildirilir; yazısız görsel
(fotoğraf, logo) için not düşülür. Şema kutuları, grafik başlık ve kategori adları, denklem içi metin, Excel metin
kutusu ve içerik denetimine sarılı tablo satırları da okunur. Okunamayan sayfası okunandan çok olan belgeden kısmi
kopya üretilmez.
Taranmış sayfalar aynı anda birden çok okunur (çekirdeklerin yarısı, en çok 4; `KVKK_TARAMA_IS=1` sırayla okutur).

Tablolarda (Excel, CSV, Word ve PowerPoint tablosu) başlığı kişisel veri gösteren sütun ("Adı Soyadı", "Telefon",
"T.C. Kimlik No", "İrtibat Kişisi"…) satırdaki ad listede olmasa da tümüyle silinir ya da `[KİŞİ#n]` olur. Form
düzeninde (etiket solda ya da üstte, değer sağda ya da altta: "Anne Adı | …", "Doğum Tarihi | tarih hücresi") değer
etiketiyle birlikte maskelenir. Başlığı olmayan listede bir sütunun çoğu tanınan kişi adıysa aynı sütundaki tanınmayan
adlar da maskelenir. Kişi sözcüğüyle başlayıp nicelik ya da kuruluş sözcüğüyle biten başlık ("Katılımcı Sayısı",
"Nihai Yararlanıcı Sayısı", "Yararlanıcı Kurum") ad sütunu sayılmaz. Hayvan ve bitki kaydında ("Küpe No | Irkı |
Hastalık") ırk ve hastalık sütunu insana ait sayılmaz, silinmez. Metin ve CSV dosyalarının kodlaması kendiliğinden
çözülür (UTF-8, UTF-16, Windows Türkçe); çözülemeyen metin yazılmaz.

**PDF'teki kişi listesi:** PDF'in metin katmanında tablo yoktur, yalnız sözcüklerin sayfadaki konumu vardır. Program
sütunları bu konumdan kurar; başlığı kişisel veri gösteren sütun ("Baba Adı", "Sicil No") değerinin örüntüsü olmasa
da silinir. Tablo başlığı sayılmak için satırın kısa, rakamsız ve büyük harfle başlayan parçalardan oluşması ve en az
birinin kişisel veri başlığı olması gerekir; iki yana yaslanmış cümle ve "Adı Soyadı :" gibi etiket satırı başlık
değildir. Başlık birkaç satıra yayılmışsa birleştirilir. Tablo, sütunlarına oturan ve sütunun türüne uyan satırlarla
sürer (ad sütununda ad, telefon sütununda numara, e-posta sütununda adres) ve son uyan satırda biter; ardından gelen
bölüm başlığı, bütçe tablosu ve sayfa altlığı düz metin kuralıyla işlenir. Satırın üstüne binen filigran ya da damga
yazısı hücrelerden ayrılır. Liste sonraki sayfada sürüyorsa üst bilgi ve yinelenen başlık tabloyu bölmez. Sütunlara
oturmayan satır iki uyan satırın arasındaysa silinir ve yerine not düşülür. Önceki sayfanın sonunda kalan ve sayfa
numarası ("3/9", "Sayfa 2") ya da altlık ifadesi ("sistemce üretilmiştir", "e-imza", "doğrulama kodu") taşıyan satır
silinmez, düz metin kuralıyla maskelenir.

**Mevzuat ve ihale metni:** kanun, yönetmelik ve şartname özel nitelikli veri sözcüklerini kural olarak anar ("adli
sicil belgesi istenir", "disiplin cezası almış olanlar", "engel oranı yüzde 40 ve üzeri olan"). Madde başlıklı ya da
ihale dokümanı niteliğindeki, kişisel veri taşımayan metin bu sözcükler yüzünden durdurulmaz. Aynı metinde bir kişi
hakkında bitmiş olayı bildiren cümle ("hakkında soruşturma açılmıştır", "engel oranı yüzde 45 olarak belirlenmiştir")
varsa belge yine gönderilmez. Gizlilik damgası her metinde durdurur.

**Rol bağlamı:** sözlükte ve ad listesinde bulunmayan ad, yanında rol ya da görev sözcüğü varsa tanınır ("Sorumlu:
…", "Hazırlayan …", "Aracın şoförü …", "yüklenici adına …"). Kurum personeli listesindeki ad açık bırakılacak
biçimde ayarlanmışsa, aynı adı taşıyan kurum dışı kişi bağlamından ayrılır ("muhtar", "şikâyetçi", "firma yetkilisi",
"… isimli vatandaş") ve maskelenir.

**Belge içi ad yayılımı:** bir ad belgenin bir yerinde etiket, rol, hitap ya da ad sütunuyla tanındıysa, aynı belgede
bağlamsız geçtiği yerde de maskelenir ve aynı numarayı alır ("Adı Soyadı: Rojda Berzani" satırından sonra "Rojda
Berzani'nin başvurusu", "Berzani ek süre istemiştir", "Berzani Rojda"). Ad belgenin sonunda tanınıyorsa (imza bloğu,
"Hazırlayan: …", sondaki tablo) çıkış kapısı önceki açık yazımı kalıntı sayar ve belge adlar baştan bilinerek yeniden
üretilir. Soyad tek başına yalnız ad bağlamla doğrulandıysa ya da soyad listesindeyse yayılır. Ön ad da yayılır: tam
adı ya da hitaplı adı ("Fatma Hanım") belgede geçen kişinin ön adı tek başına yazıldığında ("Rojda toplantıya
katıldı", "Fatma'nın raporu") maskelenir. Hâl eki almış yazım ünlü uyumuna bakılarak eşleşir ("Berzaninin",
"Berzaniye"); "İskender" adı "İskenderun" sözcüğünü maskelemez. Kişi etiketinin kişi olmayan değeri ("Personel: İş
Önlüğü", "Başvuru sahibi: … Limited Şirketi") o satırda maskelenir, belgeye yayılmaz.

**Tüzel kişi unvanı:** anonim şirket, limited şirket ve kooperatif unvanının başındaki ad tüzel kişinin adıdır ve açık
kalır ("Ahmet Yılmaz Enerji San. ve Tic. A.Ş.", "… İnşaat Ltd. Şti.", "… Kooperatifi"). Bunun için hukuki biçim adla
aynı satırda ve en çok altı unvan sözcüğü sonra gelmelidir; aradaki sözcükler büyük harfle başlar ya da "ve", "&"
olur. Şahıs firması ("Ahmet Yılmaz İnşaat"), kollektif ve komandit şirket unvanındaki ad gerçek kişinin adıdır,
maskelenir. Etiket ya da rolle tanınan ad ("Yetkili: …"), belgenin başka yerinde kişi olarak geçen ad ve unvandan
küçük harfli sözcük, virgül ya da cümle sonuyla ayrılan ad ("… katıldı ve ABC A.Ş. adına") da maskelenir.

Gündelik sözcük olan ad ve soyad ("Kaya", "Demir", "Deniz", "Umut", "Kurt") her yerde aranmaz, yalnız özel ad
yazımıyla geçtiği yerde maskelenir: kesme işaretli ek ("Kaya'nın itirazı"), cümle içinde büyük harfle başlama
("toplantıda Kaya söz aldı", "Raporu Deniz hazırlayacak") ve ad belgede büyük harfli soyadla yazıldıysa büyük harfli
yazım ("KAYA söz aldı"). Belgede tam adı geçen kişinin böyle adı cümlenin ilk sözcüğü olduğunda da, aynı cümlede
kişi yüklemi varsa ("söz aldı", "belirtti", "imzaladı", "katıldı") maskelenir: "Fatma Kaya" yazılan belgede "Kaya söz
aldı." Kişi yüklemi olmayan cümle başı ("Kaya düşmesi", "Umut verici"), ölçü biriminden sonraki kalem adı
("2 adet Çelik dolap"), büyük harfli öbek ("Deniz Kuvvetleri", "Adalet ve Kalkınma"), satır sonuna bölünmüş öbek
("Adalet" ve alt satırda "Bakanlığı"), yer adına bağlı kullanım ("Ronahi Caddesi", "Berzani köyünde", "Fatih
ilçesinde"), ay, bayram ve nehir adı ("Ramazan ayında", "Zafer Bayramı", "Dicle Nehri") ve il adıyla aynı soyad
("Aydın ilinde") maskelenmez.

**Yalın ad notu:** belgede tam adı, unvanı ya da hitabı hiç geçmeyen ön ad ("Ayşe raporu hazırlayacak") maskelenmez;
her "Ayşe" kişi verisi sayılırsa özel ad olan her sözcük silinir. Program böyle kaç ad gördüğünü belgeyi durdurmayan
notla bildirir; adı elle silmek kullanıcıya kalır.

**Dayanaklı döküm:** her belgeden sonra neyin kaç yerde, hangi maddeye göre maskelendiği yazılır ("kişi adı: 3 yerde
(KVKK m.3/1-d)"). **Dikkat notu** belgeyi durdurmaz, başka bir gizlilik rejimine girebilecek içeriği haber verir:
ihale yaklaşık maliyeti ve teklif içeriği (4734 m.9, m.61), ticari sır (TCK m.239), hukuki süreç ve finansal bilgi
(Kurum rehberi s.58). Pencereye klasör bırakılırsa içindeki desteklenen dosyalar sırayla taranır.

**Pencere (0.15.0):** belge, üstteki bırakma alanına sürüklenir ya da alana tıklanıp seçilir. Her belge sonuç
tablosunda bir satırdır (belge, sonuç, maskelenen türler), satır rengi sınıfı gösterir (yeşil, sarı, kırmızı). Satıra
tıklanınca alttaki bölmede dayanaklı döküm, çift tıklanınca temiz kopya açılır. Tarama ayrı iş parçacığında yürür;
uzun OCR sırasında pencere donmaz, ilerleme çubuğu kaçıncı belgede olunduğunu gösterir.

## Dayanaklar

Her atıf maddenin kendi metninden okunarak yazılmıştır; `kurallar.py` içinde kuralın yanında durur.

| Konu | Dayanak |
|---|---|
| Genel kişisel veri (ad, numara, adres, cihaz ve abone kimliği) | 6698 m.3/1-d (kimliği belirli veya belirlenebilir kişiye ilişkin her türlü bilgi), m.4/2-ç (ölçülülük) |
| Özel nitelikli veri | 6698 m.6/1: ırk, etnik köken, siyasi düşünce, felsefi inanç, din, mezhep veya diğer inançlar, kılık ve kıyafet, dernek, vakıf ya da sendika üyeliği, sağlık, cinsel hayat, ceza mahkûmiyeti ve güvenlik tedbirleri, biyometrik ve genetik veri; m.6/3: işlenmesi kural olarak yasaktır, istisnalar aynı fıkrada sayılmıştır |
| Yurt dışına aktarım | 6698 m.9/1 (yeterlilik kararı), m.9/4 (uygun güvence), m.9/6-7 (arızi aktarımın a, b, c bentleri kamu kurumlarının kamu hukukuna tabi faaliyetine uygulanmaz) |
| Maskeli çıktının niteliği | 6698 m.3/1-b: anonim hâle getirme, verinin "başka verilerle eşleştirilerek dahi hiçbir surette" kişiyle ilişkilendirilemeyecek hâle getirilmesidir; maskeli çıktı bu ölçüyü karşılamayabilir, kişisel veri olarak kalabilir (m.3/1-d) |
| Hukuka aykırı verme | 5237 sayılı Türk Ceza Kanunu m.136/1; suç kamu görevlisi tarafından ve görevinin verdiği yetki kötüye kullanılarak işlenirse m.137/1-a (ceza yarı oranında artar); 6698 m.18/4: veri güvenliği yükümlülüğüne aykırılık gibi m.18/1'deki eylemler kamu kurumunda işlenirse, Kurulun bildirimi üzerine görevli hakkında disiplin hükümlerine göre işlem yapılır |
| Gizlilik dereceli evrak | Gizlilik Dereceli Belgelerde Uygulanacak Usul ve Esaslar Hakkında Yönetmelik (RG 26/4/2022-31821) m.4/1, m.8/1; 657 m.31; TCK m.258; 2019/12 sayılı Cumhurbaşkanlığı Genelgesi (RG 6/7/2019-30823) bent 3 ve 9 |
| Disiplin ve soruşturma evrakı | Aynı Yönetmelik m.5/3-ç, m.5/3-d (Hizmete Özel derecesinin kullanıldığı belge türleri; program damga beklemeden ihtiyaten durdurur); 657 m.31; TCK m.258; Devlet Memurları Disiplin Yönetmeliği m.29/3 |
| Mal bildirimi | 3628 m.9 |
| Nüfus, sağlık, iletişim kayıt bilgisi, genetik ve biyometrik veri | 2019/12 sayılı Cumhurbaşkanlığı Genelgesi bent 1 ("kritik bilgi ve veriler yurtiçinde güvenli bir şekilde depolanacaktır") |
| İhale yaklaşık maliyeti ve teklif içeriği (dikkat notu) | 4734 m.9, m.61 |
| Ticari sır (dikkat notu) | TCK m.239/1, m.239/3 |

## Kaynaktan çalıştırma

Bu bölüm kaynak kodla çalışacaklar içindir. Hazır Windows paketi Python ve OCR dâhil her şeyi içerir, kurulum istemez.

Gerekenler: Python 3.11 veya üstü, Tesseract OCR 5 ve Türkçe dil dosyası.

```bash
pip install -r requirements.txt
```

Tesseract'ı programın yanına koyun (önerilen) ya da sistemde `PATH` üzerinden erişilebilir olsun:

```
araclar/
  kvkk-tarama/        bu klasör
  tesseract/          tesseract.exe ve DLL dosyaları (Windows), yoksa PATH'teki tesseract
  tessdata/           tur.traineddata (zorunlu), eng.traineddata (isteğe bağlı), configs/ (Tesseract kurulumundan)
```

Windows için Tesseract: Mannheim Üniversitesi Kütüphanesi'nin resmî derlemesi (github.com/UB-Mannheim/tesseract).
Dil dosyaları: github.com/tesseract-ocr/tessdata_best (4.1.0). İndirdiğiniz dosyanın SHA256 değerini yayın sayfasıyla
karşılaştırın.

`python tarama.py --surum` kurulumu denetler; eksik parça varsa adını yazar.

## Kullanım

```bash
pythonw tarama.py                     # pencere: dosya seçin ya da pencereye sürükleyin
python  tarama.py --konsol belge.pdf  # pencere olmadan
python  tarama.py --konsol --rapor klasor/   # klasördeki her dosya + dayanaklı döküm
python  tarama.py --konsol --hedef maskeli belge.pdf   # temiz kopyayı başka klasöre yazar
python  tarama.py --metin < metin.txt        # yapıştırılacak metni maskeler, hiçbir dosya yazmaz
python  tarama.py --surum
python  tarama.py --help
```

Temiz kopyalar `Masaüstü\KVKK Temiz Belgeler` klasörüne yazılır. Yapay zekâ aracına belgeyi **bu klasörden** ekleyin.
"Deneme" düğmesi dosya yazmadan yalnız sınıfı ve silinecek bilgi sayısını gösterir.

**Dosya yok, metin var:** sohbet kutusuna yazı yapıştıracaksanız "Metin yapıştır…" düğmesini kullanın. Metni üst kutuya
yapıştırıp "Maskele"ye basın, alt kutudaki maskeli metni "panoya kopyala" ile alın. Hiçbir şey diske yazılmaz. KIRMIZI
metin için maskeli metin üretilmez. Konsolda aynı iş `--metin` ile yapılır: metin standart girişten okunur, maskeli hâli
standart çıkışa, dayanaklı döküm hata çıkışına verilir; KIRMIZI metinde çıkış boş kalır ve dönüş kodu 1 olur.

Programı denemek için uydurma örnek belgeler:

```bash
python ornek_uret.py      # Masaüstü\Kişisel Veri Maskeleme Örnekleri
```

## Kuruma özel ayarlar

Kurumunuza özel bilgi programın içine yazılmaz. Penceredeki **Ayarlar…** düğmesi yeterlidir; elle düzenlemek isterseniz `%APPDATA%\KVKK-Tarama\ayarlar.json` dosyasını oluşturun
(Linux ve macOS'ta ev klasöründe `KVKK-Tarama`; başka klasör için `KVKK_TARAMA_AYAR` ortam değişkeni):

```json
{
  "personel_listesi": "personel.xlsx",
  "kurum_eposta_alanlari": ["ornek.gov.tr"],
  "temiz_klasor": "D:/Temiz Belgeler"
}
```

| Alan | Etkisi |
|---|---|
| `personel_listesi` | `.xlsx` ("Adı Soyadı" ve isteğe bağlı "Unvan" sütunu) ya da `.txt` (her satırda `Ad SOYAD;Unvan`). Bu kişilerin adı YEŞİL belgede kalır; SARI belgede yine silinir. SARI belgede listede tek kişinin taşıdığı unvan da silinir. Liste yoksa her ad silinir. |
| `kurum_eposta_alanlari` | Bu alanlardaki adresler silinmez. Yoksa kamu alan adlarındaki (gov.tr, bel.tr, edu.tr gibi) birim adresleri (bilgi@, evrak@) dışındaki her adres silinir; şirket ya da kişi alan adındaki birim adresi de silinir. |
| `temiz_klasor` | Temiz kopyaların yazılacağı klasör. |
| `gunluk` | `false` yazılırsa yerel tarama günlüğü tutulmaz. |
| `gunluk_gun` | Günlük satırının kaç gün duracağı (varsayılan 180, `0` süresiz). Ayarlar penceresindeki **Günlüğü sil** hepsini siler. |

**Yerel tarama günlüğü** (`tarama-gunlugu.jsonl`, ayar klasöründe): her taramanın zamanı, belgenin SHA-256 özeti, kararı
ve maske sayıları. Dosya adı, yol ve içerik yazılmaz. "Bu belge gönderilmeden önce tarandı mı" sorusunu yanıtlamak
içindir; bilgisayardan çıkmaz. 6698 m.12/1'deki tedbirlere yardımcı olabilir, Kanun böyle bir kaydı ayrıca istemez; silme, yok
etme ve anonim hâle getirme işlemlerinin kaydı yerine geçmez. Özetten içerik okunamaz, ama belgeyi elinde tutan kişi hangi
kayda ait olduğunu bulabilir.

Her belgede daima silinmesini istediğiniz terimler (proje kodu, iç ad) için Ayarlar ya da Önizle penceresindeki **Özel terimler** düğmesi
`ozel-terimler.txt` dosyasını açar.

Göreli yollar ayar klasörüne göre çözülür. Personel listesi yalnız bellekte okunur, hiçbir yere kopyalanmaz.

## Sınama

```bash
python -m pytest sinamalar -q   # uydurma verilerle uçtan uca sınama (sinamalar/ klasörü)
python olcum.py                 # örüntü ölçümü: kaçırılan ve gereksiz silinen ifade sayısı
python sinama_seti.py           # açık sınama seti: uydurma belgeler üretir, programı koşturur, sızıntıyı sayar
```

### Açık sınama seti

`sinama_seti.py` herkesin kendi bilgisayarında tekrarlayabileceği ölçümdür; kimsenin gerçek belgesine gerek yoktur.
Özel sektör ve kamuda sık görülen belge türlerini uydurma verilerle üretir (bordro, özlük kartı, özgeçmiş, iş
sözleşmesi, müşteri listesi, fatura, e-posta, izin dilekçesi, toplantı tutanağı, kira sözleşmesi, banka dekontu,
işe giriş muayene formu, adli sicil kaydı, satış sunumu, kargo etiketi fotoğrafı, kasko poliçesi, aydınlatma metni,
vatandaş dilekçesi) ve zor vakaları ekler: Excel'in gizli sayfası, hücre notu ve sayfa adı; Word yorumu ve üst
bilgisi; sunumun konuşmacı notu; taranmış PDF; WhatsApp sohbet dökümü; boşluklu kimlik numarası, bitişik ve küçük
harfli IBAN, "[at]" ile yazılmış e-posta, kart numarası; kelime anlamı taşıyan adlar ("Deniz Kaya", "Umut Güneş");
tırnaklı CSV. Ölçüm, çıktı dosyasının bütün yazı parçalarını (gövde, tablo, üst ve alt bilgi, yorum, not, belge
özellikleri, dosya adı) okur; görüntü çıktısını Tesseract ile okur.

| Ölçü (sürüm 0.16.0, 14.11.2026) | Sonuç |
|---|---|
| Belge | 26 (KIRMIZI beklenen 2 belge kopya vermedi) |
| Silinmesi gereken değer | 148; sızan 0 |
| Kalması gereken bilgi (tarih, tutar, firma, ürün, yer) | 87; gereksiz silinen 0 |
| Süre | yaklaşık 22 sn (OCR dâhil) |

Tablo 0.16.0 sürümünün ölçümüdür ve sonraki sürümler için yenilenmemiştir; o günkü set 26 belgeydi, set sonradan büyüdü.
Kullandığınız sürümün sonucunu `python sinama_seti.py` ile kendiniz alabilirsiniz; sızan ya da gereksiz silinen değer
varsa betik 1 koduyla çıkar.

### İnternetten toplanan kamuya açık belgeler

Uydurma setin göremediği fazladan silmeyi ölçmek için internette herkese açık 37 belge (aydınlatma metni, kişisel
verilerin korunması rehberi, sözleşme örneği, belediye meclis kararı, teknik şartname, faaliyet raporu, başvuru formu;
PDF ve Word) programdan geçirildi, özgün metinle çıktı sözcük sözcük karşılaştırıldı.

| Ölçü (sürüm 0.16.1, 14.11.2026) | Sonuç |
|---|---|
| Belge | 37: kopya veren 33, KIRMIZI 4 (dördü de adli sicil, mahkûmiyet ya da sağlık soran boş form) |
| Bağımsız denetimle çıktıda kalan kimlik numarası, IBAN, telefon, e-posta | 0 |
| Sözlük sözcüğü silinen (fazladan silme) | 0 (0.16.0'da 1: "Nominal") |
| KIRMIZI sayılan aydınlatma metni ve rehber | 0 (0.16.0'da 3) |
