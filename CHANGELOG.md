# Sürüm geçmişi

### Sürüm 0.30.2 (23.12.2026)

- **Ücret ve tazminat ödemesi listesi.** Tek satırlık ücret, maaş ya da tazminat ödeme listesi bordro sayılmıyor, kurum personelinin adı tutarın yanında açık kalabiliyordu. Böyle belgeler artık SARI sayılır ve personel adları da maskelenir.
- **Elle yazılmış fiyatlarda daha çok hata yakalanır.** "0.247,50" ya da "6.24 7,50" gibi bozuk toplamlar "[rakam okunaksız]" ile işaretlenir. Miktar ile birim fiyatın çarpımı satırdaki tutarı vermiyorsa satırın sonuna "[miktar x fiyat tutmuyor]" yazılır; okuma da belge de yanlış olabilir, değer asıl belgeden alınmalıdır.
- **Yapay zekâ aracı kancasında boşluklu ad.** İletiye `@` ile tırnaksız eklenen, adında boşluk bulunan belge ("@C:/Belgeler/Yıl Sonu Sunumu.pptx") tanınmıyor, ileti durmuyordu.
- **Kancada yeni uzantılar.** Makrolu ve gösteri biçimindeki sunumlar, Office şablonları, OpenDocument sunumu ile `.jfif`, `.heif`, `.avif` görsellerinin doğrudan okunması da durdurulur.
- **Soyadı sıradan bir sözcük olan personel.** Personel listesindeki tam ad, soyadı ya da adı sözlükte geçen bir sözcük olduğunda kişi sayılmıyor, açık kalabiliyordu. Listedeki tam ad artık her durumda tanınır.

### Sürüm 0.30.1 (23.12.2026)

- **Okunaksız fiyat ve tarih işaretlenir.** Elle doldurulmuş formda matbu yazı düzgün, el yazısı fiyat bozuk okunuyor, sayfa yine de sorunsuz görünüyordu. Fiyat tablosunda okunamayan satırın sonuna "[rakam okunaksız]", günü ve ayı bitişik ya da yılı bozuk okunmuş tarihin yanına "[tarih okunaksız]" yazılır; program ayrıca sayfa numarasıyla uyarır. Değer tahmin edilmez ve silinmez.
- **Kaşe bölümündeki bozuk ad ve adres.** Taranmış belgede "Ad – Soyad / Unvan (Kaşe)", "Kaşe ve İmza" gibi başlıkların altında yanlış okunmuş ad ve adres açık kalabiliyordu; artık maskelenir.
- **Malzeme adı kişi sayılmaz.** "100 Saf Bakır" gibi kalemlerde malzeme adı kişi adı sanılıp silinebiliyordu.

### Sürüm 0.30.0 (22.12.2026)

Deponun tamamı yeniden denetlendi; bulunan açıklar bu sürümde kapatıldı.

- **Üzerinde metin bulunan taranmış sayfa da okunur.** Taranmış sayfanın altına e-imza notu ya da sayfa numarası eklenmişse program sayfayı metinli sayıyor, taramadaki yazıyı okumadan "tamam" diyebiliyordu; gizlilik damgası da böyle gözden kaçabiliyordu. Artık metnin arkasındaki görüntü de okunur, yazısı maskelenip "[Sayfadaki görüntünün yazısı]" başlığıyla temiz kopyaya eklenir. Okunamayan görüntü sayfa numarasıyla bildirilir; görüntü sayfanın yarısını kaplıyorsa ya da sayfada başka yeterli metin yoksa o sayfa okunamamış sayılır. Kapak fotoğrafı ve metinli sayfadaki küçük şekil belgeyi durdurmaz, yalnız uyarı verir. Çok sayıda ince şeride bölünmüş taramalar ve yazısı çizgiye çevrilmiş sayfalar da bu kapsamdadır.
- **Araya konan görünmez harf.** Bir numaranın haneleri arasına beyaz renkle yazılmış harf numarayı tanınmaz kılıyordu; böyle harfler artık metinden çıkarılır.
- **Word ve sunum.** İzlenen değişiklikte silinmiş paragraf işareti, paragrafı bölünmüş gösterip numaranın iki yarısını açık bırakabiliyordu. Sunumda etiketin altındaki satırda duran değer maskelenir. Paketin olağan dışı klasöründe duran görseller de okunur. "Strict Open XML" olarak kaydedilmiş Word belgesi okunur; içinde okunabilir yazı bulunmayan belge için boş kopya üretilmez.
- **Excel ve CSV.** Eşittir işaretiyle başlayan yazı temiz kopyada formüle dönüşmez. Hesaplanmış değeri dosyada bulunmayan formüller bildirilir. Tek sütunlu CSV listesi, başlığı kişisel veri gösteriyorsa sütun olarak maskelenir.
- **Bozuk kodlanmış Türkçe metin.** İki kez kodlanmış ("DoÄŸum Tarihi") ya da birkaç bozuk bayt taşıyan metin düzeltilerek okunur; önce bu metindeki ad ve etiketler tanınmıyordu.
- **İşlenmeyen dosya sessiz kalmaz.** Klasör, zip ya da e-Yazışma paketinde sınırı aşan veya desteklenmeyen dosyalar pencerede ve komut satırında sayısı ve türüyle bildirilir. Bozuk paket ya da geçersiz dosya adı programı durdurmaz.
- **Geçici dosyalar.** Paketlerden çıkarılan belgeler program beklenmedik biçimde kapansa da sonraki açılışta silinir.
- **Görsel biçimi denetlenir.** Uzantısı görsel olan dosya yalnız içeriği gerçekten desteklenen bir görsel biçimiyse açılır.
- **Mevzuat ve ihale metninde adı geçen kişi.** Bu tür metinlerde sağlık ya da ceza sözcükleri genel hüküm sayılıyor, metnin içine yazılmış kişisel sağlık bilgisi belgeyi durdurmuyordu. Aynı cümlede bir kişinin adı geçiyorsa belge artık KIRMIZI sayılır.
- **Daha çok yazım tanınır.** Bitişik ya da yıldız, nokta, alt çizgi ile ayrılmış telefon ve kart numarası, "Tel.0532…", boşluklu ve bitişik doğum tarihi, alt satıra taşan IBAN, etiketli yabancı telefon, "[@]" ile gizlenmiş e-posta, kutulara tek tek yazılmış numara, "Ad-Soyad" ve "Kişi" gibi sütun başlıkları.
- **Gizlilik damgası.** Harfleri aralıklı ("G İ Z L İ"), "T.C." ile başlayan ya da sayfa numarasıyla biten damga da belgeyi durdurur.
- **Daha az gereksiz silme.** "Tel örgü", "çocuk parkı", "engelli rampası" gibi sütunlar silinmez; yazılım metnindeki "@Override" hesap adı sayılmaz.
- **Eksik ad listesi bildirilir.** Program dosyalarından biri eksik ya da bozuksa belge işlenmez; önce adlar tanınmadan kopya üretiliyordu. Bazı uzun boşluklu metinlerde görülen yavaşlık giderildi.
- **Yapay zekâ aracı kancası.** Kanca Grep aracını, komut ikamesini, joker karakterleri, uzantı değiştiren kopyalamayı, `a.csv.` ve `a.csv::$DATA` yazımlarını ve tırnaklı `@` anmalarını da durdurur. `git add`, `git status` ve `rm` artık gereksiz yere durmaz. Kanca çöker ya da süresi dolarsa araç çağrısı durur (süre aşımı için Claude Code 2.1.295 ya da üstü gerekir).
- **Sabit sürümlü kurulum.** Eklentinin ilk kurulumu sürümü ve SHA-256 özeti sabit paketleri kurar; var olan eklenti ortamı ilk açılışta yenilenir. Bilinen güvenlik açıkları için Pillow 13.0.0'a geçildi. **En az Python 3.11 gerekir.**
- **`maskeli_oku` sunucusu** bozuk istekte kapanmaz; araç tanımı yalnız okuyabildiği türleri sayar ve paketteki açılmayan ekleri bildirir.

### Sürüm 0.29.6 (21.12.2026)

- **Taranmış sayfada atlanan satır tamamlanır.** Çizgili form ve sık yazılı sayfada yazı tanıma bazı satırları hiç okumayabiliyordu; okunan satırlar düzgün olduğu için sayfa tam sayılıyordu. Artık sayfadaki yazı bölgesinin ne kadarının okunduğu ölçülür; pay düşükse sayfa iki ayrı kipte yeniden okunur ve eksik satırlar yerine konur. Tam okunan sayfada ek okuma yapılmaz.
- **Eksik kalan sayfa bildirilir.** Yeniden okumadan sonra da okunamayan yazı kalırsa program sayfa numarasıyla uyarır. El yazısı, imza ve kaşe de bu uyarıya yol açabilir.
- **Yan yana imza alanlarındaki adlar.** Taranmış belgede "Adı Soyadı" etiketi aynı satırda yinelendiğinde, iki nokta okunmadığında ya da ad bozuk okunduğunda ad açık kalabiliyordu. Artık etiketin ardındaki ad, ad listesinde olmasa da maskelenir.

### Sürüm 0.29.5 (14.12.2026)

- **Base64 ile taşınan belge de korunur.** Belgenin base64 kodu bir `.json` ya da `.txt` dosyasında taşınınca kanca dosyayı tanımıyordu; kod çözülüp belge maskelenmeden okunabiliyordu. Artık kanca içinde base64 ile taşınan PDF, Word, Excel, sunum, zip ya da resim bulunan dosyanın doğrudan okunmasını durdurur ve `maskeli_oku` aracına yönlendirir. Satır kırılmalı ve JSON kaçışlı kodlar da tanınır; web sayfasındaki veri adresli resimler sayılmaz.
- **Base64 çözen komut sorulur.** `base64 -d`, `certutil -decode`, `FromBase64String`, `b64decode` gibi çözme komutları çalışmadan önce kullanıcıya sorulur. Antigravity soru soramadığı için bu komutları durdurur; Gemini CLI ilkesi aynı komutları sorar.
- **`maskeli_oku` base64 paketlerini açar.** Araç dosyadaki base64 belgeleri çözüp her birini sıra numarasıyla maskeler; base64 içindeki zip de açılır. Base64 bulunmayan metin dosyası önceki gibi maskelenir.
- **Sınama günlüğü depoya girmez.** Sınamaların her çalışmada büyüttüğü `tarama-gunlugu.jsonl` dosyası `.gitignore` listesine eklendi.

### Sürüm 0.29.4 (13.12.2026)

- **Zip açılır.** Masaüstü programına ya da klasörle birlikte bırakılan `.zip` dosyasındaki her belge ayrı ayrı maskelenir. Zip içindeki zip bir kat daha açılır; daha derini, parolalı, bozuk ya da boyut sınırını aşan zip açılmaz ve sebebi bildirilir. Desteklenmeyen iç dosyalar da listede görünür. Windows'un eski kodlamayla sıkıştırdığı Türkçe dosya adları doğru okunur. Temiz kopya adları önceki gibi tarih ve sıra numarasıdır; iç dosya adı çıktı adına geçmez.
- **Yapay zekâ aracı kancaları zip ve e-Yazışma paketini de durdurur.** `.zip` ve `.eyp` dosyası doğrudan okunamaz, `unzip -p`, `tar -xO`, betik ya da `Expand-Archive` ile açılamaz, `@` ile eklenemez. Önce paketin içindeki belge ekrana basılabiliyordu. Gemini CLI ilkesi ve Antigravity kancası aynı listeyi kullanır.
- **`maskeli_oku` paketleri açar.** Araç zip ve e-Yazışma paketini belge belge maskeleyip her bölümü sıra numarasıyla verir; iç dosya adları kişi adı taşıyabileceği için metne yazılmaz. Önce `.eyp` dosyası bu araçta her zaman "açılamadı" diye reddediliyordu.

### Sürüm 0.29.3 (11.12.2026)

- **Birim e-posta adresi yalnız kamu alan adında açık kalır.** `bilgi@`, `satinalma@`, `muhasebe@` gibi birim adresleri her alan adında maskelenmeden bırakılıyordu. Şahıs işletmesinin kendi alan adındaki ya da genel sağlayıcıdaki (`muhasebe@gmail.com`) birim adresi kişiyi gösterebilir; alan adından şirket ile şahıs ayırt edilemediği için bu adresler artık maskelenir. Kamu alan adlarındaki (`gov.tr`, `bel.tr`, `edu.tr`, `k12.tr`, `pol.tr`, `tsk.tr`) birim adresleri ve ayardaki kurum alanları eskisi gibi kalır.
- **Yan taranmış sayfa sınaması.** Düzgün sayfaların arasındaki yan ya da baş aşağı taranmış sayfanın ya doğru okunduğunu ya da okunamayan sayfa olarak bildirildiğini denetleyen kalıcı sınama eklendi. Program kodunda bu konuda değişiklik yoktur.

### Sürüm 0.29.2 (08.12.2026)

- **Uyarının ikinci yolu düzeltildi.** Yapay zekâ ajanında belge `@` ile eklenince çıkan uyarı "temiz kopyayı ekleyin" diyordu; ajan kancası temiz kopyayı asıl belgeden ayıramadığı için onu da `@` ile durduruyordu. Uyarı artık temiz kopyanın yolunu `@` koymadan yazmayı söyler. Maskeleme kuralları değişmedi.
- **Belgeler.** README ve "Yapay zekâ araçları" belgesi iletinin neden durduğunu, iki yolu ve sohbete sürüklenen belgenin neden kendiliğinden maskelenmediğini anlatır.

### Sürüm 0.29.1 (08.12.2026)

- **Excel şablonu açılır.** `.xltx` ve `.xltm` dosyaları sıradan Excel gibi maskelenir. Makrolu kitapta (`.xlsm`) olduğu gibi temiz kopya makrosuz `.xlsx` olarak çıkar, makro çıktıya geçmez.
- **e-Yazışma paketindeki Excel ekleri.** Paketin eki makrolu Excel, Excel şablonu ya da CSV ise artık paketten çıkarılıp maskelenir; önce bu ekler atlanıyordu.
- **İkili Excel (`.xlsb`).** Açılmaz; ret iletisi dosyanın Excel'de `.xlsx` olarak kaydedilmesini söyler. Yapay zekâ aracı kancaları `.xltx`, `.xltm` ve `.xlsb` dosyalarının doğrudan okunmasını da durdurur.
- **Durdurulan ileti ne yapılacağını söyler.** Belge `@` ile eklenince çıkan uyarı iki yolu gösterir: iletiyi düzenleyip belge adının başındaki `@` işaretini silmek ya da belgeyi masaüstü programına sürükleyip temiz kopyayı eklemek. Kısa iletide `@` işaretleri kaldırılmış, kopyalanıp gönderilmeye hazır ileti de yazılır.

### Sürüm 0.29.0 (08.12.2026)

- **Claude Code eklentisi kendi paketlerini kurar.** `pip install` adımı kalktı: ilk oturum açılışında maskeleme
  paketleri eklentinin veri klasöründeki ayrı bir Python ortamına kurulur. Bilgisayarda Python 3.10 ya da üstü
  bulunması yeter; Windows'taki Microsoft Store kısayolu Python sayılmaz.
- **Python yoksa belge açılmaz.** Eskiden Python bulunamayınca kanca hiç çalışmıyor, belge maskelenmeden
  okunabiliyordu. Kanca artık bash ile başlar; Python yoksa belge uzantılı okumayı ve `@` anmasını kendisi durdurur.
- **Gemini CLI uzantısı.** `gemini extensions install <depo adresi>` ile kurulur: `maskeli_oku` aracı, belge okumayı
  reddeden ilke kuralları ve bağlam dosyası birlikte gelir. Kurulum, sunucu bağlantısı ve araç çağrısı Gemini CLI 0.72.1 ile Windows'ta sınandı; Google 18.06.2026'dan beri bireysel hesaplara (ücretsiz, AI Pro, AI Ultra) Gemini CLI'de hizmet vermiyor, uzantı API anahtarı ya da kurumsal Gemini Code Assist lisansıyla kullanılır; ilke kurallarının canlı oturumda belge okumayı reddettiği bu yüzden sınanamadı.
- **Antigravity eklentisi.** `agy plugin install <depo adresi>` ile kurulur: `maskeli_oku` aracı, belge okumayı durduran kanca ve kural birlikte gelir. Kanca bozuk girdide ve Python yokken ret kararı basar. Antigravity CLI 1.5.26 ile Windows'ta canlı oturumda sınandı: `agy plugin validate` geçti, eklenti kuruldu, kanca `read_file` ve `run_command` ile belge okumayı ve `@` ile anılan belgede iletiyi durdurdu, `maskeli_oku` maskeli metni verdi. macOS ve Linux'ta sınanmadı.
- **Codex eklentisi.** `codex plugin marketplace add` ve `codex plugin add` ile kurulur: belge okuyan kabuk komutunu
  durduran kanca ve `maskeli_oku` aracı birlikte gelir. Kanca çalışamazsa komut yine durur. Gerçek kurulumla
  sınanmamıştır.
- **Claude Desktop paketi (.mcpb, Windows).** Sürüm sayfasındaki dosya çift tıklanarak kurulur; Python, paket
  indirme ve ayar dosyası düzenlemesi gerekmez. Paket imzasızdır; resmî `mcpb` aracıyla doğrulanmış, Claude Desktop'ın kurulum penceresiyle sınanmamıştır.
- **Cursor eklenti bildirimi.** Kural ve `maskeli_oku` aracı tanımı eklendi; Cursor'da kanca yoktur, sınanmamıştır.
- **Araç kendi paketlerini kurar.** `maskeli_oku` sunucusu Claude Desktop, Cursor, Codex ve Gemini CLI'de de ilk
  açılışta paketleri kendisi kurar; kurulum bitince yeniden başlatma gerekmez.
- Kanca, okuyamadığı girdide de aracı durdurur (eskiden geçiş veriyordu).
- Komut satırı hata iletileri Windows'ta da UTF-8 basılır (Türkçe harfler bozulmaz).
- Masaüstü paketindeki Python `KISISEL_VERI_MASKELEME_PYTHON` ile gösterilirse hiçbir şey indirilmez ve paketin
  kendi motoru (yazı tanıma dâhil) kullanılır.

### Sürüm 0.28.3 (05.12.2026)

- **Ayarlar penceresi.** Uzun seçenek yazıları (Hukuk belgesi ayarı ve ötekiler) satıra sarılır; "Sağlık, sendika,
  din ve kişi hakkındaki mahkûmiyet yine durdurur" uyarısı artık sağdan kesilmez.
- Ekran görüntüleri güncel sürümle yenilendi.

### Sürüm 0.28.2 (04.12.2026)

- **e-Yazışma paketi (.eyp) açılır.** Üst yazı ve ekler ayrı ayrı temizlenir; imza ve üstveri dosyaları açılmaz.
- **Kişi adı.** Unvan, hitap ya da belgedeki tam adla birlikte geçen kısaltılmış ad ("Murat Ö.", "Sayın M. Duran"), ters yazım ("ÇAKMAK, Ferdi"), akrabalık hitabı, XML alanındaki
  ad, aynı satırda ardışık etiketli ad, soyadı kurum soneki olan kişi. Yeni kör kümede 236/264 yerine 255/264 ad
  (ikinci sayı kör değildir; ayrıntı [Bilinen sınırlar](belgeler/BILINEN-SINIRLAR.md)).
- **Daha az gereksiz durdurma.** Matbu sözleşme maddesi, iş sağlığı ve güvenliği görev tanımı ve yasaklılık sorgu
  çıktısı tek başına özel nitelikli veri sayılmaz; içindeki kimlik numarası maskelenir.
- **Taranmış belge.** Tabloda ikinci okuma geçişi, imza bloğunda bozuk okunan ad için hoşgörü; hiç maske çıkmayan
  taranmış belgede uyarı.
- **Komut satırı.** `--help` kullanımı yazar; bilinmeyen seçenek pencere açmaz, 2 koduyla döner; `--surum` yazı tanıma
  kurulumu eksikse 1 koduyla döner.

### Sürüm 0.28.1 (29.11.2026)

**Ne maskeler.** T.C. kimlik numarası, IBAN, kart, telefon, e-posta, ad-soyad, adres, doğum tarihi, plaka, pasaport,
vergi kimlik numarası (vergi dairesi yazımıyla da), abone numarası, şifre ve API anahtarı, IP adresi ve kullanıcının eklediği terimler. Her maske numaralıdır
([KİŞİ#1], [TC#1], [IBAN#1]); aynı değer belgenin her yerinde aynı numarayı alır. Adın yanında rol yazıyorsa etiket
rolü taşır ([DAVACI#1], [TANIK#2]).

**Ne okur.** Word, Excel, PowerPoint, PDF, metin dosyaları, fotoğraf ve taranmış belge, UYAP belgesi (.udf). Taranmış
sayfada yazı tanıma bilgisayarda yapılır (Tesseract; okuyamadığı sayfada yerel ikinci motor). Word'deki gizli yazı,
PDF'deki görünmeyen yazı ve gömülü ekler temiz kopyaya alınmaz.

**Ne zaman durdurur.** Sağlık, din, ırk, sendika üyeliği gibi özel nitelikli veri, gizlilik damgası, disiplin ve
soruşturma evrakı, adli sicil, mal bildirimi ve kimlik belgesi görülürse temiz kopya üretilmez. Dilekçe ve vekaletname
üzerinde çalışanlar için **Hukuk belgesi ayarı** usul sözcüklerinde belgeyi durdurmaz, dikkat notu verir; özel
nitelikli veri bu ayarda da durdurur.

**Nasıl çalışır.**
- Masaüstü programı: belge pencereye sürüklenir, temiz kopya `Masaüstü\KVKK Temiz Belgeler` klasörüne yazılır.
  **Önizle** penceresinde açık kalan yer elle maskelenir, yanlış maske kaldırılır.
- Komut satırı: `tarama.py --konsol`, `--metin`.
- Kod ajanları: Claude Code eklentisi (yerel `maskeli_oku` aracı, okuma kancası, beceri); Claude Desktop, Codex,
  Cursor, Gemini CLI ve GitHub Copilot için kurulum [YAPAY-ZEKA-ARACLARI.md](belgeler/YAPAY-ZEKA-ARACLARI.md)'de.
- Windows için kurulumsuz paket: Python ve kütüphaneler içindedir. Program ağ bağlantısı açmaz; ağ girişimleri
  içeriden engellenir.

**Sınırlar.** Her kişisel veriyi bulacağı garanti edilmez; temiz kopya paylaşılmadan önce gözle okunmalıdır.
Maskelenmiş belge anonim sayılmaz. Ayrıntı: [Bilinen sınırlar](belgeler/BILINEN-SINIRLAR.md).

Sınamalar gerçek kişi verisi içermez; T.C. kimlik numaraları doğrulama hanesi tutan uydurma değerlerdir.
