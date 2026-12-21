# Sürüm geçmişi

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
