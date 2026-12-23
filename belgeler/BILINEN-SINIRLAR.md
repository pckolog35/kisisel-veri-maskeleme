# Bilinen sınırlar

Bu sayfa programın neyi kaçırabileceğini açıkça yazar. Temiz kopyayı göndermeden önce **Önizle** ile okuyun.

## Açık sınama kümeleri (25.11.2026, 0.25.0)

Başkalarının hazırladığı, uydurma verili iki küme: hushmark (2.016 kısa cümle) ve bir avukatlık aracının iki kümesi
(140 belge). Yalnız maskeleme ölçüldü. Kaçan yazımlar görülüp kural eklendiği için ikinci sütun kör değildir.

| Tür | İlk ölçüm (kör) | Düzeltmeden sonra |
|---|---|---|
| T.C., IBAN, cep, kart (hane denetimi tutan), doğum tarihi | hushmark %100 | %100 |
| Kişi adı, belge kümeleri | %79 ve %76 | 0.27.0: %96 ve %98 |
| Kişi adı, hushmark (rastgele üretilmiş ad, bağlam az) | %48 | 0.27.0: %78 |
| Vergi numarası, hushmark | %50 | %100 |
| Telefon, belge kümeleri | %87 ve %82 | %98 ve %93 |
| Plaka | %95 | hushmark %95, belge kümeleri %100 |
| Oturum belirteci | %0 | %100 |

Az görülen ad ve soyad, tek başına ön ad en zayıf yandır. Yabancı biçimli uydurma adresler (%1) ve şirket adları (%10)
maskelenmez. Özel nitelikli bilgi cümle içinde silinmez; belge KIRMIZI sayılırsa durdurulur, her belgede yakalanmaz.

## Kişi adı kör ölçümü (27.11.2026, 0.27.0)

Kuralları görmeden yazılmış, uydurma verili üç küme (her biri 200 metin: resmî yazı, mahkeme, hastane, sohbet, e-posta,
tablo, form; 60'ı ad taşımayan tuzak). kor5 ve kor6 geliştirme sırasında kullanıldı, ikinci ölçümleri kör değildir;
kor7 bu sürümden sonra yazıldı ve kördür.

| Küme | 0.26.1 | 0.27.0 | Dokunulmayan tuzak | Fazla silinen öbek |
|---|---|---|---|---|
| kor5 (kör değil) | 153/182 | 162/182 | 58/60 | 5/258 |
| kor6 (kör değil) | 199/243 (%81,9) | 215/243 (%88,5) | 45 → 57 | 31 → 7 |
| kor7 (kör) | 219/250 (%87,6) | 230/250 (%92,0) | 45 → 47 | 14 → 14 |

kor7'de açık kalan 20 ad: baş harfle kısaltılmış ad ("E.T.", "M. Duran", "Seher B."), XML etiketi içindeki ad,
aynı satırda "Ad:" ve "Soyad:" etiketiyle yazılmış gündelik sözcük ad, komisyon ve haber cümlesinde bağlamsız ad,
metnin sonundaki imza ve yabancı dilde e-posta başlığı. Fazla silinenler çoğunlukla kişi adı taşıyan sokak, mahalle,
kulüp ve firma adıdır.

## Kişi adı kör ölçümü, ikinci tur (30.11.2026)

Kuralları görmeden yazılmış yeni bir küme (kor8: 200 metin, 20 tür, 264 ad, 61 tuzak; çift ad, ters virgüllü yazım,
kısaltılmış soyad, Gürcü ve yabancı ad, akrabalık hitabı, OCR bozuk metin). İlk sütun kördür; ikinci sütunda kaçan
yazımlar görülüp kural eklendiği için kör değildir.

| Küme | 0.28.1 (kör) | 0.28.2, düzeltmeden önce (kör) | Düzeltmeden sonra | Dokunulmayan tuzak | Fazla silinen öbek |
|---|---|---|---|---|---|
| kor8 | 236/264 (%89,4) | 240/264 (%90,9) | 255/264 (%96,6) | 49/61 | 12/124 |
| kor7 (kör değil) | 230/250 | 234/250 | 238/250 | 47/60 | 14/119 |

Eklenenler: "Murat Ö." ve "M. Duran" gibi kısaltılmış ad, "ÇAKMAK, Ferdi" ters yazımı, Gürcü soyadı (-dze, -shvili),
"Emine Anne" gibi akrabalık hitabı, XML alanındaki ad ve aynı satırda ardışık etiketli ad ("Ad: … Soyad: … Sınıf: …").
Açık kalanlar: soyadı gündelik sözcük olan ve bağlamsız geçen ad ("Sevgi Ova", "Mirza Dağ", "Çetin Altun"), il adı olan
ön ad ("Vali Aydın …"), "-ia" ve "-eli" ile biten yabancı soyad. Fazla silinenlerin çoğu kişi adı taşıyan sokak ve
mahalledir; bunlar adres olarak silinir.

## Okunamayan ve eksik okunan taranmış sayfalar

Fotoğraf, çizim, el yazısı ve çok düşük çözünürlüklü (150 dpi ve altı) tarama okunamayabilir. Güvenilir okunamayan sayfa
temiz sayılmaz ve temiz kopyaya alınmaz. Bir bölümü okunan sayfada eksik satırlar ikinci okumayla tamamlanmaya çalışılır;
yine okunamayan yazı kalırsa program sayfa numarasıyla uyarır. Uyarı çıkmaması her satırın okunduğunu garanti etmez.
Metinli sayfadaki küçük görüntünün (kapak fotoğrafı, şekil, damga) yazısı okunamazsa belge durmaz, yalnız uyarı çıkar;
o görüntüde gizlilik damgası ya da kişisel bilgi bulunup bulunmadığına elle bakın.
Yazılı sayfayı 300 dpi ile yeniden taratmak denenebilir.

Üzerinde metin bulunan sayfadaki görüntü (e-imza notu eklenmiş tarama, logo, fotoğraf) da okunur. Metin katmanında zaten
bulunan satırlar yeniden yazılmaz; görüntüdeki yazı bozuk okunmuşsa aynı satır iki kez görülebilir. Sayfanın küçük bir
bölümünü kaplayan görsel (kaşe, logo) okunmaz.

## Ad ve adres kör ölçümü (24.11.2026)

Kuralları görmeden yazılmış, bilerek zorlaştırılmış 200 uydurma metin (140 kişisel veri içeren, 60 tuzak; 322 ad ve adres). Her
iki sürüm de bu kümeyi ilk kez gördü.

| Tür | 0.22.0 | 0.23.0 (ilk ölçüm) | Düzeltmeden sonra (kör değil) |
|---|---|---|---|
| Kişi adı | 164/241 (%68,0) | 221/241 (%91,7) | 223/241 |
| Adres | 63/81 (%77,8) | 69/81 (%85,2) | 69/81 |
| **Toplam** | **227/322 (%70,5)** | **290/322 (%90,1)** | **292/322** |
| Hiç kaçağı olmayan metin | 85/140 | 115/140 | 116/140 |
| Hiç değişmeyen tuzak | 58/60 | 57/60 | 57/60 |
| Bozulan, açık kalması beklenen ifade | 25/326 | 24/326 | 15/326 |

Açık kalanların ortak yanı: gündelik sözcük olan ad ("Barış almıştı", "Sevda'ya randevu"), kapı numarasız ya da ada ve parselle
yazılmış yer, organize sanayi bölgesi adresi (bilerek), tümü büyük harfli bitişik form, İngilizce anahtarlı JSON.

## Genel kör ölçüm (24.11.2026, 0.22.0)

Program kurallarını görmeden yazılmış 240 uydurma metinle (170 kişisel veri içeren, 70 tuzak; toplam 576 değer) yapılan
ilk ölçüm. Metinler sohbet kutusuna yapıştırılan düz metin gibi işlendi; personel listesi ve özel terim yoktu.

| Tür | Maskelenen (ilk ölçüm, 0.21.1 kuralları) | Düzeltmeden sonra (0.22.0) |
|---|---|---|
| T.C. kimlik no, IBAN, kart, e-posta, IP, vergi no, abone no | 139/139 | 139/139 |
| Telefon | 77/85 | 83/85 |
| Plaka | 19/21 | 19/21 |
| Kişi adı | 192/226 | 192/226 |
| Adres | 45/53 | 45/53 |
| Doğum tarihi | 10/17 | 15/17 |
| Sosyal hesap | 9/10 | 9/10 |
| Şifre | 3/10 | 9/10 |
| Sicil no | 5/9 | 8/9 |
| Pasaport | 0/6 | 6/6 |
| **Toplam** | **499/576 (%86,6)** | **525/576 (%91,1)** |

Hiç kaçağı olmayan metin ilk ölçümde 115/170, düzeltmeden sonra 131/170. 70 tuzak metinden 65'i hiç değişmedi. Açık
kalması beklenen 376 ifadenin 16'sı silindi; bunların çoğu "Adres:" etiketinden sonra aynı satırda kalan cümledir.

**Dürüst okuma:** sağdaki sütun kör değildir, kaçaklar görülerek düzeltilmiştir. Yeni bir metinde beklenmesi gereken
başarı soldaki sütuna yakındır. Bu yüzden program tek başına yeterli sayılmaz, temiz kopya gözle okunur.

Bu ölçümde açık kalan adlar (yalnız ön adla imza, yabancı ad, sözlükte anlamı olan soyad, yapıştırılmış virgüllü tablo)
0.23.0'da ele alındı. Yine de tabloyu metin olarak
yapıştırmak yerine Excel ya da CSV dosyası olarak tarayın; dosyada sütunlar tanınır.

## Ne yapmaz

- İnternete bağlanmaz. Program açılırken Python'un ağ işlevlerini (bağlantı, alan adı çözümleme, sunucu açma) kendi
  içinde kapatır; program dosyaları ağ kitaplığı içe aktarmaz ve sınama bunu denetler. Bu engel programın kendi
  sürecindedir, işletim sistemi düzeyinde güvenlik duvarı değildir.
- Yapay zekâ modeli kullanmaz; her karar `kurallar.py` dosyasındaki sabit listeler ve örüntülerle verilir. Hukukçu ve
  bilgi işlem birimi yalnız bu dosyayı okuyarak kuralı denetleyebilir.
- Gizlilik damgası olmayan gizli belgeyi tanıyamaz. Gizli olduğunu bildiğiniz belgeyi programa da koymayın.
- Özel nitelikli veriyi (6698 m.6/1) işaret sözcükleriyle tanır; alışılmadık anlatımı ("iğnesini her akşam oluyor") tanıyamaz.
- Olağan tarihleri, il ve ilçe adlarını maskelemez; bunlar birlikte kişiyi gösterebilir, gerekirse elle genelleştirin.
- Excel'de özel nitelikli sütun silinir, kalan tablo SARI olarak çıkar.
- Aynı kişiye aynı numara verilir ([KİŞİ#1]); numara kişiyi belge içinde izlenebilir kılar. Rol etiketi ([DAVACI#1]) adın
  yanındaki rol sözcüğünden gelir; kişi ilk öğrenilen rolüyle anılır. Aynı ad ve soyadı taşıyan iki kişi aynı numarayı
  alır ("Çağla"/"Cagla" yazımı aynı kişi sayılır). "DAVACILAR" başlığı altındaki alt alta
  listede rol yerine [KİŞİ#n] yazılabilir. Etiketler temiz kopyayı okutmak içindir, kimlik eşlemesi yerine geçmez.
- UDF: temiz kopya Word belgesidir; biçim, e-imza ve görselin kendisi alınmaz, görseldeki yazı maskelenip eklenir.
  Belgenin metin konumları tutmuyorsa metin düz sırayla yazılır ve bildirilir. Açık kaynak depolardaki 25 UDF ile
  denendi (biri e-imzalı gerçek mahkeme kararı); kurum içi UYAP çıktısının bütün çeşitleriyle sınanmadı. Ceza davası
  kararı ve iddianame özel nitelikli veri (6698 m.6) sayılır, KIRMIZI çıkar ve temiz kopyası üretilmez.
- Dosya numarası (esas, karar, soruşturma, icra) yalnız Ayarlar'da açılırsa maskelenir; açıkken emsal karar künyesi de gider,
  "2024-123 Esas" gibi tireli yazım kalır.
- Önizlemede maskesi kaldırılan değer açık kalır, sorumluluğu kullanıcınındır. Etiket ile değer eşlemesi yalnız pencere
  açıkken bellekte durur, diske yazılmaz. Önizlemede elle eklenen terim aynı pencereden geri alınır;
  "Özel terimler" dosyasındaki terim yalnız dosyadan silinerek kalkar.
- Maskeli belge **anonim sayılmaz**: birim, unvan ve tarih birleşimi kişiyi yine gösterebilir, çıktı kişisel veri
  olarak kalabilir.
- Dikkat notu verdiği belgeyi durdurmaz; ihale, ticari sır ve dava belgesinde kararı siz verirsiniz.
- Kurumunuzun bulut ve yapay zekâ kullanım kuralının yerini tutmaz (kamuda bulut depolama için 2019/12 sayılı Genelge bent 3).
- Binlik ayraçla yazılmış 11 haneli sayıyı ("12.345.678.901") çevresinde milyar basamaklı tutarlar ya da tutar etiketi
  varsa tutar sayar (bütçe cetveli). Sayı T.C. kimlik numarası hane denetimini de tutuyorsa dikkat notuyla haber
  verir. Yanında "T.C." ya da "Kimlik No" etiketi olan numara her hâlde silinir.
- El yazısını, çok silik taramayı ve ters çevrilmiş bazı fotoğrafları okuyamaz; bu durumda dosya yazmaz.
- Sözlükte ve ad listesinde bulunmayan bir adı, belgenin hiçbir yerinde rol, hitap, etiket ya da ad sütunuyla
  geçmiyorsa tanıyamaz ("Zerdeşt Ronahi toplantıya katıldı." cümlesinden başka bir şey taşımayan belge). Yaygın adlar
  ve soyadlar bağlam aranmadan tanınır. Ad belgede yalnız bağlamsız geçiyorsa ("Ahmet Berzani toplantıya katıldı") ad
  ve soyad birlikte maskelenir, ama soyad listesinde bulunmayan soyad sonraki cümlede tek başına ("Berzani söz aldı")
  açık kalır.
- Gündelik sözcük olan ad ya da soyad ("Kaya", "Demir", "Deniz") cümlenin ilk sözcüğü olarak, belgede kişinin tam adı
  geçmiyorsa ya da cümlede kişi yüklemi yoksa ("Kaya toplantıdaydı.") açık kalır; cümle içinde büyük harfle
  yazıldığında maskelenir.
  "ve" ile bağlanmış büyük harfli iki sözcük kurum ya da eser adı sayılır; bu düzende tek başına yazılmış iki soyad
  ("toplantıya Kaya ve Demir katıldı") açık kalır. Satırın son sözcüğü olan böyle bir ad, alt satır büyük harfle
  başlıyorsa açık kalır. İl adıyla aynı soyad ("Aydın", "Ordu", "Konya") ile ay, bayram, nehir ve ilçe adı olan adlar
  ("Ramazan", "Zafer", "Dicle", "Fatih") tek başına hiç maskelenmez. Ad ve soyad birlikte yazıldığında ikisi de
  maskelenir. Tersine, belgede adı ya da soyadı "Güneş" olan bir kişi varsa "Güneş'in batışı" ve cümle içinde büyük
  harfle yazılmış "Güneş" de maskelenir (fazladan silme).
- İmza, hitap, sohbet ya da görev etiketi dışında yalnız ön adıyla anılan ve belgenin hiçbir yerinde tam adı ya da hitabı geçmeyen kişiyi maskelemez; kaç ad gördüğünü
  dikkat notuyla bildirir.
- Kurum personeli listesindeki adı açık bırakacak biçimde ayarlandıysa, aynı adı taşıyan kurum dışı kişiyi bağlam dış
  kişiyi göstermedikçe ayırt edemez; ad açık kaldığında dikkat notu verir.
- PDF'teki kişi listesinde, iki sayfa arasına giren ve sayfa numarası ya da bilinen altlık ifadesi taşımayan çok
  parçalı sayfa altlığını listenin oturmayan satırından ayıramaz ve siler (fazladan silme; yerine not düşer). Başlığı kişisel
  veri göstermeyen ya da tek satırı bile sütun türüne uymayan listeyi tablo saymaz; böyle listede yalnız örüntüsü
  olan değerler (telefon, e-posta, kimlik numarası) ve tanınan adlar maskelenir.
- Küçük harfle yazılmış adı ("dün ayten bozkurtlu ile görüştüm") yalnız ardından "ile", "bey", "hanım", "abi",
  "abla", "hoca", "usta", kesme ya da ayrık hâl eki ("deniz'e", "nazli ya") veya görüştüm, aradı, geldi gibi kişi
  yüklemi geliyorsa tanır; bu bağlam yoksa küçük harfli ad açık kalır.
- Kesme işaretsiz ek almış adı ("Ahmetin dosyası", "Mehmete gönderildi") tanımaz; bu yazım sözlük sözcükleriyle
  karışır.
- Etiketsiz ve ayraçsız yazılmış 11 haneli sabit hat numarasını ("dekontu 02163752974 numarasına") tanımaz; bu biçim dosya,
  sicil ve hesap numaralarıyla karışır. "Tel:" gibi bir etiketle yazıldığında maskelenir.
- Organize sanayi bölgesi, sanayi sitesi, teknopark ve serbest bölge adresini işletme adresi sayar; etiketsiz
  yazıldığında silmez. "Adres:" etiketiyle yazılmışsa siler.
- Aydınlatma metni, kişisel verilerin korunması politikası ve rehberi "sağlık verisi", "ceza mahkûmiyeti" gibi
  kategorileri yalnız saydığı için, metinde ad, kimlik, telefon ya da sağlık bilgisi yoksa KIRMIZI sayılmaz. Adli
  sicil, mahkûmiyet, engellilik ya da sağlık durumu soran **boş başvuru formu** ise doldurulunca özel nitelikli veri
  taşıyacağı için KIRMIZI kalır ve kopya vermez.
- "Adı Soyadı" etiketinin altında tek başına yazılmış, sözlükte anlamı olan ve ad listesinde bulunmayan sözcüğü
  ("Nominal") tablo başlığı sayar, silmez. Bu yazımda adı yalnız böyle bir sözcük olan kişi açık kalır.
- Görselde yalnız yazıyı okur. Yüzü, imzayı, plakayı ve fotoğraftaki kişiyi tanımaz; bu yüzden görselin kendisini
  hiçbir zaman çıktıya almaz.
- Belgeye gömülü dosyayı (Word içindeki Excel tablosu, başka belge) açmaz; açmadığını bildirir ve belge "kısmi" çıkar.
  Gömülü dosyayı ayrıca tarayın.
- Sunumun ana slaydındaki (şablon) yazıyı okumaz ve temiz kopyaya almaz. Yazısı çizgiye çevrilmiş SVG çizimi okumaz,
  bildirir.
- Hesaplanmış değeri dosyada kayıtlı olmayan Excel formülünün sonucunu bilemez; bildirir ve belge "kısmi" çıkar. Kitabı
  Excel'de açıp kaydettikten sonra yeniden tarayın.
- Etiketsiz ve bitişik yazılmış yabancı telefonu ("+4915112345678") ve çevresinde araçla ilgili sözcük bulunmayan
  noktalı ya da tireli plakayı ("34.ABC.123") tanımaz; bu yazımlar tarih ve kodlarla karışır.

## El yazısı rakam ve tarih

- Yanlış ama düzgün okunan rakam ("20" yerine "30") yalnız satırda miktar, birim fiyat ve tutar birlikte okunmuşsa ve
  çarpım tutmuyorsa işaretlenir. Miktarı ya da birimi bozuk okunan satır, genel toplam ve tarih bu yolla denetlenmez;
  el yazısı tutar, miktar ve tarih her zaman asıl belgeden alınmalıdır.
- Fiyat yalnız fiyat başlığı okunan tabloda, sıra numarası ve miktarı okunan satırda denetlenir.
- Aynı sayfaya yan yana dizilmiş fişlerin satırları birbirine karışabilir; tutarın önündeki yıldız "1" okunabilir.
- Kaşenin altındaki ad, üstündeki başlık okunamamışsa ve ad da bozuk okunmuşsa açık kalabilir.

## Yapay zekâ aracı eklentisi

- Klasör araması durdurulmaz: Grep aracının klasör hedefi, `grep -r`, `rg` ve `findstr /s` CSV, e-posta, RTF gibi metin
  biçimli belgelerden satır getirebilir.
- Belge adını açıkça yazmayan komut çözümlenmez: `find … -exec cat`, `ls * | xargs cat`, `for f in *`, değişken ya da
  betik içindeki yol, tırnakla bölünmüş uzantı, klasörün tamamını kopyalama. Dosya adı verilmeyen `git diff` CSV
  içeriğini basabilir. Kesin ayrım için asıl belgeleri ayrı klasörde tutun ve o klasörü okumaya kapatın.
- Yalnız belge üreten komut (`python uret.py --cikti rapor.xlsx`) gereksiz yere durabilir.
- Kancanın süresi dolunca aracın durması Claude Code 2.1.295 ya da üstünü ister. Kanca bozulursa eklenti düzeltilene ya
  da kapatılana kadar Read, Grep ve kabuk çalışmaz.
- ODT, ODS, RTF, EML, MSG, DOC, XLS, PPT, DOCM, XLSB, BMP, WEBP, GIF ve HEIC durdurulur ama `maskeli_oku` ile de okunamaz.
- Python 3.11 ya da üstünü ister. Hazır paketi bulunmayan platformda ilk kurulum başarısız olur, belge yine açılmaz.
- Paketler kullanıcının kendi Python'unda zaten kuruluysa sürümleri denetlenmez.
