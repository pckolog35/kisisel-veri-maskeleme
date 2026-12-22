# Kişisel Veri Maskeleme

**Kişisel Verileri Koruma Kurumu ile ilgisi yoktur; tek başına KVKK uyumu sağlamaz.**

KVKK için veri maskeleme: belgeyi ChatGPT, Claude, Gemini, Copilot gibi bir yapay zekâ aracına vermeden önce TC kimlik
numarası, IBAN, telefon, ad ve adres gibi kişisel verileri **bilgisayarınızda** maskeleyen, **çevrimdışı (internetsiz)** ve
**yapay zekâsız** Windows programı. Ücretsizdir, kaynak kodu açıktır (MIT).

[![Son sürüm](https://img.shields.io/github/v/release/pckolog35/kisisel-veri-maskeleme?label=s%C3%BCr%C3%BCm)](https://github.com/pckolog35/kisisel-veri-maskeleme/releases/latest)
[![Sınama](https://github.com/pckolog35/kisisel-veri-maskeleme/actions/workflows/sinama.yml/badge.svg)](https://github.com/pckolog35/kisisel-veri-maskeleme/actions/workflows/sinama.yml)
[![Lisans: MIT](https://img.shields.io/github/license/pckolog35/kisisel-veri-maskeleme?label=lisans)](LICENSE)

[English summary](#english)

![Kişisel Veri Maskeleme penceresi](belgeler/pencere.png)

## İndir ve kullan

1. [Sürümler sayfasından](../../releases/latest) `Kisisel-Veri-Maskeleme-…-Tasinabilir.zip` dosyasını indirin, bir klasöre çıkarın.
2. **Kisisel Veri Maskeleme.bat** dosyasına çift tıklayın. Python, kurulum, yönetici yetkisi ve internet gerekmez.
3. Belgeyi pencereye sürükleyin: Word, Excel, PowerPoint, PDF, UYAP belgesi (UDF), e-Yazışma paketi (EYP), fotoğraf, metin, CSV.
4. **Önizle** ile temiz kopyayı okuyun; açık kalan yeri seçip maskeleyin, yanlış maskeyi kaldırın. Sonra `Masaüstü\KVKK Temiz Belgeler` klasöründen yapay zekâ aracına ekleyin.

Hangi yapay zekâ aracını kullandığınız fark etmez. Dosyayı doğrudan sohbete eklerseniz program araya giremez; önce maskeleyin.

Ekran görüntülü anlatım: [Hızlı başlangıç](belgeler/HIZLI-BASLANGIC.md). Paket dijital imzalı değildir, Windows
SmartScreen uyarabilir; zip dosyasının SHA-256 özetini sürüm sayfasındaki değerle karşılaştırın.

## Sohbet uygulamalarında kullanım: Gemini, ChatGPT, Claude (web, masaüstü sohbeti, telefon)

Sohbet uygulaması bilgisayarınızda program çalıştıramaz; eklediğiniz dosya olduğu gibi karşı tarafa gider. Bu yüzden
sıra şudur: belgeyi önce bu programda maskeleyin, temiz kopyayı gözle okuyun, sohbete temiz kopyayı ekleyin.

Gem (Gemini), özel GPT (ChatGPT) ya da proje talimatı maskeleme yapmaz: bunlar hizmetin sunucusunda çalışan talimat
metinleridir, belgeyi ancak yüklendikten sonra görürler. "Önce maskele" diyen bir Gem'e asıl belgeyi yüklemek, belgeyi
maskesiz göndermek demektir. Bu depo böyle bir Gem ya da özel GPT sunmaz.

## Yapay zekâ ajanıyla kullanım: Claude Code, Antigravity, Gemini CLI, Codex, Cursor, Copilot

Claude Code, Codex, Cursor gibi bilgisayarınızdaki dosyayı kendisi okuyan bir ajan kullanıyorsanız belgeyi elle
maskelemeniz gerekmez: ajana dosyanın **yolunu** yazarsınız, ajan belgeyi bu programla maskeletir ve yalnız maskeli metni okur.

| Ajan | Ne kurulur | Ne sağlar |
|---|---|---|
| **Claude Code** | Bu depo eklenti olarak | Kanca, asıl belgenin Read, tek dosya hedefli Grep ya da kabuk komutuyla okunmasını **durdurur** (klasörün tamamında yapılan arama geçer); `maskeli_oku` aracı yalnız maskeli metni verir; skill Claude'a önce maskelemesini söyler |
| **Claude Desktop** | `maskeli_oku` yerel MCP sunucusu | Belgeyi bu bilgisayarda maskeler, Claude'a yalnız maskeli metni verir. Claude Desktop'ın içinde sınanmadı |
| **Gemini CLI** | Bu depo uzantı olarak | İlke kuralları belge uzantılı dosyanın okunmasını **reddeder**, belge adı geçen kabuk komutunu size sorar; `maskeli_oku` aracı yalnız maskeli metni verir. Kurulum, sunucu bağlantısı ve araç çağrısı Gemini CLI 0.72.1 ile Windows'ta sınandı; Google 18.06.2026'dan beri bireysel hesaplara (ücretsiz, AI Pro, AI Ultra) Gemini CLI'de hizmet vermiyor, uzantı API anahtarı ya da kurumsal Gemini Code Assist lisansıyla kullanılır; ilke kurallarının canlı oturumda belge okumayı reddettiği bu yüzden sınanamadı |
| **Antigravity** (CLI, uygulama, IDE) | Bu depo eklenti olarak | Kanca, belge uzantılı dosyanın `read_file` ile ve belge okuyan komutun `run_command` ile çalışmasını **durdurur**, `@` ile anılan belgede iletiyi durdurur; `maskeli_oku` aracı yalnız maskeli metni verir. Antigravity hata veren kancayı yok sayar: Python yoksa kanca yine durdurur. Antigravity CLI 1.5.26 ile Windows'ta canlı oturumda sınandı: `agy plugin validate` geçti, eklenti kuruldu, kanca `read_file` ve `run_command` ile belge okumayı ve `@` ile anılan belgede iletiyi durdurdu, `maskeli_oku` maskeli metni verdi. macOS ve Linux'ta sınanmadı |
| **Codex** | Bu depo eklenti olarak | Kanca, belge okuyan kabuk komutunu **durdurur** (Python yoksa da durur); `maskeli_oku` aracı yalnız maskeli metni verir. Gerçek kurulumla sınanmadı |
| **Cursor** | Bu depo eklenti olarak ya da elle | Kural Cursor'a önce maskeletmesini söyler, `maskeli_oku` aracı maskeli metni verir. Kanca yoktur, asıl belgenin okunmasını durdurmaz; sınanmadı |
| **GitHub Copilot** | `ajan/AGENTS.md` kuralı ve `maskeli_oku` MCP sunucusu | Kural ajana önce maskeletmesini söyler, araç maskeli metni verir. Kanca yoktur, asıl belgenin okunmasını durdurmaz; sınanmadı |

Hangi yolu seçeceğinizi bilmiyorsanız: sohbet penceresine dosya ekliyorsanız yukarıdaki masaüstü programı yeter; aşağıdaki kurulumlar yalnız bilgisayarınızdaki dosyayı kendisi okuyan ajanlar içindir. Hepsinin ortak ön şartı bilgisayarda Python 3.11 ya da üstünün kurulu olmasıdır (Claude Code Windows'ta ayrıca Git for Windows ister); maskeleme paketlerini eklenti ilk açılışta kendisi kurar, `pip install` gerekmez.

Claude Code eklentisi:

```
/plugin marketplace add pckolog35/kisisel-veri-maskeleme
/plugin install kisisel-veri-maskeleme@kisisel-veri-maskeleme
```

İlk oturum açılışında eklenti maskeleme paketlerini PyPI'dan kendi klasörüne kurar (birkaç dakika); bu sürede belgeler
açılmaz. Python bulunamazsa da belge açılmaz, kurulum iletisi gösterilir. Kurulum
ayrıntısı ve sınırları: [Yapay zekâ araçları](belgeler/YAPAY-ZEKA-ARACLARI.md).

Gemini CLI uzantısı (bilgisayarda `git` de bulunmalıdır):

```
gemini extensions install https://github.com/pckolog35/kisisel-veri-maskeleme
```

Antigravity eklentisi (Gemini'yi bireysel hesapla kullananlar için; bilgisayarda `git` de bulunmalıdır):

```
agy plugin install https://github.com/pckolog35/kisisel-veri-maskeleme
```

Codex eklentisi:

```
codex plugin marketplace add pckolog35/kisisel-veri-maskeleme
codex plugin add kisisel-veri-maskeleme@kisisel-veri-maskeleme
```

Claude Desktop (Windows): [Sürümler sayfasından](../../releases/latest) `.mcpb` dosyasını indirip çift tıklayın; Python ve ayar dosyası gerekmez. Paket resmî `mcpb` aracıyla doğrulanmıştır; Claude Desktop'ın kurulum penceresiyle sınanmamıştır.

Claude Desktop'ta elle kurulum, Cursor ve GitHub Copilot için kurulum birkaç satırlık ayar dosyasıdır: [Claude Desktop](belgeler/YAPAY-ZEKA-ARACLARI.md#claude-desktop) · [Cursor](belgeler/YAPAY-ZEKA-ARACLARI.md#cursor-eklentisi) · [GitHub Copilot ve elle kurulum](belgeler/YAPAY-ZEKA-ARACLARI.md#öteki-kod-ajanları). Kurduktan sonra ajana belgenin yolunu yazmanız yeter: "`ham/dilekce.docx` dosyasını maskele ve özetle".

**Belgeyi `@` ile eklerseniz ileti durdurulur** (Claude Code, Antigravity, Codex); maskelenmeden gidecekti. İki yoldan biri yeter:

1. İletiyi düzenleyin ve belge adının başındaki `@` işaretini silin. Yalnız dosya yolu kalınca ajan belgeyi bu bilgisayarda maskeler ve maskeli metni okur.
2. Ya da belgeyi masaüstü programına sürükleyin, temiz kopyayı gözden geçirin ve iletiye onun yolunu yazın (yine `@` koymadan).

Belge sohbete sürüklenince kendiliğinden maskelenmez: eki aracın kendisi yükler, eklenti yalnız iletiyi durdurabilir.

## Örnek

Programın uydurma bir metindeki gerçek çıktısı:

| Önce | Sonra |
|---|---|
| Sayın Fatma Kaya, | Sayın [KİŞİ#1], |
| 14 Mart 1988 doğumlu Rojda Berzani, | [DOĞUM#1] doğumlu [KİŞİ#2], |
| Çınar Mah. Gül Sok. No: 7/3 adresinde oturmaktadır. | [ADRES#1] adresinde oturmaktadır. |
| Pasaport no: U12345678. | Pasaport no: [KİMLİK#1]. |
| Alacaklı Rojda Berzani, cep 0532 111 22 33 | Alacaklı [ALACAKLI#1], cep [CEP#1] |

Yeri boş kalmaz: aynı değer belge boyunca aynı numarayı taşır, adın yanında rol yazıyorsa etiket rolü gösterir
(`[DAVACI#1]`, `[TANIK#2]`, `[VEKİL#1]`). Sağlık verisi, şifre, erişim anahtarı ve kart güvenlik bilgisi numarasızdır
(`[SAĞLIK silindi]`).

## Kimler için

Avukat, insan kaynakları, mali müşavir, kamu personeli, araştırmacı ve belgesini yapay zekâya özetletmek, çevirtmek ya da
düzelttirmek isteyen herkes. Dilekçe, sözleşme, tutanak, müşteri listesi, yazışma ve taranmış belge (Türkçe OCR) ile çalışır.

## Ne yapar

| Belge | Sonuç |
|---|---|
| **KIRMIZI**: gizli, disiplin, adli sicil, mal bildirimi, kimlik, sağlık ve diğer özel nitelikli veri | Program işaretini tanırsa temiz kopya **çıkmaz**, sebebi yazılır; her özel nitelikli veriyi tanıyamaz |
| **SARI**: bordro, özlük, kişi listesi | Maskelenir, kişisel sütunlar silinir |
| **YEŞİL**: diğer belgeler | İçindeki kişisel veri yine maskelenir. YEŞİL, belgenin gönderilebileceği anlamına gelmez |

Maskelenenler: T.C. kimlik no, IBAN, kart, telefon, e-posta, ad-soyad, adres, doğum tarihi, plaka, pasaport, vergi ve
abone numarası, şifre, IP ve sizin eklediğiniz terimler. Temiz kopya yazılmadan yeniden taranır; iz kalırsa dosya
yazılmaz. Asıl belgeye dokunulmaz.

## Ne yapmaz

- Her kişisel veriyi bulacağını **garanti etmez**. Kurallarını görmeden yazılmış son zorlayıcı kümedeki 250 kişi adının
  %92'sini buldu. Başkalarının hazırladığı açık sınama
  kümelerinde kişi adını %78 ile %98 arasında buldu; az görülen ad en zayıf yanıdır. Temiz kopyayı her zaman gözle okuyun. Ayrıntı: [Bilinen sınırlar](belgeler/BILINEN-SINIRLAR.md)
- Gizlilik damgası olmayan gizli belgeyi tanıyamaz; gizli olduğunu bildiğiniz belgeyi programa koymayın.
- Maskeli kopya kişisel veri olarak kalabilir. Yurt dışındaki bir yapay zekâ aracına vermek 6698 sayılı Kanunun 9. maddesindeki
  aktarım şartlarına tabidir; program bu şartları sağlamaz. Kamu kurumunun kamu hukukuna tabi faaliyetinde açık rıza istisnası uygulanmaz
  (m.9/6-a, m.9/7). Önce kurumunuzun kuralına bakın.
- Maskeli belge anonim sayılmaz. Program hukuki görüş değildir.

Bu kişisel bir çalışmadır; Kişisel Verileri Koruma Kurumu ya da başka bir kamu kurumuyla bağlantısı yoktur, onlarca
onaylanmış değildir. "Olduğu gibi" verilir; sonuçtan belgeyi gönderen
sorumludur. Geliştirici belgelerinize erişmez; belge sizin bilgisayarınızda kalır. Belgenin hangi amaçla işleneceğine ve
hangi araca verileceğine karar veren siz ya da kurumunuzdur. Hata bildirimine gerçek kişisel veri koymayın.

## Sık sorulanlar

| Soru | Yanıt |
|---|---|
| Maskeleme, anonimleştirme midir? | **Hayır.** Maskeli belge kişisel veri olarak kalabilir |
| Belgem internete gider mi? | Program internete bağlanmaz. Maskeli kopyayı yapay zekâ aracına siz verirsiniz |
| PDF'i karartır mı? | PDF ve fotoğraftan karartılmış görüntü değil, maskeli **metin** verir; görüntü dışarı çıkmaz |
| Taranmış sayfayı okuyamazsa? | Önce Tesseract okur. Okuyamadığı sayfayı ikinci yerel motor (PP-OCRv6) dener; bu motorla okunan sayfa uyarıyla bildirilir, çünkü harfi daha sık karıştırır. Yine okunamayan sayfa varsa temiz kopya çıkmaz |
| Telefonla çekilmiş, eğik ya da gölgeli belge? | Yan ve ters sayfa döndürülür, eğiklik düzeltilir. Yazı tanımanın bozuk okuduğu değer de aranır: rakam yerine harf ya da işaret ("$", "%"), "@" yerine "©" okunmuş e-posta, tablo çizgisinin yapıştığı ad. Uydurma verili 100 zor belgede sızıntı kalmadı; yine de bozuk fotoğrafın temiz kopyası asıl belgeyle karşılaştırılmalıdır |
| Word ve Excel'in biçimi kalır mı? | Hayır. Temiz kopya yeni bir belgedir: metin ve tablolar kalır, sayfa tasarımı ve görseller kalmaz. Sunum, Word belgesi olarak çıkar |
| Silinen bilginin yerine ne yazılır? | Numaralı etiket: `[KİŞİ#1]`, `[CEP#1]`, `[IBAN#1]`, `[ADRES#1]`. SARI listede kişisel sütun tümüyle çıkarılır |
| UYAP belgesi (UDF) açılır mı? | Evet, temiz kopya Word belgesidir. Açık kaynaktaki 25 UDF ile denendi (biri e-imzalı mahkeme kararı); ceza kararı KIRMIZI çıkar |
| e-Yazışma paketi (EYP) açılır mı? | Evet. Üst yazı ve ekler ayrı ayrı temizlenir, her biri kendi temiz kopyasını alır. Paketteki imza ve üstveri dosyaları açılmaz: imzalayanın ve muhatabın kimlik bilgisini taşır |
| Yanlış ya da eksik maskeyi düzeltebilir miyim? | Evet, önizlemede. TC, IBAN, telefon, e-posta, kart, kimlik, şifre, özel terim ve sağlık maskesi ile bunlardan birini taşıyan değer açılamaz |
| Esas ve dosya numarası maskelenir mi? | Ayarlardan açarsanız |
| Avukatım; dilekçem neden KIRMIZI çıkıyor? | Olağan ayar kurum evrakı içindir ve "soruşturma", "disiplin kurulu", "iddianame" sözcüğünü görünce durur. Ayarlardan **Hukuk belgesi ayarı**nı açın: usul sözcükleri durdurmaz, dikkat notu olur. Sağlık, sendika, din, ırk, gizlilik damgası ve kişi hakkındaki mahkûmiyet ("mahkûm edilmiştir", "cezaevinde bulunmaktadır") yine durdurur |
| ChatGPT'nin yanıtına gerçek adları geri koyar mı? | Hayır; eşleme diske yazılmaz, yalnız pencere açıkken bellekte durur |
| Mac veya Linux'ta çalışır mı? | Hazır paket Windows içindir; [kaynaktan çalıştırma](belgeler/AYRINTI.md#kaynaktan-çalıştırma) |

## Katkı ve geri bildirim

Kod yazmadan da katkı verebilirsiniz. En çok işe yarayan üç şey:

- **Kendi belge türünüzde deneyin.** Maskelenmeyen ya da yanlış maskelenen bir yazım görürseniz, gerçek değeri değil aynı
  biçimde uydurma bir değeri yazarak
  [yanlış tespit formunu](https://github.com/pckolog35/kisisel-veri-maskeleme/issues/new?template=yanlis-tespit.yml) doldurun.
- **Sınanmamış bir araçta kurun.** Codex, Cursor, GitHub Copilot, macOS ve Linux kurulumları gerçek ortamda denenmedi;
  deneyip sonucu yazmanız yeter.
- **İlk katkı için ayrılmış işlere bakın:**
  [`good first issue`](https://github.com/pckolog35/kisisel-veri-maskeleme/issues?q=is%3Aissue+is%3Aopen+label%3A%22good+first+issue%22)
  ve [`help wanted`](https://github.com/pckolog35/kisisel-veri-maskeleme/issues?q=is%3Aissue+is%3Aopen+label%3A%22help+wanted%22).

Kurallar [Katkı](CONTRIBUTING.md) sayfasındadır. Hiçbir bildirime gerçek kişisel veri eklemeyin.

## English

Offline personal data (PII) masking for Turkish documents, on Windows. It masks Turkish ID numbers, IBANs, phone numbers,
names and addresses in Word, Excel, PowerPoint, PDF, UYAP (UDF), scanned images (OCR) and text **before** you share them with ChatGPT,
Claude, Gemini or any other LLM. Rule-based: no AI model, no network, no telemetry. PDF and image redaction output is masked
text with consistent numbered labels (`[KİŞİ#1]`, `[DAVACI#1]`). Masked output is not anonymous data, detection is not guaranteed, and the program alone does not provide compliance
with KVKK (Turkish data protection law) or the GDPR. Always review the result. Also ships as a **Claude Code plugin** (a hook that blocks reading the original file, plus a local `maskeli_oku` MCP tool that returns only masked text; dependencies install themselves), a **Gemini CLI extension**, a **Codex plugin**, a Cursor plugin manifest, an **Agent Skill**, and AGENTS.md rules for GitHub Copilot and other coding agents. A one-file **Claude Desktop bundle** (.mcpb, Windows) is on the releases page. The Gemini extension was installed and its tool called on a real Gemini CLI; its deny policy could not be tested in a live session because Google no longer serves individual accounts in Gemini CLI (API key or enterprise licence required). An **Antigravity plugin** (hook, MCP tool, rule) is included; its hook commands were run through cmd.exe as Antigravity does on Windows; the plugin passes `agy plugin validate` and installs on Antigravity CLI 1.5.26, and in a live session on Windows the hook blocked document reads and `@` mentions while `maskeli_oku` returned masked text. Not tested on macOS or Linux. The Codex and Cursor packages have not been tested on real installs. MIT licensed; interface in Turkish.

## Daha fazlası

[Ayrıntılı anlatım ve dayanaklar](belgeler/AYRINTI.md) · [Sürüm geçmişi](CHANGELOG.md) · [Katkı](CONTRIBUTING.md) ·
[Davranış kuralları](CODE_OF_CONDUCT.md) · [Güvenlik](SECURITY.md) · [Üçüncü taraf lisansları](UCUNCU-TARAF.md) · [Lisans](LICENSE)
