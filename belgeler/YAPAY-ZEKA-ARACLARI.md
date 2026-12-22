# Hangi yapay zekâ aracıyla nasıl kullanılır

Program hiçbir yapay zekâ aracına bağlı değildir. Çıktısı düz dosya ya da metindir; dosya ekleyebildiğiniz veya metin
yapıştırabildiğiniz her araçta kullanılır. İki kullanım yolu vardır, ikisi de aynı kurallarla çalışır.

| | 1. Masaüstü programı | 2. Yerel ajan bağlantısı |
|---|---|---|
| Kimin için | Herkes | Bilgisayarında dosya okuyup komut çalıştıran ajan kullananlar |
| Araç | Tarayıcıda ya da uygulamada çalışan her sohbet aracı | Komut satırı ve kod düzenleyici ajanları |
| Nasıl | Belgeyi pencereye sürükleyin, maskeli kopyayı sohbete ekleyin | Ajana dosya yolunu yazın; maskeleyip maskeli kopyayı okur |
| Asıl belgeyi kim açar | Yalnız program | Program. Ajanın açmaması kurala ve dosya iznine bağlıdır |

## Sohbete eklenen dosya korunamaz

Bir dosyayı sohbet penceresine eklediğiniz ya da sürüklediğiniz anda dosya aracın sunucusuna gitmiş olabilir. Bundan
sonra çalışan hiçbir eklenti, depo ya da komut bunu geri alamaz. Ajan kullanırken de dosyayı sohbete eklemeyin,
**yolunu yazın**:

> `ham/dilekce.docx` dosyasını maskele, maskeli kopyayı özetle.

Yapıştırılan metin için de böyledir: önce programdaki **Metin yapıştır…** ya da `--metin` kullanılır. Dosya adında kişi adı
varsa yolu yazarken bu ad da araca gider; önce dosyanın adını değiştirin.

## Ajan iletinizi durdurursa

Claude Code, Antigravity ve Codex eklentisinde belgeyi iletiye `@` ile eklerseniz kanca iletiyi göndermez; `@` ile
eklenen belge maskelenmeden modele giderdi. Uyarı iki yol gösterir, biri yeter:

1. **İletiyi düzenleyin, `@` işaretini silin.** Belge adının başındaki `@` silinince geriye yalnız dosya yolu kalır;
   ajan belgeyi `maskeli_oku` aracıyla bu bilgisayarda maskeler ve yalnız maskeli metni okur. Kısa iletide uyarı,
   `@` işaretleri kaldırılmış hazır iletiyi de yazar; kopyalayıp gönderebilirsiniz.
2. **Masaüstü programını kullanın.** Belgeyi programın penceresine sürükleyin, temiz kopyayı gözden geçirin. Sohbet
   uygulamasında temiz kopyayı ekleyin; ajanda temiz kopyanın yolunu yazın (yine `@` koymadan, çünkü kanca temiz
   kopyayı asıl belgeden ayıramaz ve onu da durdurur).

Belge sohbete sürüklenince kendiliğinden maskelenmez: eki aracın kendisi yükler; eklenti iletiyi durdurabilir, eki
değiştiremez.

## Yerel ajan bağlantısı

1. Programı indirin ([hızlı başlangıç](HIZLI-BASLANGIC.md)) ya da depoyu klonlayın. Claude Code, Antigravity, Gemini CLI ya da Codex kullanıyorsanız bu adımlar yerine aşağıdaki eklentiyi kurun.
2. Projenizde `ham` ve `maskeli` klasörlerini açın; asıl belgeleri `ham` klasörüne koyun.
3. Kuralı ajanınıza verin. İkisinden biri yeter:
   - `ajan/AGENTS.md` metnini projenizin kural dosyasına ekleyin.
   - Ajanınız beceri (skill) klasörü destekliyorsa `skills/kisisel-veri-maskeleme` klasörünü oraya kopyalayın. Claude Code kullanıyorsanız eklenti olarak kurun (aşağıda).

   Metindeki `KVKK` yerine programın klasör yolunu yazın.
4. **Dosya iznini kapatın.** Aracınızın izin ya da dışlama ayarından `ham` klasörünü okumaya kapatın. Kural metni yalnız
   talimattır, ajan uymayabilir; kabuk komutu çalıştırabilen ajanda dosya dışlama da tek başına yetmeyebilir. Kesin
   ayrım istiyorsanız masaüstü programını kullanın ve ajana yalnız `maskeli` klasörünü açın.

`ajan/` ve `skills/` klasörlerindeki kural dosyaları düz metindir; siz kopyalamadıkça devreye girmez. Eklenti ise
kurulduğunda kendi kancasını ve yerel aracını çalıştırır (aşağıda).

## Claude Code eklentisi

Depo aynı zamanda bir Claude Code eklentisidir. Kurulunca üç parça birlikte gelir:

| Parça | Ne yapar |
|---|---|
| `maskeli_oku` aracı (yerel MCP sunucusu, `eklenti/sunucu.py`) | Belgeyi bu bilgisayarda maskeler, Claude'a yalnız maskeli metni verir. KIRMIZI belgede metin vermez |
| Kanca (`eklenti/kanca.py`) | Belge uzantılı dosyanın Read ile, tek dosya hedefli Grep ile ya da kabuk komutuyla okunmasını durdurur, `maskeli_oku` aracına yönlendirir. İçinde base64 ile taşınan belge bulunan dosyayı da durdurur; base64 çözen komutu çalıştırmadan önce size sorar |
| Beceri (`skills/kisisel-veri-maskeleme`) | Claude'a belgeyi önce maskelemesini söyler |

Kurulum:

```
/plugin marketplace add pckolog35/kisisel-veri-maskeleme
/plugin install kisisel-veri-maskeleme@kisisel-veri-maskeleme
```

Bilgisayarda Python 3.11 ya da üstü bulunmalıdır (Windows'ta python.org sürümü; Microsoft Store kısayolu Python sayılmaz).
Gereken paketleri eklenti kendisi kurar:

| Durum | Ne olur |
|---|---|
| İlk oturum açılışı | Maskeleme paketleri (pypdfium2, Pillow, numpy, OpenCV, openpyxl, python-docx, lxml, onnxruntime) PyPI'dan indirilir, yalnız eklentinin veri klasöründeki ayrı bir Python ortamına kurulur. Sürümler ve SHA-256 özetleri `eklenti/paketler.txt` dosyasında sabittir; özeti tutmayan dosya kurulmaz. Arka planda birkaç dakika sürer, oturumu bekletmez |
| Kurulum sürerken | Kanca belgeyi yine durdurur; `maskeli_oku` "kurulum tamamlanmadı" der. Bitince araç yeniden çağrılır, yeniden başlatma gerekmez |
| Eklenti güncellenip paket listesi değişince | Eklentinin kendi ortamı yeni listeyle yeniden kurulur; bitene kadar yukarıdaki satır geçerlidir |
| Paketler sizin Python'unuzda zaten kuruluysa | Hiçbir şey indirilmez; sürümlerini güncel tutmak size kalır |
| Python bulunamazsa | Belge yine açılmaz; kanca ve oturum iletisi Python kurmayı söyler |
| Kanca çöker ya da süresi (30 saniye) dolarsa | Araç çağrısı durur. Süre aşımında durması için Claude Code 2.1.295 ya da üstü gerekir (`onFailure: block`); eski sürüm süresi dolan kancayı yok sayar |
| Kurulum başarısızsa | Sonraki oturumda yeniden denenir; ayrıntı veri klasöründeki `kurulum.log` dosyasındadır |

Otomatik kurulumu istemiyorsanız `KISISEL_VERI_MASKELEME_KURULUM=0` tanımlayıp eklenti klasöründe
`python -m pip install --require-hashes --only-binary=:all: -r eklenti/paketler.txt` komutunu kendiniz çalıştırın. Masaüstü paketini indirdiyseniz paketteki Python'u gösterebilirsiniz; o zaman hiçbir şey
indirilmez: `KISISEL_VERI_MASKELEME_PYTHON=C:\KVKK\program\python\python.exe`. Maskelemenin kendisi hiçbir aşamada ağ
bağlantısı açmaz; ağ yalnız ilk kurulumda paket indirmek için kullanılır.

Kanca Git Bash ile çalışır (Git for Windows; Claude Code da onu kullanır). Taranmış belge ve fotoğraf okumak için
Tesseract programı da gerekir; bilgisayarda yoksa bu belgeler "okunamadı" sayılır ve metin verilmez. Taranmış belgeyle
çalışacaksanız masaüstü paketini kullanın ya da `KISISEL_VERI_MASKELEME_PYTHON` ile paketteki Python'u gösterin.

Bilinen sınırlar:

- Kanca, `@belge.pdf` yazılı iletiyi durdurur ve ne yapılacağını söyler ([yukarıda](#ajan-iletinizi-durdurursa));
  sohbete sürüklenen dosyayı durduramaz. `@` anmasını tümden kapatmak için `CLAUDE_CODE_DISABLE_FILE_MENTIONS=1`
  ortam değişkenini tanımlayın.
- **Klasör araması durdurulmaz.** Grep aracı bir belge dosyasını, yalnız belge türlerini seçen bir süzgeci (`*.csv`)
  ya da belge türünü (`type: csv`) hedeflerse durur. Klasörün tamamında yapılan arama geçer ve CSV, e-posta, RTF gibi metin
  biçimli belgelerden satır getirebilir; `grep -r`, `rg` ve `findstr /s` için de böyledir. Asıl belgeleri proje klasörünün
  dışında tutun ya da klasörü izin ayarından kapatın.
- Belgeyi okumadan yöneten komutlar geçer: `git add`, `git status`, `rm`, uzantıyı değiştirmeyen `cp` ve `mv`. Aynı komutta
  komut ikamesi (`$(…)`, ters tırnak) ya da çıktı yönlendirmesi varsa bu istisna uygulanmaz ve komut durur. Yalnız belge
  üreten komut da (`python uret.py --cikti rapor.xlsx`) durabilir; kanca okumayı yazmadan ayıramaz.
- Bazı türler durdurulur ama `maskeli_oku` ile de okunamaz: ODT, ODS, RTF, e-posta (EML, MSG), eski Office dosyaları (DOC,
  XLS, PPT), DOCM, XLSB, BMP, WEBP, GIF, HEIC. Dosyayı PDF ya da DOCX olarak kaydedip onu maskeletin.
- Kanca bilinen okuma yollarını durdurur; her kabuk komutunu çözümleyemez. Kesin ayrım için asıl belgeler ayrı klasörde
  tutulur ve o klasör izin ayarından okumaya kapatılır.
- Ek uzantı korumak için `KISISEL_VERI_MASKELEME_UZANTI=".txt;.md"` tanımlanabilir.

## Antigravity eklentisi

Google, Gemini CLI'yi bireysel hesaplara kapattıktan sonra yerine Antigravity'yi (CLI, uygulama, IDE) koydu. Depo aynı zamanda bir Antigravity eklentisidir (bilgisayarda `git` ve Python 3.11 ya da üstü bulunmalıdır):

```
agy plugin install https://github.com/pckolog35/kisisel-veri-maskeleme
```

| Parça | Ne yapar |
|---|---|
| `maskeli_oku` aracı (`mcp_config.json`) | Belgeyi bu bilgisayarda maskeler, Antigravity'ye yalnız maskeli metni verir |
| Kanca (`hooks.json`) | Belge uzantılı dosyanın `read_file` ile okunmasını ve belge okuyan `run_command` komutunu durdurur; `@` ile anılan belgede iletiyi modele gitmeden durdurur |
| Kural (`rules/GEMINI.md`) | Ajana belgeyi önce maskelemesini söyler |

Sınırları:

- Antigravity, hata veren kancayı yok sayar ve aracı çalıştırır. Kanca bu yüzden bozuk girdide de ret kararı basar. Python bulunamazsa cmd ve sh kabuklarında sabit bir ret yanıtı basılır: dosya okuma, komut çalıştırma ve ileti durur, Python kurmanız ya da eklentiyi kapatmanız (`agy plugin disable kisisel-veri-maskeleme`) istenir. Antigravity Windows'ta kanca komutunu cmd.exe ile çalıştırır (kendi sürüm notları); zincir bu kabukta ve sh'de çalışır. Kanca 30 saniyelik süre sınırını aşarsa Antigravity onu da yok sayar.
- Kanca yalnız `read_file` ve `run_command` araçlarını görür. Tarayıcı, alt ajan ya da başka bir MCP sunucusu üzerinden okunan belgeyi durdurmaz.
- Antigravity CLI 1.5.26 ile Windows'ta canlı oturumda sınandı: `agy plugin validate` geçti, eklenti kuruldu, kanca `read_file` ve `run_command` ile belge okumayı ve `@` ile anılan belgede iletiyi durdurdu, `maskeli_oku` maskeli metni verdi. macOS ve Linux'ta sınanmadı.
- Gözetimsiz kipte (`agy -p`) Antigravity MCP aracı için izin soramaz ve `maskeli_oku` çağrısını reddeder; belge yine okunmaz. Bu kipte aracı kullanmak için ayarlarda MCP izni tanımlamanız gerekir. Etkileşimli oturumda izin ekranda sorulur.
- `agy plugin validate` üç uyarı verir, üçü de beklenen durumdur: kökteki `.mcp.json` ve `GEMINI.md` öteki araçların dosyalarıdır, Antigravity'de yüklenmez; araç adı ön eki uzundur (`mcp_kisisel-veri-maskeleme_maskeleme_`), `maskeli_oku` adı sınıra sığar. `--strict` ile doğrulama bu uyarılar yüzünden başarısız görünür.
- `rules/` klasöründeki Cursor kural dosyası Antigravity'de de kural olarak yüklenir; içeriği aynı kuraldır.

## Gemini CLI uzantısı

Depo aynı zamanda bir Gemini CLI uzantısıdır. Tek komutla kurulur (bilgisayarda `git` bulunmalıdır):

```
gemini extensions install https://github.com/pckolog35/kisisel-veri-maskeleme
```

| Parça | Ne yapar |
|---|---|
| `maskeli_oku` aracı (`gemini-extension.json`) | Belgeyi bu bilgisayarda maskeler, Gemini'ye yalnız maskeli metni verir |
| İlke kuralları (`policies/`) | Belge uzantılı dosyanın `read_file` ve `read_many_files` ile okunmasını reddeder; belge adı geçen kabuk komutunu size sorar |
| Bağlam dosyası (`GEMINI.md`) | Gemini'ye belgeyi önce maskelemesini söyler |

İlke kuralları Gemini CLI'nin kendi ilke motorunda çalışır; Python kurulu olmasa da belge açılmaz. `maskeli_oku` aracı
için Python 3.11 ya da üstü gerekir ve `python` komutuyla çalışmalıdır. Paketler aracın ilk açılışında kendiliğinden
kurulur (Claude Code eklentisindeki tabloyla aynı); kurulum bitene kadar araç "kurulum tamamlanmadı" der.

Bilinen sınırlar:

- Kurulum, sunucu bağlantısı ve araç çağrısı Gemini CLI 0.72.1 ile Windows'ta sınandı; Google 18.06.2026'dan beri bireysel hesaplara (ücretsiz, AI Pro, AI Ultra) Gemini CLI'de hizmet vermiyor, uzantı API anahtarı ya da kurumsal Gemini Code Assist lisansıyla kullanılır; ilke kurallarının canlı oturumda belge okumayı reddettiği bu yüzden sınanamadı. Bireysel hesapla Gemini kullananlar için yukarıdaki Antigravity eklentisi vardır.
- Kabuk komutu reddedilmez, size sorulur: onaylarsanız komut belgeyi okuyabilir. Kendi ayarınızdaki bir izin kuralı
  uzantının kuralından önce gelir.
- Arama araçları (`grep_search`) metin biçimli belgelerin (CSV, e-posta) içinden satır getirebilir. Kesin ayrım için
  asıl belgeleri ayrı klasörde tutun ve `.geminiignore` dosyasına yazın.
- `@belge.pdf` anmasının ilke kuralından geçip geçmediği sınanmamıştır; belgeyi `@` ile anmayın, yolunu yazın.

## Codex eklentisi

Depo aynı zamanda bir Codex (OpenAI) eklentisidir. İki komutla kurulur:

```
codex plugin marketplace add pckolog35/kisisel-veri-maskeleme
codex plugin add kisisel-veri-maskeleme@kisisel-veri-maskeleme
```

| Parça | Ne yapar |
|---|---|
| Kanca (`.codex-plugin/hooks.json`) | Belge uzantılı dosyanın içeriğini okuyan kabuk komutunu ve `@` ile anılan belgeyi durdurur |
| `maskeli_oku` aracı (`.codex-plugin/mcp.json`) | Belgeyi bu bilgisayarda maskeler, Codex'e yalnız maskeli metni verir |

Kanca "çalışamazsa durdur" ayarıyla yazılmıştır (`onFailure: block`): Python bulunamazsa ya da kanca bozulursa kabuk
komutu çalışmaz, kapı açık kalmaz. Bunun bedeli, Python kurulana kadar Codex'in hiçbir kabuk komutu çalıştıramamasıdır.
Windows'ta kanca `python` komutuyla, macOS ve Linux'ta `bash` ile başlar. Codex eklenti kancalarını ilk kullanımda
size onaylatır; onaylamazsanız kanca çalışmaz.

Bilinen sınırlar:

- Eklenti Codex'in açık kaynak kodu okunarak hazırlanmıştır; Codex üzerinde gerçek kurulumla sınanmamıştır. Windows
  kanca satırı `cmd.exe` ile ayrıca denenmiştir.
- `onFailure` ayarını tanımayan eski Codex sürümünde kanca çalışamazsa komut durmaz. Codex'i güncel tutun.
- Codex dosyayı kabuk komutuyla okur; kanca yalnız kabuk aracını denetler. Görsel açma gibi başka araçlar kancadan
  geçmez.

## Cursor eklentisi

Depoda Cursor eklenti bildirimi (`.cursor-plugin/plugin.json`), bir kural (`rules/kisisel-veri-maskeleme.mdc`) ve
`maskeli_oku` aracının tanımı (`.cursor-plugin/mcp.json`) bulunur. Cursor'da **kanca yoktur**: kural Cursor'a belgeyi
önce maskelemesini söyler, ama asıl belgenin okunmasını durdurmaz.

Bu paket Cursor'un kendi eklenti deposundaki şema ve örneklere göre yazılmıştır ve Cursor üzerinde sınanmamıştır.
Cursor'un belge okumayı durduran kancalarının biçimi resmî kaynaktan doğrulanamadığı için kanca eklenmemiştir. Eklenti
pazar yeri dışından kurulamıyorsa aşağıdaki "Öteki kod ajanları" bölümündeki elle kurulum kullanılır; o yol
doğrulanmış olandır. Kesin ayrım için asıl belgeleri ayrı klasörde tutun ve `.cursorignore` dosyasına yazın.

## Claude Desktop

Claude Desktop eklenti kancası çalıştırmaz; yalnız `maskeli_oku` aracı eklenir.

**Windows'ta tek dosyayla kurulum.** [Sürümler sayfasından](../../../releases/latest)
`Kisisel-Veri-Maskeleme-<sürüm>.mcpb` dosyasını indirin, çift tıklayın ve açılan pencerede kurulumu onaylayın.
Çift tıklama açmazsa Claude Desktop'ta Ayarlar > Uzantılar bölümüne dosyayı sürükleyin. Python kurmak, paket
indirmek ve ayar dosyası düzenlemek gerekmez; paket kendi Python'unu ve yazı tanıma motorunu taşır (yaklaşık
160 MB). Paket imzasızdır; Claude Desktop bunu kurulum penceresinde belirtebilir. Dosyanın SHA-256 özeti sürüm
sayfasındaki `SHA256SUMS.txt` ile karşılaştırılabilir. Paket resmî `mcpb` aracıyla (2.1.2) doğrulanmış ve
açılmış, içindeki sunucu boş bir klasörde denenmiştir; Claude Desktop'ın kurulum penceresiyle sınanmamıştır.

**Elle kurulum (macOS, Linux ya da paketi kullanmak istemeyenler).** `%APPDATA%\Claude\claude_desktop_config.json`
dosyasına şu bölüm yazılır (yol programın klasörüdür), uygulama yeniden başlatılır:

```json
{"mcpServers": {"maskeleme": {"command": "python", "args": ["C:\\KVKK\\eklenti\\sunucu.py"]}}}
```

Sonra sohbette belgenin yolunu yazıp "maskeli_oku ile oku" denir. Sohbete eklenen dosya bu araçtan geçmez.

Bu ve aşağıdaki örneklerde iki yol vardır:

| Elinizdeki | `command` | `args` |
|---|---|---|
| Masaüstü paketi (Python gerekmez, taranmış belge de okunur) | `C:\KVKK\program\python\python.exe` | `C:\KVKK\program\eklenti\sunucu.py` |
| Klonlanmış depo ve bilgisayardaki Python | `python` | `C:\KVKK\eklenti\sunucu.py` |

İkinci yolda `pip install` gerekmez: araç ilk açılışta maskeleme paketlerini kendi klasörüne
(`~/.kisisel-veri-maskeleme`) kurar; kurulum bitene kadar "kurulum tamamlanmadı" der. İstemiyorsanız
`KISISEL_VERI_MASKELEME_KURULUM=0` tanımlayıp paketleri kendiniz kurun.

## Öteki kod ajanları

Codex ve Cursor için yukarıdaki eklentiler kullanılamıyorsa ya da GitHub Copilot kullanılıyorsa kurulum elle yapılır; koruma kural metnine ve sizin dosya izni ayarınıza dayanır (yukarıda 4. adım). Kural için
`ajan/AGENTS.md` metni, araç için `maskeli_oku` yerel sunucusu kullanılır. Örneklerdeki `C:\KVKK` programın klasörüdür.

| Ajan | Kural metni nereye | `maskeli_oku` aracı nereye |
|---|---|---|
| Codex (OpenAI) | Proje kökündeki `AGENTS.md` | `~/.codex/config.toml` ya da projede `.codex/config.toml` |
| Cursor | Proje kökündeki `AGENTS.md` | Projede `.cursor/mcp.json` ya da `~/.cursor/mcp.json` |
| GitHub Copilot (VS Code) | Proje kökündeki `AGENTS.md` ya da `.github/copilot-instructions.md` | Projede `.vscode/mcp.json` |

Codex (`config.toml`):

```toml
[mcp_servers.maskeleme]
command = "python"
args = ['C:\KVKK\eklenti\sunucu.py']
```

Cursor (`mcp.json`):

```json
{"mcpServers": {"maskeleme": {"command": "python", "args": ["C:\\KVKK\\eklenti\\sunucu.py"]}}}
```

GitHub Copilot (`.vscode/mcp.json`; üst anahtar `servers`):

```json
{"servers": {"maskeleme": {"command": "python", "args": ["C:\\KVKK\\eklenti\\sunucu.py"]}}}
```

Ayar dosyalarının yeri ve biçimi araçların kendi belgelerinden alınmıştır, araç sürümüyle değişebilir. `maskeli_oku`
aracı Claude Code, Antigravity ve Gemini CLI ile sınanmıştır; Claude Desktop'ın içinde ve öteki ajanlarda sınanmamıştır. Ajan aracı görmüyorsa belgeyi
masaüstü programında maskeleyip ajana yalnız `maskeli` klasörünü açın.

## Komutlar

```
python tarama.py --konsol --hedef maskeli belge.docx    # maskeli kopya bu klasöre yazılır
python tarama.py --konsol --rapor --hedef maskeli ham   # klasörün tamamı, dayanaklı dökümle
python tarama.py --metin < metin.txt                    # maskeli metin standart çıkışa, dosya yazılmaz
```

| Dönüş kodu | Anlamı |
|---|---|
| 0 | Bütün belgelerin maskeli kopyası çıktı (TAMAM ya da KISMI) |
| 1 | En az bir belge KIRMIZI ya da okunamadı; onun maskeli kopyası yok |
| 2 | Komut yanlış yazıldı |

Ekrana belge içeriği ve asıl dosyanın adı basılmaz: yalnız karar, sayılar ve maskeli kopyanın adı yazılır.
