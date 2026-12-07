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

## Yerel ajan bağlantısı

1. Programı indirin ([hızlı başlangıç](HIZLI-BASLANGIC.md)) ya da depoyu klonlayın. Claude Code, Gemini CLI ya da Codex kullanıyorsanız bu adımlar yerine aşağıdaki eklentiyi kurun.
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
| Kanca (`eklenti/kanca.py`) | Belge uzantılı dosyanın Read ile ya da kabuk komutuyla okunmasını durdurur, `maskeli_oku` aracına yönlendirir |
| Beceri (`skills/kisisel-veri-maskeleme`) | Claude'a belgeyi önce maskelemesini söyler |

Kurulum:

```
/plugin marketplace add <depo-sahibi>/kisisel-veri-maskeleme
/plugin install kisisel-veri-maskeleme@kisisel-veri-maskeleme
```

`<depo-sahibi>` yerine bu deponun GitHub hesap adını yazın (deponun adresinde `github.com/` sonrasındaki ad).

Bilgisayarda Python 3.10 ya da üstü bulunmalıdır (Windows'ta python.org sürümü; Microsoft Store kısayolu Python sayılmaz).
Gereken paketleri eklenti kendisi kurar:

| Durum | Ne olur |
|---|---|
| İlk oturum açılışı | Maskeleme paketleri (pypdfium2, Pillow, numpy, OpenCV, openpyxl, python-docx, lxml, onnxruntime) PyPI'dan indirilir, yalnız eklentinin veri klasöründeki ayrı bir Python ortamına kurulur. Arka planda birkaç dakika sürer, oturumu bekletmez |
| Kurulum sürerken | Kanca belgeyi yine durdurur; `maskeli_oku` "kurulum tamamlanmadı" der. Bitince araç yeniden çağrılır, yeniden başlatma gerekmez |
| Paketler zaten kuruluysa | Hiçbir şey indirilmez |
| Python bulunamazsa | Belge yine açılmaz; kanca ve oturum iletisi Python kurmayı söyler |
| Kurulum başarısızsa | Sonraki oturumda yeniden denenir; ayrıntı veri klasöründeki `kurulum.log` dosyasındadır |

Otomatik kurulumu istemiyorsanız `KISISEL_VERI_MASKELEME_KURULUM=0` tanımlayıp `pip install -r requirements.txt`
komutunu kendiniz çalıştırın. Masaüstü paketini indirdiyseniz paketteki Python'u gösterebilirsiniz; o zaman hiçbir şey
indirilmez: `KISISEL_VERI_MASKELEME_PYTHON=C:\KVKK\program\python\python.exe`. Maskelemenin kendisi hiçbir aşamada ağ
bağlantısı açmaz; ağ yalnız ilk kurulumda paket indirmek için kullanılır.

Kanca Git Bash ile çalışır (Git for Windows; Claude Code da onu kullanır). Taranmış belge ve fotoğraf okumak için
Tesseract programı da gerekir; bilgisayarda yoksa bu belgeler "okunamadı" sayılır ve metin verilmez. Taranmış belgeyle
çalışacaksanız masaüstü paketini kullanın ya da `KISISEL_VERI_MASKELEME_PYTHON` ile paketteki Python'u gösterin.

Bilinen sınırlar:

- `@dosya` ile anılan ya da sohbete sürüklenen belge kanca çalışmadan sohbete eklenir. Kanca yazdığınız `@belge.pdf`
  iletisini durdurur, ama sürüklenen dosyayı durduramaz. `@` anmasını tümden kapatmak için `CLAUDE_CODE_DISABLE_FILE_MENTIONS=1`
  ortam değişkenini tanımlayın.
- Kanca bilinen okuma yollarını durdurur; her kabuk komutunu çözümleyemez. Kesin ayrım için asıl belgeler ayrı klasörde
  tutulur ve o klasör izin ayarından okumaya kapatılır.
- Ek uzantı korumak için `KISISEL_VERI_MASKELEME_UZANTI=".txt;.md"` tanımlanabilir.

## Gemini CLI uzantısı

Depo aynı zamanda bir Gemini CLI uzantısıdır. Tek komutla kurulur (bilgisayarda `git` bulunmalıdır):

```
gemini extensions install https://github.com/<depo-sahibi>/kisisel-veri-maskeleme
```

| Parça | Ne yapar |
|---|---|
| `maskeli_oku` aracı (`gemini-extension.json`) | Belgeyi bu bilgisayarda maskeler, Gemini'ye yalnız maskeli metni verir |
| İlke kuralları (`policies/`) | Belge uzantılı dosyanın `read_file` ve `read_many_files` ile okunmasını reddeder; belge adı geçen kabuk komutunu size sorar |
| Bağlam dosyası (`GEMINI.md`) | Gemini'ye belgeyi önce maskelemesini söyler |

İlke kuralları Gemini CLI'nin kendi ilke motorunda çalışır; Python kurulu olmasa da belge açılmaz. `maskeli_oku` aracı
için Python 3.10 ya da üstü gerekir ve `python` komutuyla çalışmalıdır. Paketler aracın ilk açılışında kendiliğinden
kurulur (Claude Code eklentisindeki tabloyla aynı); kurulum bitene kadar araç "kurulum tamamlanmadı" der.

Bilinen sınırlar:

- Uzantı kural dosyalarıyla ve kaynak kod okunarak hazırlanmıştır; Gemini CLI üzerinde gerçek kurulumla sınanmamıştır.
- Kabuk komutu reddedilmez, size sorulur: onaylarsanız komut belgeyi okuyabilir. Kendi ayarınızdaki bir izin kuralı
  uzantının kuralından önce gelir.
- Arama araçları (`grep_search`) metin biçimli belgelerin (CSV, e-posta) içinden satır getirebilir. Kesin ayrım için
  asıl belgeleri ayrı klasörde tutun ve `.geminiignore` dosyasına yazın.
- `@belge.pdf` anmasının ilke kuralından geçip geçmediği sınanmamıştır; belgeyi `@` ile anmayın, yolunu yazın.

## Codex eklentisi

Depo aynı zamanda bir Codex (OpenAI) eklentisidir. İki komutla kurulur:

```
codex plugin marketplace add <depo-sahibi>/kisisel-veri-maskeleme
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

Claude Desktop eklenti kancası çalıştırmaz; yalnız `maskeli_oku` aracı eklenir. `%APPDATA%\Claude\claude_desktop_config.json`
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
aracı Claude Code ve Claude Desktop ile sınanmıştır; Gemini CLI ve öteki ajanlarda sınanmamıştır. Ajan aracı görmüyorsa belgeyi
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
