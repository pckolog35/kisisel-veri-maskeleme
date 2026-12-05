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

1. Programı indirin ([hızlı başlangıç](HIZLI-BASLANGIC.md)) ya da depoyu klonlayıp `pip install -r requirements.txt` çalıştırın.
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

Kurulum (Python 3.10 ve `pip install -r requirements.txt` gerekir):

```
/plugin marketplace add <depo-sahibi>/kisisel-veri-maskeleme
/plugin install kisisel-veri-maskeleme@kisisel-veri-maskeleme
```

`<depo-sahibi>` yerine bu deponun GitHub hesap adını yazın (deponun adresinde `github.com/` sonrasındaki ad).

Bilinen sınırlar:

- `@dosya` ile anılan ya da sohbete sürüklenen belge kanca çalışmadan sohbete eklenir. Kanca yazdığınız `@belge.pdf`
  iletisini durdurur, ama sürüklenen dosyayı durduramaz. `@` anmasını tümden kapatmak için `CLAUDE_CODE_DISABLE_FILE_MENTIONS=1`
  ortam değişkenini tanımlayın.
- Kanca bilinen okuma yollarını durdurur; her kabuk komutunu çözümleyemez. Kesin ayrım için asıl belgeler ayrı klasörde
  tutulur ve o klasör izin ayarından okumaya kapatılır.
- Ek uzantı korumak için `KISISEL_VERI_MASKELEME_UZANTI=".txt;.md"` tanımlanabilir.

## Claude Desktop

Claude Desktop eklenti kancası çalıştırmaz; yalnız `maskeli_oku` aracı eklenir. `%APPDATA%\Claude\claude_desktop_config.json`
dosyasına şu bölüm yazılır (yol programın klasörüdür), uygulama yeniden başlatılır:

```json
{"mcpServers": {"maskeleme": {"command": "python", "args": ["C:\\KVKK\\eklenti\\sunucu.py"]}}}
```

Sonra sohbette belgenin yolunu yazıp "maskeli_oku ile oku" denir. Sohbete eklenen dosya bu araçtan geçmez.

## Öteki kod ajanları

Bu ajanlarda kanca yoktur; koruma kural metnine ve sizin dosya izni ayarınıza dayanır (yukarıda 4. adım). Kural için
`ajan/AGENTS.md` metni, araç için `maskeli_oku` yerel sunucusu kullanılır. Örneklerdeki `C:\KVKK` programın klasörüdür.

| Ajan | Kural metni nereye | `maskeli_oku` aracı nereye |
|---|---|---|
| Codex (OpenAI) | Proje kökündeki `AGENTS.md` | `~/.codex/config.toml` ya da projede `.codex/config.toml` |
| Cursor | Proje kökündeki `AGENTS.md` | Projede `.cursor/mcp.json` ya da `~/.cursor/mcp.json` |
| Gemini CLI | Proje kökündeki `GEMINI.md` | Projede `.gemini/settings.json` ya da `~/.gemini/settings.json` |
| GitHub Copilot (VS Code) | Proje kökündeki `AGENTS.md` ya da `.github/copilot-instructions.md` | Projede `.vscode/mcp.json` |

Codex (`config.toml`):

```toml
[mcp_servers.maskeleme]
command = "python"
args = ['C:\KVKK\eklenti\sunucu.py']
```

Cursor ve Gemini CLI (`mcp.json`, `settings.json`):

```json
{"mcpServers": {"maskeleme": {"command": "python", "args": ["C:\\KVKK\\eklenti\\sunucu.py"]}}}
```

GitHub Copilot (`.vscode/mcp.json`; üst anahtar `servers`):

```json
{"servers": {"maskeleme": {"command": "python", "args": ["C:\\KVKK\\eklenti\\sunucu.py"]}}}
```

Ayar dosyalarının yeri ve biçimi araçların kendi belgelerinden alınmıştır, araç sürümüyle değişebilir. `maskeli_oku`
aracı Claude Code ve Claude Desktop ile sınanmıştır; öteki ajanlarda sınanmamıştır. Ajan aracı görmüyorsa belgeyi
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
