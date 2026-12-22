# Güvenlik

## Açık bildirimi

Kişisel verinin temiz kopyaya sızmasına, programın ağa çıkmasına ya da kötü niyetli bir belgenin kod çalıştırmasına yol
açan bir açık bulduysanız **herkese açık hata formu açmayın**. Depo sayfasında **Security → Report a vulnerability**
(özel güvenlik bildirimi) yolunu kullanın.

Bildirimde yer alsın: sürüm (`--surum`), adımlar, **uydurma** verili en küçük örnek. Gerçek belge göndermeyin.

Bu gönüllü bir çalışmadır; yanıt süresi garanti edilmez. Yalnız son sürüm düzeltilir.

## Açık sayılmayanlar

Tek bir adın ya da yazım biçiminin kaçması güvenlik açığı değil, tespit hatasıdır: "Yanlış tespit" formunu kullanın.
[Bilinen sınırlar](belgeler/BILINEN-SINIRLAR.md) sayfasına da bakın.

## İnceleyenler için: dikkat çekebilecek yerler

| Nerede | Ne yapar |
|---|---|
| `tarama.py` başı, `socket` | Ağı **kapatır**: bağlantı çağrıları ve denetim olayı (audit hook) ile engellenir. Maskeleme motoru hiçbir adrese bağlanmaz; ağı yalnız eklentinin ilk kurulumu kullanır (aşağıda, `eklenti/kur.py`) |
| `belge.py`, `subprocess` | Yalnız yerel Tesseract'ı çalıştırır (OCR) |
| `tarama.py`, `os.startfile` / `open` / `xdg-open` | Kullanıcı düğmeye basınca temiz kopyayı ya da klasörünü açar |
| `ctypes` | Pencereye sürükle-bırak, ekran ölçeği, OCR işlemci süresi, PDF nesne bilgisi |
| Pakette "Masaustu kisayolu.bat" | PowerShell ile masaüstüne kısayol koyar, yalnız kullanıcı çalıştırırsa. Yönetici yetkisi, kayıt defteri ve başlangıç kaydı yok |
| `veri/wikidata_cek.py` | Ad listesini **geliştirirken** açık Wikidata sorgusuyla indirir. Program bu betiği çağırmaz |
| `eklenti/kanca.py`, `eklenti/baslat.sh` | Eklenti kurulunca her Read, Grep ve kabuk çağrısında, her iletide çalışır: dosya yolunu ve komutu inceler, belge okumasını durdurur. Base64 ile taşınan belgeyi aramak için dosyanın içine bakar; hiçbir şeyi göndermez. Çalışamazsa aracı durdurur |
| `eklenti/kur.py` | İlk oturumda PyPI'dan paket indirir ve arka planda, oturumdan bağımsız bir süreçte eklentinin kendi veri klasörüne kurar. Sürümler ve SHA-256 özetleri `eklenti/paketler.txt` dosyasında sabittir (`--require-hashes`, yalnız hazır paket); özeti tutmayan dosya kurulmaz. `KISISEL_VERI_MASKELEME_KURULUM=0` ile kapanır |
| `eklenti/sunucu.py` | Yerel MCP sunucusu; yalnız standart giriş ve çıkışla konuşur, ağ kapısı açmaz. Gerekirse kendisini paketlerin kurulu olduğu Python ile alt süreçte yeniden başlatır |
| `ajan/`, `rules/`, `skills/` | Düz metin talimat. Bu klasörlerde betik ve kanca yok; kullanıcı kopyalamadıkça etkisizdir. Ajana "asıl belgeyi okuma" der |
| Taşınabilir paket | Python, Python kütüphaneleri ve Tesseract içerir (.exe, .dll). Açık depoda derlenmiş dosya yoktur |
| `sinamalar/` | Ad, kimlik numarası ve adresler uydurmadır |

Program parola, anahtar, tarayıcı verisi ya da ortam değişkenlerini toplamaz; kendi ayar klasörüne, temiz belge
klasörüne ve geçici klasöre yazar.

## İndirilen paketi doğrulama

```powershell
Get-FileHash .\Kisisel-Veri-Maskeleme-X.Y.Z-Tasinabilir.zip -Algorithm SHA256
```

`X.Y.Z` yerine indirdiğiniz sürümü yazın. Çıkan değeri sürüm sayfasındaki değerle karşılaştırın. Paketin içindeki her dosyanın özeti OZETLER.txt'dedir.
