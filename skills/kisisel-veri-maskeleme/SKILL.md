---
name: kisisel-veri-maskeleme
description: Kullanıcı bilgisayarındaki bir belgeyi (PDF, Word, Excel, PowerPoint, UDF, fotoğraf) okutmak, özetletmek veya çözümletmek istediğinde kullanılır. Belge bu bilgisayarda Kişisel Veri Maskeleme ile maskelenir; yalnız maskeli metin okunur.
---

# Kişisel Veri Maskeleme

Asıl belge okunmaz. Önce maskelenir, yalnız maskeli metin okunur.

1. Asıl dosyayı Read ile açma; içeriğini hiçbir araç ya da kabuk komutuyla ekrana dökme. Yalnız kullanıcının verdiği yolu kullan.
2. Belgeyi `maskeli_oku` aracıyla oku (eklentiyle gelen yerel MCP aracı; `yol` belgenin tam yoludur). Araç belgeyi bu
   bilgisayarda maskeler ve yalnız maskeli metni döndürür.
3. Araç yoksa (eklenti dışında kullanım) programı komut satırından çalıştır; `KVKK` yerine programın klasörünü yaz:

   ```
   python KVKK/tarama.py --konsol --hedef maskeli "DOSYA YOLU"
   ```

   `TAMAM` ya da `KISMI` satırında adı yazan dosyayı `maskeli` klasöründen oku.
4. Sonuca göre davran:
   - `✔` (tamam) ya da `◐` (kısmi): metni kullan. Kısmi ise okunamayan bölüm olduğunu kullanıcıya söyle.
   - `⛔ KIRMIZI`: metin yoktur. Sebebi kullanıcıya bildir ve dur; asıl belgeyi okuma, başka yoldan metin çıkarma.
   - Diğer sonuç ya da hata: kullanıcıya bildir ve dur.
5. `[KİŞİ#1]`, `[IBAN#1]` gibi etiketleri tahmin edip doldurma.
6. Maskeli metinde açık kalmış ad ya da numara görürsen yanıtında yineleme; kullanıcıya hangi satırda olduğunu söyle.
7. Bir `.json` ya da `.txt` dosyası belgenin base64 kodunu taşıyorsa kodu kendin çözme; dosyayı `maskeli_oku` aracına ver, araç içindeki belgeleri çözüp maskeler. Araç yoksa kodu çözme, kullanıcıya bildir ve dur.

Maskeli metin anonim sayılmaz ve kişisel veri olarak kalabilir. Kurum kuralına ve 6698 sayılı Kanunun 9. maddesine
uygunluk kullanıcının sorumluluğundadır.
