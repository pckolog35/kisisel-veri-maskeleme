# Belge okuma kuralı (kendi projenize kopyalayın)

Bu dosya, AGENTS.md okuyan yerel yapay zekâ ajanları içindir. Aracınız başka bir kural dosyası kullanıyorsa aynı metni
oraya yapıştırın. `ham` klasörüne asıl belgeler, `maskeli` klasörüne maskeli kopyalar konur.

`ham` klasöründeki dosyalar okunmaz. Önce maskelenir, yalnız maskeli kopya okunur.

1. Asıl dosyayı açma; içeriğini hiçbir araç ya da kabuk komutuyla ekrana dökme. Yalnız kullanıcının verdiği yolu kullan.
2. Maskele (`KVKK` yerine programın klasörünü yaz; taşınabilir pakette `program\python\python.exe -I program\tarama.py`):

   ```
   python KVKK/tarama.py --konsol --hedef maskeli "DOSYA YOLU"
   ```

3. Sonuca göre davran:
   - `TAMAM`, `KISMI`: satırda adı yazan dosyayı `maskeli` klasöründen oku. `KISMI` ise okunamayan bölüm olduğunu kullanıcıya söyle.
   - `KIRMIZI`: maskeli kopya yoktur. Sebebi kullanıcıya bildir ve dur; asıl belgeyi okuma, başka yoldan metin çıkarma.
   - Diğer sonuç ya da hata: kullanıcıya bildir ve dur.
4. `[KİŞİ#1]`, `[IBAN#1]` gibi etiketleri tahmin edip doldurma.
5. Maskeli kopyada açık kalmış ad ya da numara görürsen yanıtında yineleme; kullanıcıya hangi satırda olduğunu söyle.
6. Bir `.json` ya da `.txt` dosyası belgenin base64 kodunu taşıyorsa kodu çözüp belgeyi açma; kullanıcıya bildir ve dur.

Maskeli kopya anonim sayılmaz ve kişisel veri olarak kalabilir. Kurum kuralına ve 6698 sayılı Kanunun 9. maddesine
uygunluk kullanıcının sorumluluğundadır.
