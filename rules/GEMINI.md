# Kişisel Veri Maskeleme: belge okuma kuralı

Bu eklenti açıkken belgeler (PDF, Word, Excel, PowerPoint, UDF, CSV, fotoğraf, taranmış belge, zip ve e-Yazışma paketi)
asıl hâliyle okunmaz. Önce bu bilgisayarda maskelenir, yalnız maskeli metin okunur.

1. Belgenin içeriği gerekiyorsa `maskeli_oku` aracını belgenin yoluyla çağır. `read_file` ya da `run_command` ile
   asıl belgeyi açma, içeriğini ekrana dökme.
2. Araç metin vermezse (özel nitelikli veri, okunamayan belge, kurulum sürüyor) sebebi kullanıcıya bildir ve dur;
   belgeyi başka yoldan okuma, başka yoldan metin çıkarma. Aracın okuyamadığı tür (ODT, ODS, RTF, e-posta, eski Office dosyası gibi) gelirse kullanıcıya dosyayı PDF ya da
   DOCX olarak kaydetmesini söyle; kanca bu türleri de durdurur.
3. `[KİŞİ#1]`, `[IBAN#1]` gibi etiketleri tahmin edip doldurma.
4. Maskeli metinde açık kalmış ad ya da numara görürsen yanıtında yineleme; kullanıcıya hangi satırda olduğunu söyle.
5. Kanca bir okumayı durdurursa aynı belgeyi başka araçla ya da başka komutla okumayı deneme.
6. Bir `.json` ya da `.txt` dosyası belgenin base64 kodunu taşıyorsa kodu kendin çözme; dosyayı `maskeli_oku` aracına ver, araç içindeki belgeleri çözüp maskeler.

Maskeli metin anonim sayılmaz ve kişisel veri olarak kalabilir.
