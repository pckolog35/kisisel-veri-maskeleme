# Kişisel Veri Maskeleme: belge okuma kuralı

Bu uzantı kuruluyken belgeler (PDF, Word, Excel, PowerPoint, UDF, ODT, RTF, CSV, e-posta, fotoğraf, taranmış belge, zip ve e-Yazışma paketi)
asıl hâliyle okunmaz. Önce bu bilgisayarda maskelenir, yalnız maskeli metin okunur.

1. Belgenin içeriği gerekiyorsa `maskeli_oku` aracını belgenin yoluyla çağır. `read_file`, `read_many_files` ya da
   kabuk komutuyla asıl belgeyi açma, içeriğini ekrana dökme.
2. Araç metin vermezse (özel nitelikli veri, okunamayan belge, kurulum sürüyor) sebebi kullanıcıya bildir ve dur;
   belgeyi başka yoldan okuma, başka yoldan metin çıkarma.
3. `[KİŞİ#1]`, `[IBAN#1]` gibi etiketleri tahmin edip doldurma.
4. Maskeli metinde açık kalmış ad ya da numara görürsen yanıtında yineleme; kullanıcıya hangi satırda olduğunu söyle.
5. Bir `.json` ya da `.txt` dosyası belgenin base64 kodunu taşıyorsa kodu kendin çözme; dosyayı `maskeli_oku` aracına ver, araç içindeki belgeleri çözüp maskeler.

Maskeli metin anonim sayılmaz ve kişisel veri olarak kalabilir.
