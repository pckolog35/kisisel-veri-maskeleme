# Üçüncü taraf çalışmalar ve lisanslar

Kendi kodumuz MIT lisanslıdır. Program yine de başkalarının yazdığı bileşenleri kullanır; bunları aynı pakette
birleştirmek lisanslarını ortadan kaldırmaz, bildirimleri birlikte dağıtılır.

| Bileşen | Lisans |
|---|---|
| Python 3.12, Tcl/Tk | PSF-2.0, Tcl/Tk |
| pypdfium2 / PDFium | BSD-3-Clause, Apache-2.0 |
| Pillow | MIT-CMU |
| NumPy (OpenBLAS dâhil) | BSD-3-Clause ve içerdikleri |
| OpenCV (video kitaplığı olmadan) | Apache-2.0 ve içerdikleri |
| openpyxl, et-xmlfile, python-docx | MIT |
| lxml (libxml2, libxslt) | BSD-3-Clause, MIT |
| typing-extensions | PSF-2.0 |
| onnxruntime (içindeki bileşenlerin bildirimi ThirdPartyNotices) | MIT |
| PP-OCRv6 algılama ve tanıma, PP-OCR satır yönü modelleri | Apache-2.0 |
| Tesseract ve dil verisi, OpenSSL | Apache-2.0 |
| Leptonica, libarchive, LZ4, OpenJPEG | BSD-2-Clause |
| libwebp, Zstandard, libjpeg-turbo | BSD-3-Clause (libjpeg-turbo ayrıca IJG) |
| Expat, giflib, winpthreads | MIT |
| libpng, LibTIFF, zlib, bzip2 | kendi serbest lisansları |
| XZ (liblzma), BLAKE2 | 0BSD, CC0-1.0 |
| GCC çalışma kütüphaneleri | GPL-3.0 + GCC Runtime Library Exception |
| GNU libiconv | LGPL-2.1 (kaynağı sürüm sayfasında) |

Tam metinler: `lisanslar/` klasörü ve Windows paketindeki LISANSLAR.txt. Kişisel Veri Maskeleme
Tesseract'ı ayrı bir program olarak çalıştırır, onunla bağlanmaz. LibTIFF, değiştirilmemiş 4.7.2 kaynağından dış
kütüphanesiz derlenmiştir; bu yüzden GPL lisanslı JBIG-KIT pakette yer almaz.

## Yararlanılan çalışmalar ve lisanslar

Tanıma kuralları, maskeleme, sınıflandırma, pencere ve ölçüm betikleri bu proje için yazıldı. Belge okuma, görüntüden
yazı tanıma ve Türkçe sözcük listeleri için aşağıdaki açık kaynak çalışmalardan yararlanıldı; her birinin lisansı
yeniden dağıtıma izin verir ve şartı olan atıf bu bölümle yerine getirilir. Emeği geçenlere teşekkür ederiz.

### Program içinde dağıtılan veri

| Veri | Kaynak | Lisans | Yapılan değişiklik |
|---|---|---|---|
| Türkçe ad ve soyad listesi, ana kaynak ve sıralama (`veri/adlar.txt`, `adlar-nadir.txt`, `soyadlar.txt`) | Wikidata (wikidata.org): Türkiye ve Osmanlı vatandaşı ya da Türkiye doğumlu kişi kayıtları, QLever sorgu ucuyla indirildi (`veri/wikidata_cek.py`) | CC0 | Kişi etiketleri ad ve soyada ayrıldı; adlar kadın ve erkek içinde ayrı paylanıp doğum on yılına göre ağırlıklandırıldı ve bu sıraya göre yazıldı; ad ile soyad ayrı listelerde tutulur, kişi kaydı dağıtılmaz |
| Aynı listelere harmanlanan adlar ve soyadlar | MIT lisanslı açık ad listesi | MIT (`veri/ad-listesi-LICENSE.txt`) | Yalnız ad dizgisi alındı: en az 100 kişide görülen ve Wikidata listesinde olmayan adlar ve soyadlar alfabetik sırayla sona eklendi; kişi sayısı ve sıra alınmadı (`veri/ad_listesi_uret.py`) |
| Sözcük, yer ya da kurum adı da olan adlar ve soyadlar (`veri/sozcuk-adlar.txt`, `sozcuk-soyadlar.txt`) | MIT lisanslı açık ad listesi | MIT (`veri/ad-listesi-LICENSE.txt`) | Yalnız ad dizgisi alındı, alfabetik; kişi sayısı ve sıra alınmadı (`veri/sozcuk_ad_listesi_uret.py`) |
| Yabancı ön adlar (`veri/yabanci-adlar.txt`) | Elle yazıldı | MIT (bu depo) | |
| Ortak düzenleme | | | İl, kurum ve gündelik sözcükler çıkarıldı; Türkçe harfler ASCII'ye katlandı |
| Türkçe genel sözlük (`veri/genel-sozcukler.txt`) | Zemberek NLP, Ahmet A. Akın ve Mehmet D. Akın (github.com/ahmetaa/zemberek-nlp), `master-dictionary.dict` | Apache-2.0 (`veri/zemberek-LICENSE.txt`, tam metin `veri/Apache-2.0.txt`) | Bir kez türetildi: yalnız küçük harfli sözcükler alındı, ad ve soyad listesindeki sözcükler çıkarıldı, ASCII'ye katlandı. Zemberek kodu kullanılmaz, program çalışırken Zemberek'e bağlanmaz |
| Mevzuat sözcük listesi (`veri/sozcukler.txt`) | Kamuya açık Türk mevzuat metinleri | Resmî metin | Küçük harfle en az 5 kez geçen sözcükler |

Listeler kişi kaydı içermez, yalnız ad ve soyad dizgisidir. Adının listeden çıkarılmasını isteyen depoya bildirebilir.

### Program çalışırken kullanılan kitaplıklar

| Bileşen | Lisans |
|---|---|
| Tesseract OCR ve Türkçe, İngilizce dil dosyaları (hazır pakette) | Apache-2.0 |
| pypdfium2 / PDFium | Apache-2.0, BSD-3-Clause |
| Pillow | MIT-CMU |
| NumPy | BSD-3-Clause |
| OpenCV | Apache-2.0 |
| openpyxl | MIT |
| python-docx | MIT |
| lxml | BSD-3-Clause |
| onnxruntime (ikinci yazı tanıma motoru; Windows kullanım kaydı program içinden kapatılır) | MIT |
| PP-OCRv6 modelleri (PaddleOCR, Baidu; RapidOCR 3.10.0 dağıtımı, SHA-256 sabit) | Apache-2.0 |
| RapidOCR'ın algılama ve tanıma adımları (`ikinci_ocr.py` içine sadeleştirilerek aktarıldı, RapidAI) | Apache-2.0 |

Yalnız sınama ve örnek belge üretiminde: reportlab (BSD), python-pptx (MIT), pytest (MIT).

Programın kendisi MIT lisanslıdır (`LICENSE`).
