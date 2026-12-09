# Katkı

Katkılar memnuniyetle karşılanır. Kod yazmanız gerekmez: aşağıdaki işlerin çoğu bir deneme yapıp sonucunu yazmaktan
ibarettir.

## Nereden başlanır

| Ne yapabilirsiniz | Ne kadar sürer | Nasıl |
|---|---|---|
| Programı kendi belge türünüzde deneyip sonucu yazmak | 10 dakika | Uydurma bir örnek hazırlayın, [yanlış tespit formunu](../../issues/new?template=yanlis-tespit.yml) doldurun |
| Maskelenmeyen ya da yanlış maskelenen bir yazımı bildirmek | 5 dakika | Aynı form; gerçek değeri değil, aynı biçimde uydurma bir değeri yazın |
| Bir yapay zekâ aracında kurulumu sınamak (Codex, Cursor, GitHub Copilot, Claude Desktop, macOS, Linux) | 30 dakika | [Sınanmamış araçlar](belgeler/YAPAY-ZEKA-ARACLARI.md) listesinden birini kurun, ne olduğunu yazın |
| Belgelerdeki yazım ya da anlatım hatasını düzeltmek | 5 dakika | Dosyayı GitHub'da düzenleyip değişiklik isteği gönderin |
| Yeni bir kural ya da belge türü önermek | değişir | Önce [öneri formu](../../issues/new?template=oneri.yml); büyük değişikliği yazmadan önce konuşalım |

İlk katkı için uygun işler [`good first issue`](../../issues?q=is%3Aissue+is%3Aopen+label%3A%22good+first+issue%22)
etiketiyle, yardım beklenen işler [`help wanted`](../../issues?q=is%3Aissue+is%3Aopen+label%3A%22help+wanted%22)
etiketiyle işaretlidir. Bir işi almak için altına yazmanız yeter.

## Kurallar

1. **Gerçek kişisel veri göndermeyin.** Hata bildiriminde, sınamada, ekran görüntüsünde yalnız uydurma ad ve numara
   kullanın. Gerçek veri içeren bildirim silinir.
2. Önce bir hata ya da öneri formu açın; büyük değişikliği yazmadan önce konuşalım.
3. Her kural değişikliği iki sınama getirir: yakalanması gereken uydurma örnek ve **yakalanmaması** gereken benzeri.
4. Değişiklikten sonra çalıştırın:
   ```
   python -m pytest sinamalar -q
   python olcum.py
   ```
5. Program internete bağlanmaz ve yapay zekâ modeli kullanmaz; bu iki ilkeyi bozan katkı kabul edilmez.
6. Yeni bağımlılık eklemeyin; gerekiyorsa lisansı ve gerekçesiyle önerin.
7. Arayüz, belge ve kod yorumları Türkçedir.
8. Yapay zekâ yardımıyla yazılmış katkı kabul edilir; gönderdiğiniz her değişikliği kendiniz okuyup çalıştırmış olmanız
   beklenir.

## Kaynaktan çalıştırma

Kurulum adımları: [Ayrıntılı anlatım](belgeler/AYRINTI.md#kaynaktan-çalıştırma).

## Davranış

Bu depoda [Davranış kuralları](CODE_OF_CONDUCT.md) geçerlidir. Güvenlik açığını herkese açık kayıtla değil,
[Güvenlik](SECURITY.md) sayfasındaki yolla bildirin.

Katkınız MIT lisansıyla yayımlanır.
