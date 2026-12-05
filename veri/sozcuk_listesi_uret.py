"""
Kişisel Veri Maskeleme sözcük listesi: mevzuat metinlerinde küçük harfle geçen (yani özel ad olmayan) Türkçe sözcükler.
- Kaynak: mevzuat tam metin veritabanı (SQLite, mevzuat_fts tablosu, icerik sütunu); yol MEVZUAT_DB ortam
  değişkeniyle verilir. Yalnız küçük harfle başlayan sözcük alınır;
  büyük harfle yazılan kişi adı bu yüzden listeye giremez. En az 5 kez geçen sözcük alınır.
- Çıktı: veri/sozcukler.txt (Türkçe→ASCII katlanmış). kurallar.py "Medeni Durumu", "Adalet Bakanı", "sona ermiş" gibi
  iki sözlük sözcüğünden oluşan öbeği, ad çok yaygın değilse kişi saymaz.
- Kullanım: python veri/sozcuk_listesi_uret.py <mevzuat_fts.db>   (ya da MEVZUAT_DB ortam değişkeni)
- veri/genel-sozcukler.txt bu betikle üretilmez: Zemberek genel sözlüğünden (Apache-2.0) bir kez türetilmiş sabit
  veri dosyasıdır; kaynak notu dosyanın başında, lisans veri/zemberek-LICENSE.txt dosyasındadır.

Son güncelleme: 2026-11-01
"""
import os
import re
import sqlite3
import sys
from collections import Counter
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")
HEDEF = Path(__file__).resolve().parent
DB = Path(sys.argv[1] if len(sys.argv) > 1 else os.environ.get("MEVZUAT_DB", ""))
if not DB.is_file():
    sys.exit("Kullanım: python veri/sozcuk_listesi_uret.py <mevzuat_fts.db>")
sys.path.insert(0, str(HEDEF.parent))
import kurallar as K  # noqa: E402

SOZCUK = re.compile(r"(?<![A-Za-zÇĞİÖŞÜçğıöşüÂÎÛâîû])[a-zçğıöşüâîû]{3,}")
sayac = Counter()
with sqlite3.connect(f"file:{DB}?mode=ro", uri=True) as c:
    for (icerik,) in c.execute("SELECT icerik FROM mevzuat_fts"):
        sayac.update(K.katla(s) for s in SOZCUK.findall(icerik or ""))
liste = sorted(k for k, n in sayac.items() if n >= 5)
(HEDEF / "sozcukler.txt").write_text(
    "# Kaynak: kamuya açık Türk mevzuat metinleri (kanun, yönetmelik, genelge), küçük harfle en az 5 kez geçen sözcükler.\n"
    "# Türkçe→ASCII katlanmış. Kişi adı içermez (büyük harfli sözcük alınmaz). Üretim: 01.11.2026\n"
    + "\n".join(liste) + "\n", encoding="utf-8")
print("sözcük:", len(liste))
