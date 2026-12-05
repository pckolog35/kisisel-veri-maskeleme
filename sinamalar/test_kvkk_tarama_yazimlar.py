"""
Kişisel Veri Maskeleme: kör ölçümde kaçan yazımlar (0.22.0, 24.11.2026)
- Kaynak: uydurma cümleler; gerçek kişi verisi yoktur · Çıktı: pytest
- Kullanım: python -m pytest sinamalar/test_kvkk_tarama_yazimlar.py -q
Son güncelleme: 2026-11-24
"""
import os
import sys
from pathlib import Path

import pytest

BURA = Path(__file__).resolve().parent
PROG = BURA.parent if (BURA.parent / "tarama.py").is_file() else BURA.parents[1] / "tools" / "kvkk-tarama"
os.environ["KVKK_TARAMA_AYAR"] = str(BURA / "veri" / "kvkk-tarama-ayar")
sys.path.insert(0, str(PROG))
import tarama as T  # noqa: E402


@pytest.mark.parametrize("metin,deger", [
    ("Pasaport numaram U 12345678 olarak kayıtlı.", "12345678"),
    ("Beni +995 555 14 22 08 numarasından arayın.", "555 14 22 08"),
    ("İş yeri telefonu 0 464 213 10 10 idi.", "213 10 10"),
    ("doğum 8 Ocak 1990", "8 Ocak 1990"),
    ("sicil 57120 olan personel", "57120"),
    ("Sistemin yeni şifresi Ab12cd34 oldu.", "Ab12cd34"),
])
def test_maskelenir(metin, deger):
    r = T.metin_maskele(metin)
    assert r["durum"] == "tamam" and deger not in r["metin"], r


@pytest.mark.parametrize("metin", [
    "Ödenek +125 250 000 TL artırıldı.",
    "Fark +2 250 000 $ olarak hesaplandı.",
    "Ticaret sicil 57120 kaydı incelendi.",
    "Dosya şifresi AES-256 ile korunur.",
    "Sicil 2024 yılında açıldı.",
])
def test_dokunulmaz(metin):
    assert T.metin_maskele(metin)["metin"] == metin
