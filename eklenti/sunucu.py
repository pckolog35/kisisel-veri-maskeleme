"""
Kişisel Veri Maskeleme yerel MCP sunucusu: belgeyi bu bilgisayarda maskeler, yapay zekâ aracına yalnız maskeli metni verir
- Kaynak: masaüstü programının kendi motoru (tarama.isle, tarama.onizleme_metni); ayrı kural yoktur, sonuç pencereyle aynıdır
- Çıktı: MCP stdio (JSON-RPC 2.0, satır başına bir ileti). Araç: maskeli_oku(yol). Ağ bağlantısı açmaz, ek kütüphane istemez
- Kullanım: python -I eklenti/sunucu.py   (Claude Code eklentisi .mcp.json ile kendisi başlatır)
Son güncelleme: 2026-11-28
"""
import contextlib
import json
import shutil
import sys
import tempfile
from pathlib import Path

PROG = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROG))

PROTOKOL = "2025-06-18"
ARAC = {
    "name": "maskeli_oku",
    "description": (
        "Bilgisayardaki bir belgeyi (PDF, Word, Excel, PowerPoint, UDF, ODT, RTF, CSV, metin, fotoğraf) kişisel verileri "
        "maskelenmiş olarak okur. Maskeleme bu bilgisayarda yapılır; asıl belge okunmaz ve dışarı gönderilmez. Özel "
        "nitelikli veri (sağlık, adli sicil vb.) taşıyan belge için metin verilmez, yalnız sebep bildirilir. Belge "
        "içeriği gerektiğinde Read yerine bu araç kullanılır."),
    "inputSchema": {
        "type": "object",
        "properties": {"yol": {"type": "string", "description": "Belgenin bilgisayardaki tam yolu"}},
        "required": ["yol"],
    },
}
UYARI = ("Not: maskeli metin anonim sayılmaz, kişisel veri olarak kalabilir. [KİŞİ#1] gibi etiketleri tahmin edip "
         "doldurma; açık kalmış ad ya da numara görürsen yanıtında yineleme, kullanıcıya hangi satırda olduğunu söyle.")


def _motor():
    """Motor ilk çağrıda yüklenir: sunucu el sıkışmayı OCR kütüphaneleri yüklenmeden yanıtlar."""
    import tarama
    return tarama


def maskeli_oku(yol: str) -> tuple:
    """(metin, hata_mi). Asıl belgenin içeriği hiçbir durumda dönmez; yalnız maskeli kopya ya da sebep döner."""
    T = _motor()
    kaynak = Path(yol).expanduser()
    if not kaynak.is_file():
        return f"Dosya bulunamadı: {kaynak.name}", True
    gecici = Path(tempfile.mkdtemp(prefix="kvm-mcp-"))
    try:
        r = T.isle(kaynak, cikis=gecici)
        T.gunluk_yaz(kaynak, r)
        bas, _, ayrinti = T._sonuc_ozeti(r)
        ust = [f"Kişisel Veri Maskeleme {T.SURUM} · {kaynak.name} · {bas}"]
        ust += [a for a in ayrinti if not a.startswith("Temiz kopya:")]
        if r["durum"] not in ("tamam", "kismi"):
            if r["durum"] == "kirmizi":
                ust.append("Maskeli metin verilmedi. Asıl belgeyi başka yoldan okuma ya da metnini çıkarma.")
            return "\n".join(ust), True
        parcalar = []
        for c in r.get("cikti", []):
            metin = T.onizleme_metni(c)
            parcalar.append(metin if len(r["cikti"]) == 1 else f"=== {Path(c).name} ===\n{metin}")
        return "\n".join(ust) + "\n\n" + "\n\n".join(parcalar) + "\n\n" + UYARI, False
    finally:
        shutil.rmtree(gecici, ignore_errors=True)


def yanit(istek: dict):
    """Tek JSON-RPC isteğine yanıt (bildirimde None)."""
    yontem, kimlik = istek.get("method"), istek.get("id")
    if kimlik is None:
        return None
    if yontem == "initialize":
        surum = istek.get("params", {}).get("protocolVersion") or PROTOKOL
        sonuc = {"protocolVersion": surum, "capabilities": {"tools": {}},
                 "serverInfo": {"name": "kisisel-veri-maskeleme", "version": _surum()}}
    elif yontem == "ping":
        sonuc = {}
    elif yontem == "tools/list":
        sonuc = {"tools": [ARAC]}
    elif yontem == "tools/call":
        p = istek.get("params", {})
        yol = (p.get("arguments") or {}).get("yol")
        if p.get("name") != ARAC["name"]:
            return {"jsonrpc": "2.0", "id": kimlik, "error": {"code": -32602, "message": "bilinmeyen araç"}}
        if not isinstance(yol, str) or not yol.strip():
            metin, hata = "yol yazılmadı", True
        else:
            try:
                metin, hata = maskeli_oku(yol)
            except Exception as e:          # ileti hatanın yalnız türünü taşır (içerik sızmasın)
                metin, hata = f"beklenmeyen hata: {e.__class__.__name__}", True
        sonuc = {"content": [{"type": "text", "text": metin}], "isError": hata}
    else:
        return {"jsonrpc": "2.0", "id": kimlik, "error": {"code": -32601, "message": f"yöntem yok: {yontem}"}}
    return {"jsonrpc": "2.0", "id": kimlik, "result": sonuc}


def _surum() -> str:
    import re
    m = re.search(r'^SURUM = "([^"]+)"', (PROG / "tarama.py").read_text(encoding="utf-8"), re.M)
    return m.group(1) if m else "?"


def calistir(giris=None, cikis=None) -> None:
    giris = giris or sys.stdin.buffer
    cikis = cikis or sys.stdout.buffer
    for satir in giris:
        if not satir.strip():
            continue
        try:
            istek = json.loads(satir)
        except ValueError:
            y = {"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": "çözümlenemeyen ileti"}}
        else:
            # motorun ekrana yazdığı her şey stderr'e gider: stdout yalnız protokolündür
            with contextlib.redirect_stdout(sys.stderr):
                y = yanit(istek) if isinstance(istek, dict) else None
        if y is not None:
            cikis.write((json.dumps(y, ensure_ascii=False) + "\n").encode("utf-8"))
            cikis.flush()


if __name__ == "__main__":
    calistir()
