"""
Kişisel Veri Maskeleme yerel MCP sunucusu: belgeyi bu bilgisayarda maskeler, yapay zekâ aracına yalnız maskeli metni verir
- Kaynak: masaüstü programının kendi motoru (tarama.isle, tarama.onizleme_metni); ayrı kural yoktur, sonuç pencereyle aynıdır
- Çıktı: MCP stdio (JSON-RPC 2.0, satır başına bir ileti). Araç: maskeli_oku(yol). Ağ bağlantısı açmaz, ek kütüphane istemez
- Kullanım: python -I eklenti/sunucu.py   (Claude Code eklentisi .mcp.json ile kendisi başlatır)
Son güncelleme: 2026-12-22 (bozuk istek sunucuyu düşürmez; tanım yalnız okunabilen türleri sayar)
"""
import contextlib
import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

PROG = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROG))

PROTOKOL = "2025-06-18"
ARAC = {
    "name": "maskeli_oku",
    "description": (
        "Bilgisayardaki bir belgeyi (PDF, Word, Excel, PowerPoint, UDF, CSV, metin, fotoğraf; zip ve e-Yazışma "
        "paketi içindeki ve bir dosyada base64 ile taşınan belgeler dâhil) kişisel verileri maskelenmiş olarak okur. Maskeleme bu bilgisayarda yapılır; asıl belge okunmaz ve dışarı gönderilmez. Özel "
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


def _tek_belge(T, kaynak: Path, ad: str, gecici: Path) -> tuple:
    """Tek belgenin (başlık satırları, maskeli metin parçaları); metin verilmediyse parça listesi boştur."""
    r = T.isle(kaynak, cikis=gecici)
    T.gunluk_yaz(kaynak, r)
    bas, _, ayrinti = T._sonuc_ozeti(r)
    ust = [f"Kişisel Veri Maskeleme {T.SURUM} · {ad} · {bas}"]
    ust += [a for a in ayrinti if not a.startswith("Temiz kopya:")]
    if r["durum"] not in ("tamam", "kismi"):
        if r["durum"] == "kirmizi":
            ust.append("Maskeli metin verilmedi. Asıl belgeyi başka yoldan okuma ya da metnini çıkarma.")
        return ust, []
    cikti = r.get("cikti", [])
    return ust, [T.onizleme_metni(c) if len(cikti) == 1 else f"=== {Path(c).name} ===\n{T.onizleme_metni(c)}"
                 for c in cikti]


def maskeli_oku(yol: str) -> tuple:
    """(metin, hata_mi). Asıl belgenin içeriği hiçbir durumda dönmez; yalnız maskeli kopya ya da sebep döner.
    Zip ve e-Yazışma paketi (.eyp) masaüstü programındaki gibi belgelerine açılır, her belge ayrı maskelenir
    (13.12.2026: paket doğrudan isle()'ye gidiyor ve her seferinde "açılamadı" diye reddediliyordu).
    Belge olmayan dosyada (.json gibi; .txt ve .csv dâhil) base64 ile taşınan belge varsa bu belgeler çözülüp ayrı ayrı
    maskelenir (14.12.2026)."""
    T = _motor()
    kaynak = Path(yol).expanduser()
    if not kaynak.is_file():
        return f"Dosya bulunamadı: {kaynak.name}", True
    T.gecici_artiklari_temizle()            # zorla kapatılmış önceki oturumdan kalanlar (bir saatten eski)
    gecici = Path(tempfile.mkdtemp(prefix="kvm-mcp-"))
    try:
        uz = kaynak.suffix.lower()
        belgeler = (T.dosyalari_ac([str(kaynak)]) if uz in T.ARSIVLER
                    else [] if uz in set(T.TURLER) - {".txt", ".csv"} else T.b64_ac(kaynak))
        notlar = [f"İşlenmeyen: {n}" for n in getattr(belgeler, "notlar", [])]      # açılmayan ek sessiz kalmaz
        belgeler = belgeler or [str(kaynak)]
        if len(belgeler) == 1 and Path(belgeler[0]) == kaynak:
            ust, parcalar = _tek_belge(T, kaynak, kaynak.name, gecici)
            ust += notlar
            if not parcalar:
                return "\n".join(ust), True
            return "\n".join(ust) + "\n\n" + "\n\n".join(parcalar) + "\n\n" + UYARI, False
        bolumler, metinli = [f"Kişisel Veri Maskeleme {T.SURUM} · {kaynak.name} · {len(belgeler)} dosya açıldı, "
                             "her biri ayrı maskelendi", *notlar], 0
        for sira, b in enumerate(belgeler, 1):
            ic = Path(b).name.split("__", 1)[-1]
            ust, parcalar = _tek_belge(T, Path(b), f"{sira}/{len(belgeler)} {Path(ic).suffix or 'uzantısız'}",
                                       gecici)
            metinli += bool(parcalar)
            bolumler.append("\n".join(ust) + ("\n\n" + "\n\n".join(parcalar) if parcalar else ""))
        return "\n\n".join(bolumler) + ("\n\n" + UYARI if metinli else ""), not metinli
    finally:
        shutil.rmtree(gecici, ignore_errors=True)


def _hata(kimlik, kod: int, ileti: str) -> dict:
    return {"jsonrpc": "2.0", "id": kimlik, "error": {"code": kod, "message": ileti}}


def yanit(istek: dict):
    """Tek JSON-RPC isteğine yanıt (bildirimde None)."""
    yontem, kimlik = istek.get("method"), istek.get("id")
    if kimlik is None:
        return None
    p = istek.get("params", {})
    if not isinstance(p, dict):
        return _hata(kimlik, -32602, "params bir nesne olmalı")
    if yontem == "initialize":
        surum = p.get("protocolVersion") or PROTOKOL
        sonuc = {"protocolVersion": surum, "capabilities": {"tools": {}},
                 "serverInfo": {"name": "kisisel-veri-maskeleme", "version": _surum()}}
    elif yontem == "ping":
        sonuc = {}
    elif yontem == "tools/list":
        sonuc = {"tools": [ARAC]}
    elif yontem == "tools/call":
        if p.get("name") != ARAC["name"]:
            return _hata(kimlik, -32602, "bilinmeyen araç")
        girdi = p.get("arguments") or {}
        if not isinstance(girdi, dict):
            return _hata(kimlik, -32602, "arguments bir nesne olmalı")
        yol = girdi.get("yol")
        if not isinstance(yol, str) or not yol.strip():
            metin, hata = "yol yazılmadı", True
        else:
            try:
                metin, hata = maskeli_oku(yol)
            except ImportError as e:        # bu yorumlayıcıda paket yok: kurulum bittiyse kurulu ortama devredilir
                metin, hata = _devret(yol) or (
                    f"Kişisel Veri Maskeleme kurulumu tamamlanmadı (eksik paket: {e.name or '?'}). İlk kurulum "
                    "kendiliğinden başlar ve arka planda birkaç dakika sürer (Python 3.11 ya da üstü gerekir); bitince "
                    "araç yeniden çağrılır. "
                    "Belgeyi başka yoldan okuma, kullanıcıya bildir.", True)
            except Exception as e:          # ileti hatanın yalnız türünü taşır (içerik sızmasın)
                metin, hata = f"beklenmeyen hata: {e.__class__.__name__}", True
        sonuc = {"content": [{"type": "text", "text": metin}], "isError": hata}
    else:
        return _hata(kimlik, -32601, f"yöntem yok: {yontem}")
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
            y = _hata(None, -32700, "çözümlenemeyen ileti")
        else:
            # motorun ekrana yazdığı her şey stderr'e gider: stdout yalnız protokolündür
            with contextlib.redirect_stdout(sys.stderr):
                try:
                    y = yanit(istek) if isinstance(istek, dict) else None
                except Exception as e:      # tek bozuk istek sunucuyu düşürmez; ileti hatanın yalnız türünü taşır
                    y = _hata(istek.get("id"), -32603, f"iç hata: {e.__class__.__name__}")
        if y is not None:
            cikis.write((json.dumps(y, ensure_ascii=False) + "\n").encode("utf-8"))
            cikis.flush()


def _paket_sunucusu():
    """KISISEL_VERI_MASKELEME_PYTHON masaüstü paketinin Python'unu gösteriyorsa (yorumlayıcı, paketin sunucu.py'si).
    Paketin kendi motoru çalışır: yazı tanıma programı ve modelleri yalnız pakettedir."""
    py = Path(os.environ.get("KISISEL_VERI_MASKELEME_PYTHON") or "")
    paket = py.parent.parent / "eklenti" / "sunucu.py"           # program/python/python.exe → program/eklenti
    if py.is_file() and paket.is_file() and paket.resolve() != Path(__file__).resolve():
        return py, paket
    return None


def _kurulu_python():
    """İlk kurulumun kaydettiği, paketleri taşıyan yorumlayıcı; bu süreçten farklıysa onu döner, yoksa None."""
    if os.environ.get("KISISEL_VERI_MASKELEME_ALT"):
        return None
    try:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        import kur
        p = kur.calisma_python()
    except Exception:
        return None
    if p is None or Path(p).resolve() == Path(sys.executable).resolve():
        return None
    return p


def _devret(yol: str):
    """Kurulum bu süreç açıldıktan sonra bittiyse tek çağrıyı kurulu ortamda çalıştırır: (metin, hata_mi) ya da None."""
    p = _kurulu_python()
    if p is None:
        return None
    istek = {"jsonrpc": "2.0", "id": 1, "method": "tools/call", "params": {"name": ARAC["name"], "arguments": {"yol": yol}}}
    try:
        r = subprocess.run([str(p), "-E", str(Path(__file__).resolve())], input=json.dumps(istek).encode("utf-8") + b"\n",
                           capture_output=True, timeout=900, env={**os.environ, "KISISEL_VERI_MASKELEME_ALT": "1"})
        sonuc = json.loads(r.stdout.decode("utf-8").strip().splitlines()[-1])["result"]
        return sonuc["content"][0]["text"], bool(sonuc.get("isError"))
    except Exception:
        return None


def _ilk_kurulum() -> None:
    """Paketler hiçbir yorumlayıcıda yoksa kurulumu başlatır (oturum kancası olmayan araçlarda tek başlatıcı budur)."""
    try:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        import kur
        kur.sunucu_acilisi()
    except Exception:
        pass


if __name__ == "__main__":
    # Araç sunucuyu sistem Python'uyla başlatır; paketler masaüstü paketinde ya da eklentinin kendi ortamındadır
    _alt = os.environ.get("KISISEL_VERI_MASKELEME_ALT")
    _hedef = None if _alt else _paket_sunucusu()
    if not _alt and not _hedef:
        _ilk_kurulum()
        if _kurulu_python():
            _hedef = (_kurulu_python(), Path(__file__).resolve())
    if _hedef:
        sys.exit(subprocess.run([str(_hedef[0]), "-E", str(_hedef[1])],
                                env={**os.environ, "KISISEL_VERI_MASKELEME_ALT": "1"}).returncode)
    calistir()
