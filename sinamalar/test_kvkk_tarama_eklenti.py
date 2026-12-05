"""
Kişisel Veri Maskeleme Claude Code eklentisi sınaması: kanca asıl belgeyi durdurur mu, MCP aracı masaüstü programıyla
aynı maskeli metni verir mi, KIRMIZI belgede metin sızar mı
- Kaynak: ornek_uret.py uydurma belgeleri ve elle kurulan kanca girdileri; gerçek kişi verisi YOK
- Çıktı: pytest sonucu; yazım yalnız tmp_path altında. MCP sunucusu ayrı süreçte, gerçek stdio ile sınanır

Kullanım:
    python -m pytest sinamalar/test_kvkk_tarama_eklenti.py -q

Son güncelleme: 2026-11-28
"""
import json
import os
import subprocess
import sys
from pathlib import Path

import pytest

KOK = Path(__file__).resolve().parents[2]
_ACIK = Path(__file__).resolve().parents[1]
PROG = _ACIK if (_ACIK / "tarama.py").is_file() else KOK / "tools" / "kvkk-tarama"
AYAR = str(Path(__file__).resolve().parent / "veri" / "kvkk-tarama-ayar")
os.environ["KVKK_TARAMA_AYAR"] = AYAR
sys.path.insert(0, str(PROG))
sys.path.insert(0, str(PROG / "eklenti"))
import kanca  # noqa: E402
import tarama as m  # noqa: E402


def _kanca(girdi: dict, **ortam):
    """Kancayı Claude Code'un çağırdığı gibi ayrı süreçte çalıştırır: (stdout JSON ya da None, çıkış kodu)."""
    env = {**os.environ, **ortam}
    p = subprocess.run([sys.executable, "-I", str(PROG / "eklenti" / "kanca.py")], input=json.dumps(girdi).encode(),
                       capture_output=True, env=env, timeout=30)
    return (json.loads(p.stdout) if p.stdout.strip() else None), p.returncode


def _ret_mi(cikti) -> bool:
    return bool(cikti) and cikti["hookSpecificOutput"]["permissionDecision"] == "deny"


# ================================================================== kanca
@pytest.mark.parametrize("yol, ret", [
    (r"C:\Belgeler\dilekce.pdf", True), (r"C:\Belgeler\liste.XLSX", True), ("/ev/a/tutanak.docx", True),
    (r"C:\Belgeler\tarama.jpg", True), (r"C:\Belgeler\karar.udf", True), (r"C:\Belgeler\not.txt", False),
    (r"C:\kod\tarama.py", False), (r"C:\kod\README.md", False),
])
def test_kanca_read(yol, ret):
    cikti, kod = _kanca({"hook_event_name": "PreToolUse", "tool_name": "Read", "tool_input": {"file_path": yol}})
    assert kod == 0 and _ret_mi(cikti) is ret
    if ret:
        neden = cikti["hookSpecificOutput"]["permissionDecisionReason"]
        assert "maskeli_oku" in neden and Path(yol.replace("\\", "/")).name in neden


@pytest.mark.parametrize("komut, ret", [
    ('cat "C:/Belgeler/dilekce.docx"', True),
    ("Get-Content C:\\Belgeler\\liste.csv", True),
    ('python -c "import docx; print(docx.Document(\'a.docx\'))"', True),
    ("pdftotext karar.pdf -", True),
    ("ls *.pdf | xargs cat", True),
    ("git show HEAD:belge.pdf", True),
    ("Copy-Item a.pdf b.pdf; type b.pdf", True),
    ('echo x > "rapor.pdf"', True),
    ('python KVKK/tarama.py --konsol --hedef maskeli "ham/dilekce.docx"', False),
    ("ls -la ham/*.pdf", False),
    ('Get-ChildItem "C:\\Belgeler" -Filter *.docx', False),
    ("mv ham/a.pdf arsiv/a.pdf", False),
    ("Get-FileHash .\\Kisisel-Veri-Maskeleme.zip", False),
    ("git status", False),
    ("python -m pytest tests -q", False),
])
def test_kanca_kabuk(komut, ret):
    for arac in ("Bash", "PowerShell"):
        cikti, kod = _kanca({"hook_event_name": "PreToolUse", "tool_name": arac, "tool_input": {"command": komut}})
        assert kod == 0 and _ret_mi(cikti) is ret, (arac, komut, cikti)


def test_kanca_baska_arac_ve_olay_sessiz():
    for girdi in ({"hook_event_name": "PreToolUse", "tool_name": "Glob", "tool_input": {"pattern": "**/*.pdf"}},
                  {"hook_event_name": "PreToolUse", "tool_name": "Write", "tool_input": {"file_path": "a.docx"}},
                  {"hook_event_name": "PostToolUse", "tool_name": "Read", "tool_input": {"file_path": "a.pdf"}}, {}):
        assert _kanca(girdi) == (None, 0)


@pytest.mark.parametrize("ileti, ret", [
    ("@ham/dilekce.pdf dosyasını özetle", True), ('Şunu oku: @"C:/Belge ler/karar.docx"', True),
    ("ham/dilekce.pdf dosyasını maskeleyip özetle", False), ("@README.md dosyasına bak", False),
    ("e-posta adresi ornek@alan.pdf değil", False),
])
def test_kanca_at_anmasi(ileti, ret):
    cikti, kod = _kanca({"hook_event_name": "UserPromptSubmit", "prompt": ileti})
    assert kod == 0 and (bool(cikti) and cikti.get("decision") == "block") is ret, cikti


def test_kanca_ek_uzanti():
    girdi = {"hook_event_name": "PreToolUse", "tool_name": "Read", "tool_input": {"file_path": "C:/ham/not.txt"}}
    assert _kanca(girdi) == (None, 0)
    assert _ret_mi(_kanca(girdi, KISISEL_VERI_MASKELEME_UZANTI=".txt;md")[0])


def test_kanca_bozuk_girdi_acik_birakmaz(monkeypatch):
    """Karar verilemezse araç durur (çıkış 2), sessiz geçiş olmaz."""
    monkeypatch.setattr(kanca, "karar", lambda g: 1 / 0)
    monkeypatch.setattr(sys, "stdin", type("G", (), {"buffer": __import__("io").BytesIO(b'{"a": 1}')})())
    assert kanca.ana() == 2


# ================================================================== MCP sunucusu
class Sunucu:
    def __init__(self):
        self.p = subprocess.Popen([sys.executable, str(PROG / "eklenti" / "sunucu.py")], stdin=subprocess.PIPE,
                                  stdout=subprocess.PIPE, stderr=subprocess.PIPE, env={**os.environ})
        self.no = 0

    def iste(self, yontem, params=None, bildirim=False):
        ileti = {"jsonrpc": "2.0", "method": yontem, **({"params": params} if params is not None else {})}
        if not bildirim:
            self.no += 1
            ileti["id"] = self.no
        self.p.stdin.write((json.dumps(ileti) + "\n").encode())
        self.p.stdin.flush()
        if bildirim:
            return None
        satir = self.p.stdout.readline()
        y = json.loads(satir)                       # stdout'ta protokol dışı satır olursa burada patlar
        assert y["id"] == self.no
        return y

    def kapat(self):
        self.p.stdin.close()
        self.p.wait(timeout=30)
        return self.p.stdout.read()


@pytest.fixture(scope="module")
def sunucu():
    s = Sunucu()
    y = s.iste("initialize", {"protocolVersion": "2025-06-18", "capabilities": {},
                              "clientInfo": {"name": "sinama", "version": "0"}})
    assert y["result"]["serverInfo"]["version"] == m.SURUM and "tools" in y["result"]["capabilities"]
    s.iste("notifications/initialized", bildirim=True)
    yield s
    assert s.kapat() == b""                          # kapanışta stdout'a artık yazılmaz


def test_mcp_arac_listesi(sunucu):
    araclar = sunucu.iste("tools/list")["result"]["tools"]
    assert [a["name"] for a in araclar] == ["maskeli_oku"]
    assert araclar[0]["inputSchema"]["required"] == ["yol"]


def test_mcp_bilinmeyen(sunucu):
    assert sunucu.iste("yok/boyle")["error"]["code"] == -32601
    assert sunucu.iste("tools/call", {"name": "baska", "arguments": {}})["error"]["code"] == -32602
    y = sunucu.iste("tools/call", {"name": "maskeli_oku", "arguments": {"yol": "C:/yok/olmayan.pdf"}})["result"]
    assert y["isError"] and "bulunamadı" in y["content"][0]["text"]


def test_mcp_masaustu_ile_ayni(sunucu, tmp_path):
    """Her uydurma belgede: MCP'nin verdiği metin = masaüstü programının temiz kopyasının metni; KIRMIZI'da metin yok."""
    import ornek_uret
    ornekler = ornek_uret.uret(tmp_path / "ornek")
    for p in ornekler:
        masaustu = m.isle(p, cikis=tmp_path / "temiz" / p.stem)
        y = sunucu.iste("tools/call", {"name": "maskeli_oku", "arguments": {"yol": str(p)}})["result"]
        metin = y["content"][0]["text"]
        assert p.exists()                                                   # asıl belgeye dokunulmaz
        if masaustu["durum"] in ("tamam", "kismi"):
            assert not y["isError"], (p.name, metin[:300])
            for c in masaustu["cikti"]:
                govde = m.onizleme_metni(c)
                assert govde in metin, p.name
        else:
            assert y["isError"], p.name
            assert "\n\n" not in metin.strip()                              # yalnız başlık ve sebep satırları
        if masaustu["durum"] == "kirmizi":
            assert "KIRMIZI" in metin and "verilmedi" in metin
    # ornek 01 ve 02'de bilinen ad ve numaralar MCP metninde de yok
    metinler = {p.name[:2]: sunucu.iste("tools/call", {"name": "maskeli_oku", "arguments": {"yol": str(p)}})["result"]
                ["content"][0]["text"] for p in ornekler}
    assert "TAŞDEMİR" not in metinler["01"] and "0532" not in metinler["01"]
    assert "YILDIRIM" not in metinler["02"] and "%40" not in metinler["02"]
    assert "ARSLANTAŞ" not in metinler["03"] and "ARSLANTAŞ" not in metinler["10"]
    assert not list(Path(os.environ.get("TEMP", tmp_path)).glob("kvm-mcp-*"))  # geçici kopya bırakılmaz


def test_mcp_cozumlenemeyen_ileti():
    s = Sunucu()
    s.p.stdin.write(b"{bozuk\n")
    s.p.stdin.flush()
    assert json.loads(s.p.stdout.readline())["error"]["code"] == -32700
    s.kapat()


def test_eklenti_bildirimleri(tmp_path):
    """Paketleyicinin yazdığı plugin.json sürümü programla aynıdır; kanca ve sunucu yolları eklenti kökünden."""
    yol = PROG / "paketle.py"
    if not yol.is_file():                              # açık depoda paketleyici yok; bildirimler dosya olarak gelir
        pytest.skip("paketleyici yok")
    import importlib.util                              # başka sınama sys.modules'a sahte "paketle" koyabilir: dosyadan yüklenir
    spec = importlib.util.spec_from_file_location("paketle_eklenti_sinama", yol)
    paketle = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(paketle)
    paketle.eklenti_bildirimleri(tmp_path)
    e = json.loads((tmp_path / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))
    pz = json.loads((tmp_path / ".claude-plugin" / "marketplace.json").read_text(encoding="utf-8"))
    assert e["version"] == m.SURUM and e["name"] == pz["plugins"][0]["name"] and pz["plugins"][0]["source"] == "./"
    assert e["network"] == {"hosts": []}
    depo = PROG / "depo"
    if depo.is_dir():                                  # geliştirme düzeni; açık depoda dosyalar kökte
        kancalar = json.loads((depo / "hooks" / "hooks.json").read_text(encoding="utf-8"))
        mcp = json.loads((depo / ".mcp.json").read_text(encoding="utf-8"))
        assert kancalar["hooks"]["PreToolUse"][0]["hooks"][0]["args"][-1] == "${CLAUDE_PLUGIN_ROOT}/eklenti/kanca.py"
        assert mcp["mcpServers"]["maskeleme"]["args"] == ["${CLAUDE_PLUGIN_ROOT}/eklenti/sunucu.py"]
        assert (depo / ".claude-plugin" / "icon.png").is_file()
