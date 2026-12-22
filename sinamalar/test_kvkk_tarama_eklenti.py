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
    (r"C:\Belgeler\arsiv.zip", True), (r"C:\Belgeler\Evrak.EYP", True),          # 13.12.2026: paketler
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
    ("unzip -p arsiv.zip", True),                                                     # 13.12.2026: paket içi
    ("unzip -d cikti arsiv.zip", True),
    ("tar -xOf arsiv.zip", True),
    ("python -c \"import zipfile; print(zipfile.ZipFile('Evrak.eyp').read('UstYazi/a.pdf'))\"", True),
    ("Expand-Archive arsiv.zip -DestinationPath cikti", True),
    ("mv arsiv.zip eski/arsiv.zip", False),
])
def test_kanca_kabuk(komut, ret):
    for arac in ("Bash", "PowerShell"):
        cikti, kod = _kanca({"hook_event_name": "PreToolUse", "tool_name": arac, "tool_input": {"command": komut}})
        assert kod == 0 and _ret_mi(cikti) is ret, (arac, komut, cikti)


def _b64_paket(klasor: Path) -> dict:
    """14.12.2026: belgenin base64'ü JSON, satır kırılmalı metin ve veri adresli sayfa içinde (uydurma içerik)."""
    import base64
    import zipfile
    from io import BytesIO
    tampon = BytesIO()
    with zipfile.ZipFile(tampon, "w") as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("word/document.xml", "<w:document/>" + "x" * 400)
    kod = base64.b64encode(tampon.getvalue()).decode()
    klasor.mkdir(parents=True, exist_ok=True)
    yollar = {"json": klasor / "paket.json", "sarili": klasor / "sarili.txt", "kacisli": klasor / "kacis.json",
              "sayfa": klasor / "sayfa.html", "kod": klasor / "ana.py"}
    yollar["json"].write_text(json.dumps([{"ad": "a.docx", "b64": kod}]), encoding="utf-8")
    yollar["sarili"].write_text(base64.encodebytes(tampon.getvalue()).decode(), encoding="utf-8")
    yollar["kacisli"].write_text('{"b64": "' + kod.replace("/", "\\/") + '"}', encoding="utf-8")
    png = base64.b64encode(b"\x89PNG\r\n\x1a\n" + bytes(400)).decode()
    yollar["sayfa"].write_text(f'<img src="data:image/png;base64,{png}">', encoding="utf-8")
    yollar["kod"].write_text("import base64\nprint('merhaba')\n", encoding="utf-8")
    return yollar


def test_kanca_base64_tasiyan_dosya(tmp_path):
    y = _b64_paket(tmp_path)
    for ad, ret in (("json", True), ("sarili", True), ("kacisli", True), ("sayfa", False), ("kod", False)):
        cikti, kod = _kanca({"hook_event_name": "PreToolUse", "tool_name": "Read", "tool_input": {"file_path": str(y[ad])}})
        assert kod == 0 and _ret_mi(cikti) is ret, ad
        if ret:
            neden = cikti["hookSpecificOutput"]["permissionDecisionReason"]
            assert "base64" in neden and "maskeli_oku" in neden
    cikti, _ = _kanca({"hook_event_name": "PreToolUse", "tool_name": "Read", "tool_input": {"file_path": "paket.json"},
                       "cwd": str(tmp_path)})                                 # göreli yol, çalışma klasöründen
    assert _ret_mi(cikti)
    assert kanca.B64_BELGE == m.B64_BELGE                                      # program ve kanca aynı öbeği arar


@pytest.mark.parametrize("komut, sor", [
    ("base64 -d paket.txt > cikti.bin", True), ("cat x | base64 --decode", True),
    ("certutil -decode paket.txt cikti.bin", True), ("certutil.exe /decode a b", True),
    ("python -c \"import base64,json; open('cikti.bin','wb').write(base64.b64decode(json.load(open('p.json'))[0]['b64']))\"", True),
    ("[IO.File]::WriteAllBytes('cikti.bin', [Convert]::FromBase64String((Get-Content p.txt)))", True),
    ("node -e \"Buffer.from(s, 'base64')\"", True), ("openssl base64 -d -in p.txt", True),
    ("git status", False), ("echo base64", False), ("ls b64decode_notlar", False), ("base64 a.txt", False),
])
def test_kanca_base64_cozme_sorulur(komut, sor):
    for arac in ("Bash", "PowerShell"):
        cikti, kod = _kanca({"hook_event_name": "PreToolUse", "tool_name": arac, "tool_input": {"command": komut}})
        assert kod == 0
        if sor:
            assert cikti["hookSpecificOutput"]["permissionDecision"] == "ask", (arac, komut, cikti)
            assert "base64" in cikti["hookSpecificOutput"]["permissionDecisionReason"]
        else:
            assert cikti is None, (arac, komut, cikti)
    belge, _ = _kanca({"hook_event_name": "PreToolUse", "tool_name": "Bash",
                       "tool_input": {"command": "base64 -d p.txt > a.pdf; cat a.pdf"}})
    assert _ret_mi(belge)                                                     # belge anılırsa soru değil ret


def test_programin_actigi_her_tur_kancada():
    """13.12.2026: .eyp programa eklenip kancaya eklenmemişti. Programın açtığı her tür kanca listesinde olmalı;
    .txt bilerek dışarıdadır (kod ve not dosyaları okunabilsin)."""
    assert (set(m.TURLER) | set(m.ARSIVLER)) - kanca.UZANTILAR == {".txt"}


def test_kanca_baska_arac_ve_olay_sessiz():
    for girdi in ({"hook_event_name": "PreToolUse", "tool_name": "Glob", "tool_input": {"pattern": "**/*.pdf"}},
                  {"hook_event_name": "PreToolUse", "tool_name": "Write", "tool_input": {"file_path": "a.docx"}},
                  {"hook_event_name": "PostToolUse", "tool_name": "Read", "tool_input": {"file_path": "a.pdf"}}, {}):
        assert _kanca(girdi) == (None, 0)


@pytest.mark.parametrize("ileti, ret", [
    ("@ham/dilekce.pdf dosyasını özetle", True), ('Şunu oku: @"C:/Belge ler/karar.docx"', True),
    ("ham/dilekce.pdf dosyasını maskeleyip özetle", False), ("@README.md dosyasına bak", False),
    ("e-posta adresi ornek@alan.pdf değil", False),
    ("@ham/arsiv.zip içindekileri özetle", True), ("@ham/Evrak.eyp yazısını özetle", True),
])
def test_kanca_at_anmasi(ileti, ret):
    cikti, kod = _kanca({"hook_event_name": "UserPromptSubmit", "prompt": ileti})
    assert kod == 0 and (bool(cikti) and cikti.get("decision") == "block") is ret, cikti


def test_kanca_at_uyarisi_iki_yolu_ve_hazir_iletiyi_gosterir():
    """08.12.2026: durdurulan iletinin açıklaması iki kolay yolu ve iletinin @ kaldırılmış hazır hâlini taşır."""
    cikti, _ = _kanca({"hook_event_name": "UserPromptSubmit", "prompt": 'Şunu özetle @ham/dilekce.pdf ve @"C:/Belge ler/karar.docx"'})
    neden = cikti["reason"]
    assert "ileti gönderilmedi" in neden and "1)" in neden and "2)" in neden and "@ işaretini silin" in neden and "masaüstündeki" in neden
    assert neden.endswith('Şunu özetle ham/dilekce.pdf ve "C:/Belge ler/karar.docx"')
    uzun, _ = _kanca({"hook_event_name": "UserPromptSubmit", "prompt": "@ham/dilekce.pdf " + "çok uzun ileti " * 80})
    assert "hazır ileti" not in uzun["reason"] and "2)" in uzun["reason"]


def test_kanca_ek_uzanti():
    girdi = {"hook_event_name": "PreToolUse", "tool_name": "Read", "tool_input": {"file_path": "C:/ham/not.txt"}}
    assert _kanca(girdi) == (None, 0)
    assert _ret_mi(_kanca(girdi, KISISEL_VERI_MASKELEME_UZANTI=".txt;md")[0])


def test_kanca_bozuk_girdi_acik_birakmaz(monkeypatch):
    """Karar verilemezse araç durur (çıkış 2), sessiz geçiş olmaz."""
    monkeypatch.setattr(kanca, "karar", lambda g: 1 / 0)
    monkeypatch.setattr(sys, "stdin", type("G", (), {"buffer": __import__("io").BytesIO(b'{"a": 1}')})())
    assert kanca.ana() == 2


def test_kanca_okunamayan_girdi_acik_birakmaz(monkeypatch):
    """Girdi JSON değilse de araç durur; boş girdi (olay yok) geçer."""
    G = lambda b: type("G", (), {"buffer": __import__("io").BytesIO(b)})()
    monkeypatch.setattr(sys, "stdin", G(b"{bozuk"))
    assert kanca.ana() == 2
    monkeypatch.setattr(sys, "stdin", G(b""))
    assert kanca.ana() == 0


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


def test_mcp_paketleri_acar(sunucu, tmp_path):
    """13.12.2026: zip ve e-Yazışma paketi belge belge maskelenir; iç dosya adı (kişi adı taşıyabilir) metne girmez."""
    import zipfile
    tc, ad = "10000000146", "Hüseyin TAŞDEMİR"                              # uydurma
    zp = tmp_path / "Arsiv.zip"
    with zipfile.ZipFile(zp, "w") as z:
        z.writestr(f"{ad} dilekce.txt", f"Dilekçe. İlgili kişi {ad}, T.C. Kimlik No {tc}.")
        z.writestr("ikinci.txt", "Kişisel veri içermeyen ikinci belge.")
    ep = tmp_path / "Evrak.eyp"
    with zipfile.ZipFile(ep, "w") as z:
        z.writestr("UstYazi/ustyazi.txt", f"Üst yazı. T.C. Kimlik No {tc}.")
        z.writestr("Ekler/ek1.txt", "Ek metni.")
        z.writestr("NihaiOzet/NihaiOzet.xml", f"<imzalayan tc='{tc}'/>")
    for paket in (zp, ep):
        y = sunucu.iste("tools/call", {"name": "maskeli_oku", "arguments": {"yol": str(paket)}})["result"]
        metin = y["content"][0]["text"]
        assert not y["isError"], metin[:400]
        assert "1/2" in metin and "2/2" in metin, metin[:400]
        assert tc not in metin and "TAŞDEMİR" not in metin and "dilekce" not in metin
    bozuk = tmp_path / "bozuk.zip"
    bozuk.write_bytes(b"zip degil")
    y = sunucu.iste("tools/call", {"name": "maskeli_oku", "arguments": {"yol": str(bozuk)}})["result"]
    assert y["isError"] and "zip" in y["content"][0]["text"]


def test_mcp_base64_paketi(sunucu, tmp_path):
    """14.12.2026: JSON içinde base64 ile taşınan belgeler çözülüp belge belge maskelenir."""
    import base64
    import docx
    from io import BytesIO
    tc, ad = "10000000146", "Hüseyin TAŞDEMİR"                              # uydurma
    kodlar = []
    for metin in (f"Dilekçe. İlgili kişi {ad}, T.C. Kimlik No {tc}.", "Kişisel veri içermeyen ikinci belge."):
        d = docx.Document()
        d.add_paragraph(metin)
        t = BytesIO()
        d.save(t)
        kodlar.append(base64.b64encode(t.getvalue()).decode())
    paket = tmp_path / "paket.json"
    paket.write_text(json.dumps([{"ad": f"{ad}.docx", "b64": k} for k in kodlar]), encoding="utf-8")
    y = sunucu.iste("tools/call", {"name": "maskeli_oku", "arguments": {"yol": str(paket)}})["result"]
    metin = y["content"][0]["text"]
    assert not y["isError"], metin[:400]
    assert "1/2" in metin and "2/2" in metin and "ikinci belge" in metin
    assert tc not in metin and "TAŞDEMİR" not in metin
    duz = tmp_path / "duz.txt"
    duz.write_text(f"Base64 yok. T.C. Kimlik No {tc}.", encoding="utf-8")
    y = sunucu.iste("tools/call", {"name": "maskeli_oku", "arguments": {"yol": str(duz)}})["result"]
    assert not y["isError"] and tc not in y["content"][0]["text"]            # base64 yoksa .txt önceki gibi maskelenir
    duz = tmp_path / "duz.json"
    duz.write_text('{"ad": "belge yok"}', encoding="utf-8")
    assert sunucu.iste("tools/call", {"name": "maskeli_oku", "arguments": {"yol": str(duz)}})["result"]["isError"]


def test_mcp_cozumlenemeyen_ileti():
    s = Sunucu()
    s.p.stdin.write(b"{bozuk\n")
    s.p.stdin.flush()
    assert json.loads(s.p.stdout.readline())["error"]["code"] == -32700
    s.kapat()


def test_claude_desktop_paketi_bildirimi():
    """.mcpb bildirimi: zorunlu alanlar tam, sunucu paketin kendi Python'uyla ve yalıtık başlar, araç adı sunucuyla aynı."""
    yol = PROG / "paketle.py"
    if not yol.is_file():
        pytest.skip("paketleyici yok")
    import importlib.util
    spec = importlib.util.spec_from_file_location("paketle_mcpb_sinama", yol)
    paketle = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(paketle)
    b = paketle.mcpb_bildirimi("1.2.3")
    assert {"manifest_version", "name", "version", "description", "author", "server"} <= set(b)
    assert b["version"] == "1.2.3" and b["author"]["name"] and b["license"] == "MIT"
    c = b["server"]["mcp_config"]
    assert c["command"] == "${__dirname}/python/python.exe"            # sistemdeki Python'a güvenilmez
    assert c["args"] == ["-I", "${__dirname}/" + b["server"]["entry_point"]]
    assert c["env"] == {"KISISEL_VERI_MASKELEME_KURULUM": "0"}         # paket hiçbir şey indirmez
    assert (PROG / b["server"]["entry_point"]).is_file()
    assert [t["name"] for t in b["tools"]] == ["maskeli_oku"]
    assert b["compatibility"]["platforms"] == ["win32"]                 # içindeki Python Windows içindir
    assert "anonim" in b["long_description"] and "KVKK uyumu sağlamaz" in b["long_description"]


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
    assert e["network"] == {"hosts": ["pypi.org", "files.pythonhosted.org"]}     # yalnız ilk kurulumun pip adresleri
    depo = PROG / "depo"
    if depo.is_dir():                                  # geliştirme düzeni; açık depoda dosyalar kökte
        # kökte hooks/hooks.json YOK: o yolu Gemini CLI de okur, Claude Code olaylarını tanımaz ve her açılışta uyarır
        assert not (depo / "hooks").exists() and e["hooks"] == "./.claude-plugin/hooks.json"
        kancalar = json.loads((depo / ".claude-plugin" / "hooks.json").read_text(encoding="utf-8"))
        mcp = json.loads((depo / ".mcp.json").read_text(encoding="utf-8"))
        for olay, kip in (("SessionStart", "kur"), ("PreToolUse", "kanca"), ("UserPromptSubmit", "kanca")):
            k = kancalar["hooks"][olay][0]["hooks"][0]
            assert k["shell"] == "bash" and k["command"] == f'bash "${{CLAUDE_PLUGIN_ROOT}}/eklenti/baslat.sh" {kip}'
        assert mcp["mcpServers"]["maskeleme"]["args"] == ["${CLAUDE_PLUGIN_ROOT}/eklenti/sunucu.py"]
        assert (depo / ".claude-plugin" / "icon.png").is_file()
        assert "*.sh text eol=lf" in (depo / ".gitattributes").read_text(encoding="utf-8")
    g = json.loads((tmp_path / "gemini-extension.json").read_text(encoding="utf-8"))
    assert g["version"] == m.SURUM and g["name"] == e["name"] and g["contextFileName"] == "GEMINI.md"
    assert g["mcpServers"]["maskeleme"] == {"command": "python", "args": ["${extensionPath}/eklenti/sunucu.py"]}
    cx = json.loads((tmp_path / ".codex-plugin" / "plugin.json").read_text(encoding="utf-8"))
    assert cx["version"] == m.SURUM and cx["name"] == e["name"]
    assert cx["hooks"] == "./.codex-plugin/hooks.json" and cx["mcpServers"] == "./.codex-plugin/mcp.json"
    cr = json.loads((tmp_path / ".cursor-plugin" / "plugin.json").read_text(encoding="utf-8"))
    crp = json.loads((tmp_path / ".cursor-plugin" / "marketplace.json").read_text(encoding="utf-8"))
    assert cr["version"] == m.SURUM and cr["name"] == e["name"] == crp["plugins"][0]["name"]
    # Cursor şeması bilinmeyen üst alanı reddeder (additionalProperties: false)
    assert set(cr) <= {"name", "displayName", "description", "version", "author", "license", "keywords", "rules",
                       "mcpServers", "hooks", "logo", "homepage", "repository", "category", "tags"}
    assert cr["rules"] == "./rules/" and cr["mcpServers"] == "./.cursor-plugin/mcp.json"


def _depo_dosyasi(*parca):
    for kok in (PROG / "depo", PROG):                  # geliştirme düzeni / açık depo
        if (kok.joinpath(*parca)).is_file():
            return kok.joinpath(*parca)
    pytest.skip("dosya yok: " + "/".join(parca))


def test_codex_kancalari_kapali_kalir():
    """Codex kancası çalışamazsa (Python yok, betik bozuk) araç çağrısı durur: her kancada onFailure block bulunur.
    Windows'ta Codex kancayı cmd.exe ile çalıştırır; bash satırı orada geçmez, ayrı komut verilir."""
    d = json.loads(_depo_dosyasi(".codex-plugin", "hooks.json").read_text(encoding="utf-8"))
    assert set(d) <= {"description", "hooks"}              # Codex bilinmeyen üst alanı reddeder
    assert set(d["hooks"]) == {"PreToolUse", "UserPromptSubmit"}
    assert d["hooks"]["PreToolUse"][0]["matcher"] == "Bash"
    for olay in d["hooks"].values():
        for k in olay[0]["hooks"]:
            assert k["type"] == "command" and k["onFailure"] == "block"
            assert k["command"] == 'bash "${PLUGIN_ROOT}/eklenti/baslat.sh" kanca'
            assert k["commandWindows"] == 'python -I "%PLUGIN_ROOT%\\eklenti\\kanca.py"'
    # Codex yerel araç dosyasında değişken açmaz; göreli cwd eklenti köküne çözülür
    mcp = json.loads(_depo_dosyasi(".codex-plugin", "mcp.json").read_text(encoding="utf-8"))
    assert mcp["mcpServers"]["maskeleme"] == {"command": "python", "args": ["eklenti/sunucu.py"], "cwd": "."}


def test_codex_kanca_girdisi_kancada_durur():
    """Codex kabuk aracını kancaya Bash adıyla ve {"command": ...} girdisiyle verir; kanca aynı kararı üretir."""
    metin, kod = kanca.karar({"hook_event_name": "PreToolUse", "tool_name": "Bash", "turn_id": "t1",
                              "tool_input": {"command": "cat ham/dilekce.pdf"}})
    assert kod == 0 and json.loads(metin)["hookSpecificOutput"]["permissionDecision"] == "deny"
    assert kanca.karar({"hook_event_name": "PreToolUse", "tool_name": "Bash",
                        "tool_input": {"command": "ls ham"}}) == (None, 0)
    assert kanca.karar({"hook_event_name": "PreToolUse", "tool_name": "apply_patch", "tool_input": {}}) == (None, 0)


def test_cursor_kurali_ve_araci():
    kural = _depo_dosyasi("rules", "kisisel-veri-maskeleme.mdc").read_text(encoding="utf-8")
    assert kural.startswith("---\n") and "alwaysApply: true" in kural.split("---")[1] and "maskeli_oku" in kural
    mcp = json.loads(_depo_dosyasi(".cursor-plugin", "mcp.json").read_text(encoding="utf-8"))
    assert mcp["mcpServers"]["maskeleme"]["args"] == ["${CURSOR_PLUGIN_ROOT}/eklenti/sunucu.py"]


def _gemini_kurallari():
    import tomllib
    for kok in (PROG / "depo", PROG):                  # geliştirme düzeni / açık depo
        yol = kok / "policies" / "kisisel-veri-maskeleme.toml"
        if yol.is_file():
            assert (kok / "GEMINI.md").is_file()
            return tomllib.loads(yol.read_text(encoding="utf-8"))["rule"]
    pytest.skip("Gemini ilke dosyası yok")


def test_gemini_ilkesi_kancayla_ayni_uzantilari_korur():
    """Gemini CLI'de kapıyı ilke motoru tutar (Python gerekmez): uzantı listesi kancadakiyle aynı olmalı."""
    import re
    okuma, kabuk, coz = _gemini_kurallari()
    assert coz["toolName"] == "run_shell_command" and coz["decision"] == "ask_user"
    assert "(?=" not in coz["argsPattern"] and "(?<" not in coz["argsPattern"]
    assert okuma["toolName"] == ["read_file", "read_many_files"] and okuma["decision"] == "deny"
    assert kabuk["toolName"] == "run_shell_command" and kabuk["decision"] == "ask_user"
    for kural in (okuma, kabuk):
        uz = {"." + u for u in re.search(r"\(\?:([a-z0-9|]+)\)", kural["argsPattern"]).group(1).split("|")}
        assert uz == kanca.UZANTILAR
        assert "(?=" not in kural["argsPattern"] and "(?!" not in kural["argsPattern"]      # RE2: ileri bakış yok


@pytest.mark.parametrize("arac,girdi,durur", [
    ("okuma", {"file_path": "C:\\ham\\Dilekce.PDF"}, True),
    ("okuma", {"include": ["ham/*.docx"]}, True),
    ("okuma", {"file_path": "src/ana.py"}, False),
    ("kabuk", {"command": "cat ham/a.pdf"}, True),
    ("kabuk", {"command": "type b.xlsx | more"}, True),
    ("kabuk", {"command": "ls src/pdfium"}, False),
    ("okuma", {"file_path": "ham/arsiv.zip"}, True),
    ("kabuk", {"command": "unzip -p ham/Evrak.eyp"}, True),
    ("coz", {"command": "base64 -d paket.txt > a.pdf"}, True),                            # 14.12.2026
    ("coz", {"command": "certutil -decode p.txt a.pdf"}, True),
    ("coz", {"command": "python -c \"import base64; base64.b64decode(s)\""}, True),
    ("coz", {"command": "base64 a.txt"}, False),
    ("coz", {"command": "git status"}, False),
])
def test_gemini_ilkesi_ornekler(arac, girdi, durur):
    """Kural, Gemini'nin argümanları çevirdiği biçimde sınanır: üst düzey her argümanın başında \\x00 bulunur."""
    import re
    kurallar = dict(zip(("okuma", "kabuk", "coz"), _gemini_kurallari()))
    metin = "{" + ",".join("\x00" + json.dumps(k) + ":" + json.dumps(v, separators=(",", ":"))
                           for k, v in girdi.items()) + "}"
    assert bool(re.search(kurallar[arac]["argsPattern"], metin)) is durur


# ================================================================== başlatıcı ve ilk kurulum
import shutil  # noqa: E402

import kur  # noqa: E402


def _bash():
    for aday in (shutil.which("bash"), r"C:\Program Files\Git\bin\bash.exe"):
        if aday and Path(aday).is_file():
            return aday
    pytest.skip("bash yok")


def _baslat(kip: str, girdi: dict, tmp_path, python=None):
    """baslat.sh'i Claude Code gibi çalıştırır. python=None: yol yalnız bash araçlarını içerir, Python yoktur."""
    bash = _bash()
    env = {k: v for k, v in os.environ.items() if not k.startswith(("KISISEL_VERI_MASKELEME", "PYTHON"))}
    env["CLAUDE_PLUGIN_DATA"] = str(tmp_path / "veri")
    araclar = Path(bash).resolve().parents[1] / "usr" / "bin"
    env["PATH"] = str(araclar) if araclar.is_dir() else "/usr/bin:/bin"
    if python:
        env["KISISEL_VERI_MASKELEME_PYTHON"] = python
    p = subprocess.run([bash, str(PROG / "eklenti" / "baslat.sh"), kip], input=json.dumps(girdi).encode(),
                       capture_output=True, env=env, timeout=60)
    return (json.loads(p.stdout) if p.stdout.strip() else None), p.returncode


def test_baslatici_lf_satir_sonu():
    """CRLF'li bash betiği çalışmaz ve kanca açık kalırdı."""
    assert b"\r\n" not in (PROG / "eklenti" / "baslat.sh").read_bytes()


@pytest.mark.parametrize("girdi, ret", [
    ({"hook_event_name": "PreToolUse", "tool_name": "Read", "tool_input": {"file_path": r"C:\B\dilekce.pdf"}}, True),
    ({"hook_event_name": "PreToolUse", "tool_name": "Bash", "tool_input": {"command": "cat 'a b/liste.XLSX'"}}, True),
    ({"hook_event_name": "PreToolUse", "tool_name": "Read", "tool_input": {"file_path": r"C:\B\not.txt"}}, False),
    ({"hook_event_name": "PreToolUse", "tool_name": "Edit", "tool_input": {"file_path": r"C:\B\a.pdf"}}, False),
    ({"hook_event_name": "UserPromptSubmit", "prompt": "şunu özetle @belgeler/karar.docx"}, True),
    ({"hook_event_name": "UserPromptSubmit", "prompt": "a@b.com adresine yaz"}, False),
])
def test_python_yokken_belge_acilmaz(girdi, ret, tmp_path):
    """Python bulunamazsa kapı açık kalmaz: belge uzantılı okuma ve @ anması bash içinde durdurulur."""
    cikti, kod = _baslat("kanca", girdi, tmp_path)
    assert kod == 0
    if not ret:
        assert cikti is None
    elif girdi["hook_event_name"] == "UserPromptSubmit":
        assert cikti["decision"] == "block" and "Python" in cikti["reason"]
    else:
        h = cikti["hookSpecificOutput"]
        assert h["permissionDecision"] == "deny" and "python.org" in h["permissionDecisionReason"]


def test_python_yokken_oturum_iletisi(tmp_path):
    cikti, kod = _baslat("kur", {"hook_event_name": "SessionStart"}, tmp_path)
    assert kod == 0 and "Python 3.11" in cikti["systemMessage"]


def test_python_varken_kanca_calisir(tmp_path):
    girdi = {"hook_event_name": "PreToolUse", "tool_name": "Read", "tool_input": {"file_path": r"C:\B\dilekce.pdf"}}
    cikti, kod = _baslat("kanca", girdi, tmp_path, python=sys.executable)
    assert kod == 0 and _ret_mi(cikti) and "maskeli_oku" in cikti["hookSpecificOutput"]["permissionDecisionReason"]
    girdi["tool_input"]["file_path"] = r"C:\B\not.txt"
    assert _baslat("kanca", girdi, tmp_path, python=sys.executable)[0] is None


def test_gereksinimler_calisma_bolumu():
    """İlk kurulum yalnız motorun paketlerini kurar; sınama paketleri kurulmaz."""
    g = kur.gereksinimler()
    adlar = {s.split(">")[0].split("<")[0].split("=")[0].strip().lower() for s in g}
    assert {"pypdfium2", "pillow", "numpy", "opencv-python-headless", "openpyxl", "python-docx", "lxml",
            "onnxruntime"} == adlar
    assert len(kur.MODULLER) == len(adlar)


@pytest.fixture
def kur_ortami(tmp_path, monkeypatch):
    v = tmp_path / "veri"
    for ad, deger in (("VERI", v), ("ORTAM", v / "ortam"), ("DURUM", v / "durum.json"), ("GUNLUK", v / "kurulum.log"),
                      ("KILIT", v / "kurulum.kilit")):
        monkeypatch.setattr(kur, ad, deger)
    monkeypatch.delenv("KISISEL_VERI_MASKELEME_KURULUM", raising=False)
    monkeypatch.delenv("KISISEL_VERI_MASKELEME_PYTHON", raising=False)
    baslatilan = []
    monkeypatch.setattr(kur, "arka_plan_baslat", lambda: (v.mkdir(parents=True, exist_ok=True),
                                                         kur.KILIT.write_text("1"), baslatilan.append(1)))
    return v, baslatilan


def _ileti(capsys) -> str:
    out = capsys.readouterr().out.strip()
    return json.loads(out)["systemMessage"] if out else ""


def test_kurulu_python_varsa_sessiz(kur_ortami, capsys):
    """Bu sınamayı koşan Python motor paketlerini taşır: kurulum başlamaz, yorumlayıcı kaydedilir."""
    v, baslatilan = kur_ortami
    assert kur.oturum_acilisi() == 0 and _ileti(capsys) == "" and not baslatilan
    assert Path(kur.calisma_python()).resolve() == Path(sys.executable).resolve()


def test_paket_yoksa_kurulum_baslar_ve_tekrarlanmaz(kur_ortami, capsys, monkeypatch):
    v, baslatilan = kur_ortami
    monkeypatch.setattr(kur, "paketler_var_mi", lambda p: False)
    kur.oturum_acilisi()
    assert "ilk kurulum başladı" in _ileti(capsys) and baslatilan == [1]
    kur.oturum_acilisi()                                  # kurulum sürerken ikinci oturum yeniden başlatmaz
    assert "sürüyor" in _ileti(capsys) and baslatilan == [1]


def test_kurulum_kapali_ve_onceki_hata(kur_ortami, capsys, monkeypatch):
    v, baslatilan = kur_ortami
    monkeypatch.setattr(kur, "paketler_var_mi", lambda p: False)
    monkeypatch.setenv("KISISEL_VERI_MASKELEME_KURULUM", "0")
    kur.oturum_acilisi()
    assert "kapalı" in _ileti(capsys) and not baslatilan
    monkeypatch.delenv("KISISEL_VERI_MASKELEME_KURULUM")
    v.mkdir(parents=True, exist_ok=True)
    kur.DURUM.write_text(json.dumps({"hata": "CalledProcessError", "ozet": kur.gereksinim_ozeti()}), encoding="utf-8")
    kur.oturum_acilisi()
    assert "başarısız" in _ileti(capsys) and baslatilan == [1]


def test_gereksinim_degisince_kayit_gecersiz(kur_ortami):
    v, _ = kur_ortami
    v.mkdir(parents=True, exist_ok=True)
    kur.DURUM.write_text(json.dumps({"python": sys.executable, "ozet": "eski"}), encoding="utf-8")
    assert kur.calisma_python() is None


def test_masaustu_paketi_python_u_paketin_sunucusunu_calistirir(tmp_path, monkeypatch):
    """Paketteki Python gösterilince paketin kendi sunucusu çalışır (yazı tanıma yalnız pakettedir)."""
    import sunucu
    prog = tmp_path / "Kisisel Veri Maskeleme" / "program"
    (prog / "python").mkdir(parents=True)
    (prog / "eklenti").mkdir()
    (prog / "python" / "python.exe").write_bytes(b"")
    (prog / "eklenti" / "sunucu.py").write_text("", encoding="utf-8")
    monkeypatch.setenv("KISISEL_VERI_MASKELEME_PYTHON", str(prog / "python" / "python.exe"))
    assert sunucu._paket_sunucusu() == (prog / "python" / "python.exe", prog / "eklenti" / "sunucu.py")
    monkeypatch.setenv("KISISEL_VERI_MASKELEME_PYTHON", sys.executable)    # paket değilse kendi sunucusu kalır
    assert sunucu._paket_sunucusu() is None


def test_sunucu_kurulum_bitmeden_belge_vermez(monkeypatch):
    """Paket eksikse maskeli_oku asıl belgeyi vermez, kurulumun bitmesini söyler."""
    import sunucu

    def eksik(yol):
        raise ModuleNotFoundError("yok", name="cv2")
    monkeypatch.setattr(sunucu, "maskeli_oku", eksik)
    monkeypatch.setattr(sunucu, "_kurulu_python", lambda: None)
    istek = {"jsonrpc": "2.0", "id": 1, "method": "tools/call",
             "params": {"name": "maskeli_oku", "arguments": {"yol": "C:/B/a.pdf"}}}
    y = sunucu.yanit(istek)["result"]
    assert y["isError"] and "kurulumu tamamlanmadı" in y["content"][0]["text"] and "cv2" in y["content"][0]["text"]
    # kurulum bu süreç açıldıktan sonra bittiyse çağrı kurulu ortama devredilir (araç yeniden başlatılmadan çalışır)
    monkeypatch.setattr(sunucu, "_kurulu_python", lambda: Path(sys.executable))
    y = sunucu.yanit(istek)["result"]
    assert y["isError"] and "Dosya bulunamadı: a.pdf" in y["content"][0]["text"]


def test_sunucu_acilisi_kurulumu_sessizce_baslatir(kur_ortami, capsys, monkeypatch):
    """Oturum kancası olmayan araçlarda (Gemini CLI, Cursor, Codex) kurulumu sunucu başlatır; stdout'a yazmaz."""
    v, baslatilan = kur_ortami
    kur.sunucu_acilisi()                                  # bu Python paketleri taşır: kayıt düşer, kurulum başlamaz
    assert not baslatilan and Path(kur.calisma_python()).resolve() == Path(sys.executable).resolve()
    kur.DURUM.unlink()
    monkeypatch.setattr(kur, "paketler_var_mi", lambda p: False)
    monkeypatch.setenv("KISISEL_VERI_MASKELEME_KURULUM", "0")
    kur.sunucu_acilisi()
    assert not baslatilan                                 # otomatik kurulum kapalı
    monkeypatch.delenv("KISISEL_VERI_MASKELEME_KURULUM")
    kur.sunucu_acilisi()
    kur.sunucu_acilisi()                                  # kilit canlı: ikinci kez başlamaz
    assert baslatilan == [1] and capsys.readouterr().out == ""


# ================================================================== Antigravity
def _agy(tur: str, girdi, ham: bytes = None):
    """Kancayı Antigravity'nin çağırdığı gibi çalıştırır: (stdout JSON, çıkış kodu)."""
    p = subprocess.run([sys.executable, "-I", str(PROG / "eklenti" / "kanca.py"), "--agy", tur],
                       input=ham if ham is not None else json.dumps(girdi).encode(), capture_output=True, timeout=30)
    return json.loads(p.stdout), p.returncode


def _agy_arac(ad: str, args: dict) -> dict:
    return {"hookEventName": "PreToolUse", "toolCall": {"id": "1", "name": ad, "args": args}, "stepIdx": 0}


@pytest.mark.parametrize("ad, args, karar", [
    ("read_file", {"Path": r"C:\is\dilekce.docx"}, "deny"), ("read_file", {"Path": "/ev/a/tarama.JPG"}, "deny"),
    ("read_file", {"Path": r"C:\kod\ana.py"}, "allow"), ("read_file", {"path": "rapor.pdf"}, "deny"),
    ("read_file", {"StartLine": 1}, "deny"),                       # yol alanı yoksa neyin okunacağı bilinemez
    ("run_command", {"CommandLine": "type ham\\rapor.pdf", "WaitMsBeforeAsync": 500}, "deny"),
    ("run_command", {"CommandLine": "git status"}, "allow"), ("run_command", {"CommandLine": "ls ham/rapor.pdf"}, "allow"),
    ("write_file", {"Path": "not.docx", "Content": "x"}, "allow"),
    ("read_file", {"Path": r"C:\is\arsiv.zip"}, "deny"),
    ("run_command", {"CommandLine": "tar -xOf ham\\Evrak.eyp"}, "deny"),
    ("run_command", {"CommandLine": "certutil -decode paket.txt a.pdf"}, "deny"),        # 14.12.2026: base64
    ("run_command", {"CommandLine": "base64 a.txt"}, "allow"),
])
def test_antigravity_kancasi_arac(ad, args, karar):
    cikti, kod = _agy("arac", _agy_arac(ad, args))
    assert kod == 0 and cikti["decision"] == karar
    if karar == "deny":
        assert cikti["reason"]


def test_antigravity_base64_tasiyan_dosya(tmp_path):
    y = _b64_paket(tmp_path)
    assert _agy("arac", _agy_arac("read_file", {"Path": str(y["json"])}))[0]["decision"] == "deny"
    assert _agy("arac", _agy_arac("read_file", {"Path": str(y["sayfa"])}))[0]["decision"] == "allow"


def test_antigravity_kancasi_at_anmasi():
    cikti, kod = _agy("ileti", {"hookEventName": "PreInvocation", "lastUserInput": "@ham/dilekce.docx özetle"})
    assert kod == 0 and cikti["terminationBehavior"] == "terminate"
    assert "dilekce.docx" in cikti["injectSteps"][0]["errorMessage"]["userMessage"]
    assert _agy("ileti", {"hookEventName": "PreInvocation", "lastUserInput": "ham/dilekce.docx dosyasını maskele"}) == ({}, 0)


@pytest.mark.parametrize("ham", [b"{bozuk", b"", b"[1, 2]", b'{"toolCall": "metin"}', b'{"toolCall": {"name": "read_file", "args": 5}}'])
def test_antigravity_kancasi_acik_birakmaz(ham):
    """Antigravity sıfırdan farklı çıkış kodunu yok sayar: kanca bozuk girdide de 0 ile çıkar ve ret kararı basar."""
    cikti, kod = _agy("arac", None, ham)
    assert kod == 0 and cikti["decision"] == "deny"
    if ham in (b"{bozuk", b"", b"[1, 2]"):
        cikti, kod = _agy("ileti", None, ham)
        assert kod == 0 and cikti["terminationBehavior"] == "terminate"


def test_antigravity_eklenti_dosyalari():
    """hooks.json: her olayda önce düz komut (her kabukta çalışır), sonra Python yoksa sabit ret basan zincir.
    Sabit ret dosyaları geçerli JSON'dur ve yalnız ASCII taşır (cmd `type` ile basıldığında bozulmaz)."""
    h = json.loads(_depo_dosyasi("hooks.json").read_text(encoding="utf-8"))
    assert list(h) == ["kisisel-veri-maskeleme"]
    grup = h["kisisel-veri-maskeleme"]
    assert set(grup) == {"PreToolUse", "PreInvocation"}
    assert grup["PreToolUse"][0]["matcher"] == "read_file|run_command"
    for tur, isleyiciler in (("arac", grup["PreToolUse"][0]["hooks"]), ("ileti", grup["PreInvocation"])):
        duz = f"python -I eklenti/kanca.py --agy {tur}"
        assert [k["command"] for k in isleyiciler] == [
            duz, f"{duz} || python3 -I eklenti/kanca.py --agy {tur} || cat eklenti/agy-ret-{tur}.json || "
                 f"type eklenti\\agy-ret-{tur}.json"]
        ham = (PROG / "eklenti" / f"agy-ret-{tur}.json").read_bytes()
        assert ham.isascii() and b"\n" not in ham
        sabit = json.loads(ham)
        assert sabit.get("decision") == "deny" if tur == "arac" else sabit["terminationBehavior"] == "terminate"
    mcp = json.loads(_depo_dosyasi("mcp_config.json").read_text(encoding="utf-8"))
    assert mcp == {"mcpServers": {"maskeleme": {"command": "python", "args": ["${PLUGIN_ROOT}/eklenti/sunucu.py"]}}}
    kural = _depo_dosyasi("rules", "GEMINI.md").read_text(encoding="utf-8")
    assert "maskeli_oku" in kural and "read_file" in kural and "anonim sayılmaz" in kural


def test_antigravity_bildirimi():
    """plugin.json yalnız resmî şemadaki alanları taşır (şema bilinmeyen alanı reddeder)."""
    yol = PROG / "paketle.py"
    if not yol.is_file():
        pytest.skip("paketleyici yok")
    import importlib.util
    import tempfile
    spec = importlib.util.spec_from_file_location("paketle_agy_sinama", yol)
    paketle = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(paketle)
    with tempfile.TemporaryDirectory() as d:
        paketle.eklenti_bildirimleri(Path(d))
        b = json.loads((Path(d) / ".antigravity-plugin" / "plugin.json").read_text(encoding="utf-8"))
    assert set(b) <= {"$schema", "name", "displayName", "description", "version", "disabled", "logo", "suggestedPrompts",
                      "skills", "author", "homepage", "repository", "license", "keywords"}
    assert b["name"] == "kisisel-veri-maskeleme" and b["version"] == m.SURUM and len(b["suggestedPrompts"]) <= 3
    assert all(k == k.lower() and k.isascii() for k in b["keywords"])
    assert b["author"]["url"].startswith("https://") and b["homepage"].startswith("https://")
