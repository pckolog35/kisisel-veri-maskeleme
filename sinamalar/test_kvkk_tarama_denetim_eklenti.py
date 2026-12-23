"""
Kişisel Veri Maskeleme eklentisinin 22.12.2026 denetiminde bulunan açıkların sınamaları
- Kaynak: eklenti/{kanca,sunucu,kur}.py, eklenti/baslat.sh, eklenti/paketler.txt ve eklenti bildirimleri
- Çıktı: pytest sonucu; bütün belge adları ve içerikler uydurmadır
- Kullanım: python -m pytest sinamalar/test_kvkk_tarama_denetim_eklenti.py -q   (açık depoda sinamalar/)
Son güncelleme: 2026-12-22
"""
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

KOK = Path(__file__).resolve().parents[2]
_ACIK = Path(__file__).resolve().parents[1]
PROG = _ACIK if (_ACIK / "tarama.py").is_file() else KOK / "tools" / "kvkk-tarama"
os.environ.setdefault("KVKK_TARAMA_AYAR", str(Path(__file__).resolve().parent / "veri" / "kvkk-tarama-ayar"))
sys.path.insert(0, str(PROG))
sys.path.insert(0, str(PROG / "eklenti"))
import kanca  # noqa: E402
import kur  # noqa: E402
import sunucu  # noqa: E402


def _depo(*parca) -> Path:
    for kok in (PROG / "depo", PROG):                  # geliştirme düzeni / açık depo
        if kok.joinpath(*parca).is_file():
            return kok.joinpath(*parca)
    pytest.skip("dosya yok: " + "/".join(parca))


def _ret(arac: str, giris: dict, cwd="") -> bool:
    metin, kod = kanca.karar({"hook_event_name": "PreToolUse", "tool_name": arac, "tool_input": giris, "cwd": str(cwd)})
    assert kod == 0
    return bool(metin) and json.loads(metin)["hookSpecificOutput"]["permissionDecision"] == "deny"


def _kabuk(komut: str, arac: str = "Bash", cwd="") -> bool:
    return _ret(arac, {"command": komut}, cwd)


@pytest.fixture
def klasor(tmp_path):
    for ad in ("a.csv", "not.txt", "ham/b.pdf", "kod/ana.py", "kod/yardim.py"):
        (tmp_path / ad).parent.mkdir(parents=True, exist_ok=True)
        (tmp_path / ad).write_text("uydurma", encoding="utf-8")
    return tmp_path


# ------------------------------------------------------------------ 1. komut ikamesi
@pytest.mark.parametrize("arac, komut, ret", [
    ("Bash", "echo $(cat a.csv)", True), ("Bash", "echo `cat a.csv`", True), ("Bash", 'echo "$(<a.csv)"', True),
    ("Bash", "ls <(cat a.csv)", True), ("Bash", 'cd ham && echo "x $(head -5 b.pdf)"', True),
    ("PowerShell", "echo (Get-Content a.csv)", True), ("PowerShell", 'echo "$(gc a.csv)"', True),
    ("PowerShell", "echo @(gc a.csv)", True), ("PowerShell", 'echo "`"" (gc a.csv) "x"', True),
    ("PowerShell", 'Copy-Item "a (1).pdf" "yedek/a (1).pdf"', False), ("Bash", 'ls "a (1).pdf"', False),
    ("PowerShell", "Get-ChildItem a.csv", False), ("Bash", "echo $(date)", False),
])
def test_komut_ikamesi(arac, komut, ret):
    assert _kabuk(komut, arac) is ret


# ------------------------------------------------------------------ 2. Grep
@pytest.mark.parametrize("giris, ret", [
    ({"path": "a.csv", "pattern": ".", "output_mode": "content"}, True), ({"path": r"C:\ham\A.CSV", "pattern": "x"}, True),
    ({"pattern": ".", "glob": "*.csv"}, True), ({"pattern": ".", "glob": "**/*.{txt,csv}"}, True),
    ({"pattern": ".", "glob": "*.{py,md}"}, False), ({"pattern": ".", "glob": "*.c*"}, True),
    ({"pattern": ".", "glob": "*.py,*.csv"}, True), ({"pattern": ".", "glob": "!*.csv"}, False),
    ({"pattern": ".", "type": "csv"}, True), ({"pattern": ".", "type": "py"}, False),
    ({"pattern": r"\.csv", "path": "src"}, False), ({"pattern": "x"}, False), ({"pattern": "x", "glob": "*"}, False),
])
def test_grep(giris, ret):
    assert _ret("Grep", giris) is ret


def test_grep_base64_tasiyan_dosya(tmp_path):
    (tmp_path / "p.json").write_text('{"b": "JVBERi0' + "A" * 400 + '"}', encoding="utf-8")
    assert _ret("Grep", {"pattern": ".", "path": "p.json"}, tmp_path)
    assert not _ret("Grep", {"pattern": ".", "path": "."}, tmp_path)


# ------------------------------------------------------------------ 3. @ anması
@pytest.mark.parametrize("ileti, adlar", [
    ("@a.csv, özetle", ["a.csv"]), ("özetle @a.csv.", ["a.csv"]), ("(@a.csv)", ["a.csv"]), ("@a.csv#L1-5", ["a.csv"]),
    ("şunu:@a.csv", ["a.csv"]), ("@'a b.csv' özetle", ["a b.csv"]), ('@"a b.csv" özetle', ["a b.csv"]),
    ("@a.csv'yi özetle", ["a.csv"]), ("“@a.csv”", ["a.csv"]), ("@a.csv;@b.pdf", None), ("@ham/a.csv?", ["ham/a.csv"]),
    ("@a\\ b.csv özetle", ["a\\ b.csv"]), ("bak @x.py @b.PDF!", ["b.PDF"]),
    ("ornek@alan.pdf", []), ("ad.soyad@alan.csv, yaz", []), ("@a.csv.txt", []), ("@arsiv.zip/oku.md", []),
    ("@a.pdf-notlar.md", []), ("@README.md.", []), ("a.csv, özetle", []),
])
def test_at_anmasi(ileti, adlar):
    bulunan = kanca.anilan_belgeler(ileti)
    assert bulunan == adlar if adlar is not None else bulunan


@pytest.mark.parametrize("ileti, adlar", [
    ("@C:/x/Yıl Sonu Sunumu.pptx", ["C:/x/Yıl Sonu Sunumu.pptx"]), ("bak @C:\\x\\a b.pdf'yi özetle", ["C:\\x\\a b.pdf"]),
    ("@C:/x/a b.pdf @C:/x/c d.ppsx, bak", ["C:/x/a b.pdf", "C:/x/c d.ppsx"]), ("@C:/x/1. Bölüm.docx", ["C:/x/1. Bölüm.docx"]),
    ("@C:/x/main.py ile rapor.pdf üret", []), ("@C:/x/src ile D:/y/rapor.pdf üret", []), ("@C:/x/ içindeki rapor.pdf", []),
    ("@src/uygulama ile rapor.pdf üret", []), ("@C:/x/klasor bak\nrapor.pdf", []), ("@Explore rapor.pdf bul", []),
])
def test_at_anmasi_bosluklu_ad(ileti, adlar):
    assert kanca.anilan_belgeler(ileti) == adlar


def test_at_anmasi_bosluklu_goreli_ad_diskte(tmp_path):
    (tmp_path / "Yıl Sonu.pdf").write_bytes(b"x")
    assert kanca.anilan_belgeler("@Yıl Sonu.pdf özetle", str(tmp_path)) == ["Yıl Sonu.pdf"]
    assert kanca.anilan_belgeler("@Yıl Başı.pdf özetle", str(tmp_path)) == []


def test_at_anmasi_hazir_ileti():
    for ileti, hazir in (("@a.csv, özetle", "a.csv, özetle"), ("@'a b.csv' özetle", "'a b.csv' özetle"),
                         ("(@a.csv#L1-5) nedir", "(a.csv#L1-5) nedir")):
        metin, _ = kanca.karar({"hook_event_name": "UserPromptSubmit", "prompt": ileti})
        assert json.loads(metin)["reason"].endswith("\n" + hazir)


# ------------------------------------------------------------------ 4. uzantı değiştiren kopya
@pytest.mark.parametrize("arac, komut, ret", [
    ("Bash", "cp a.csv a.txt", True), ("Bash", "mv a.csv a.txt", True), ("PowerShell", "Copy-Item a.csv a.txt", True),
    ("Bash", "cp a.csv /dev/stdout", True), ("Bash", "cp a.csv /dev/fd/1", True), ("PowerShell", "copy a.csv con", True),
    ("PowerShell", "Rename-Item a.csv b.txt", True), ("PowerShell", "ren a.csv b.txt", True),
    ("PowerShell", "Rename-Item -Path a.csv -NewName b.txt", True), ("PowerShell", "Copy-Item -Dest b.txt -Path a.csv", True),
    ("PowerShell", "Move-Item a.csv -Destination:b.txt", True), ("Bash", "cp a.csv b", True), ("Bash", "cp a.csv $H", True),
    ("Bash", "cp a.csv b.txt # c.csv", True), ("Bash", "cp -d a.csv b.txt", True), ("Bash", "cp a.csv a.csv.txt", True),
    ("Bash", "ln -s a.csv b.txt", True), ("PowerShell", "New-Item -ItemType HardLink -Path b.txt -Target a.csv", True),
    ("Bash", "cp a.c* b.txt", True), ("Bash", "cp a.csv b.csv", False), ("Bash", "cp a.csv ham", False),
    ("Bash", "cp a.csv yeni/", False), ("Bash", "mkdir -p yeni && cp a.csv yeni", False), ("Bash", "cp a.csv .", False),
    ("Bash", "cp -t ham a.csv", False), ("Bash", "cp a.csv not.txt ham/", False), ("Bash", "cp a.* ham/", False),
    ("PowerShell", "Copy-Item a.csv -Destination ham -Force", False), ("PowerShell", "Copy-Item ham\\b.pdf .", False),
    ("PowerShell", "Rename-Item a.csv -NewName yeni.csv", False),
])
def test_kopya_hedefi(arac, komut, ret, klasor):
    assert _kabuk(komut, arac, klasor) is ret


def test_kopya_retinde_yol_gosterilir(klasor):
    metin, _ = kanca.karar({"hook_event_name": "PreToolUse", "tool_name": "Bash", "cwd": str(klasor),
                            "tool_input": {"command": "cp a.csv a.txt"}})
    assert "belge uzantısıyla" in metin


# ------------------------------------------------------------------ 5. program çağrısı
@pytest.mark.parametrize("komut, ret", [
    ("cat a.csv # tarama.py --konsol", True), ("cat a.csv tarama.py --konsol", True),
    ("python x.py a.csv tarama.py --konsol", True), ("python -c 'print(1)' tarama.py --konsol a.csv", True),
    ("python tarama.py --konsol a.csv; cat a.csv", True), ("python tarama.py --konsol $(cat a.csv)", True),
    ("python tarama.py --konsol a.csv # not", True), ("python tarama.py a.csv", True),
    ("python tarama.py --konsol --hedef maskeli a.csv", False), ("python3 KVKK/tarama.py --konsol 'ham/a b.pdf'", False),
    ("PYTHONUTF8=1 python -I tarama.py --konsol a.pdf", False), ("py -3 KVKK\\tarama.py --konsol a.pdf", False),
    ('"C:/Program Files/KVKK/program/python/python.exe" -I "C:/Program Files/KVKK/program/tarama.py" --konsol a.pdf', False),
    ("program\\python\\python.exe -I program\\tarama.py --konsol --hedef maskeli a.pdf", False),
])
def test_program_cagrisi(komut, ret):
    assert _kabuk(komut) is ret


# ------------------------------------------------------------------ 6. dosya adı yazımları
@pytest.mark.parametrize("yol, belge", [
    ("a.csv.", True), ("a.csv . ", True), ("a.csv::$DATA", True), ("a.csv:akis", True), (r"C:\ham\a.csv::$DATA", True),
    ("C:a.csv", True), ("C:/ham.pdf/not.txt", False), ("a.txt", False), ("a.csv.txt", False), ("C:/kod/ana.py", False),
])
def test_belge_adi(yol, belge):
    assert kanca.belge_mi(yol) is belge
    assert _ret("Read", {"file_path": yol}) is belge


# ------------------------------------------------------------------ 7. joker
@pytest.mark.parametrize("arac, komut, ret", [
    ("Bash", "cat *", True), ("Bash", "cat a.c*", True), ("Bash", "cat a.cs?", True), ("Bash", "grep -n . *", True),
    ("PowerShell", "gc a.cs*", True), ("PowerShell", 'gc "a.cs*"', True), ("Bash", "cd ham && cat *", True),
    ("Bash", "echo $(cat *)", True), ("Bash", "head -3 ./a.[c]sv", True), ("Bash", "cat $H/x.cs*", True),
    ("Bash", "cat kod/*", False), ("Bash", "cd kod; cat *", False), ("Bash", "cat *.txt", False), ("Bash", "ls *", False),
    ("Bash", "grep 'a.*' not.txt", False), ("Bash", "git add *", False), ("Bash", "sed 's/a*/b/' not.txt", False),
    ("PowerShell", 'Select-String "a.*" not.txt', False), ("Bash", "cat $H/*.py", False),
])
def test_joker(arac, komut, ret, klasor):
    assert _kabuk(komut, arac, klasor) is ret


def test_joker_git_bash_yolu(klasor):
    if os.name != "nt":
        pytest.skip("yalnız Windows")
    y = klasor.as_posix()
    assert _kabuk(f"cat /{y[0].lower()}{y[2:]}/a.c*")


# ------------------------------------------------------------------ 14. gereksiz ret
@pytest.mark.parametrize("arac, komut, ret", [
    ("Bash", "git add logo.png", False), ("Bash", "git status -- logo.png", False), ("Bash", "rm a.csv", False),
    ("Bash", 'rm -f "a b.csv"', False), ("PowerShell", "Remove-Item a.csv -Force", False),
    ("Bash", "git add -- logo.png && git status --short", False),
    ("Bash", "git add -p a.csv", True), ("Bash", "git add --patch a.csv", True), ("Bash", "git status -v a.csv", True),
    ("Bash", "git add --pathspec-from-file=a.csv", True), ("Bash", "git diff a.csv", True), ("Bash", "git show :a.csv", True),
    ("Bash", "rm $(cat a.csv)", True), ("Bash", "git add `cat a.csv`", True), ("Bash", "rm a.csv; cat b.csv", True),
    ("Bash", "git -c core.pager=x add a.csv", True),
])
def test_dar_istisna(arac, komut, ret):
    assert _kabuk(komut, arac) is ret


def test_antigravity_ayni_kurallar(klasor):
    def durur(komut):
        return kanca.karar_agy("arac", {"toolCall": {"name": "run_command", "args": {
            "CommandLine": komut, "Cwd": str(klasor)}}})["decision"] == "deny"
    assert all(map(durur, ("echo $(type a.csv)", "echo (gc a.csv)", "copy a.csv a.txt", "type a.cs*", "cp a.csv a.txt")))
    assert not any(map(durur, ("copy a.csv b.csv", "dir a.csv", "cp a.csv ham", "git status")))


# ------------------------------------------------------------------ 8. uzantı ve sürüm eşitliği
def test_baslatici_uzantilari_kancayla_ayni():
    metin = (PROG / "eklenti" / "baslat.sh").read_text(encoding="utf-8")
    uz = re.search(r"^UZ='([^']+)'", metin, re.M).group(1).split("|")
    assert {"." + u for u in uz} == kanca.UZANTILAR and len(uz) == len(set(uz))


def test_surumler_ayni():
    """Sunucu sürümü ve (açık depoda dosya olarak gelen) bütün bildirimler tarama.SURUM ile aynıdır."""
    surum = re.search(r'^SURUM = "([^"]+)"', (PROG / "tarama.py").read_text(encoding="utf-8"), re.M).group(1)
    assert sunucu._surum() == surum
    for ad in (".claude-plugin/plugin.json", "gemini-extension.json", ".codex-plugin/plugin.json",
               ".cursor-plugin/plugin.json", ".antigravity-plugin/plugin.json"):
        if (PROG / ad).is_file():
            assert json.loads((PROG / ad).read_text(encoding="utf-8"))["version"] == surum, ad


# ------------------------------------------------------------------ 9. sunucu bozuk istekte ayakta kalır
@pytest.mark.parametrize("istek", [
    {"method": "tools/call", "params": None}, {"method": "tools/call", "params": []},
    {"method": "tools/call", "params": {"name": "maskeli_oku", "arguments": "x"}},
    {"method": "initialize", "params": [1]}, {"method": "tools/call", "params": "x"},
])
def test_sunucu_bozuk_istek(istek):
    assert sunucu.yanit({"jsonrpc": "2.0", "id": 7, **istek})["error"]["code"] == -32602


def test_sunucu_bozuk_istekten_sonra_yanit_verir(monkeypatch):
    import io
    satirlar = [{"id": 1, "method": "tools/call", "params": None}, {"id": 2, "method": ["x"]}, [1],
                {"id": 3, "method": "ping"}, {"id": 4, "method": "tools/list"}, {"id": 5, "method": "ping"}]
    asil = sunucu.yanit
    monkeypatch.setattr(sunucu, "yanit", lambda i: 1 / 0 if i.get("id") == 4 else asil(i))
    cikis = io.BytesIO()
    sunucu.calistir(io.BytesIO(b"\n".join(json.dumps(s).encode() for s in satirlar)), cikis)
    y = {s["id"]: s for s in map(json.loads, cikis.getvalue().splitlines())}
    assert y[1]["error"]["code"] == -32602 and "error" in y[2] and y[3]["result"] == {}
    assert y[4]["error"]["code"] == -32603 and "ZeroDivisionError" in y[4]["error"]["message"] and y[5]["result"] == {}


# ------------------------------------------------------------------ 10. kanca çalışamazsa kapı kapanır
def _bash():
    for aday in (shutil.which("bash"), r"C:\Program Files\Git\bin\bash.exe"):
        if aday and Path(aday).is_file():
            return aday
    pytest.skip("bash yok")


def _baslat(girdi: dict, veri: Path, python=None):
    bash = _bash()
    env = {k: v for k, v in os.environ.items() if not k.startswith(("KISISEL_VERI_MASKELEME", "PYTHON"))}
    araclar = Path(bash).resolve().parents[1] / "usr" / "bin"
    env.update(CLAUDE_PLUGIN_DATA=str(veri), PATH=str(araclar) if araclar.is_dir() else "/usr/bin:/bin")
    if python:
        env["KISISEL_VERI_MASKELEME_PYTHON"] = python
    return subprocess.run([bash, str(PROG / "eklenti" / "baslat.sh"), "kanca"], input=json.dumps(girdi).encode(),
                          capture_output=True, env=env, timeout=60)


OKU = {"hook_event_name": "PreToolUse", "tool_name": "Read", "tool_input": {"file_path": "C:/B/dilekce.pdf"}}


def test_claude_kancasi_bildirimi():
    k = json.loads(_depo(".claude-plugin", "hooks.json").read_text(encoding="utf-8"))["hooks"]
    assert set(k["PreToolUse"][0]["matcher"].split("|")) == {"Read", "Grep", "Bash", "PowerShell"}
    for olay in ("PreToolUse", "UserPromptSubmit"):
        for h in k[olay][0]["hooks"]:
            assert h["timeout"] >= 30 and h["onFailure"] == "block"


def test_bozuk_bellekteki_python(tmp_path):
    """Bellekte kayıtlı yorumlayıcı bozulmuşsa başkası aranır; hiçbiri yoksa Python'suz ret verilir."""
    bozuk = tmp_path / "python.exe"
    bozuk.write_text("#!/bin/sh\nexit 1\n", encoding="utf-8", newline="\n")
    bozuk.chmod(0o755)
    (tmp_path / "python-yolu").write_text(bozuk.as_posix() + "\n", encoding="utf-8", newline="\n")
    p = _baslat(OKU, tmp_path)
    assert p.returncode == 0 and "python.org" in json.loads(p.stdout)["hookSpecificOutput"]["permissionDecisionReason"]
    p = _baslat(OKU, tmp_path, python=sys.executable)
    assert "maskeli_oku" in json.loads(p.stdout)["hookSpecificOutput"]["permissionDecisionReason"]


def test_kanca_cokerse_arac_durur(tmp_path):
    """Yorumlayıcı denemeyi geçip kancada çökerse çıkış kodu 2 olur (Claude Code 1'i engel saymaz)."""
    sahte = tmp_path / "sahte.sh"
    sahte.write_text('#!/bin/sh\n[ "$2" = "-c" ] && exit 0\ncat >/dev/null\nexit 1\n', encoding="utf-8", newline="\n")
    sahte.chmod(0o755)
    p = _baslat(OKU, tmp_path, python=sahte.as_posix())
    assert p.returncode == 2 and p.stderr


@pytest.mark.parametrize("girdi, ret", [
    ({"hook_event_name": "PreToolUse", "tool_name": "Grep", "tool_input": {"path": "a.csv", "pattern": "."}}, True),
    ({"hook_event_name": "PreToolUse", "tool_name": "Read", "tool_input": {"file_path": "a.zip"}}, True),
    ({"hook_event_name": "PreToolUse", "tool_name": "Read", "tool_input": {"file_path": "a.eyp"}}, True),
    ({"hook_event_name": "PreToolUse", "tool_name": "Grep", "tool_input": {"path": "src", "pattern": "x"}}, False),
    ({"hook_event_name": "UserPromptSubmit", "prompt": 'oku: @"C:/Belge ler/karar.docx"'}, True),
    ({"hook_event_name": "UserPromptSubmit", "prompt": "oku: @'a b.eyp'"}, True),
])
def test_python_yokken(girdi, ret, tmp_path):
    p = _baslat(girdi, tmp_path)
    assert p.returncode == 0 and bool(p.stdout.strip()) is ret
    if ret:
        json.loads(p.stdout)


# ------------------------------------------------------------------ 11. bildirilen türler gerçekten okunur
def test_arac_tanimi_yalniz_okunan_turleri_sayar():
    import tarama
    assert not {".odt", ".rtf"} & set(tarama.TURLER)       # program bu türleri açarsa tanımlar da güncellenir
    assert not re.search(r"\b(ODT|RTF)\b", sunucu.ARAC["description"])
    for yol in (("rules", "GEMINI.md"), ("rules", "kisisel-veri-maskeleme.mdc")):
        metin = _depo(*yol).read_text(encoding="utf-8")
        assert not re.search(r"UDF, ODT", metin) and "okuyamadığı tür" in metin


# ------------------------------------------------------------------ 13. sabit sürümler
def _kilit() -> dict:
    satirlar = (PROG / "eklenti" / "paketler.txt").read_text(encoding="utf-8").replace("\\\n", " ").splitlines()
    return {re.split(r"[ ;]", s)[0]: re.findall(r"--hash=sha256:([0-9a-f]{64})\b", s) for s in satirlar
            if s.strip() and not s.startswith("#")}


def test_ilk_kurulum_surumleri_ve_ozetleri_sabit():
    kilit = _kilit()
    assert all(re.fullmatch(r"[A-Za-z0-9_-]+==[\d.]+", ad) and ozetler for ad, ozetler in kilit.items())
    surum = {a.split("==")[0].lower(): tuple(map(int, a.split("==")[1].split("."))) for a in kilit}
    for s in kur.gereksinimler():                          # her çalışma paketi kilitte ve alt sınırı karşılıyor
        ad, alt = re.match(r"([A-Za-z0-9_-]+)>=([\d.]+)", s).groups()
        assert surum[ad.lower()] >= tuple(map(int, alt.split("."))), s
    assert surum["pillow"] >= (13, 0, 0) and "Pillow>=13.0.0" in kur.gereksinimler()


def test_kurulum_komutu_ozet_ister(tmp_path, monkeypatch):
    cagrilar = []
    for ad, yol in (("VERI", tmp_path), ("ORTAM", tmp_path / "ortam"), ("DURUM", tmp_path / "durum.json"),
                    ("KILIT", tmp_path / "k")):
        monkeypatch.setattr(kur, ad, yol)
    monkeypatch.setattr(kur.subprocess, "run", lambda a, **k: cagrilar.append([str(x) for x in a]) or
                        type("R", (), {"returncode": 0})())
    kur.ortam_python().parent.mkdir(parents=True)
    kur.ortam_python().write_bytes(b"")
    assert not kur.ortam_guncel()                          # önceki sürümün ortamı yeniden kurulmadan kullanılmaz
    assert kur.kur() == 0 and kur.ortam_guncel()
    pip = next(c for c in cagrilar if "install" in c)
    assert "--require-hashes" in pip and "--only-binary=:all:" in pip and pip[-1].endswith("paketler.txt")


def test_eski_ortam_aday_degil(tmp_path, monkeypatch):
    monkeypatch.setattr(kur, "VERI", tmp_path)
    monkeypatch.setattr(kur, "ORTAM", tmp_path / "ortam")
    monkeypatch.delenv("KISISEL_VERI_MASKELEME_PYTHON", raising=False)
    kur.ortam_python().parent.mkdir(parents=True)
    kur.ortam_python().write_bytes(b"")
    assert kur.adaylar() == [Path(sys.executable)]


def test_is_akisi_eylemleri_sabit():
    metin = _depo(".github", "workflows", "sinama.yml").read_text(encoding="utf-8")
    eylemler = re.findall(r"uses:\s*(\S+)", metin)
    assert eylemler and all(re.fullmatch(r"[\w./-]+@[0-9a-f]{40}", e) for e in eylemler)
    assert re.search(r"choco install tesseract --version[= ][\d.]+", metin)


# ------------------------------------------------------------------ 12, 15. belgeler
def test_belgeler():
    guvenlik = _depo("SECURITY.md").read_text(encoding="utf-8")
    assert all(ad in guvenlik for ad in ("eklenti/kanca.py", "eklenti/kur.py", "eklenti/sunucu.py", "PyPI"))
    ayrinti = _depo("belgeler", "AYRINTI.md").read_text(encoding="utf-8")
    assert "her sürümde yeniden alınır" not in ayrinti
    assert "Yardımcısı" not in (PROG / "ornek_uret.py").read_text(encoding="utf-8")[:900]
    for m in (guvenlik, ayrinti, _depo("belgeler", "YAPAY-ZEKA-ARACLARI.md").read_text(encoding="utf-8")):
        assert "Python 3.10" not in m
