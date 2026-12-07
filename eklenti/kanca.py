"""
Kişisel Veri Maskeleme Claude Code kancası: belgenin asıl hâlinin sohbete okunmasını durdurur, maskeli okumaya yönlendirir
- Kaynak: Claude Code kanca girdisi (stdin JSON). PreToolUse: Read, Bash, PowerShell · UserPromptSubmit: @dosya anması
- Çıktı: belge uzantılı asıl dosya okunacaksa ret ve sebep (maskeli_oku aracını kullan); başka her durumda sessiz geçiş
- Kullanım: python -I eklenti/kanca.py   (eklentinin hooks/hooks.json dosyası çağırır)
  Ek uzantı: KISISEL_VERI_MASKELEME_UZANTI=".txt;.md" ortam değişkeni (varsayılan listeye eklenir)
Son güncelleme: 2026-11-28
"""
import json
import os
import re
import sys

UZANTILAR = {".pdf", ".docx", ".doc", ".docm", ".xlsx", ".xlsm", ".xls", ".pptx", ".ppt", ".udf", ".odt", ".ods", ".rtf",
             ".csv", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp", ".gif", ".heic", ".eml", ".msg"}
# Dosyanın içeriğini okumayan komutlar (ad, taşıma, kopya, klasör); zincirin her halkası bunlardan biri olmalı
GUVENLI = {"ls", "dir", "get-childitem", "gci", "test-path", "mkdir", "md", "new-item", "cp", "copy", "copy-item", "mv",
           "move", "move-item", "ren", "rename-item", "stat", "du", "cd", "set-location", "pwd", "echo", "explorer",
           "explorer.exe", "start", "invoke-item", "ii", "get-filehash", "sha256sum"}
YONLENDIR = ("Kişisel Veri Maskeleme: bu belgenin asıl hâli sohbete okunmaz. İçeriği gerekiyorsa maskeli_oku aracını "
             "çağır (yol: {ad}); araç belgeyi bu bilgisayarda maskeler ve yalnız maskeli metni verir. Araç metin vermezse "
             "belgeyi başka yoldan okuma, sebebi kullanıcıya bildir.")


def uzantilar() -> set:
    ek = os.environ.get("KISISEL_VERI_MASKELEME_UZANTI", "")
    return UZANTILAR | {("." + u.strip().lstrip(".")).lower() for u in re.split(r"[;,\s]+", ek) if u.strip()}


def belge_mi(yol: str) -> bool:
    return os.path.splitext(yol.strip().strip("\"'"))[1].lower() in uzantilar()


# Komut içinde belge uzantılı sözcük: tırnaklı yol ya da boşluksuz parça
def _belge_parcalari(komut: str) -> list:
    ux = "|".join(re.escape(u[1:]) for u in sorted(uzantilar(), key=len, reverse=True))
    rx = re.compile(r"""("[^"]*\.(?:%s)"|'[^']*\.(?:%s)'|[^\s"'|;&<>()]+\.(?:%s))(?![\w])""" % (ux, ux, ux), re.I)
    return [m.group(1).strip("\"'") for m in rx.finditer(komut)]


def _program_cagrisi(halka: str) -> bool:
    """Maskeleme programının kendi çağrısı (tarama.py --konsol): asıl belgeyi okur ama yalnız maskeli kopya yazar."""
    return bool(re.search(r"tarama\.py[\"']?\s+--konsol\b", halka))


def komut_okur_mu(komut: str) -> list:
    """Komut belge uzantılı bir dosyanın içeriğini okuyabilecekse o belgelerin adları; yoksa boş liste."""
    belgeler = _belge_parcalari(komut)
    if not belgeler:
        return []
    # belge anılan komutta HER halka güvenli olmalı: "ls *.pdf | xargs cat" ikinci halkada okur
    for halka in re.split(r"\|\||&&|[|;&\n]", komut):
        if not halka.strip() or _program_cagrisi(halka):
            continue
        ilk = re.match(r"\s*([^\s]+)", halka)
        if ilk and os.path.basename(ilk.group(1).strip("\"'&")).lower() in GUVENLI and not re.search(
                r"\s-(?:Raw|Encoding)\b|>\s*\S", halka, re.I):
            continue
        return belgeler
    return []


def karar(girdi: dict):
    """Kanca girdisine göre (stdout metni, çıkış kodu); geçişte (None, 0)."""
    olay = girdi.get("hook_event_name")
    if olay == "UserPromptSubmit":
        anilan = [m.group(1) for m in re.finditer(r"(?:^|\s)@(\"[^\"]+\"|\S+)", girdi.get("prompt") or "")]
        belgeler = [a.strip('"') for a in anilan if belge_mi(a)]
        if not belgeler:
            return None, 0
        neden = ("Kişisel Veri Maskeleme: @ ile anılan belge asıl hâliyle sohbete eklenirdi ("
                 + ", ".join(os.path.basename(b) for b in belgeler) + "). İletiyi @ olmadan, yalnız dosya yolunu yazarak "
                 "gönderin; içerik maskeli_oku aracıyla maskelenerek okunur.")
        return json.dumps({"decision": "block", "reason": neden}, ensure_ascii=False), 0
    if olay != "PreToolUse":
        return None, 0
    arac, giris = girdi.get("tool_name"), girdi.get("tool_input") or {}
    if arac == "Read":
        yol = giris.get("file_path") or ""
        belgeler = [yol] if belge_mi(yol) else []
    elif arac in ("Bash", "PowerShell"):
        belgeler = komut_okur_mu(giris.get("command") or "")
    else:
        return None, 0
    if not belgeler:
        return None, 0
    ad = ", ".join(sorted({os.path.basename(b.replace("\\", "/")) for b in belgeler}))
    return json.dumps({"hookSpecificOutput": {"hookEventName": "PreToolUse", "permissionDecision": "deny",
                                              "permissionDecisionReason": YONLENDIR.format(ad=ad)}},
                      ensure_ascii=False), 0


def ana() -> int:
    try:
        girdi = json.loads(sys.stdin.buffer.read().decode("utf-8", errors="replace") or "{}")
    except ValueError:          # okunamayan girdi de açık bırakmaz: neye izin verildiği bilinemez
        print("Kişisel Veri Maskeleme kancası girdiyi okuyamadı; araç durduruldu.", file=sys.stderr)
        return 2
    try:
        metin, kod = karar(girdi if isinstance(girdi, dict) else {})
    except Exception as e:      # kanca bozulursa açık kalmaz: araç durur, sebep türüyle bildirilir
        print(f"Kişisel Veri Maskeleme kancası çalışmadı ({e.__class__.__name__}); araç durduruldu.", file=sys.stderr)
        return 2
    if metin:
        sys.stdout.buffer.write(metin.encode("utf-8"))
    return kod


if __name__ == "__main__":
    sys.exit(ana())
