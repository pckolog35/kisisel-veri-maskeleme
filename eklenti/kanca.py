"""
Kişisel Veri Maskeleme Claude Code kancası: belgenin asıl hâlinin sohbete okunmasını durdurur, maskeli okumaya yönlendirir
- Kaynak: Claude Code kanca girdisi (stdin JSON). PreToolUse: Read, Bash, PowerShell · UserPromptSubmit: @dosya anması
- Çıktı: belge uzantılı asıl dosya okunacaksa ret ve sebep (maskeli_oku aracını kullan); başka her durumda sessiz geçiş
- Kullanım: python -I eklenti/kanca.py   (eklentinin hooks/hooks.json dosyası çağırır)
  Ek uzantı: KISISEL_VERI_MASKELEME_UZANTI=".txt;.md" ortam değişkeni (varsayılan listeye eklenir)
  Antigravity: python -I eklenti/kanca.py --agy arac|ileti   (kökteki hooks.json çağırır; her durumda karar JSON'u basar)
Son güncelleme: 2026-12-13 (zip ve e-Yazışma paketi de durdurulur)
"""
import json
import os
import re
import sys

UZANTILAR = {".pdf", ".docx", ".doc", ".docm", ".xlsx", ".xlsm", ".xltx", ".xltm", ".xlsb", ".xls", ".pptx", ".ppt", ".udf", ".odt", ".ods", ".rtf",
             ".csv", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp", ".gif", ".heic", ".eml", ".msg",
             ".zip", ".eyp"}
# Zip ve e-Yazışma paketi (13.12.2026): içindeki belge "unzip -p", "tar -xO" ya da betikle ekrana basılabiliyordu. Klasöre
# çıkarmak da durdurulur: çıkan .txt, .xml gibi listede olmayan dosyalar serbestçe okunurdu. maskeli_oku paketi açar.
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


def anilan_belgeler(ileti: str) -> list:
    """İletide @ ile anılan belge uzantılı dosyalar."""
    anilan = [m.group(1) for m in re.finditer(r"(?:^|\s)@(\"[^\"]+\"|\S+)", ileti)]
    return [a.strip('"') for a in anilan if belge_mi(a)]


HAZIR_ILETI_SINIRI = 600


def anma_iletisi(belgeler: list, ileti: str) -> str:
    """@ ile anılan belge yüzünden durdurulan iletinin açıklaması (08.12.2026): kullanıcıya iki kolay yol ve iletinin
    @ işaretleri kaldırılmış, kopyalanıp gönderilmeye hazır hâli gösterilir. İleti uzunsa hazır hâli yazılmaz."""
    adlar = ", ".join(os.path.basename(b) for b in belgeler)
    metin = (f"Kişisel Veri Maskeleme: ileti gönderilmedi; eklenen belge ({adlar}) maskelenmeden gidecekti.\n"
             "Yeniden gönderirken iki yoldan birini kullanın:\n"
             "1) İletiyi düzenleyin ve belge adının başındaki @ işaretini silin (yalnız dosya yolu kalsın); "
             "belge maskelenerek okunur.\n"
             "2) Ya da belgeyi masaüstündeki Kişisel Veri Maskeleme programına sürükleyin, temiz kopyayı gözden "
             "geçirin ve iletiye onun yolunu yazın (yine @ koymadan).")
    hazir = ileti
    for b_ in belgeler:
        hazir = hazir.replace('@"' + b_ + '"', '"' + b_ + '"').replace("@" + b_, b_)
    hazir = hazir.strip()
    if hazir != ileti.strip() and len(hazir) <= HAZIR_ILETI_SINIRI and "@" + belgeler[0] not in hazir:
        metin += "\nBirinci yol için hazır ileti (kopyalayıp gönderin):\n" + hazir
    return metin


def karar(girdi: dict):
    """Kanca girdisine göre (stdout metni, çıkış kodu); geçişte (None, 0)."""
    olay = girdi.get("hook_event_name")
    if olay == "UserPromptSubmit":
        belgeler = anilan_belgeler(girdi.get("prompt") or "")
        if not belgeler:
            return None, 0
        neden = anma_iletisi(belgeler, girdi.get("prompt") or "")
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


# --- Antigravity (agy) -------------------------------------------------------------------------------------------
# Antigravity sıfırdan farklı çıkış kodunu yok sayar ve aracı çalıştırır. Bu yüzden kanca her durumda 0 ile çıkar ve
# kararı stdout'a JSON olarak yazar; bozuk girdide ve hatada karar rettir.
AGY_ILETI = ("Kişisel Veri Maskeleme: ileti gönderilmedi; eklenen belge ({ad}) maskelenmeden gidecekti. "
             "Ya iletiyi düzenleyip belge adının başındaki @ işaretini silin (yalnız dosya yolu kalsın; belge "
             "maskelenerek okunur) ya da belgeyi masaüstündeki Kişisel Veri Maskeleme programına sürükleyip temiz "
             "kopyanın yolunu yazın (yine @ koymadan).")


def agy_ret(tur: str, neden: str) -> dict:
    if tur == "ileti":
        return {"injectSteps": [{"errorMessage": {"userMessage": neden}}], "terminationBehavior": "terminate"}
    return {"decision": "deny", "reason": neden}


def karar_agy(tur: str, girdi: dict) -> dict:
    """Antigravity kanca girdisine göre stdout'a yazılacak karar. tur: 'arac' (PreToolUse) ya da 'ileti' (PreInvocation)."""
    if tur == "ileti":
        belgeler = anilan_belgeler(girdi.get("lastUserInput") or "")
        if not belgeler:
            return {}
        return agy_ret(tur, AGY_ILETI.format(ad=", ".join(os.path.basename(b) for b in belgeler)))
    cagri = girdi.get("toolCall")
    if not isinstance(cagri, dict) or not isinstance(cagri.get("args", {}), dict):
        return agy_ret(tur, "Kişisel Veri Maskeleme kancası araç çağrısını okuyamadı; araç durduruldu.")
    arac, giris = cagri.get("name"), cagri.get("args") or {}
    metinler = [v for v in giris.values() if isinstance(v, str)]
    if arac == "read_file":
        if not metinler:        # yol alanı yoksa neyin okunacağı bilinemez
            return agy_ret(tur, "Kişisel Veri Maskeleme kancası okunacak dosyanın yolunu bulamadı; araç durduruldu.")
        belgeler = [v for v in metinler if belge_mi(v)]
    elif arac == "run_command":
        belgeler = [b for v in metinler for b in komut_okur_mu(v)]
    else:
        return {"decision": "allow"}
    if not belgeler:
        return {"decision": "allow"}
    ad = ", ".join(sorted({os.path.basename(b.replace("\\", "/")) for b in belgeler}))
    return agy_ret(tur, YONLENDIR.format(ad=ad))


def ana_agy(tur: str) -> int:
    try:
        girdi = json.loads(sys.stdin.buffer.read().decode("utf-8", errors="replace") or "null")
        if not isinstance(girdi, dict):
            raise ValueError
        sonuc = karar_agy(tur, girdi)
    except Exception as e:      # okunamayan girdi ve kanca hatası açık bırakmaz
        sonuc = agy_ret(tur, f"Kişisel Veri Maskeleme kancası çalışmadı ({e.__class__.__name__}); işlem durduruldu.")
    sys.stdout.buffer.write(json.dumps(sonuc, ensure_ascii=True).encode("ascii"))
    return 0


def ana() -> int:
    if "--agy" in sys.argv:
        return ana_agy("ileti" if sys.argv[-1] == "ileti" else "arac")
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
