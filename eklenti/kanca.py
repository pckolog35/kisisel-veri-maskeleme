"""
Kişisel Veri Maskeleme Claude Code kancası: belgenin asıl hâlinin sohbete okunmasını durdurur, maskeli okumaya yönlendirir
- Kaynak: Claude Code kanca girdisi (stdin JSON). PreToolUse: Read, Grep, Bash, PowerShell · UserPromptSubmit: @dosya anması
- Çıktı: belge uzantılı asıl dosya okunacaksa ret ve sebep (maskeli_oku aracını kullan); başka her durumda sessiz geçiş
- Kullanım: python -I eklenti/kanca.py   (eklentinin .claude-plugin/hooks.json dosyası çağırır)
  Ek uzantı: KISISEL_VERI_MASKELEME_UZANTI=".txt;.md" ortam değişkeni (varsayılan listeye eklenir)
  Antigravity: python -I eklenti/kanca.py --agy arac|ileti   (kökteki hooks.json çağırır; her durumda karar JSON'u basar)
Son güncelleme: 2026-12-22 (komut ikamesi, Grep, uzantı değiştiren kopya, joker ve @ anması yazımları kapatıldı)
"""
import fnmatch
import glob
import itertools
import json
import os
import re
import sys

UZANTILAR = {".pdf", ".docx", ".doc", ".docm", ".xlsx", ".xlsm", ".xltx", ".xltm", ".xlsb", ".xls", ".pptx", ".ppt", ".udf", ".odt", ".ods", ".rtf",
             ".csv", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp", ".gif", ".heic", ".eml", ".msg",
             ".zip", ".eyp",
             ".pptm", ".ppsx", ".ppsm", ".pps", ".potx", ".potm", ".dotx", ".dotm", ".xlt", ".odp", ".ots", ".ott", ".jfif", ".heif", ".avif"}
# Zip ve e-Yazışma paketi (13.12.2026): içindeki belge "unzip -p", "tar -xO" ya da betikle ekrana basılabiliyordu. Klasöre
# çıkarmak da durdurulur: çıkan .txt, .xml gibi listede olmayan dosyalar serbestçe okunurdu. maskeli_oku paketi açar.
# Dosyanın içeriğini okumayan komutlar (ad, taşıma, kopya, klasör); zincirin her halkası bunlardan biri olmalı
GUVENLI = {"ls", "dir", "get-childitem", "gci", "test-path", "mkdir", "md", "new-item", "cp", "copy", "copy-item", "mv",
           "move", "move-item", "ren", "rename-item", "stat", "du", "cd", "set-location", "pwd", "echo", "explorer",
           "explorer.exe", "start", "invoke-item", "ii", "get-filehash", "sha256sum", "rm", "del", "erase", "unlink",
           "remove-item", "ri"}
# Kopya, taşıma ve ad değiştirme (22.12.2026): hedef belge uzantısı taşımazsa ("cp a.csv a.txt") sonraki okuma
# kancadan geçerdi. Hedef belge uzantılı ya da klasör olmalı.
KOPYA = {"cp", "copy", "copy-item", "cpi", "mv", "move", "move-item", "mi", "ren", "rename-item", "rni"}
# Dosya içeriğini basan komutlar: joker ("cat *", "gc a.cs*") çalışma klasöründe açılıp belgeye denk geliyor mu bakılır
OKUYAN = {"cat", "type", "gc", "get-content", "head", "tail", "less", "more", "bat", "strings", "xxd", "od", "hexdump",
          "format-hex", "nl", "tac", "rev", "sort", "uniq", "cut", "paste", "column", "tr", "awk", "gawk", "sed", "grep",
          "egrep", "fgrep", "rg", "findstr", "select-string", "sls", "import-csv", "ipcsv", "diff", "cmp", "fold",
          "base64", "tee"}
JOKER_SINIRI = 5000
# git'in içerik basmayan iki işi: dosyayı hazırlığa alma ve durum. -p, -i, -e, -v (fark basar) bilerek dışarıda
GIT_GUVENLI = re.compile(r"""\s*git(?:\.exe)?\s+(?:add|status)(?:\s+(?:--|-[Afun]|--all|--force|--update|--dry-run|-s|-b|-sb|"""
                         r"""--short|--branch|--porcelain|"[^"]*"|'[^']*'|[^\s"'\-][^\s"']*))*\s*""")
# Base64 ile taşınan belge (14.12.2026): belge bir .json ya da .txt içine base64 olarak konursa uzantı listesi onu
# tanımaz; dosyayı okuyup çözen komut maskelemeyi atlatırdı. Çözme komutu kullanıcıya sorulur; dosyanın içinde belge
# başlangıcının (PDF, zip/Office, eski Office, PNG, JPEG, TIFF) base64'ü ve ardından uzun bir öbek varsa dosya okunmaz.
# Aynı örüntü tarama.py içinde B64_BELGE adıyla durur (sınama ikisinin aynı olduğunu denetler).
# Öbek satır kırılmalı (base64 -w 76) ya da JSON kaçışlı (\\n, \\/) olabilir.
B64_BELGE = rb"(JVBERi0|UEsDB[A-Za-z0-9+/]|0M8R4KGx|iVBORw0KGgo|/9j/4|SUkqA|TU0AK)(?:[A-Za-z0-9+/\r\n]|\\[rn/]){200}"
B64_RESIM = (b"iVBORw0KGgo", b"/9j/4", b"SUkqA", b"TU0AK")    # web sayfasına gömülü (data:…;base64,) resim sayılmaz
B64_TARAMA_SINIRI = 64 * 1024 * 1024
B64_COZ = re.compile(r"""\bbase64\b[^|;&\n]*\s(?:-d|--decode|-D)\b|\bcertutil(?:\.exe)?\s+[-/]decode\b|frombase64string|"""
                     r"""\b(?:\w*b64decode|decodebytes|a2b_base64)\b|\batob\s*\(|\bopenssl\s+(?:base64|enc)\b[^|;&\n]*\s-d\b|"""
                     r"""buffer\.from\s*\([^)]*base64""", re.I)
COZ_SOR = ("Kişisel Veri Maskeleme: komut base64 çözüyor. Base64 içinde taşınan belge çözülürse maskelenmeden okunur. "
           "Çözülen içerik bir belge (PDF, Word, Excel, fotoğraf) ise belge dosyasını maskeli_oku aracına verin; değilse onaylayın.")
B64_YONLENDIR = ("Kişisel Veri Maskeleme: bu dosyanın içinde base64 ile taşınan belge var ({ad}); asıl hâli sohbete "
                 "okunmaz ve çözülmez. maskeli_oku aracını dosya yoluyla çağır; araç içindeki belgeleri bu bilgisayarda "
                 "maskeler.")


def b64_belge_var(yol: str, cwd: str = "") -> bool:
    """Dosyanın ilk 64 MB'ında base64 ile taşınan belge izi var mı. Okunamayan ya da olmayan dosyada False (Read aracı
    kendi hatasını verir)."""
    p = yol.strip().strip("\"'")
    if cwd and not os.path.isabs(p):
        p = os.path.join(cwd, p)
    try:
        with open(p, "rb") as f:
            veri = f.read(B64_TARAMA_SINIRI)
    except (OSError, ValueError):
        return False
    for m in re.finditer(B64_BELGE, veri):
        if m.group(1) in B64_RESIM and veri[max(0, m.start() - 8):m.start()] == b";base64,":
            continue
        return True
    return False


YONLENDIR = ("Kişisel Veri Maskeleme: bu belgenin asıl hâli sohbete okunmaz. İçeriği gerekiyorsa maskeli_oku aracını "
             "çağır (yol: {ad}); araç belgeyi bu bilgisayarda maskeler ve yalnız maskeli metni verir. Araç metin vermezse "
             "belgeyi başka yoldan okuma, sebebi kullanıcıya bildir.")


KOPYA_IZI = re.compile(r"(?:^|[|;&\n])\s*(?:%s)\s" % "|".join(sorted(KOPYA)), re.I)
KOPYA_NOTU = (" Komut yalnız kopyalıyor, taşıyor ya da adını değiştiriyorsa hedefi aynı belge uzantısıyla ya da sonu / "
              "ile biten klasör olarak yaz.")


def uzantilar() -> set:
    ek = os.environ.get("KISISEL_VERI_MASKELEME_UZANTI", "")
    return UZANTILAR | {("." + u.strip().lstrip(".")).lower() for u in re.split(r"[;,\s]+", ek) if u.strip()}


def belge_mi(yol: str) -> bool:
    """Yol belge uzantılı mı. Windows adın sonundaki nokta ve boşluğu atar, ":" sonrasını dosyanın veri akışı sayar:
    "a.csv." ve "a.csv::$DATA" da a.csv'dir (22.12.2026)."""
    ad = re.split(r"[\\/]", yol.strip().strip("\"'"))[-1]
    return any(os.path.splitext(p.rstrip(" ."))[1].lower() in uzantilar() for p in ad.split(":"))


def _uz_secenek() -> str:
    return "|".join(re.escape(u[1:]) for u in sorted(uzantilar(), key=len, reverse=True))


# Komut içinde belge uzantılı sözcük: tırnaklı yol ya da boşluksuz parça
def _belge_parcalari(komut: str) -> list:
    ux = _uz_secenek()
    rx = re.compile(r"""("[^"]*\.(?:%s)"|'[^']*\.(?:%s)'|[^\s"'|;&<>()]+\.(?:%s))(?![\w])""" % (ux, ux, ux), re.I)
    return [m.group(1).strip("\"'") for m in rx.finditer(komut)]


def _program_cagrisi(halka: str) -> bool:
    """Maskeleme programının kendi çağrısı (python tarama.py --konsol): asıl belgeyi okur ama yalnız maskeli kopya yazar.
    Halka Python yorumlayıcısıyla başlamalı ve yorum taşımamalı: "cat a.csv # tarama.py --konsol" program çağrısı
    değildir (22.12.2026)."""
    return not re.search(r"\s#", halka) and bool(re.match(
        r"""\s*(?:PYTHON(?:UTF8|IOENCODING)=\S+\s+)*&?\s*(?:"(?:[^"]*[\\/])?|'(?:[^']*[\\/])?|(?:[^\s"']*[\\/])?)"""
        r"""(?:python(?:w|\d(?:\.\d+)?)?|py)(?:\.exe)?["']?(?:\s+-(?:[IEsuB]|\d(?:\.\d+)?|X\s*utf8))*\s+"""
        r"""(?:"(?:[^"]*[\\/])?tarama\.py"|'(?:[^']*[\\/])?tarama\.py'|(?:[^\s"']*[\\/])?tarama\.py)\s+--konsol\b""",
        halka, re.I))


def _ikame_var(komut: str, kabuk: str) -> bool:
    """Komutun içinde başka komut çalışıyor mu: $(…), ters tırnak, <(…); PowerShell'de her ayraç içi ifade.
    "echo $(cat a.csv)" yalnız ilk sözcüğe bakılınca zararsız görünürdü (22.12.2026)."""
    if "$(" in komut or re.search(r"[<>]\(", komut) or (kabuk != "PowerShell" and "`" in komut):
        return True
    if kabuk == "Bash":
        return False
    # tırnak içindeki düz ayraç ("a (1).pdf") ifade değildir; ters tırnak kaçışı varsa tırnak eşlemesine güvenilmez
    return "(" in (komut if "`" in komut else re.sub(r""""[^"]*"|'[^']*'""", "", komut))


def _komut_adi(halka: str) -> str:
    ilk = re.match(r"\s*([^\s]+)", halka)
    return re.split(r"[\\/]", ilk.group(1).strip("\"'&"))[-1].lower() if ilk else ""


def _sozcukler(halka: str) -> list:
    """Halkanın ilk sözcükten sonraki parçaları (tırnaklı bölüm bütün kalır, tırnağıyla döner)."""
    return re.findall(r"""(?:"[^"]*"|'[^']*'|[^\s"'])+""", halka)[1:]


def _yerinde(yol: str, cwd: str) -> str:
    """Kabuktaki yolu çalışma klasörüne göre çözer; Git Bash'in /c/… yazımı Windows yoluna çevrilir."""
    yol = os.path.expanduser(yol.replace('"', "").replace("'", ""))
    if os.name == "nt":
        yol = re.sub(r"^/([A-Za-z])(?=/|$)", r"\1:", yol)
        yol = yol + "/" if yol.endswith(":") else yol
    return os.path.join(cwd or os.getcwd(), yol)


def _hedef_uygun(halka: str, cwd: str, powershell: bool, acilan: set) -> bool:
    """Kopya, taşıma ya da ad değiştirme komutunun hedefi belge uzantılı mı ya da klasör mü."""
    konum, hedef, atla = [], None, ""
    for w in _sozcukler(halka):
        a = w.lower()
        if atla:
            if atla == "hedef":
                hedef = w
            elif atla == "kaynak":
                konum.insert(0, w)
            atla = ""
        elif w.startswith("#"):
            break
        elif powershell and re.match(r"-(?:d[a-z]*|ne?w?[a-z]*)(?::|$)", a):       # -Destination, -NewName ve kısaltmaları
            hedef = w.split(":", 1)[1] if ":" in w else None
            atla = "" if hedef else "hedef"
        elif powershell and re.match(r"-(?:pat?h?|l[a-z]*|psp[a-z]*)$", a):        # -Path, -LiteralPath
            atla = "kaynak"
        elif powershell and re.match(r"-(?:fi[a-z]*|i[a-z]*|e[a-z]*|cr[a-z]*|to[a-z]*|fr[a-z]*)$", a):
            atla = "deger"
        elif not powershell and re.match(r"(?:-[a-z]*t|--target-directory)$", w):
            atla = "hedef"
        elif not powershell and a.startswith("--target-directory="):
            hedef = w.split("=", 1)[1]
        elif not powershell and w == "-S":
            atla = "deger"
        elif w.startswith("-") or re.fullmatch(r"/[a-z]", a):
            continue
        else:
            konum.append(w)
    if hedef is None:
        if len(konum) < 2:                 # hedef yazılmadı: PowerShell bulunulan klasöre aynı adla kopyalar
            return True
        hedef = konum[-1]
    h = hedef.replace('"', "").replace("'", "")
    if re.match(r"/(?:dev|proc)/", h):
        return False
    if belge_mi(h) or h.endswith(("/", "\\")) or h in (".", "..") or h in acilan:
        return True
    return "$" not in h and os.path.isdir(_yerinde(h, cwd))


def _halka_okumaz(halka: str, cwd: str, kabuk: str, acilan: set) -> bool:
    """Halka, içinde adı geçen belgenin içeriğini okumuyor mu."""
    if not halka.strip() or _program_cagrisi(halka) or GIT_GUVENLI.fullmatch(halka):
        return True
    ad = _komut_adi(halka)
    if ad not in GUVENLI | KOPYA or re.search(r"\s-(?:Raw|Encoding|Redirect\w*)\b|>\s*\S", halka, re.I):
        return False
    if ad == "new-item" and re.search(r"link|junction|\s-(?:v|ta)", halka, re.I):    # bağ, belgeyi başka adla açar
        return False
    if ad in ("mkdir", "md"):
        acilan |= {w.strip("\"'") for w in _sozcukler(halka)}
    if ad in KOPYA:                        # kabuk bilinmiyorsa (Antigravity) iki yazım da uygun olmalı
        return all(_hedef_uygun(halka, cwd, ps, acilan) for ps in (True, False)
                   if kabuk not in ("Bash", "PowerShell") or ps == (kabuk == "PowerShell"))
    return True


def _joker_belgesi(sozcuk: str, cwd: str) -> str:
    """Joker taşıyan yolun ilk denk geldiği belge; yoksa boş metin."""
    temiz = sozcuk.replace('"', "").replace("'", "")
    son = re.split(r"[\\/]", temiz)[-1].rpartition(".")
    if "$" in temiz:                       # değişkenli yol açılamaz: uzantı kalıbına bakılır
        return temiz if son[1] and _uz_kalibi(son[2]) else ""
    try:
        bulunan = glob.iglob(_yerinde(temiz, cwd))
        return next((os.path.basename(b) for b in itertools.islice(bulunan, JOKER_SINIRI) if belge_mi(b)), "")
    except (OSError, ValueError, re.error):
        return ""


def _uz_kalibi(kalip: str) -> bool:
    """Uzantı kalıbı ("csv", "c*", "cs?") belge uzantısına denk mi; yalnız "*" her dosyadır, sayılmaz."""
    return bool(kalip.strip("*")) and any(fnmatch.fnmatchcase(u[1:], kalip.lower()) for u in uzantilar())


def _joker_belgeleri(komut: str, cwd: str, kabuk: str) -> list:
    """İçerik basan (ya da uygunsuz hedefe kopyalayan) komutta jokerin denk geldiği belgeler."""
    bulunan, acilan = [], set()
    for halka in re.split(r"[|;&\n()`]", komut):
        ad, sozcukler = _komut_adi(halka), _sozcukler(halka)
        ad = ad[:-4] if ad.endswith(".exe") else ad
        if ad in ("cd", "set-location", "sl", "pushd") and sozcukler:
            cwd = _yerinde(sozcukler[-1], cwd)
        elif ad in OKUYAN or ad in KOPYA:
            arama = ad in ("grep", "egrep", "fgrep", "rg", "findstr", "select-string", "sls", "sed", "awk", "gawk")
            for w in sozcukler:
                # tırnaklı joker Bash'te açılmaz; arama komutunda tırnaklı sözcük aranan ifadedir
                if not re.search(r"[*?\[]", w) or w[0] in "\"'" and (kabuk == "Bash" or arama):
                    continue
                belge = _joker_belgesi(w, cwd)
                if belge and (ad in OKUYAN or not _halka_okumaz(halka, cwd, kabuk, acilan)):
                    bulunan.append(belge)
    return bulunan


def komut_okur_mu(komut: str, cwd: str = "", kabuk: str = "") -> list:
    """Komut belge uzantılı bir dosyanın içeriğini okuyabilecekse o belgelerin adları; yoksa boş liste."""
    belgeler = _belge_parcalari(komut)
    if not belgeler:
        return _joker_belgeleri(komut, cwd, kabuk)
    if _ikame_var(komut, kabuk):
        return belgeler
    # belge anılan komutta HER halka güvenli olmalı: "ls *.pdf | xargs cat" ikinci halkada okur
    acilan = set()
    if all(_halka_okumaz(h, cwd, kabuk, acilan) for h in re.split(r"\|\||&&|[|;&\n]", komut)):
        return []
    return belgeler


def aranan_belgeler(giris: dict) -> list:
    """Grep aracının hedefi belgeyse adı: tek dosya yolu, belge uzantılı süzgeç (glob) ya da tür. Klasör araması
    geçer; klasördeki metin biçimli belgeden (CSV, e-posta) satır getirebilir (BILINEN-SINIRLAR)."""
    yol, suzgec, tur = (str(giris.get(k) or "") for k in ("path", "glob", "type"))
    if belge_mi(yol):
        return [yol]
    if "." + tur.lower() in uzantilar():
        return ["*." + tur]
    for parca in re.split(r"\s+", suzgec.strip()):
        if parca and not parca.startswith("!"):
            # "*.{csv,txt}" ve "*.csv,*.txt": son noktadan sonraki her seçenek ayrı kalıptır
            if any(_uz_kalibi(u) for son in re.findall(r"\.(\{[^}]*\}|[^.,{}/\\]+)(?=$|,|\})", parca)
                   for u in son.strip("{}").replace(" ", "").split(",")):
                return [parca]
    return []


def _bosluklu_yol(kalan: str, uz, cwd: str) -> str:
    """Tırnaksız ve boşluklu @ yolu ("@C:/x/Bina Sunumu.pptx", 23.12.2026). Yolun nerede bittiği yazımdan anlaşılmaz: diskte
    bulunan ad kesindir; bulunamıyorsa yalnız sürücüyle başlayan ve ilk parçası uzantısız yol belge sayılır."""
    satir = re.split(r"[\r\n]|\s@", kalan, maxsplit=1)[0][:400]
    adaylar = [satir[:m.end()] for m in uz.finditer(satir)]
    for a in adaylar:
        if os.path.isfile(_yerinde(a, cwd)):
            return a
    ilk = satir.split()[0] if satir.split() else ""
    tam = re.match(r"[A-Za-z]:[\\/]|\\\\|/[a-zA-Z]/", ilk)
    if not adaylar or not tam or ilk[-1] in "/\\" or re.search(r"\.[A-Za-z]\w{0,7}\W*$", ilk) or os.path.exists(_yerinde(ilk, cwd)):
        return ""
    # arada ikinci bir yol başlıyorsa ("@C:/x/src ile D:/y/rapor.pdf") belge ona aittir, anılan yola değil
    return "" if re.search(r"\s(?:[A-Za-z]:)?[\\/]", adaylar[0]) else adaylar[0]


def anilan_belgeler(ileti: str, cwd: str = "") -> list:
    """İletide @ ile anılan belge uzantılı dosyalar. @ ayraçtan ya da tırnaktan sonra da gelebilir; adın ardından gelen
    noktalama, satır aralığı (#L1-5) ve ek ('yi) ada sayılmaz. E-posta adresi (ornek@alan.pdf) anma değildir."""
    # uzantıdan sonra ad sürüyorsa (a.csv.txt, a.pdf-notlar, a.zip/oku.md) belge değildir
    uz = re.compile(r".*?\.(?:%s)(?![\w\\/]|[.\-]\w)" % _uz_secenek(), re.I | re.S)
    son = re.compile(r"\.(?:%s)(?![\w\\/]|[.\-]\w)" % _uz_secenek(), re.I)
    belgeler = []
    for m in re.finditer(r"""(?<![\w.%+\-])@(?:"([^"]+)"|'([^']+)'|((?:\\\ |\S)+))""", ileti):
        ad = m.group(1) or m.group(2)
        if ad:
            belgeler += [ad] if belge_mi(re.sub(r"#L[\d\-L]+$", "", ad)) else []
        else:
            b = uz.match(m.group(3))
            b = b.group(0) if b else _bosluklu_yol(ileti[m.start(3):], son, cwd)
            belgeler += [b] if b else []
    return belgeler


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
        hazir = hazir.replace('@"' + b_ + '"', '"' + b_ + '"').replace("@'" + b_ + "'", "'" + b_ + "'").replace("@" + b_, b_)
    hazir = hazir.strip()
    if hazir != ileti.strip() and len(hazir) <= HAZIR_ILETI_SINIRI and "@" + belgeler[0] not in hazir:
        metin += "\nBirinci yol için hazır ileti (kopyalayıp gönderin):\n" + hazir
    return metin


def karar(girdi: dict):
    """Kanca girdisine göre (stdout metni, çıkış kodu); geçişte (None, 0)."""
    olay = girdi.get("hook_event_name")
    if olay == "UserPromptSubmit":
        belgeler = anilan_belgeler(girdi.get("prompt") or "", girdi.get("cwd") or "")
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
        if not belgeler and yol and b64_belge_var(yol, girdi.get("cwd") or ""):
            return _ret(B64_YONLENDIR.format(ad=os.path.basename(yol.replace("\\", "/")))), 0
    elif arac == "Grep":
        belgeler, yol = aranan_belgeler(giris), str(giris.get("path") or "")
        if not belgeler and yol and b64_belge_var(yol, girdi.get("cwd") or ""):
            return _ret(B64_YONLENDIR.format(ad=os.path.basename(yol.replace("\\", "/")))), 0
    elif arac in ("Bash", "PowerShell"):
        komut = giris.get("command") or ""
        belgeler = komut_okur_mu(komut, girdi.get("cwd") or "", arac)
        if belgeler and KOPYA_IZI.search(komut):
            ad = ", ".join(sorted({os.path.basename(b.replace("\\", "/")) for b in belgeler}))
            return _ret(YONLENDIR.format(ad=ad) + KOPYA_NOTU), 0
        if not belgeler and B64_COZ.search(komut):
            return json.dumps({"hookSpecificOutput": {"hookEventName": "PreToolUse", "permissionDecision": "ask",
                                                      "permissionDecisionReason": COZ_SOR}}, ensure_ascii=False), 0
    else:
        return None, 0
    if not belgeler:
        return None, 0
    ad = ", ".join(sorted({os.path.basename(b.replace("\\", "/")) for b in belgeler}))
    return _ret(YONLENDIR.format(ad=ad)), 0


def _ret(neden: str) -> str:
    return json.dumps({"hookSpecificOutput": {"hookEventName": "PreToolUse", "permissionDecision": "deny",
                                              "permissionDecisionReason": neden}}, ensure_ascii=False)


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
        b64 = [v for v in metinler if not belgeler and b64_belge_var(v)]
        if b64:
            return agy_ret(tur, B64_YONLENDIR.format(ad=os.path.basename(b64[0].replace("\\", "/"))))
    elif arac == "run_command":
        belgeler = [b for v in metinler for b in komut_okur_mu(v, next((str(giris[k]) for k in ("Cwd", "cwd") if giris.get(k)), ""))]
        if not belgeler and any(B64_COZ.search(v) for v in metinler):   # Antigravity'de "sor" kararı yok: durdurulur
            return agy_ret(tur, COZ_SOR.replace("değilse onaylayın", "değilse komutu kullanıcı kendisi çalıştırsın"))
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
