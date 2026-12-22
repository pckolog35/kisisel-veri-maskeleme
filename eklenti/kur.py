"""
Kişisel Veri Maskeleme eklentisinin ilk açılış kurulumu: maskeleme motorunun Python paketlerini eklentinin kendi klasörüne kurar
- Kaynak: eklenti/paketler.txt (sürümü ve SHA-256 özeti sabit paketler; sınama paketleri yoktur) · Claude Code SessionStart
  kancası (baslat.sh kur)
- Çıktı: $CLAUDE_PLUGIN_DATA/ortam (ayrı Python ortamı), durum.json, kurulum.log; ekrana yalnız kısa SessionStart iletisi
- Kullanım: bash eklenti/baslat.sh kur   (Claude Code her oturum açılışında çağırır; kurulu ise sessiz geçer)
  Kurulumu kapatmak: KISISEL_VERI_MASKELEME_KURULUM=0 (paketleri kendiniz kurarsınız)
Son güncelleme: 2026-12-22

Paketler PyPI'dan indirilir; özeti paketler.txt ile tutmayan dosya kurulmaz. Maskelemenin kendisi ağ bağlantısı açmaz. Kurulum arka planda sürer, oturumu bekletmez.
Bitene kadar kanca belgeleri yine durdurur, maskeli_oku "kurulum sürüyor" der: kapı hiçbir aşamada açık kalmaz.
"""
import hashlib
import json
import os
import re
import subprocess
import sys
import time
from pathlib import Path

PROG = Path(__file__).resolve().parents[1]
VERI = Path(os.environ.get("CLAUDE_PLUGIN_DATA") or Path.home() / ".kisisel-veri-maskeleme")
ORTAM = VERI / "ortam"
DURUM = VERI / "durum.json"
GUNLUK = VERI / "kurulum.log"
KILIT = VERI / "kurulum.kilit"
KILIT_DOSYASI = PROG / "eklenti" / "paketler.txt"
PIP_SECENEK = ("--require-hashes", "--only-binary=:all:")
EN_AZ_PYTHON = (3, 11)          # sabitlenen Pillow ve numpy sürümlerinin istediği alt sınır
KILIT_OMRU = 30 * 60            # yarıda kalmış kurulum 30 dakika sonra yeniden denenir
# maskeleme motorunun içe aktardığı modüller (requirements.txt çalışma bölümüyle aynı; sınama bunu denetler)
MODULLER = ("pypdfium2", "PIL", "numpy", "cv2", "openpyxl", "docx", "lxml", "onnxruntime")
SINAMA_BASI = "# yalnız sınama"


def gereksinimler() -> list:
    """requirements.txt'in çalışma bölümü: sınama başlığından önceki paket satırları."""
    satirlar = []
    for s in (PROG / "requirements.txt").read_text(encoding="utf-8").splitlines():
        if s.strip().startswith(SINAMA_BASI):
            break
        if s.strip() and not s.lstrip().startswith("#"):
            satirlar.append(s.strip())
    return satirlar


def gereksinim_ozeti() -> str:
    """Sabit paket listesinin özeti: liste değişince (güvenlik güncellemesi gibi) ortam yeniden kurulur."""
    return hashlib.sha256(KILIT_DOSYASI.read_text(encoding="utf-8").encode("utf-8")).hexdigest()[:16]


def ortam_python() -> Path:
    return ORTAM / ("Scripts/python.exe" if os.name == "nt" else "bin/python")


def ortam_guncel() -> bool:
    """Eklentinin kendi ortamı bu sürümün paket listesiyle mi kuruldu."""
    try:
        return (ORTAM / "kurulan.txt").read_text(encoding="utf-8").strip() == gereksinim_ozeti()
    except (OSError, ValueError):
        return False


def ortam_eski_python() -> bool:
    """Ortam EN_AZ_PYTHON'dan eski bir Python ile mi açılmış (pyvenv.cfg'den; okunamıyorsa False)."""
    try:
        m = re.search(r"^version\S*\s*=\s*(\d+)\.(\d+)", (ORTAM / "pyvenv.cfg").read_text(encoding="utf-8"), re.M)
    except (OSError, ValueError):
        return False
    return bool(m) and (int(m.group(1)), int(m.group(2))) < EN_AZ_PYTHON


def elle_komut() -> str:
    return f'"{sys.executable}" -m pip install {" ".join(PIP_SECENEK)} -r "{KILIT_DOSYASI}"'


def paketler_var_mi(python) -> bool:
    """Yorumlayıcı motorun bütün modüllerini bulabiliyor mu (içe aktarmadan, hızlı)."""
    kod = ("import importlib.util, sys; sys.exit(0 if all(importlib.util.find_spec(m) for m in %r) else 1)"
           % (MODULLER,))
    # -I değil -E: kullanıcının kendi (--user) kurduğu paketler de görülsün; -c çalışma klasörünü yola kattığından
    # klasör eklentinin veri klasörüdür (proje klasöründeki aynı adlı bir dosya içe aktarılmasın)
    VERI.mkdir(parents=True, exist_ok=True)
    try:
        return subprocess.run([str(python), "-E", "-c", kod], capture_output=True, timeout=60,
                              cwd=str(VERI)).returncode == 0
    except (OSError, subprocess.SubprocessError):
        return False


def adaylar() -> list:
    """Motoru çalıştırabilecek yorumlayıcılar, öncelik sırasıyla. Eklentinin kendi ortamı yalnız güncelse adaydır."""
    liste = []
    elle = os.environ.get("KISISEL_VERI_MASKELEME_PYTHON")
    if elle:
        liste.append(Path(elle))
    liste += ([ortam_python()] if ortam_guncel() else []) + [Path(sys.executable)]
    return [p for p in liste if p.is_file()]


def calisma_python():
    """Kayıtlı ve hâlâ geçerli motor yorumlayıcısı; yoksa None. sunucu.py da bunu kullanır."""
    try:
        d = json.loads(DURUM.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    p = Path(d.get("python") or "")
    return p if d.get("ozet") == gereksinim_ozeti() and p.is_file() else None


def durum_yaz(python, **ek) -> None:
    VERI.mkdir(parents=True, exist_ok=True)
    DURUM.write_text(json.dumps({"python": str(python), "ozet": gereksinim_ozeti(), "zaman": time.strftime("%Y-%m-%d %H:%M"),
                                 **ek}, ensure_ascii=False), encoding="utf-8")


def kilit_canli() -> bool:
    try:
        return time.time() - KILIT.stat().st_mtime < KILIT_OMRU
    except OSError:
        return False


def ileti(metin: str) -> None:
    sys.stdout.write(json.dumps({"systemMessage": "Kişisel Veri Maskeleme: " + metin}, ensure_ascii=False) + "\n")


def arka_plan_baslat() -> None:
    """Kurulumu oturumdan bağımsız süreçte başlatır; bu süreç hemen döner."""
    VERI.mkdir(parents=True, exist_ok=True)
    KILIT.write_text(str(os.getpid()), encoding="utf-8")
    secenek = {}
    if os.name == "nt":
        secenek["creationflags"] = (subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP
                                    | subprocess.CREATE_NO_WINDOW)
    else:
        secenek["start_new_session"] = True
    with open(GUNLUK, "ab") as g:
        subprocess.Popen([sys.executable, "-I", str(Path(__file__).resolve()), "--arka"], stdin=subprocess.DEVNULL,
                         stdout=g, stderr=g, close_fds=True, **secenek)


class PythonEski(RuntimeError):
    """Kurulumu başlatan Python sabit paketler için eski."""


def kur() -> int:
    """Arka plan süreci: ortamı açar, paketleri kurar, sonucu durum.json'a yazar."""
    try:
        print(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] kurulum başladı: {sys.executable}", flush=True)
        if sys.version_info < EN_AZ_PYTHON:
            raise PythonEski(f"Python {EN_AZ_PYTHON[0]}.{EN_AZ_PYTHON[1]} ya da üstü gerekir")
        if not ortam_python().is_file() or ortam_eski_python():
            subprocess.run([sys.executable, "-m", "venv", "--clear", str(ORTAM)], check=True)
        subprocess.run([str(ortam_python()), "-m", "pip", "install", "--disable-pip-version-check", "--no-input",
                        *PIP_SECENEK, "-r", str(KILIT_DOSYASI)], check=True)
        if not paketler_var_mi(ortam_python()):
            raise RuntimeError("paketler kuruldu ama motor modülleri bulunamadı")
        (ORTAM / "kurulan.txt").write_text(gereksinim_ozeti() + "\n", encoding="utf-8")
        durum_yaz(ortam_python())
        print("kurulum tamamlandı", flush=True)
        return 0
    except Exception as e:                       # sonuç kaydedilir; bir sonraki oturum kullanıcıya bildirir
        print(f"kurulum başarısız: {e.__class__.__name__}: {e}", flush=True)
        VERI.mkdir(parents=True, exist_ok=True)
        DURUM.write_text(json.dumps({"hata": f"{e.__class__.__name__}", "ozet": gereksinim_ozeti(),
                                     "zaman": time.strftime("%Y-%m-%d %H:%M")}, ensure_ascii=False), encoding="utf-8")
        return 1
    finally:
        try:
            KILIT.unlink()
        except OSError:
            pass


def oturum_acilisi() -> int:
    """SessionStart: hazırsa sessiz; değilse kurulumu başlatır ya da durumunu söyler. Her zaman 0 döner."""
    if calisma_python():
        return 0
    for p in adaylar():                            # paketler zaten kurulu bir Python varsa kurulum gerekmez
        if paketler_var_mi(p):
            durum_yaz(p)
            return 0
    if kilit_canli():
        ileti("ilk kurulum sürüyor. Bitene kadar belgeler açılmaz, maskeli_oku aracı beklemenizi söyler.")
        return 0
    try:
        onceki = json.loads(DURUM.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        onceki = {}
    if os.environ.get("KISISEL_VERI_MASKELEME_KURULUM", "").strip() == "0":
        ileti("otomatik kurulum kapalı ve maskeleme paketleri bulunamadı. Belgeler açılmaz. Kurmak için: "
              + elle_komut())
        return 0
    if onceki.get("hata") and onceki.get("ozet") == gereksinim_ozeti():
        ileti(f"önceki kurulum başarısız oldu ({onceki['hata']}), yeniden deneniyor. Ayrıntı: {GUNLUK}")
    else:
        ileti("ilk kurulum başladı. Maskeleme paketleri (pypdfium2, Pillow, numpy, OpenCV, openpyxl, python-docx, "
              "lxml, onnxruntime) PyPI'dan indirilip yalnız bu eklentinin klasörüne kuruluyor; birkaç dakika sürer. "
              "Bu sürede belgeler açılmaz. Maskeleme ağ bağlantısı açmaz; kurulumu istemiyorsanız "
              "KISISEL_VERI_MASKELEME_KURULUM=0 tanımlayın.")
    arka_plan_baslat()
    return 0


def sunucu_acilisi() -> None:
    """Yerel araç sunucusu açılırken (oturum kancası olmayan araçlar: Gemini CLI, Cursor, Codex, Claude Desktop):
    paketler hiçbir yorumlayıcıda yoksa kurulumu sessizce başlatır. Ekrana yazmaz (stdout protokolündür)."""
    if calisma_python():
        return
    for p in adaylar():
        if paketler_var_mi(p):
            durum_yaz(p)
            return
    if kilit_canli() or os.environ.get("KISISEL_VERI_MASKELEME_KURULUM", "").strip() == "0":
        return
    arka_plan_baslat()


def ana() -> int:
    if "--arka" in sys.argv[1:]:
        return kur()
    try:
        sys.stdin.read()                            # kanca girdisi okunur ve bırakılır
    except (OSError, ValueError):
        pass
    try:
        return oturum_acilisi()
    except Exception as e:                       # oturum açılışı kilitlenmez; kapıyı kanca tutar
        ileti(f"kurulum denetimi çalışmadı ({e.__class__.__name__}). Belgeler yine açılmaz.")
        return 0


if __name__ == "__main__":
    sys.exit(ana())
