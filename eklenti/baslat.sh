#!/usr/bin/env bash
# Kişisel Veri Maskeleme Claude Code eklentisi başlatıcısı: çalışan bir Python 3.11+ bulur ve kancayı ya da ilk kurulumu
# onunla çalıştırır.
# - Kaynak: Claude Code kanca girdisi (stdin JSON); .claude-plugin/hooks.json çağırır
# - Çıktı: kanca: kanca.py'nin kararı · kur: kur.py'nin ilk açılış iletisi
# - Kullanım: bash eklenti/baslat.sh kanca | kur
#
# Python yoksa kapı AÇIK KALMAZ: kanca kararı burada, Python'suz verilir. Belge uzantılı bir dosyanın okunması ya da
# @ ile anılması durdurulur ve kullanıcıya Python kurması söylenir. Öteki araç çağrıları geçer (oturum kilitlenmez).
# Kanca başlayıp çökerse çıkış kodu 2 verilir: Claude Code yalnız 2'yi engel sayar, öteki kodlarda aracı çalıştırır.
#
# Python arama sırası:
#   1. KISISEL_VERI_MASKELEME_PYTHON (elle verilen yorumlayıcı, örn. masaüstü paketindeki program/python/python.exe)
#   2. ilk kurulumun açtığı ortam: $CLAUDE_PLUGIN_DATA/ortam
#   3. python3, python, py -3 (Windows'ta Microsoft Store yönlendiricisi Python sayılmaz: deneme komutu başarısız olur)
# Bulunan yol bir gün için $CLAUDE_PLUGIN_DATA/python-yolu dosyasında tutulur; her kancada yeniden aranmaz,
# yalnız hâlâ çalıştığı denenir.
# Son güncelleme: 2026-12-22

export PYTHONUTF8=1
KIP="${1:-kanca}"
DIZIN="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
VERI="${CLAUDE_PLUGIN_DATA:-$HOME/.kisisel-veri-maskeleme}"
BELLEK="$VERI/python-yolu"

# Windows Python'u Git Bash'in /c/... yolunu anlamaz: betik yolu yerel biçime çevrilir
yerel_yol() {
    if command -v cygpath >/dev/null 2>&1; then cygpath -m "$1"; else printf '%s' "$1"; fi
}

# $@: yorumlayıcı komutu (py -3 gibi çok sözcüklü olabilir); 3.11+ ise 0
dene() {
    "$@" -I -c 'import sys; sys.exit(0 if sys.version_info >= (3, 11) else 1)' >/dev/null 2>&1 </dev/null
}

PY=()
python_bul() {
    local aday satir
    if [ -r "$BELLEK" ]; then
        IFS= read -r satir < "$BELLEK" || satir=""
        if [ -n "$satir" ] && [ -n "$(find "$BELLEK" -mmin -1440 2>/dev/null)" ] && [ -f "$satir" ] && dene "$satir"; then
            PY=("$satir"); return 0
        fi
    fi
    for aday in "${KISISEL_VERI_MASKELEME_PYTHON:-}" "$VERI/ortam/Scripts/python.exe" "$VERI/ortam/bin/python"; do
        if [ -n "$aday" ] && [ -f "$aday" ] && dene "$aday"; then
            PY=("$aday"); return 0
        fi
    done
    for aday in python3 python "py -3"; do
        # shellcheck disable=SC2086
        command -v ${aday%% *} >/dev/null 2>&1 || continue
        # shellcheck disable=SC2086
        if dene $aday; then
            read -r -a PY <<< "$aday"
            # gerçek yolu belleğe yaz (py -3 ve Store takma adı her seferinde süreç başlatmasın)
            satir="$("${PY[@]}" -I -c 'import sys; print(sys.executable)' 2>/dev/null </dev/null | tr -d '\r')"
            if [ -n "$satir" ] && mkdir -p "$VERI" 2>/dev/null; then
                printf '%s\n' "$(yerel_yol "$satir")" > "$BELLEK" 2>/dev/null || true
            fi
            return 0
        fi
    done
    return 1
}

UZ='pdf|docx|doc|docm|xlsx|xlsm|xltx|xltm|xlsb|xls|pptx|ppt|pptm|ppsx|ppsm|pps|potx|potm|dotx|dotm|xlt|odp|ots|ott|jfif|heif|avif|udf|odt|ods|rtf|csv|png|jpg|jpeg|tif|tiff|bmp|webp|gif|heic|eml|msg|zip|eyp'
PYTHON_YOK="Kişisel Veri Maskeleme: bu bilgisayarda Python 3.11 ya da üstü bulunamadı, belge maskelenemiyor. Belge açılmadı. Python'u python.org'dan kurun (Microsoft Store sürümü değil) ve Claude Code'u yeniden başlatın; ya da masaüstü paketindeki program\\\\python\\\\python.exe yolunu KISISEL_VERI_MASKELEME_PYTHON ortam değişkenine yazın."

# Python'suz kanca kararı: yalnız belge uzantısı geçen okuma ve @ anması durur
python_yok_kanca() {
    local girdi olay
    girdi="$(cat)"
    olay="$(printf '%s' "$girdi" | grep -o -E '"hook_event_name"[[:space:]]*:[[:space:]]*"[A-Za-z]+"' | head -n 1)"
    case "$olay" in
        *'"UserPromptSubmit"')
            if printf '%s' "$girdi" | grep -q -i -E "@(\\\\\"[^\"]*|'[^']*|[^[:space:]]*|[A-Za-z]:[/\\\\][^\"@]*)\\.($UZ)([^A-Za-z0-9_]|\$)"; then
                printf '{"decision": "block", "reason": "%s"}\n' "$PYTHON_YOK"
            fi ;;
        *'"PreToolUse"')
            if printf '%s' "$girdi" | grep -q -E '"tool_name"[[:space:]]*:[[:space:]]*"(Read|Grep|Bash|PowerShell)"' &&
               printf '%s' "$girdi" | grep -q -i -E "\\.($UZ)([^A-Za-z0-9_]|\$)|\"(type|glob)\"[[:space:]]*:[[:space:]]*\"([^\"]*[.{,])?($UZ)([^A-Za-z0-9_]|\$)"; then
                printf '{"hookSpecificOutput": {"hookEventName": "PreToolUse", "permissionDecision": "deny", "permissionDecisionReason": "%s"}}\n' "$PYTHON_YOK"
            fi ;;
    esac
    exit 0
}

case "$KIP" in
    kanca)
        python_bul || python_yok_kanca
        "${PY[@]}" -I "$(yerel_yol "$DIZIN/kanca.py")"
        kod=$?
        case "$kod" in 0|2) exit "$kod" ;; esac
        rm -f "$BELLEK" 2>/dev/null          # kayıtlı yorumlayıcı bozulmuş olabilir: sonraki çağrıda yeniden aranır
        echo "Kişisel Veri Maskeleme: kanca çalışamadı (çıkış kodu $kod). Belgenin maskesiz okunmaması için işlem durduruldu. Yineliyorsa eklentiyi güncelleyin ya da /plugin ile kapatın." >&2
        exit 2 ;;
    kur)
        if ! python_bul; then
            cat >/dev/null
            printf '{"systemMessage": "%s"}\n' "$PYTHON_YOK"
            exit 0
        fi
        exec "${PY[@]}" -I "$(yerel_yol "$DIZIN/kur.py")" ;;
    *)
        echo "kullanım: bash baslat.sh kanca|kur" >&2
        exit 2 ;;
esac
