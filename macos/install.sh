#!/bin/bash
# Office-Live – instalace MCP serverů word-live, excel-live a ppt-live pro Claude Code na macOS
# (živé úpravy dokumentů ve Wordu, sešitů v Excelu a prezentací v PowerPointu)
#
# Použití (Terminál):  bash ~/Downloads/office-live-macos/install.sh [--no-claude-md] [--python /cesta/python3]
#                                                               [--user-name "Jméno Příjmení"] [--server-only]
#                                                               [--server-key "ssh-ed25519 AAAA… server"]
#   --server-only: jen server pro vzdálený Claude Code (přes SSH) – bez registrace, CLAUDE.md a ikony
#   --server-key:  varianta „server volá tento počítač“: klíč serveru se zapíše do ~/.ssh/authorized_keys
#                  omezený na command="…ol_ssh.sh",restrict – rozcestník spustí jen server word-live,
#                  excel-live nebo ppt-live (podle slova excel / ppt v příkazu SSH), nic jiného;
#                  opačná varianta „tento počítač otevře tunel na server“ je v menu ikony (Kde běží Claude Code)
#
# Co udělá:
#   1. najde Python 3.10+ (Homebrew / python.org),
#   2. vytvoří virtuální prostředí ~/.claude/tools/office-live/venv a nainstaluje balíček mcp 2.x,
#   3. zkopíruje servery do ~/.claude/tools/office-live/ (z dřívější word-live převezme nastavení),
#   4. zaregistruje je v ~/.claude.json (uživatelská úroveň, všechny projekty; excel-live / ppt-live jen když
#      najde Excel / PowerPoint),
#   5. ověří, že servery naběhnou (macOS se může zeptat na povolení ovládat Word / Excel / PowerPoint),
#   6. vypíše jméno agenta ve Wordu: Claude + iniciály (např. ClaudeMS); jméno bere z účtu macOS,
#      jiné lze zadat --user-name "Jméno Příjmení" (uloží se do config.json),
#   7. doplní / aktualizuje pokyn v ~/.claude/CLAUDE.md (vypnout: --no-claude-md),
#   8. nainstaluje a spustí ikonu Office-Live v liště nabídek (hlídání úkolů v komentářích, pozastavení);
#      spouští se po přihlášení (vypnout: --no-autostart). Ruční spuštění: dvojklik na Office-Live.command.
# Lze spustit opakovaně (aktualizace na novou verzi).
set -euo pipefail

HERE="$(cd "$(dirname "$0")" && pwd)"
# soubor ze zipu (vše v jedné složce) nebo z repozitáře (macos/ + common/ + docs/navod.md)
src() {
  if [ -f "$HERE/$1" ]; then echo "$HERE/$1"
  elif [ "$1" = "README.md" ] && [ -f "$HERE/../docs/navod.md" ]; then echo "$HERE/../docs/navod.md"
  else echo "$HERE/../common/$1"; fi
}
ADD_MD=1
PY_ARG=""
USER_NAME=""
AUTOSTART=1
SERVER_ONLY=0
SERVER_KEY=""
TH="$HOME"          # jen pro testování: --home <adresář>
while [ $# -gt 0 ]; do
  case "$1" in
    --no-claude-md) ADD_MD=0 ;;
    --python) PY_ARG="$2"; shift ;;
    --home) TH="$2"; shift ;;
    --user-name) USER_NAME="$2"; shift ;;
    --no-autostart) AUTOSTART=0 ;;
    --server-only) SERVER_ONLY=1; ADD_MD=0; AUTOSTART=0 ;;
    --server-key) SERVER_KEY="$2"; shift ;;
    *) echo "Neznámý parametr: $1"; exit 2 ;;
  esac
  shift
done

c_ok()   { printf '   \033[32mOK\033[0m  %s\n' "$1"; }
c_warn() { printf '   \033[33m!\033[0m   %s\n' "$1"; }
step()   { printf '\n\033[36m== %s\033[0m\n' "$1"; }
selftest_others() {  # excel-live / ppt-live: neběžící aplikace instalaci nezastaví (selftest jen upozorní)
  if [ -d "/Applications/Microsoft Excel.app" ]; then
    "$VPY" "$DEST/selftest.py" "$VPY" "$DEST/excel_server_mac.py" || c_warn "excel-live se nespustil – viz chyba výše"
  fi
  if [ -d "/Applications/Microsoft PowerPoint.app" ]; then
    "$VPY" "$DEST/selftest.py" "$VPY" "$DEST/ppt_server_mac.py" || c_warn "ppt-live se nespustil – viz chyba výše"
  fi
}

step "Kontrola prostředí"
[ "$(uname)" = "Darwin" ] || { echo "Tento instalátor je pro macOS. Ve Windows použijte install.cmd."; exit 1; }
if [ -d "/Applications/Microsoft Word.app" ]; then c_ok "Microsoft Word nalezen"
else c_warn "Microsoft Word nebyl v /Applications nalezen – server poběží, ale bez Wordu nebude co upravovat."; fi

step "Python"
py_ok() { "$1" -c 'import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)' >/dev/null 2>&1; }
PY=""
if [ -n "$PY_ARG" ]; then
  py_ok "$PY_ARG" && PY="$PY_ARG" || { echo "Zadaný Python '$PY_ARG' není 3.10+."; exit 1; }
else
  for c in python3.13 python3.12 python3.11 python3.10 /opt/homebrew/bin/python3 /usr/local/bin/python3 \
           /Library/Frameworks/Python.framework/Versions/Current/bin/python3 python3; do
    if command -v "$c" >/dev/null 2>&1 && py_ok "$c"; then PY="$(command -v "$c")"; break; fi
  done
fi
if [ -z "$PY" ]; then
  c_warn "Python 3.10+ nenalezen (systémový python3 z Xcode je obvykle 3.9 – nestačí)."
  echo "   Nainstalujte ho:  brew install python@3.13   nebo z https://www.python.org/downloads/macos/"
  echo "   a spusťte instalaci znovu."
  exit 1
fi
c_ok "Python: $PY ($("$PY" -c 'import sys; print(sys.version.split()[0])'))"

step "Virtuální prostředí a balíček mcp"
DEST="$TH/.claude/tools/office-live"
OLD="$TH/.claude/tools/word-live"   # dřívější instalace (word-live ≤ 1.8)
mkdir -p "$DEST"
if [ ! -x "$DEST/venv/bin/python" ]; then "$PY" -m venv "$DEST/venv"; fi
VPY="$DEST/venv/bin/python"
"$VPY" -m pip install --disable-pip-version-check -q --upgrade pip
"$VPY" -m pip install --disable-pip-version-check -q --upgrade "mcp>=2.3,<3" "pystray>=0.19" "pillow>=10"
"$VPY" -c "import mcp, pystray, PIL" || { echo "Balíčky se nepodařilo načíst."; exit 1; }
c_ok "venv: $DEST/venv"

step "Kopírování serveru"
pkill -f "word_live_tray.py" 2>/dev/null || true   # běžící ikonu (starou verzi) ukončit
pkill -f "office_live_tray.py" 2>/dev/null || true
launchctl unload "$TH/Library/LaunchAgents/cz.zcu.word-live.plist" 2>/dev/null || true
rm -f "$TH/Library/LaunchAgents/cz.zcu.word-live.plist"
if [ -f "$OLD/config.json" ] && [ ! -f "$DEST/config.json" ]; then cp "$OLD/config.json" "$DEST/config.json"; fi
for f in server_mac.py excel_server_mac.py ppt_server_mac.py ol_ssh.sh office_live_tray.py README.md selftest.py selftest_mac.py register.py uninstall.sh claude-md-snippet.md; do
  cp "$(src "$f")" "$DEST/$f"
done
chmod +x "$DEST/uninstall.sh" "$DEST/ol_ssh.sh"
printf '#!/bin/bash\nnohup "%s" "%s" >/dev/null 2>&1 &\n' "$VPY" "$DEST/office_live_tray.py" > "$DEST/Office-Live.command"
chmod +x "$DEST/Office-Live.command"
c_ok "$DEST"

# Přístup ze serveru (SSH) – dřívější omezený klíč command="…/word-live/server_mac.py" by po smazání staré složky
# přestal fungovat: cestu přepnout na office-live (se zálohou)
AK="$TH/.ssh/authorized_keys"
if [ -f "$AK" ] && grep -q "/.claude/tools/word-live/" "$AK"; then
  cp "$AK" "$AK.bak-officelive"
  sed -i '' 's#/\.claude/tools/word-live/#/.claude/tools/office-live/#g' "$AK"
  c_ok "$AK: vynucený příkaz přepnut z word-live na office-live (záloha .bak-officelive)"
fi
# Klíč omezený jen na server_mac.py (do 2.3.1) → rozcestník ol_ssh.sh, ať týž klíč obslouží i Excel a PowerPoint
if [ -f "$AK" ] && grep -qE 'command="[^ ]*office-live/(venv/bin/python[^ ]* )?[^ ]*office-live/server_mac\.py' "$AK"; then
  cp "$AK" "$AK.bak-olssh"
  sed -E -i '' 's#command="([^"\\]|\\")*office-live/server_mac\.py([^"\\]|\\")*"#command="\\"'"$DEST"'/ol_ssh.sh\\""#' "$AK"
  c_ok "$AK: vynucený příkaz přepnut na rozcestník ol_ssh.sh – Word, Excel i PowerPoint (záloha .bak-olssh)"
fi
if [ -n "$SERVER_KEY" ]; then
  step "Přístup ze serveru: server volá tento počítač"
  case "$SERVER_KEY" in ssh-*|ecdsa-*|sk-*) ;; *) echo "--server-key nevypadá jako veřejný klíč SSH"; exit 2 ;; esac
  BODY="$(echo "$SERVER_KEY" | awk '{print $2}')"
  mkdir -p "$TH/.ssh" && chmod 700 "$TH/.ssh"
  touch "$AK" && cp "$AK" "$AK.bak-officelive"
  grep -v -F "$BODY" "$AK.bak-officelive" > "$AK" || true
  printf 'command="\\"%s\\"",restrict %s\n' "$DEST/ol_ssh.sh" "$SERVER_KEY" >> "$AK"
  chmod 600 "$AK"
  c_ok "klíč serveru zapsán do $AK (smí spustit jen servery Office-Live přes ol_ssh.sh)"
  if ! systemsetup -getremotelogin 2>/dev/null | grep -qi "on"; then
    c_warn "zapněte Vzdálené přihlášení: Nastavení systému → Obecné → Sdílení → Vzdálené přihlášení"
  fi
  SFX="$(hostname -s | tr 'A-Z' 'a-z' | sed 's/[^a-z0-9]\{1,\}/-/g')"
  echo "   Na serveru zaregistrujte (adresu případně upravte, např. jméno v Tailscale):"
  echo "     claude mcp add-json -s user word-live-$SFX '{\"command\":\"ssh\",\"args\":[\"-T\",\"-o\",\"BatchMode=yes\",\"$(whoami)@$(hostname -s)\"]}'"
  echo "     claude mcp add-json -s user excel-live-$SFX '{\"command\":\"ssh\",\"args\":[\"-T\",\"-o\",\"BatchMode=yes\",\"$(whoami)@$(hostname -s)\",\"excel\"]}'"
  echo "     claude mcp add-json -s user ppt-live-$SFX '{\"command\":\"ssh\",\"args\":[\"-T\",\"-o\",\"BatchMode=yes\",\"$(whoami)@$(hostname -s)\",\"ppt\"]}'"
fi

if [ "$SERVER_ONLY" = "1" ]; then
  # Claude Code běží jinde (hub) a server spouští přes SSH – tady jen ověřit, že naběhne a vidí Word
  step "Ověření (jen server, Claude Code běží na jiném stroji)"
  "$VPY" "$DEST/selftest.py" "$VPY" "$DEST/server_mac.py" || { echo "Server se nespustil – viz chyba výše."; exit 1; }
  selftest_others
  printf '\n\033[32mHotovo.\033[0m Server je v %s, spouští ho vzdálený Claude Code přes SSH.\n' "$DEST"
  exit 0
fi

step "Registrace v Claude Code"
# Přednostně přes `claude mcp`: ~/.claude.json si drží v paměti i běžící Claude Code / aplikace Claude
# a při dalším zápisu by přímou úpravu souboru přepsal (registrace by tiše zmizela).
CC="$(command -v claude || true)"
register() {  # register <jméno> <soubor serveru>
  if [ -n "$CC" ] && [ "$TH" = "$HOME" ]; then
    "$CC" mcp remove --scope user "$1" >/dev/null 2>&1 || true
    JSON="$("$VPY" -c 'import json,sys; print(json.dumps({"type": "stdio", "command": sys.argv[1], "args": [sys.argv[2]], "env": {"PYTHONIOENCODING": "utf-8"}}))' "$VPY" "$DEST/$2")"
    if "$CC" mcp add-json --scope user "$1" "$JSON" >/dev/null; then
      c_ok "$1 zaregistrován přes claude mcp (uživatelská úroveň)"
    else
      c_warn "claude mcp add-json selhal – zapisuji $1 přímo do ~/.claude.json"
      "$VPY" "$DEST/register.py" add "$TH/.claude.json" "$VPY" "$DEST/$2" "$1"
    fi
  else
    "$VPY" "$DEST/register.py" add "$TH/.claude.json" "$VPY" "$DEST/$2" "$1"
    c_warn "zapsáno přímo do ~/.claude.json – pokud běží aplikace Claude, ukončete ji a spusťte instalaci znovu"
  fi
}
register word-live server_mac.py
HAS_EXCEL=0; HAS_PPT=0
[ -d "/Applications/Microsoft Excel.app" ] && HAS_EXCEL=1 && register excel-live excel_server_mac.py
[ -d "/Applications/Microsoft PowerPoint.app" ] && HAS_PPT=1 && register ppt-live ppt_server_mac.py

step "Ověření"
echo "   (macOS se může zeptat, zda Terminál smí ovládat Microsoft Word / Excel / PowerPoint – povolte)"
"$VPY" "$DEST/selftest.py" "$VPY" "$DEST/server_mac.py" || { echo "Server se nespustil – viz chyba výše."; exit 1; }
selftest_others

step "OpenAI Codex (volitelně)"
CODEX_BIN="$("$VPY" -c 'import sys; sys.path.insert(0, sys.argv[1]); import office_live_tray as T; print(T.find_codex() or "")' "$DEST")"
if [ -n "$CODEX_BIN" ]; then
  "$VPY" "$DEST/register.py" codex "$TH/.codex/config.toml" "$VPY" "$DEST/server_mac.py" word-live
  [ "$HAS_EXCEL" = "1" ] && "$VPY" "$DEST/register.py" codex "$TH/.codex/config.toml" "$VPY" "$DEST/excel_server_mac.py" excel-live
  [ "$HAS_PPT" = "1" ] && "$VPY" "$DEST/register.py" codex "$TH/.codex/config.toml" "$VPY" "$DEST/ppt_server_mac.py" ppt-live
  if [ "$ADD_MD" = "1" ]; then "$VPY" "$DEST/register.py" md "$TH/.codex/AGENTS.md" "$(src claude-md-snippet.md)"; fi
  if [ -z "$(command -v claude || true)" ]; then
    "$VPY" -c 'import json,os,sys; p=sys.argv[1]; c=json.load(open(p, encoding="utf-8")) if os.path.exists(p) else {}; c.setdefault("agent","codex"); json.dump(c, open(p,"w",encoding="utf-8"), ensure_ascii=False, indent=1)' "$DEST/config.json"
    c_ok "Claude Code nenalezen – úkoly z komentářů bude zpracovávat Codex (změna v menu ikony → AI agent)"
  fi
  c_ok "Codex: $CODEX_BIN"
else
  c_ok "OpenAI Codex nenalezen – server je jen pro Claude Code"
fi

step "Jméno agenta ve Wordu (Claude / Codex + iniciály)"
CFG="$DEST/config.json"
WHO=""
if [ -n "$USER_NAME" ]; then  # doplnit do config.json (ostatní nastavení ikony zachovat)
  "$VPY" -c 'import json,os,sys; p=sys.argv[1]; c=json.load(open(p, encoding="utf-8")) if os.path.exists(p) else {}; c["user_name"]=sys.argv[2]; json.dump(c, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=1)' "$CFG" "$USER_NAME"
  WHO="$USER_NAME"
elif [ -f "$CFG" ]; then
  WHO="$("$VPY" -c 'import json,sys; print(json.load(open(sys.argv[1], encoding="utf-8")).get("user_name",""))' "$CFG")"
fi
[ -n "$WHO" ] || WHO="$(id -F 2>/dev/null || true)"
[ -n "$WHO" ] || WHO="$USER"
INI="$("$VPY" -c 'import sys; sys.path.insert(0, sys.argv[1]); from server_mac import _initials; print(_initials(sys.argv[2]))' "$DEST" "$WHO")"
PRE="$("$VPY" -c 'import json,os,sys; p=os.path.join(sys.argv[1],"config.json"); c=json.load(open(p,encoding="utf-8")) if os.path.exists(p) else {}; print("Codex" if (c.get("agent") or "").lower()=="codex" else "Claude")' "$DEST")"
c_ok "uživatel: $WHO → agent ve Wordu: $PRE$INI (při shodě iniciál v dokumentu $PRE${INI}2 …)"
if [ "${#INI}" -lt 2 ]; then
  c_warn "Jméno nevypadá jako 'Jméno Příjmení'. Nastavte ho:  bash install.sh --user-name \"Jméno Příjmení\""
fi

if [ "$ADD_MD" = "1" ]; then
  step "Pokyn v CLAUDE.md"
  mkdir -p "$TH/.claude"
  "$VPY" "$DEST/register.py" md "$TH/.claude/CLAUDE.md" "$(src claude-md-snippet.md)"
fi

step "Ikona Office-Live (hlídání úkolů v komentářích)"
CLAUDE_BIN="$("$VPY" -c 'import sys; sys.path.insert(0, sys.argv[1]); import office_live_tray as T; print(T.find_claude() or "")' "$DEST")"
if [ -n "$CLAUDE_BIN" ]; then c_ok "Claude Code pro úkoly z komentářů: $CLAUDE_BIN"
else c_warn "Claude Code nebyl nalezen – úkoly z komentářů nepůjde spouštět (nainstalujte aplikaci Claude nebo Claude Code CLI)."; fi
if [ "$AUTOSTART" = "1" ] && [ "$TH" = "$HOME" ]; then
  "$VPY" -c 'import sys; sys.path.insert(0, sys.argv[1]); import office_live_tray as T; T.set_autostart(True)' "$DEST"
  c_ok "spouští se po přihlášení (vypnout v menu ikony)"
fi
if [ "$TH" = "$HOME" ]; then
  nohup "$VPY" "$DEST/office_live_tray.py" >/dev/null 2>&1 &
  c_ok "ikona spuštěna (lišta nabídek nahoře); ruční spuštění: $DEST/Office-Live.command"
fi

printf '\n\033[32mHotovo.\033[0m Spusťte NOVOU session Claude Code (aplikace Claude → Code, nebo „claude“ v Terminálu).\n'
echo "Při prvním použití macOS požádá, aby aplikace Claude směla ovládat Microsoft Word – povolte."
echo "Vyzkoušejte: „Jaké dokumenty mám otevřené ve Wordu?“"
[ "$TH" = "$HOME" ] && [ -d "$OLD" ] && rm -rf "$OLD" && c_ok "dřívější instalace $OLD odstraněna"
echo "Úplný test všech funkcí (vytvoří a zase zavře zkušební dokument):  $VPY $DEST/selftest_mac.py"
