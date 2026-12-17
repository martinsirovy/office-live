#!/bin/bash
# Office-Live – odinstalace na macOS: odebere registrace (word-live, excel-live, ppt-live) z ~/.claude.json a smaže ~/.claude/tools/office-live
# (včetně venv). Pokyn v ~/.claude/CLAUDE.md ponechá – případně ho smažte ručně.
set -euo pipefail
TH="${1:-$HOME}"
DEST="$TH/.claude/tools/office-live"
PYX="$DEST/venv/bin/python"
[ -x "$PYX" ] || PYX="$(command -v python3 || true)"
CC="$(command -v claude || true)"
if [ -n "$CC" ] && [ "$TH" = "$HOME" ]; then
  for n in word-live excel-live ppt-live; do "$CC" mcp remove --scope user "$n" >/dev/null 2>&1 || true; done
fi
if [ -n "$PYX" ] && [ -f "$DEST/register.py" ] && [ -f "$TH/.claude.json" ]; then
  for n in word-live excel-live ppt-live; do "$PYX" "$DEST/register.py" remove "$TH/.claude.json" "$n"; done
else
  echo "Registraci odeberte ručně: v $TH/.claude.json smažte položky mcpServers.word-live / excel-live / ppt-live"
fi
if [ -n "$PYX" ] && [ -f "$DEST/register.py" ] && [ -f "$TH/.codex/config.toml" ]; then
  for n in word-live excel-live ppt-live; do "$PYX" "$DEST/register.py" codex-remove "$TH/.codex/config.toml" "$n"; done
fi
pkill -f "(word|office)_live_tray.py" 2>/dev/null || true
rm -f "$TH/Library/LaunchAgents/cz.zcu.word-live.plist" "$TH/Library/LaunchAgents/cz.zcu.office-live.plist"
rm -rf "$DEST"
echo "Smazáno $DEST. Změna se projeví v nové session Claude Code."
