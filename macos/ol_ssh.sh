#!/bin/bash
# Office-Live – rozcestník pro klíč serveru omezený v ~/.ssh/authorized_keys (command="…/ol_ssh.sh",restrict).
# Podle prvního slova příkazu SSH spustí server: `ssh mac excel` → excel-live, `ssh mac ppt` → ppt-live,
# cokoli jiného (i bez příkazu) → word-live. Jeden klíč tak obslouží Word, Excel i PowerPoint a nic jiného nespustí.
D="$(cd "$(dirname "$0")" && pwd)"
case "${SSH_ORIGINAL_COMMAND%% *}" in
  excel) exec "$D/venv/bin/python" "$D/excel_server_mac.py" ;;
  ppt)   exec "$D/venv/bin/python" "$D/ppt_server_mac.py" ;;
  *)     exec "$D/venv/bin/python" "$D/server_mac.py" ;;
esac
