# Office-Live – AI agent Claude živě ve Wordu, Excelu a PowerPointu

Claude Code čte a upravuje dokumenty **otevřené v Microsoft Wordu** – jako sledované změny podepsané
`Claude<iniciály>` (např. ClaudeMS). Úkoly mu zadáte i **komentářem ve Wordu** (`@Claude zkrať tento odstavec`):
ikona Office-Live ho převezme, agent ho provede a odpoví do vlákna komentáře.

**Excel (Windows, macOS):** totéž pro sešity otevřené v Excelu (čtení, zápis hodnot a vzorců, úkoly v komentářích); Excel nemá sledované změny, proto každou úpravu agenta zapíše do listu `ClaudeLog` a umí ji vrátit. 

**PowerPoint (Windows od 2.3, macOS bez komentářů):** prezentace otevřené v PowerPointu – čtení snímků, úpravy textů, tabulek a poznámek, nové / přesunuté / smazané snímky, úkoly v komentářích; každá úprava jde vrátit (log změn).

Jedna ikona **Office-Live** hlídá Word, Excel i PowerPoint (dřív word-live – nastavení se při instalaci převezme).

**OpenAI Codex:** kdo nemá Claude Code, může místo něj používat Codex (ChatGPT) – instalátor ho zaregistruje a v menu ikony se volí *AI agent: Claude Code / Codex* (agent pak vystupuje jako `CodexXY`).

## ⬇️ Stáhnout (nejnovější verze)

| | Balíček | Instalace | Stav |
|---|---|---|---|
| **Windows 10/11** | [**office-live-windows.zip**](https://github.com/martinsirovy/office-live/releases/latest/download/office-live-windows.zip) | rozbalit → dvakrát kliknout na `install.cmd` | ověřeno |
| **macOS** | [**office-live-macos.zip**](https://github.com/martinsirovy/office-live/releases/latest/download/office-live-macos.zip) | rozbalit → v Terminálu `bash install.sh` | beta, ověřeno na Macu |

Potřebujete desktopový Word, [Claude Code](https://claude.com/claude-code) **nebo OpenAI Codex** a Python 3.10+ (na Windows ho
instalátor v případě potřeby nabídne sám). Aktualizace = stáhnout a nainstalovat znovu, nastavení zůstane.
Všechny verze a seznam změn: [Releases](https://github.com/martinsirovy/office-live/releases).

## 🎬 Návodné video (2 min)
[Česky](https://github.com/martinsirovy/office-live/releases/latest/download/word-live-navod.mp4) ·
[English](https://github.com/martinsirovy/office-live/releases/latest/download/word-live-guide-en.mp4)

## 📖 Návod
Podrobný návod (instalace, použití, úkoly v komentářích, ikona Office-Live, Claude Code přes SSH, bezpečnost,
řešení potíží): **[docs/navod.md](docs/navod.md)** – stejný text je v každém balíčku jako `README.md`.

## 🗂️ Co je kde v repozitáři

| Složka | Obsah |
|---|---|
| [`windows/`](windows) | verze pro Windows: server `server.py` (Word přes COM), `excel_server.py` (Excel přes COM), `ppt_server.py` (PowerPoint přes COM), instalátor `install.cmd` / `install.ps1`, `uninstall.ps1`, most pro přístup ze serveru `wl_bridge.py` / `wl_connect.py` |
| [`macos/`](macos) | verze pro Mac: server `server_mac.py` (Word přes AppleScript), `install.sh`, `uninstall.sh`, test `selftest_mac.py` |
| [`common/`](common) | společné pro obě: ikona Office-Live a hlídač komentářů `office_live_tray.py`, `register.py`, `selftest.py`, pokyn pro CLAUDE.md |
| [`docs/`](docs) | návod |
| `build.py` | sestaví balíčky `dist/office-live-windows.zip` a `dist/office-live-macos.zip` (= soubory platformy + common + návod) |

## English
Office-Live lets Claude Code (or OpenAI Codex) edit documents that are open in Microsoft Word, workbooks in Excel and presentations in PowerPoint (Windows and macOS; on macOS without PowerPoint comments), live, as tracked changes signed
`Claude<initials>`. Assign tasks via Word comments (`@Claude …`) – the Office-Live tray icon picks them up (in Word, Excel and PowerPoint), runs
Claude Code in the background and replies in the comment thread. Windows (COM) and macOS (AppleScript); Claude Code
may also run on a remote server over SSH. Download the zip for your system above and watch the
[English video guide](https://github.com/martinsirovy/office-live/releases/latest/download/word-live-guide-en.mp4).
Detailed documentation is in Czech ([docs/navod.md](docs/navod.md)).

---
Autor: Martin Sirový (FEL ZČU) · opravy a ověření verze pro Mac: David Rot · vytvořeno s pomocí Claude Code
