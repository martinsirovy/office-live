# -*- coding: utf-8 -*-
"""
word-live (macOS) – MCP server pro Claude Code, který pracuje s dokumenty otevřenými
v Microsoft Wordu pro Mac přes AppleScript (osascript). Stejné názvy nástrojů jako verze pro Windows.

Rozdíly proti Windows (omezení AppleScriptu Wordu pro Mac):
- odpověď na komentář se vytvoří jako nový komentář u stejného textu („↳ …“), řešení komentářů
  (Vyřešit) není dostupné,
- úpravy nejdou sloučit do jednoho kroku Zpět,
- autor sledovaných změn: server zkusí dočasně nastavit jméno uživatele ve Wordu na „Claude<iniciály>“
  (ClaudeMS, při shodě v dokumentu ClaudeMS2 …);
  pokud Word bere jméno z účtu Office, zůstane autorem uživatel.
Při prvním použití macOS požádá o povolení „ovládat Microsoft Word“ – je nutné povolit.

STAV: beta – napsáno a zkontrolováno ve Windows, ověřit na Macu skriptem selftest_mac.py.
"""
import atexit
import json
import os
import re
import subprocess
import sys
import time
import unicodedata

try:  # mcp >= 2
    from mcp.server.mcpserver import MCPServer as FastMCP
    from mcp.server.mcpserver.exceptions import ToolError
except ImportError:  # mcp 1.x
    from mcp.server.fastmcp import FastMCP
    from mcp.server.fastmcp.exceptions import ToolError

__version__ = "2.4.2"
MAX_TEXT = 4000
TRACK_WAIT_S = 5    # jak dlouho čekat, než uživatel odklikne z komentáře (viz _osa); config.json "track_wait_s"
US, RS = "\x1f", "\x1e"

def _version_kw() -> dict:
    """Verze serveru do odpovědi na initialize (serverInfo.version) – jen SDK, které to umí."""
    import inspect
    try:
        return {"version": __version__} if "version" in inspect.signature(FastMCP.__init__).parameters else {}
    except (TypeError, ValueError):
        return {}


mcp = FastMCP(
    "word-live",
    **_version_kw(),
    instructions=(
        "Nástroje pro práci s dokumenty otevřenými v Microsoft Wordu pro Mac. "
        "Postup: word_list_documents → word_outline / word_read → úprava. "
        "Odstavce se adresují indexem z word_read; po vložení/smazání odstavců se indexy posunou, "
        "proto před další úpravou znovu načti. Úpravy jsou standardně sledované změny s autorem "
        "Claude<iniciály uživatele> (např. ClaudeMS; při shodě iniciál v dokumentu s číslem ClaudeMS2) – "
        "jméno přiděluje server, zjistíš ho ve word_list_documents (pole agent). V dokumentu může pracovat "
        "více lidí a jejich agentů: komentáře adresované jinému agentovi (@ClaudeXY) nezpracovávej a cizí "
        "sledované změny bez pokynu nepřijímej ani neodmítej. "
        "Souběžná práce: lidé a jiní agenti mohou psát současně – před úpravou odstavce předej jeho text "
        "z word_read v parametru `expect`; když se mezitím změnil, server úpravu odmítne a ty text načti znovu. "
        "Úkoly zadané v komentářích (@ClaudeXY) vypíše word_list_tasks; odpovědi do vlákna začínej značkou "
        "⏳ (pracuji) / ✅ (hotovo) / ❓ (dotaz na zadavatele) / ❌ (nepodařilo se) a jménem agenta. "
        "Dokument neukládej, pokud o to uživatel výslovně nepožádá."
    ),
)

# ---------------------------------------------------------------- AppleScript

HEAD = r'''
on run argv
  set wlFieldSep to character id 31
  set wlRecSep to character id 30
  if application "Microsoft Word" is not running then error "WORD_NOT_RUNNING"
  tell application "Microsoft Word"
    if (count of documents) = 0 then error "NO_DOCUMENTS"
    set wl_docName to item 1 of argv
    if wl_docName is "" then
      set wl_d to active document
    else
      set wl_d to document wl_docName
    end if
'''
TAIL = r'''
  end tell
end run

-- Hledání v textu rozsahu. Word pro Mac při hledání přes find object rozsah na nalezené místo NEZÚŽÍ,
-- takže zápis do „nalezeného“ rozsahu přepsal celý odstavec / dokument. Proto se pozice počítá z textu
-- a před vrácením se ověří, že na ní hledaný text opravdu je; když ne (pole, obrázek …), chyba.
on wlFind(wl_hay, wl_needle, wl_mc)
  if wl_mc then
    considering case
      return offset of wl_needle in wl_hay
    end considering
  else
    ignoring case
      return offset of wl_needle in wl_hay
    end ignoring
  end if
end wlFind

on wlSame(wl_a, wl_b, wl_mc)
  if wl_mc then
    considering case
      return (wl_a as string) = (wl_b as string)
    end considering
  end if
  return (wl_a as string) = (wl_b as string)
end wlSame

on wlLocate(wl_d, wl_s0, wl_e0, wl_needle, wl_mc)
  if wl_needle is "" or wl_e0 <= wl_s0 then return {}
  tell application "Microsoft Word"
    set wl_txt to content of (create range wl_d start wl_s0 end wl_e0)
  end tell
  set wl_o to my wlFind(wl_txt, wl_needle, wl_mc)
  if wl_o = 0 then return {}
  set wl_ps to wl_s0 + wl_o - 1
  set wl_pe to wl_ps + (length of wl_needle)
  tell application "Microsoft Word"
    set wl_got to content of (create range wl_d start wl_ps end wl_pe)
  end tell
  if not my wlSame(wl_got, wl_needle, wl_mc) then error "WL_POS_MISMATCH: pozice nalezeného textu v dokumentu nesedí (pole, obrázek nebo skrytý text v rozsahu) – nic jsem nezměnil."
  return {wl_ps, wl_pe}
end wlLocate
'''
# společné pomocné bloky (vkládají se do skriptů)
# Jméno uživatele ve Wordu se na dobu úpravy přepne na jméno agenta. Musí se vrátit VŽDY, i když úprava
# skončí chybou (neplatný index, text nenalezen …) – jinak uživatel dál píše a komentuje jako „ClaudeMS“
# a jeho úkoly v komentářích se začnou brát jako odpovědi agenta. Proto _guarded() obalí tělo skriptu
# v try/on error, které jméno i sledování změn vrátí a chybu pošle dál.
# Pojistka pro případ, kdy osascript zabije timeout uprostřed (on error se nespustí): poslední argument
# skriptu je skutečné jméno člověka (state/human.json); když Word právě hlásí jméno „Claude…“, obnoví se
# na ně místo na jméno agenta.
USER_ON = r'''
    set wl_oldUser to missing value
    try
      set wl_oldUser to user name
      if (wl_oldUser starts with "Claude" or wl_oldUser starts with "Codex") and (last item of argv) is not "" then set wl_oldUser to (last item of argv)
      set user name to "__AGENT__"
    end try
'''
USER_OFF = r'''
    try
      if wl_oldUser is not missing value then set user name to wl_oldUser
    end try
'''
TRACK_ON = r'''
    set wl_oldTrack to track revisions of wl_d
    set wl_wantTrack to ((item 2 of argv) is "true")
    -- nastavovat jen při rozdílu (jako verze pro Windows); když Word nastavení odmítne (-10006, typicky
    -- kurzor v podokně komentářů), srozumitelná chyba místo úpravy bez sledování změn
    if wl_oldTrack is not wl_wantTrack then
      try
        set track revisions of wl_d to wl_wantTrack
      on error
        error "WORD_TRACK_BUSY: Word teď nedovolil přepnout sledování změn – nejspíš je kurzor v podokně komentářů nebo je otevřený dialog. Uživatel má kliknout do textu dokumentu (nebo stisknout Esc); pak úpravu zopakuj. Nic jsem nezměnil."
      end try
    end if
'''
TRACK_OFF = r'''
    try
      if (track revisions of wl_d) is not wl_oldTrack then set track revisions of wl_d to wl_oldTrack
    end try
'''


def _guarded(code: str, track: bool = True, tail: str = "") -> str:
    """Tělo skriptu s autorem = agent; jméno (a sledování změn) se vrátí i při chybě."""
    off = (TRACK_OFF if track else "") + USER_OFF
    return (USER_ON + "    try\n" + (TRACK_ON if track else "") + code
            + "    on error errMsg number errNum\n" + off + "      error errMsg number errNum\n"
            + "    end try\n" + off + tail)


HERE = os.path.dirname(os.path.abspath(__file__))
STATE = os.path.join(HERE, "state")            # sdílený stav s ikonou Office-Live (pozastavení, aktivita)
PAUSE_FLAG = os.path.join(STATE, "paused")


def _state_path(name: str) -> str:
    os.makedirs(STATE, exist_ok=True)
    return os.path.join(STATE, name)


def _activity(doc: str = ""):
    try:
        with open(_state_path(f"activity-{os.getpid()}.json"), "w", encoding="utf-8") as f:
            json.dump({"pid": os.getpid(), "t": time.time(), "doc": doc or "",
                       "mode": os.environ.get("WORD_LIVE_ROLE") or "interactive"}, f, ensure_ascii=False)
    except Exception:
        pass


@atexit.register
def _cleanup():
    try:
        os.remove(os.path.join(STATE, f"activity-{os.getpid()}.json"))
    except Exception:
        pass


def _check_paused():
    if os.path.exists(PAUSE_FLAG):
        raise RuntimeError("Office-Live je pozastavený uživatelem (ikona Office-Live) – úpravy dokumentů jsou "
                           "zablokované, čtení funguje. Pokračovat lze po obnovení v ikoně.")


def tool(fn):
    """Registrace nástroje + zápis chyb do state/server-errors.log."""
    import functools
    import traceback

    @functools.wraps(fn)
    def wrapper(*a, **kw):
        try:
            return fn(*a, **kw)
        except ToolError:
            raise
        except Exception as e:
            # běžné stavy (Word neběží – hlídač se ptá každých pár sekund –, pozastaveno, text se mezitím změnil)
            # nezapisovat, log by rostl o ~1 MB denně; nad 5 MB přejmenovat na .1
            if not (isinstance(e, RuntimeError) and any(m in str(e) for m in (
                    "neběží", "není otevřen", "pozastaven", "_BUSY", "mezitím změnil"))):
                try:
                    path = _state_path("server-errors.log")
                    if os.path.exists(path) and os.path.getsize(path) > 5 * 1024 * 1024:
                        os.replace(path, path + ".1")
                    with open(path, "a", encoding="utf-8") as f:
                        f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} {fn.__name__} {kw}\n{traceback.format_exc()}\n")
                except Exception:
                    pass
            # mcp 2.x pošle klientovi text chyby jen u ToolError; jinou výjimku nahradí obecným
            # „Error executing tool …“ – agent by se nedozvěděl, že Word neběží nebo že se odstavec mezitím změnil
            raise ToolError(str(e)) from e
    return mcp.tool()(wrapper)


def _osa(body: str, *args, timeout: int = 120, extra: str = "") -> str:
    script = HEAD + body + TAIL + extra
    if args:
        _activity(str(args[0]))
    if "__AGENT__" in script or body in (SET_STYLE, SAVE):
        _check_paused()
    if "__AGENT__" in script:  # jméno agenta Claude<iniciály>[číslo] pro daný dokument (item 1 of argv)
        script = script.replace("__AGENT__", _agent(str(args[0]) if args else ""))
        args = (*args, _human_name())  # poslední argument: skutečné jméno člověka (viz USER_ON)
    # WORD_TRACK_BUSY = Word nedovolil zapnout sledování změn (kurzor v podokně komentářů – typicky hned po
    # napsání úkolu). Selže dřív, než se cokoli změní, takže je bezpečné chvíli počkat a zkusit to znovu:
    # uživatel z komentáře obvykle do minuty odklikne.
    deadline = time.time() + float(_config().get("track_wait_s", TRACK_WAIT_S))
    while True:
        p = subprocess.run(["osascript", "-", *[str(a) for a in args]], input=script, capture_output=True,
                           text=True, encoding="utf-8", timeout=timeout)
        if p.returncode != 0 and "WORD_TRACK_BUSY" in (p.stderr or "") and time.time() < deadline:
            time.sleep(3)
            continue
        break
    if p.returncode != 0:
        err = (p.stderr or "").strip()
        if "WORD_NOT_RUNNING" in err:
            raise RuntimeError("Word neběží. Otevři dokument ve Wordu a zkus to znovu.")
        if "NO_DOCUMENTS" in err:
            raise RuntimeError("Ve Wordu není otevřený žádný dokument.")
        if "-1743" in err or "Not authorized" in err:
            raise RuntimeError("macOS nepovolil ovládání Wordu. Povolte ho v Nastavení systému → "
                               "Soukromí a zabezpečení → Automatizace (aplikace Claude / Terminál → Microsoft Word).")
        raise RuntimeError("AppleScript: " + err[-600:])
    out = p.stdout
    return out[:-1] if out.endswith("\n") else out


# ---------------------------------------------------------------- jméno agenta
# Pravidlo: agent vystupuje ve Wordu jako „Claude<iniciály uživatele>“ (Martin Sirový → ClaudeMS).
# Když v dokumentu už stejné jméno používá agent jiného uživatele, přidá se číslo (ClaudeMS2 …).
# Přidělená jména se pamatují v dokumentu (proměnná dokumentu REGISTRY), stejně jako ve verzi pro Windows.
# Ruční nastavení: config.json vedle serveru: {"user_name": "Jméno Příjmení", "agent_name": "ClaudeXY"}.

REGISTRY = "word-live.agents"
CONFIG = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.json")
TITLES = {"ing", "mgr", "bc", "doc", "prof", "phd", "dr", "rndr", "judr", "mudr", "phdr", "csc", "drsc",
          "dipl", "msc", "ba", "ma", "mba", "dis", "paeddr", "ingarch", "arch"}

AGENT_INFO = r'''
    set wl_un to ""
    try
      set wl_un to user name
    end try
    set wl_rv to ""
    try
      set wl_rv to variable value of variable "word-live.agents" of wl_d
    end try
    set wl_au to {}
    if (item 2 of argv) is "1" then
      try
        set wl_au to wl_au & (get author of every revision of wl_d)
      end try
      try
        set wl_au to wl_au & (get author of every Word comment of wl_d)
      end try
    end if
    set AppleScript's text item delimiters to wlFieldSep
    return wl_un & wlRecSep & wl_rv & wlRecSep & (wl_au as string)
'''
SET_REGISTRY = r'''
    try
      set variable value of variable "word-live.agents" of wl_d to (item 2 of argv)
    on error
      make new variable at wl_d with properties {name:"word-live.agents", variable value:(item 2 of argv)}
    end try
    return "ok"
'''


def _config() -> dict:
    try:
        with open(CONFIG, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _ascii(s: str) -> str:
    return unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()


def _initials(name: str) -> str:
    """„Ing. Martin Sirový, Ph.D.“ → „MS“ (první písmeno jména a příjmení, bez titulů a diakritiky)."""
    name = name.split(",")[0]
    words = []
    for w in re.split(r"\s+", _ascii(name)):
        key = re.sub(r"[^A-Za-z]", "", w).lower()
        if not key or key in TITLES or (w.endswith(".") and len(key) <= 5):
            continue
        words.append(re.sub(r"[^A-Za-z]", "", w))
    if not words:
        return ""
    return (words[0][0] + (words[-1][0] if len(words) > 1 else "")).upper()


def _parse_registry(raw: str) -> dict:
    out = {}
    for part in (raw or "").split(";"):
        if "=" in part:
            k, v = part.split("=", 1)
            out[k.strip()] = v.strip()
    return out


HUMAN = "human.json"


def _human_name() -> str:
    """Skutečné jméno uživatele ve Wordu, naposledy viděné jindy než během úpravy agenta."""
    try:
        with open(_state_path(HUMAN), encoding="utf-8") as f:
            return (json.load(f).get("user") or "").strip()
    except Exception:
        return ""


def _remember_human(un: str):
    if not un or un.lower().startswith(("claude", "codex")) or un == _human_name():
        return
    try:
        tmp = _state_path(f"{HUMAN}.{os.getpid()}.tmp")
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump({"user": un}, f, ensure_ascii=False)
        os.replace(tmp, _state_path(HUMAN))
    except Exception:
        pass


def _agent_state(doc: str, scan: bool = True):
    un, rv, au = (_osa(AGENT_INFO, doc, "1" if scan else "0").split(RS) + ["", "", ""])[:3]
    _remember_human(un.strip())
    return un.strip(), _parse_registry(rv), {a for a in au.split(US) if a}


def _owner(word_user: str) -> str:
    name = (_config().get("user_name") or "").strip()
    if not name and word_user and not word_user.lower().startswith(("claude", "codex")):
        name = word_user
    if not name:
        try:  # celé jméno účtu macOS
            name = subprocess.run(["id", "-F"], capture_output=True, text=True).stdout.strip()
        except Exception:
            name = ""
    return name or os.environ.get("USER", "uživatel")


def _agent(doc: str, register: bool = True, state=None) -> str:
    """Jméno agenta pro dokument podle pravidla Claude<iniciály>[číslo]."""
    un, reg, authors = state or _agent_state(doc)
    owner = _owner(un)
    for k, v in reg.items():
        if v == owner:
            return k
    name = (_config().get("agent_name") or "").strip()
    if not name:
        base = ("Codex" if (_config().get("agent") or "").lower() == "codex" else "Claude") + (_initials(owner) or "X")
        taken = set(reg) | {a for a in authors if a.startswith(base)}
        name, n = base, 1
        while name in taken:
            n += 1
            name = f"{base}{n}"
    if register:
        reg[name] = owner
        val = ";".join(f"{k}={v.replace(';', ',').replace('=', '-')}" for k, v in reg.items())
        try:
            _osa(SET_REGISTRY, doc, val)
        except Exception:
            pass  # jméno se použije i bez zápisu do registru
    return name


def _same_person(a: str, b: str) -> bool:
    def words(s):
        return {w for w in re.findall(r"[a-z]+", _ascii(s or "").lower()) if w not in TITLES}
    wa, wb = words(a), words(b)
    return bool(wa) and wa == wb


def _is_owner(author: str, owner: str) -> bool:
    aliases = _config().get("owner_aliases") or []
    return _same_person(author, owner) or any(_same_person(author, x) for x in aliases)


# úkoly v komentářích – stejná pravidla jako ve verzi pro Windows (viz server.py)
MARK_START, MARK_DONE, MARK_FAIL, MARK_WAIT, MARK_ASK = "⏳", "✅", "❌", "✋", "❓"
MARK_PAUSE = "⏸"  # úkol přerušen ikonou (časový limit / zastaveno) – vlákno dál sleduje, „pokračuj“ = nový úkol


def _fuzzy_at(text: str, names: list[str]) -> bool:
    """Zmínka s překlepem (@CaudeMS, @Cluade …) – jen pro vlastníka; podobnost ≥ 0,8 se jménem agenta / Claude."""
    import difflib
    for w in re.findall(r"(?<![\w.])@([A-Za-zÀ-ž0-9]{4,})(?![\w-]*\.[A-Za-z]{2,})", text or ""):  # ne e-mail
        for n in names:
            if difflib.SequenceMatcher(None, w.lower(), n.lower()).ratio() >= 0.8:
                return True
    return False


def _mentions(text: str, agent: str, by_owner: bool) -> bool:
    if re.search(rf"@{re.escape(agent)}(?![A-Za-z0-9])", text or "", re.I):
        return True
    if not by_owner:
        return False
    if re.search(r"@(Claude|Codex)(?![A-Za-z0-9])", text or "", re.I):
        return True
    return _fuzzy_at(text, [agent, "Claude", "Codex"])


def _task_state(msgs: list[dict], agent: str, owner: str):
    """msgs = [{author, text}] vlákna v pořadí. Vrátí (stav, index zprávy s požadavkem) nebo (None, None)."""
    pending, state = None, None
    engaged = False       # agent už ve vlákně odpovídal → další zpráva vlastníka = pokračování konverzace
    tasked = False        # agent ve vlákně odpověděl značkou (⏳ ✅ …) → úkol mu tu někdo zadal, vlákno sleduje
    requesters = set()    # kdo agentovi ve vlákně zadával úkoly
    marks = (MARK_START, MARK_DONE, MARK_FAIL, MARK_WAIT, MARK_ASK, MARK_PAUSE)
    for i, m in enumerate(msgs):
        t = (m["text"] or "").lstrip().removeprefix("↳").lstrip()
        # zpráva agenta: autor = jméno agenta, nebo (když Word nepřevzal jméno) značka + „<agent>:“
        if m["author"] == agent or re.match(rf"[{''.join(marks)}]️?\s*{re.escape(agent)}:", t):
            engaged = True
            if t.startswith(marks):
                tasked = True
            if pending is None:
                continue
            if t.startswith((MARK_DONE, MARK_FAIL, MARK_ASK, MARK_PAUSE)):
                pending, state = None, None
            elif t.startswith(MARK_START):
                state = "in_progress"
            elif t.startswith(MARK_WAIT):
                state = "waiting_approval"
            continue
        if re.search(r"@(Claude|Codex)[A-Za-z0-9]+", t) and not _mentions(t, agent, False):
            continue  # zpráva výslovně pro jiného agenta
        if not t.strip():
            continue  # prázdná odpověď (otevřená karta „Odpovědět“) není pokyn
        by_owner = _is_owner(m["author"], owner)
        # pokračování jen ve vláknu, kde agenta někdo aspoň jednou oslovil @Claude… (requesters neprázdné),
        # nebo kde už agent odpověděl značkou (⏳/✅/…) – úvodní zmínku mohl zadavatel mezitím přepsat
        # (překlep); vlastní připomínka agenta („ClaudeMS: …“) bez zmínky pokyn ke sledování vlákna není
        follow_up = engaged and (bool(requesters) or tasked) and (by_owner or m["author"] in requesters)
        if _mentions(m["text"], agent, by_owner) or follow_up:
            pending, state = i, ("new" if by_owner else "needs_approval")
            requesters.add(m["author"])
    return state, pending


def _norm_text(t: str) -> str:
    # řídicí znaky (např. \x05 – značka odkazu, kterou Word dočasně vloží do rozepsaného komentáře) neporovnávat
    return re.sub(r"\s+", " ", re.sub(r"[\x00-\x08\x0e-\x1f]", "", _clean(t))).strip()


def _check_expect(actual: str, expect: str, where: str):
    if not expect:
        return
    a, e = _norm_text(actual), _norm_text(expect)
    if a == e or (len(e) >= MAX_TEXT - 100 and a.startswith(e[:MAX_TEXT - 200])):
        return
    raise RuntimeError(f"{where} se od načtení změnil (někdo v něm mezitím psal) – nic jsem nepřepsal. "
                       f"Načti ho znovu a úpravu zopakuj. Aktuální text: {_clean(actual)[:1500]}")


def _rows(out: str) -> list[list[str]]:
    return [r.split(US) for r in out.split(RS)] if out else []


def _clean(t: str) -> str:
    t = t or ""
    while t.endswith("\r\x07"):
        t = t[:-2]
    return t.replace("\r\x07", " | ").replace("\x07", "").replace("\r", "").replace("\x0b", "\n").strip()


def _b(v) -> str:
    return "true" if v else "false"


HEADING = re.compile(r"(heading|nadpis|überschrift)\s*(\d)", re.I)


def _level(style: str):
    m = HEADING.search(style or "")
    return int(m.group(2)) if m else None


# ---------------------------------------------------------------- dokumenty

LIST_DOCS = r'''
    set wl_out to {}
    repeat with wl_i from 1 to count of documents
      set wl_dd to document wl_i
      set wl_nc to 0
      set wl_nr to 0
      try
        set wl_nc to count of Word comments of wl_dd
      end try
      try
        set wl_nr to count of revisions of wl_dd
      end try
      set end of wl_out to (name of wl_dd) & wlFieldSep & (full name of wl_dd) & wlFieldSep & ((saved of wl_dd) as string) & wlFieldSep & ((track revisions of wl_dd) as string) & wlFieldSep & ((count of paragraphs of wl_dd) as string) & wlFieldSep & (wl_nc as string) & wlFieldSep & (wl_nr as string)
    end repeat
    set AppleScript's text item delimiters to wlRecSep
    return (name of active document) & wlRecSep & (wl_out as string)
'''


def _list_docs():
    rows = _rows(_osa(LIST_DOCS, ""))
    active = rows[0][0] if rows else ""
    return active, rows[1:]


def _resolve(doc: str) -> str:
    """Vrátí přesný název dokumentu ve Wordu (prázdné = aktivní)."""
    if not doc:
        return ""
    active, rows = _list_docs()
    names = [r[0] for r in rows]
    if doc.isdigit() and 1 <= int(doc) <= len(rows):
        return names[int(doc) - 1]
    needle = doc.lower()
    hits = [r[0] for r in rows if needle in r[1].lower() or needle == r[0].lower()]
    if len(hits) == 1:
        return hits[0]
    if not hits:
        raise RuntimeError(f"Dokument „{doc}“ není otevřený. Otevřené: " + "; ".join(names))
    raise RuntimeError(f"„{doc}“ odpovídá více dokumentům: " + "; ".join(hits))


@tool
def word_list_documents() -> list[dict]:
    """Seznam dokumentů otevřených ve Wordu (pořadí, název, cesta, uloženo, sledování změn, aktivní)
    a `agent` = jméno, pod kterým v dokumentu vystupuješ (Claude<iniciály>[číslo]); `agents` = jména
    agentů už přidělená v dokumentu a jejich lidé."""
    active, rows = _list_docs()
    out = []
    for k, r in enumerate(rows, 1):
        item = {"doc": k, "name": r[0], "path": r[1], "saved": r[2] == "true",
                "track_changes": r[3] == "true", "paragraphs": int(r[4]), "comments": int(r[5]),
                "revisions": int(r[6]), "active": r[0] == active}
        try:
            st = _agent_state(r[0], scan=False)
            item["agent"], item["agents"] = _agent(r[0], register=False, state=st), st[1]
        except Exception:
            pass
        out.append(item)
    return out


# ---------------------------------------------------------------- čtení

READ = r'''
    set wl_s to (item 2 of argv) as integer
    set wl_e to (item 3 of argv) as integer
    set wl_n to count of paragraphs of wl_d
    if wl_e > wl_n then set wl_e to wl_n
    set wl_tb to {}
    repeat with wl_k from 1 to count of tables of wl_d
      set wl_tr to text object of table wl_k of wl_d
      set end of wl_tb to ((start of content of wl_tr) as string) & wlFieldSep & ((end of content of wl_tr) as string)
    end repeat
    set wl_out to {}
    repeat with wl_i from wl_s to wl_e
      set wl_p to paragraph wl_i of wl_d
      set wl_r to text object of wl_p
      set wl_st to ""
      try
        set wl_st to name local of (get style of wl_p)
      on error
        try
          set wl_st to (style of wl_p) as string
        end try
      end try
      set wl_ls to ""
      try
        set wl_ls to list string of list format of wl_r
      end try
      set end of wl_out to (wl_i as string) & wlFieldSep & wl_st & wlFieldSep & wl_ls & wlFieldSep & ((start of content of wl_r) as string) & wlFieldSep & (content of wl_r)
    end repeat
    set AppleScript's text item delimiters to "|"
    set wl_tbs to wl_tb as string
    set AppleScript's text item delimiters to wlRecSep
    return (wl_n as string) & wlRecSep & wl_tbs & wlRecSep & (wl_out as string)
'''


def _read(doc: str, start: int, count: int):
    name = _resolve(doc)
    out = _osa(READ, name, max(1, start), max(1, start) + count - 1)
    parts = out.split(RS)
    total = int(parts[0])
    tables = []
    if parts[1]:
        for t in parts[1].split("|"):
            a, b = t.split(US)
            tables.append((int(a), int(b)))
    paras = []
    for row in parts[2:]:
        if not row:
            continue
        f = row.split(US, 4)
        i, st, ls, pos, txt = int(f[0]), f[1], f[2], int(f[3]), f[4] if len(f) > 4 else ""
        item = {"i": i, "style": st, "text": _clean(txt)[:MAX_TEXT]}
        lvl = _level(st)
        if lvl:
            item["level"] = lvl
        if ls:
            item["list"] = ls
        for k, (a, b) in enumerate(tables, 1):
            if a <= pos < b:
                item["table"] = k
                break
        paras.append(item)
    return name, total, paras


@tool
def word_read(doc: str = "", start: int = 1, count: int = 150) -> dict:
    """Načte odstavce `start`..`start+count-1` (index, styl, úroveň nadpisu, číslování, č. tabulky, text)."""
    name, total, paras = _read(doc, start, count)
    return {"doc": name or "(aktivní)", "total_paragraphs": total, "from": start,
            "to": paras[-1]["i"] if paras else start, "paragraphs": paras}


@tool
def word_outline(doc: str = "") -> list[dict]:
    """Osnova dokumentu: nadpisy (podle stylu Nadpis/Heading n) s indexem odstavce."""
    _, total, paras = _read(doc, 1, 100000)
    return [{"i": p["i"], "level": p["level"], "list": p.get("list", ""), "text": p["text"][:200]}
            for p in paras if p.get("level")]


FIND = r'''
    set wl_ft to item 2 of argv
    set wl_mc to (item 3 of argv) is "true"
    set wl_mx to (item 4 of argv) as integer
    set wl_docEnd to end of content of text object of wl_d
    set wl_cur to 0
    set wl_out to {}
    repeat while (count of wl_out) < wl_mx and wl_cur < wl_docEnd
      set wl_hit to my wlLocate(wl_d, wl_cur, wl_docEnd, wl_ft, wl_mc)
      if wl_hit is {} then exit repeat
      set wl_ps to item 1 of wl_hit
      set wl_pidx to count of paragraphs of (create range wl_d start 0 end (wl_ps + 1))
      set end of wl_out to (wl_pidx as string) & wlFieldSep & (content of text object of paragraph wl_pidx of wl_d)
      set wl_cur to item 2 of wl_hit
    end repeat
    set AppleScript's text item delimiters to wlRecSep
    return wl_out as string
'''


@tool
def word_find(text: str, doc: str = "", match_case: bool = False, max_hits: int = 20) -> list[dict]:
    """Najde výskyty textu a vrátí indexy odstavců s kontextem."""
    out = _osa(FIND, _resolve(doc), text, _b(match_case), max_hits)
    return [{"i": int(r[0]), "paragraph": _clean(r[1])[:300]} for r in _rows(out)]


SELECTION = r'''
    set wl_sel to selection
    set wl_s to selection start of wl_sel
    set wl_e to selection end of wl_sel
    set wl_a to count of paragraphs of (create range wl_d start 0 end (wl_s + 1))
    set wl_b to count of paragraphs of (create range wl_d start 0 end (wl_e + 1))
    set wl_t to ""
    try
      set wl_t to content of wl_sel
    end try
    return (wl_a as string) & wlFieldSep & (wl_b as string) & wlFieldSep & ((wl_s = wl_e) as string) & wlFieldSep & wl_t
'''


@tool
def word_get_selection(doc: str = "") -> dict:
    """Co má uživatel ve Wordu právě označené (text a rozsah odstavců)."""
    f = _osa(SELECTION, _resolve(doc)).split(US, 3)
    return {"text": _clean(f[3] if len(f) > 3 else "")[:MAX_TEXT], "from_paragraph": int(f[0]),
            "to_paragraph": int(f[1]), "collapsed": f[2] == "true"}


READ_TABLE = r'''
    set wl_t to table ((item 2 of argv) as integer) of wl_d
    set wl_nr to number of rows of wl_t
    set wl_nc to number of columns of wl_t
    set wl_out to {}
    repeat with wl_r from 1 to wl_nr
      set wl_rowv to {}
      repeat with wl_c from 1 to wl_nc
        set wl_v to ""
        try
          set wl_v to content of text object of (get cell from table wl_t row wl_r column wl_c)
        end try
        set end of wl_rowv to wl_v
      end repeat
      set AppleScript's text item delimiters to wlFieldSep
      set end of wl_out to wl_rowv as string
    end repeat
    set wl_ts to start of content of text object of wl_t
    set wl_fp to count of paragraphs of (create range wl_d start 0 end (wl_ts + 1))
    set AppleScript's text item delimiters to wlRecSep
    return (wl_fp as string) & wlRecSep & (wl_out as string)
'''


@tool
def word_read_table(table: int, doc: str = "") -> dict:
    """Načte tabulku (číslováno od 1 v pořadí dokumentu) jako matici textů."""
    parts = _osa(READ_TABLE, _resolve(doc), table).split(RS)
    return {"table": table, "first_paragraph": int(parts[0]),
            "rows": [[_clean(c) for c in r.split(US)] for r in parts[1:]]}


LIST_COMMENTS = r'''
    set wl_out to {}
    repeat with wl_k from 1 to count of Word comments of wl_d
      set wl_c to Word comment wl_k of wl_d
      set wl_ct to ""
      try
        set wl_ct to content of (comment text of wl_c)
      on error
        try
          set wl_ct to (comment text of wl_c) as string
        end try
      end try
      set wl_sc to ""
      set wl_pidx to 0
      set wl_sS to -1
      set wl_sE to -1
      try
        set wl_sr to scope of wl_c
        set wl_sc to content of wl_sr
        set wl_sS to start of content of wl_sr
        set wl_sE to end of content of wl_sr
        set wl_pidx to count of paragraphs of (create range wl_d start 0 end ((start of content of wl_sr) + 1))
      end try
      set end of wl_out to (wl_k as string) & wlFieldSep & (author of wl_c) & wlFieldSep & wl_ct & wlFieldSep & wl_sc & wlFieldSep & (wl_pidx as string) & wlFieldSep & (wl_sS as string) & wlFieldSep & (wl_sE as string)
    end repeat
    set AppleScript's text item delimiters to wlRecSep
    return wl_out as string
'''


@tool
def word_list_comments(doc: str = "", include_resolved: bool = False) -> list[dict]:
    """Komentáře v dokumentu: číslo, autor, text, komentovaný text, odstavec.
    (Na Macu nejsou dostupné stavy „vyřešeno“ ani vlákna odpovědí – vrací všechny komentáře.)"""
    return [{k: v for k, v in c.items() if k not in ("start", "end")} for c in _comments(_resolve(doc))]


def _comments(name: str) -> list[dict]:
    out = _osa(LIST_COMMENTS, name)
    res = []
    for r in _rows(out):
        r = r + ["-1", "-1"]
        res.append({"comment": int(r[0]), "author": r[1], "text": _clean(r[2]), "scope": _clean(r[3])[:1500],
                    "paragraph": int(r[4]), "resolved": None, "replies": [],
                    "start": int(r[5] or -1), "end": int(r[6] or -1)})
    return res


def _threads(comments: list[dict]) -> list[list[dict]]:
    """Na Macu nejsou vlákna dostupná – vlákno = komentáře u stejného textu (stejný rozsah), v pořadí."""
    groups: dict = {}
    for c in comments:
        key = (c["start"], c["end"]) if c["start"] >= 0 else ("k", c["comment"])
        groups.setdefault(key, []).append(c)
    return list(groups.values())


@tool
def word_list_tasks(doc: str = "", include_done: bool = False) -> list[dict]:
    """Úkoly pro tohoto agenta zadané v komentářích (zmínka @Claude<iniciály>, od vlastníka i obecné @Claude).
    `doc` prázdné = všechny otevřené dokumenty. Stav: new, needs_approval (zadal někdo jiný – odpověz ✋
    a počkej na „@agent ok“ od vlastníka), waiting_approval, in_progress (⏳). Na Macu je vlákno skupina
    komentářů u stejného textu; „vyřešeno“ není dostupné."""
    names = [_resolve(doc)] if doc else [r[0] for r in _list_docs()[1]]
    out = []
    for name in names:
        try:
            comments = _comments(name)
        except Exception:
            continue
        if not comments:
            continue
        st = _agent_state(name, scan=False)
        agent = _agent(name, register=False, state=st)
        owner = _owner(st[0])
        for th in _threads(comments):
            msgs = [{"author": c["author"], "text": c["text"]} for c in th]
            state, i = _task_state(msgs, agent, owner)
            if state is None and not include_done:
                continue
            root = th[0]
            out.append({
                "doc": name, "path": name, "agent": agent, "owner": owner,
                "comment": root["comment"], "comment_text": root["text"][:120], "status": state or "done",
                "requested_by": msgs[i]["author"] if i is not None else "",
                "request": msgs[i]["text"] if i is not None else "",
                "message": i,
                "scope": root["scope"], "paragraph": root["paragraph"], "thread": msgs, "resolved": None,
            })
    return out


LIST_REVISIONS = r'''
    set wl_out to {}
    repeat with wl_k from 1 to count of revisions of wl_d
      set wl_rv to revision wl_k of wl_d
      set wl_tx to ""
      set wl_pidx to 0
      try
        set wl_rr to text object of wl_rv
        set wl_tx to content of wl_rr
        set wl_pidx to count of paragraphs of (create range wl_d start 0 end ((start of content of wl_rr) + 1))
      end try
      set wl_ty to ""
      try
        set wl_ty to (revision type of wl_rv) as string
      end try
      set end of wl_out to (wl_k as string) & wlFieldSep & (author of wl_rv) & wlFieldSep & wl_ty & wlFieldSep & wl_tx & wlFieldSep & (wl_pidx as string)
    end repeat
    set AppleScript's text item delimiters to wlRecSep
    return wl_out as string
'''


@tool
def word_list_revisions(doc: str = "", author: str = "") -> list[dict]:
    """Sledované změny v dokumentu (číslo, autor, typ, text, odstavec); volitelně jen od autora."""
    out = _osa(LIST_REVISIONS, _resolve(doc))
    res = [{"revision": int(r[0]), "author": r[1], "type": r[2], "text": _clean(r[3])[:300],
            "paragraph": int(r[4])} for r in _rows(out)]
    return [r for r in res if not author or r["author"] == author]


# ---------------------------------------------------------------- úpravy

BOLD_RE = re.compile(r"\*\*(.+?)\*\*", re.S)


def _split_bold(text: str):
    """'a **b** c' -> ('a b c', ['b'])"""
    bolds = [m.group(1) for m in BOLD_RE.finditer(text)]
    plain = BOLD_RE.sub(lambda m: m.group(1), text)
    return plain.replace("\n", "\x0b"), bolds


# argv: 1 doc, 2 track, 3 odstavec/pozice ..., poslední = tučné úseky oddělené US
APPLY_BOLD = r'''
on applyBold(wl_d, wl_rr, wl_boldList)
  tell application "Microsoft Word"
    set wl_s0 to start of content of wl_rr
    set wl_e0 to end of content of wl_rr
    try
      set bold of font object of wl_rr to false
    end try
  end tell
  repeat with wl_b in wl_boldList
    if (wl_b as string) is not "" then
      set wl_hit to my wlLocate(wl_d, wl_s0, wl_e0, (wl_b as string), true)
      if wl_hit is not {} then
        tell application "Microsoft Word"
          set bold of font object of (create range wl_d start (item 1 of wl_hit) end (item 2 of wl_hit)) to true
        end tell
      end if
    end if
  end repeat
end applyBold
'''

REPLACE_PARA = _guarded(r'''
    set wl_i to (item 3 of argv) as integer
    set wl_newText to item 4 of argv
    set AppleScript's text item delimiters to wlFieldSep
    set wl_boldList to text items of (item 5 of argv)
    set wl_r to text object of paragraph wl_i of wl_d
    set wl_s to start of content of wl_r
    set wl_e to (end of content of wl_r) - 1
    if wl_e < wl_s then set wl_e to wl_s
    set wl_rr to create range wl_d start wl_s end wl_e
    set content of wl_rr to wl_newText
    set wl_r to text object of paragraph wl_i of wl_d
    my applyBold(wl_d, wl_r, wl_boldList)
''', tail=r'''
    return content of text object of paragraph wl_i of wl_d
''')


COUNT_PARAS = r'''
    return (count of paragraphs of wl_d) as string
'''


def _check_paras(name: str, first: int, last: int | None = None, allow_zero: bool = False):
    """Odstavec mimo dokument Word pro Mac neodmítne (smazání neexistujícího odstavce „uspělo“) – hlídat tady."""
    total = int(_osa(COUNT_PARAS, name) or 0)
    last = first if last is None else last
    lo = 0 if allow_zero else 1
    if not (lo <= first <= total and first <= last <= total):
        raise RuntimeError(f"Odstavec {first}{'' if last == first else f'–{last}'} v dokumentu není "
                           f"(dokument má {total} odstavců). Načti dokument znovu (word_read).")


def _osa_edit(body: str, *args) -> str:
    # pomocný handler applyBold musí stát mimo „on run“
    return _osa(body, *args, extra=APPLY_BOLD)


@tool
def word_replace_paragraph(paragraph: int, text: str, doc: str = "", track_changes: bool = True,
                           expect: str = "") -> dict:
    """Nahradí text odstavce (formát odstavce zůstane). `**text**` = tučně, `\\n` = zalomení řádku.
    `expect` = text odstavce z word_read – když se mezitím změnil, úprava se odmítne."""
    name = _resolve(doc)
    _check_paras(name, paragraph)
    if expect:
        _check_expect(_read(name, paragraph, 1)[2][0]["text"], expect, f"Odstavec {paragraph}")
    plain, bolds = _split_bold(text)
    out = _osa_edit(REPLACE_PARA, name, _b(track_changes), paragraph, plain, US.join(bolds))
    return {"i": paragraph, "text": _clean(out)}


REPLACE_TEXT = _guarded(r'''
    set wl_ft to item 3 of argv
    set wl_rt to item 4 of argv
    set wl_pidx to (item 5 of argv) as integer
    set wl_allOcc to (item 6 of argv) is "true"
    set wl_mc to (item 7 of argv) is "true"
    set AppleScript's text item delimiters to wlFieldSep
    set wl_boldList to text items of (item 8 of argv)
    if wl_pidx > 0 then
      set wl_sr to text object of paragraph wl_pidx of wl_d
    else
      set wl_sr to text object of wl_d
    end if
    set wl_cur to start of content of wl_sr
    set wl_n to 0
    repeat 500 times
      set wl_lim to end of content of wl_sr
      if wl_cur >= wl_lim then exit repeat
      set wl_hit to my wlLocate(wl_d, wl_cur, wl_lim, wl_ft, wl_mc)
      if wl_hit is {} then exit repeat
      set wl_s to item 1 of wl_hit
      set content of (create range wl_d start wl_s end (item 2 of wl_hit)) to wl_rt
      set wl_nr to create range wl_d start wl_s end (wl_s + (length of wl_rt))
      my applyBold(wl_d, wl_nr, wl_boldList)
      set wl_n to wl_n + 1
      set wl_cur to wl_s + (length of wl_rt)
      -- při sledování změn zůstává smazaný původní text v obsahu hned za novým – přeskočit ho,
      -- jinak by ho další kolo našlo znovu
      try
        if my wlSame(content of (create range wl_d start wl_cur end (wl_cur + (length of wl_ft))), wl_ft, true) then set wl_cur to wl_cur + (length of wl_ft)
      end try
      if wl_pidx > 0 then set wl_sr to text object of paragraph wl_pidx of wl_d
      if wl_pidx = 0 then set wl_sr to text object of wl_d
      if not wl_allOcc then exit repeat
    end repeat
''', tail=r'''
    return wl_n as string
''')


@tool
def word_replace_text(find: str, replace: str, doc: str = "", paragraph: int = 0, all_occurrences: bool = False,
                      match_case: bool = True, track_changes: bool = True) -> dict:
    """Najde a nahradí text (volitelně jen v odstavci `paragraph`). Vrací počet náhrad."""
    plain, bolds = _split_bold(replace)
    out = _osa_edit(REPLACE_TEXT, _resolve(doc), _b(track_changes), find, plain, paragraph,
                    _b(all_occurrences), _b(match_case), US.join(bolds))
    return {"replaced": int(out or 0)}


INSERT = _guarded(r'''
    set wl_i to (item 3 of argv) as integer
    set wl_st to item 4 of argv
    set AppleScript's text item delimiters to wlRecSep
    set wl_texts to text items of (item 5 of argv)
    set wl_boldSets to text items of (item 6 of argv)
    set wl_made to {}
    set wl_cur to wl_i
    repeat with wl_k from 1 to count of wl_texts
      -- Word pro Mac nezná „insert paragraph before/after“; „insert paragraph at“ do sbaleného rozsahu
      -- vloží značku odstavce: před značku odstavce wl_cur (= nový prázdný odstavec za ním, se stejným
      -- formátem), nebo na začátek dokumentu (wl_cur = 0)
      if wl_cur = 0 then
        set wl_pos to start of content of text object of paragraph 1 of wl_d
        insert paragraph at (create range wl_d start wl_pos end wl_pos)
        set wl_cur to 1
      else
        set wl_pos to (end of content of text object of paragraph wl_cur of wl_d) - 1
        insert paragraph at (create range wl_d start wl_pos end wl_pos)
        set wl_cur to wl_cur + 1
      end if
      set wl_r to text object of paragraph wl_cur of wl_d
      set wl_rr to create range wl_d start (start of content of wl_r) end ((end of content of wl_r) - 1)
      set content of wl_rr to (item wl_k of wl_texts)
      set AppleScript's text item delimiters to wlFieldSep
      -- text items of "" = {} → u jediného odstavce bez tučných úseků by „item 1“ spadlo
      set wl_bl to {}
      if wl_k <= (count of wl_boldSets) then set wl_bl to text items of (item wl_k of wl_boldSets)
      my applyBold(wl_d, text object of paragraph wl_cur of wl_d, wl_bl)
      set AppleScript's text item delimiters to wlRecSep
      if wl_st is not "" then set style of paragraph wl_cur of wl_d to wl_st
      set end of wl_made to (wl_cur as string)
    end repeat
''', tail=r'''
    set AppleScript's text item delimiters to wlFieldSep
    return wl_made as string
''')


@tool
def word_insert_paragraphs(after: int, paragraphs: list[str], doc: str = "", style: str = "",
                           track_changes: bool = True) -> dict:
    """Vloží odstavce za odstavec `after` (0 = na začátek). Styl převezme z odstavce `after`,
    nebo použije `style` (název stylu, např. 'Heading 2' / 'Nadpis 2')."""
    split = [_split_bold(t) for t in paragraphs]
    name = _resolve(doc)
    _check_paras(name, after, allow_zero=True)
    out = _osa_edit(INSERT, name, _b(track_changes), after, style,
                    RS.join(p for p, _ in split), RS.join(US.join(b) for _, b in split))
    return {"inserted_paragraphs": [int(x) for x in out.split(US) if x]}


DELETE = _guarded(r'''
    set wl_a to (item 3 of argv) as integer
    set wl_b to (item 4 of argv) as integer
    set wl_rr to create range wl_d start (start of content of text object of paragraph wl_a of wl_d) end (end of content of text object of paragraph wl_b of wl_d)
    set content of wl_rr to ""
''', tail=r'''
    return "ok"
''')


@tool
def word_delete_paragraphs(first: int, last: int = 0, doc: str = "", track_changes: bool = True,
                           expect: str = "") -> dict:
    """Smaže odstavce `first`..`last` (last=0 → jen jeden). `expect` = text prvního mazaného odstavce."""
    name = _resolve(doc)
    _check_paras(name, first, last or first)
    if expect:
        _check_expect(_read(name, first, 1)[2][0]["text"], expect, f"Odstavec {first}")
    _osa(DELETE, name, _b(track_changes), first, last or first)
    return {"deleted": [first, last or first]}


SET_STYLE = r'''
    set wl_a to (item 2 of argv) as integer
    set wl_b to (item 3 of argv) as integer
    repeat with wl_i from wl_a to wl_b
      set style of paragraph wl_i of wl_d to (item 4 of argv)
    end repeat
    return "ok"
'''


@tool
def word_set_style(first: int, style: str, last: int = 0, doc: str = "") -> dict:
    """Nastaví styl odstavců `first`..`last`."""
    name = _resolve(doc)
    _check_paras(name, first, last or first)
    _osa(SET_STYLE, name, first, last or first, style)
    return {"styled": [first, last or first], "style": style}


SET_CELL = _guarded(r'''
    set wl_t to table ((item 3 of argv) as integer) of wl_d
    set wl_c to get cell from table wl_t row ((item 4 of argv) as integer) column ((item 5 of argv) as integer)
    set wl_r to text object of wl_c
    set wl_rr to create range wl_d start (start of content of wl_r) end ((end of content of wl_r) - 1)
    set content of wl_rr to (item 6 of argv)
    set AppleScript's text item delimiters to wlFieldSep
    my applyBold(wl_d, text object of wl_c, text items of (item 7 of argv))
''', tail=r'''
    return content of text object of wl_c
''')


@tool
def word_set_table_cell(table: int, row: int, column: int, text: str, doc: str = "",
                        track_changes: bool = True, expect: str = "") -> dict:
    """Přepíše text buňky tabulky (`**tučně**` podporováno). `expect` = původní text buňky z word_read_table."""
    name = _resolve(doc)
    if expect:
        rows = word_read_table(table, doc=name)["rows"]
        _check_expect(rows[row - 1][column - 1], expect, f"Buňka [{row},{column}] tabulky {table}")
    plain, bolds = _split_bold(text)
    out = _osa_edit(SET_CELL, name, _b(track_changes), table, row, column, plain, US.join(bolds))
    return {"table": table, "row": row, "column": column, "text": _clean(out)}


ADD_ROW = _guarded(r'''
    set wl_t to table ((item 3 of argv) as integer) of wl_d
    set wl_ar to (item 4 of argv) as integer
    set wl_nr to number of rows of wl_t
    if wl_ar = 0 or wl_ar > wl_nr then set wl_ar to wl_nr
    set wl_oldS to selection start of selection
    set wl_oldE to selection end of selection
    select (text object of (get cell from table wl_t row wl_ar column 1))
    insert rows selection position below number of rows 1
    set wl_newRow to wl_ar + 1
    set AppleScript's text item delimiters to wlRecSep
    set wl_vals to text items of (item 5 of argv)
    repeat with wl_k from 1 to count of wl_vals
      try
        set wl_c to get cell from table wl_t row wl_newRow column wl_k
        set wl_r to text object of wl_c
        set content of (create range wl_d start (start of content of wl_r) end ((end of content of wl_r) - 1)) to (item wl_k of wl_vals)
      end try
    end repeat
    try
      select (create range wl_d start wl_oldS end wl_oldE)
    end try
''', tail=r'''
    return wl_newRow as string
''')


@tool
def word_add_table_row(table: int, cells: list[str], after_row: int = 0, doc: str = "",
                       track_changes: bool = True) -> dict:
    """Přidá řádek do tabulky za `after_row` (0 = na konec) a vyplní buňky."""
    out = _osa(ADD_ROW, _resolve(doc), _b(track_changes), table, after_row,
               RS.join(c.replace("**", "") for c in cells))
    return {"table": table, "row": int(out)}


ADD_COMMENT = _guarded(r'''
    set wl_pidx to (item 2 of argv) as integer
    set wl_an to item 3 of argv
    set wl_tx to item 4 of argv
    if wl_pidx > 0 then
      set wl_sr to text object of paragraph wl_pidx of wl_d
    else
      set wl_sr to text object of wl_d
    end if
    if wl_an is not "" then
      set wl_hit to my wlLocate(wl_d, start of content of wl_sr, end of content of wl_sr, wl_an, true)
      if wl_hit is {} then error "Text nenalezen: " & wl_an
      set wl_r to create range wl_d start (item 1 of wl_hit) end (item 2 of wl_hit)
    else
      set wl_r to create range wl_d start (start of content of wl_sr) end ((end of content of wl_sr) - 1)
    end if
    try
      make new Word comment at wl_r with properties {comment text:wl_tx}
    on error
      make new Word comment at wl_d with properties {comment text:wl_tx, scope:wl_r}
    end try
''', track=False, tail=r'''
    return "ok"
''')


@tool
def word_add_comment(text: str, paragraph: int = 0, anchor_text: str = "", doc: str = "") -> dict:
    """Přidá komentář k odstavci nebo k prvnímu výskytu `anchor_text` (v odstavci, je-li zadán)."""
    if not paragraph and not anchor_text:
        raise RuntimeError("Zadej `paragraph` nebo `anchor_text`.")
    name = _resolve(doc)
    if paragraph:
        _check_paras(name, paragraph)
    _osa(ADD_COMMENT, name, paragraph, anchor_text, text)
    return {"comment_added": True}


REPLY = _guarded(r'''
    set wl_c to Word comment ((item 2 of argv) as integer) of wl_d
    set wl_sr to scope of wl_c
    set wl_r to create range wl_d start (start of content of wl_sr) end (end of content of wl_sr)
    try
      make new Word comment at wl_r with properties {comment text:(item 3 of argv)}
    on error
      make new Word comment at wl_d with properties {comment text:(item 3 of argv), scope:wl_r}
    end try
''', track=False, tail=r'''
    return "ok"
''')


@tool
def word_reply_comment(comment: int, text: str, resolve: bool = False, doc: str = "",
                       comment_text: str = "") -> dict:
    """Odpoví na komentář (na Macu jako nový komentář „↳ …“ u stejného textu; řešení komentáře není dostupné).
    `comment_text` = začátek textu komentáře (pojistka, kdyby se číslování posunulo)."""
    name = _resolve(doc)
    if comment_text:
        key = _norm_text(comment_text)[:60]
        cs = _comments(name)
        if not any(c["comment"] == comment and _norm_text(c["text"]).startswith(key) for c in cs):
            hit = [c for c in cs if _norm_text(c["text"]).startswith(key)]
            if not hit:
                raise RuntimeError(f"Komentář „{comment_text[:60]}“ už v dokumentu není.")
            comment = hit[0]["comment"]
    _osa(REPLY, name, comment, "↳ " + text)
    return {"replied": comment, "resolved": False,
            "note": "macOS: odpověď vložena jako nový komentář; označení „vyřešeno“ musí udělat uživatel."}


@tool
def word_resolve_comment(comment: int, doc: str = "") -> dict:
    """Na Macu není dostupné – AppleScript Wordu neumí označit komentář jako vyřešený."""
    raise RuntimeError("Na macOS nelze komentář označit jako vyřešený přes AppleScript; udělejte to ve Wordu ručně.")


SAVE = r'''
    save wl_d
    return full name of wl_d
'''


@tool
def word_save(doc: str = "") -> dict:
    """Uloží dokument (jen na výslovný pokyn uživatele)."""
    return {"saved": _osa(SAVE, _resolve(doc))}


def _run_http(port: int):
    """Režim pro vzdálený Claude Code (SSH tunel z ikony Office-Live): HTTP jen na 127.0.0.1, přístup jen
    s tokenem z proměnné WORD_LIVE_TOKEN (hlavička Authorization: Bearer …)."""
    import hmac
    import uvicorn
    token = os.environ.get("WORD_LIVE_TOKEN", "")
    if len(token) < 16:
        raise SystemExit("WORD_LIVE_TOKEN chybí nebo je příliš krátký")
    try:  # přes tunel přichází Host 127.0.0.1:<vzdálený port> – přístup chrání token, ne kontrola hostitele
        from mcp.server.transport_security import TransportSecuritySettings
        app = mcp.streamable_http_app(host="127.0.0.1",
                                      transport_security=TransportSecuritySettings(enable_dns_rebinding_protection=False))
    except ImportError:
        app = mcp.streamable_http_app(host="127.0.0.1")
    want = ("Bearer " + token).encode()

    async def guarded(scope, receive, send):
        if scope["type"] == "http":
            got = dict(scope.get("headers") or []).get(b"authorization", b"")
            if not hmac.compare_digest(got, want):
                await send({"type": "http.response.start", "status": 401,
                            "headers": [(b"content-type", b"text/plain; charset=utf-8")]})
                await send({"type": "http.response.body", "body": b"word-live: unauthorized"})
                return
        await app(scope, receive, send)

    uvicorn.run(guarded, host="127.0.0.1", port=port, log_level="warning")


if __name__ == "__main__":
    if "--http" in sys.argv:  # pro vzdálený Claude Code přes SSH tunel (spouští ikona Office-Live)
        _run_http(int(sys.argv[sys.argv.index("--http") + 1]))
    else:
        mcp.run()
