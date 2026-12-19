# -*- coding: utf-8 -*-
"""
word-live – MCP server pro Claude Code, který pracuje s dokumenty otevřenými v běžícím
Microsoft Wordu (Windows, COM). Změny se projeví okamžitě v otevřeném okně.

Zásady:
- Připojuje se jen k už běžícímu Wordu (GetActiveObject); Word nespouští, dokumenty nezavírá.
- Úpravy jdou ve výchozím stavu jako sledované změny s autorem „Claude<iniciály uživatele>“
  (ClaudeMS; při shodě iniciál v dokumentu ClaudeMS2 …) – viz „jméno agenta“ níže.
- Každá úprava je jeden krok zpět (Ctrl+Z) díky UndoRecord.
- Odstavce se adresují indexem (1 = první odstavec dokumentu, včetně odstavců v tabulkách).
  Po vložení či smazání se indexy posunou – před další úpravou znovu načti.
"""
import re
import subprocess
import time
from contextlib import contextmanager

import pythoncom
import win32com.client
try:  # mcp >= 2
    from mcp.server.mcpserver import MCPServer as FastMCP
    from mcp.server.mcpserver.exceptions import ToolError
except ImportError:  # mcp 1.x
    from mcp.server.fastmcp import FastMCP
    from mcp.server.fastmcp.exceptions import ToolError

__version__ = "2.4.4"
MAX_TEXT = 4000

# ---------------------------------------------------------------- jméno agenta
# Pravidlo: agent vystupuje ve Wordu jako „Claude<iniciály uživatele>“ (Martin Sirový → ClaudeMS).
# Když v dokumentu už stejné jméno používá agent jiného uživatele, přidá se číslo (ClaudeMS2, ClaudeMS3 …).
# Přidělená jména se pamatují přímo v dokumentu (proměnná dokumentu REGISTRY: „ClaudeMS=Martin Sirový;…“),
# takže při společné práci více lidí a jejich agentů zůstane každé jméno jednoznačné.
# Ruční nastavení: config.json vedle serveru: {"user_name": "Jméno Příjmení", "agent_name": "ClaudeXY"}.
import atexit
import html
import json
import os
import sys
import unicodedata

REGISTRY = "word-live.agents"
CONFIG = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.json")
TITLES = {"ing", "mgr", "bc", "doc", "prof", "phd", "dr", "rndr", "judr", "mudr", "phdr", "csc", "drsc",
          "dipl", "msc", "ba", "ma", "mba", "dis", "paeddr", "ingarch", "arch"}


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
    for w in re.split(r"[\s]+", _ascii(name)):
        key = re.sub(r"[^A-Za-z]", "", w).lower()
        if not key or key in TITLES or (w.endswith(".") and len(key) <= 5):
            continue
        words.append(re.sub(r"[^A-Za-z]", "", w))
    if not words:
        return ""
    ini = words[0][0] + (words[-1][0] if len(words) > 1 else "")
    return ini.upper()


AGENT_PREFIXES = ("Claude", "Codex")


def _prefix() -> str:
    """Předpona jména agenta podle AI, se kterým uživatel pracuje (config.json → "agent": "claude" / "codex")."""
    return "Codex" if (_config().get("agent") or "").lower() == "codex" else "Claude"


def _is_agent_name(name) -> bool:
    return str(name or "").lower().startswith(tuple(p.lower() for p in AGENT_PREFIXES))


HERE = os.path.dirname(os.path.abspath(__file__))
STATE = os.path.join(HERE, "state")            # sdílený stav s ikonou Office-Live (pozastavení, aktivita)
PAUSE_FLAG = os.path.join(STATE, "paused")


def _state_path(name: str) -> str:
    os.makedirs(STATE, exist_ok=True)
    return os.path.join(STATE, name)


# ---------------------------------------------------------------- autor úprav (rychle a bez blikání)
# Aby Word bral autora z app.UserName (ClaudeMS), musí být zapnutá volba „Vždy používat tyto hodnoty“
# (Options.UseLocalUserInfo). Její přepnutí trvá ve Wordu ~0,7 s a překreslí okno – proto se nezapíná/
# nevypíná při každé úpravě, ale jednou na sérii úprav („zápůjčka“ v state/author-lease.json) a původní
# hodnota se vrátí až LEASE_SEC po poslední úpravě (při nejbližším volání kteréhokoli procesu word-live).
# Jméno uživatele se mezi úpravami vrací hned, takže vlastní úpravy člověka nesou dál jeho jméno.
LEASE_SEC = 90


def _read_json(path):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None


def _write_json(path, data):
    try:
        tmp = f"{path}.{os.getpid()}.tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False)
        os.replace(tmp, path)
    except Exception:
        pass


_lease_thread = None


def _lease_watchdog():
    """Vlákno na pozadí: po skončení série úprav vrátí UseLocalUserInfo (i když už nikdo nic nevolá)."""
    import threading

    def run():
        pythoncom.CoInitialize()
        path = _state_path("author-lease.json")
        while True:
            time.sleep(15)
            lease = _read_json(path)
            if not lease:
                continue
            if time.time() < lease.get("until", 0):
                continue
            try:
                _lease_expire(win32com.client.GetActiveObject("Word.Application"))
            except Exception:
                pass

    global _lease_thread
    if _lease_thread is None:
        _lease_thread = threading.Thread(target=run, daemon=True)
        _lease_thread.start()


@contextmanager
def _lease_lock():
    """Zámek mezi procesy word-live (ikona, agent, session Claude Code) pro začátek / konec zápůjčky –
    bez něj mohl souběh uložit dočasnou hodnotu jako „původní“."""
    path = _state_path("author-lease.lock")
    t0, fd = time.time(), None
    while True:
        try:
            fd = os.open(path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            break
        except FileExistsError:
            try:
                if time.time() - os.path.getmtime(path) > 10:  # zámek po spadlém procesu
                    os.remove(path)
                    continue
            except Exception:
                pass
            if time.time() - t0 > 3:
                break  # raději pokračovat bez zámku než čekat
            time.sleep(0.05)
        except Exception:
            break
    try:
        yield
    finally:
        if fd is not None:
            try:
                os.close(fd)
                os.remove(path)
            except Exception:
                pass


def _lease_begin(app, original_local):
    """Zapne UseLocalUserInfo na dobu série úprav (zapamatuje původní hodnotu)."""
    _lease_watchdog()
    path = _state_path("author-lease.json")
    with _lease_lock():
        lease = _read_json(path)
        if not lease:
            try:  # původní hodnota = stav teď, kdy žádná zápůjčka neběží
                original_local = app.Options.UseLocalUserInfo
            except Exception:
                pass
            lease = {"local": original_local}
        lease["until"] = time.time() + LEASE_SEC
        _write_json(path, lease)
        if lease.get("local") is None:
            return
        try:
            if not app.Options.UseLocalUserInfo:
                app.Options.UseLocalUserInfo = True
        except Exception:
            pass


def _lease_expire(app, force: bool = False):
    """Po skončení série úprav vrátí UseLocalUserInfo na původní hodnotu."""
    path = _state_path("author-lease.json")
    lease = _read_json(path)
    if not lease or (not force and time.time() < lease.get("until", 0)):
        return
    try:
        if _is_agent_name(app.UserName):
            return  # právě probíhá úprava jiného procesu
        with _lease_lock():
            lease = _read_json(path)  # mezitím mohla začít nová série úprav
            if not lease or (not force and time.time() < lease.get("until", 0)):
                return
            if lease.get("local") is not None and app.Options.UseLocalUserInfo != lease["local"]:
                app.Options.UseLocalUserInfo = lease["local"]
            os.remove(path)
    except Exception:
        pass


def _human_identity(app) -> dict:
    """Skutečné jméno uživatele ve Wordu. Když právě běží úprava jiného procesu (jméno „Claude…“),
    vezme se poslední uložené – aby se po úpravě nikdy neobnovilo jméno agenta místo člověka."""
    user, init = app.UserName, app.UserInitials
    lease = _read_json(_state_path("author-lease.json"))
    if lease and "local" in lease:
        local = lease["local"]  # během série úprav je UseLocalUserInfo dočasně zapnuté serverem
    else:
        try:
            local = app.Options.UseLocalUserInfo
        except Exception:
            local = None
    path = _state_path("human.json")
    if not _is_agent_name(user):
        data = {"user": user, "init": init, "local": local}
        try:
            with open(path, encoding="utf-8") as f:
                same = json.load(f) == data
        except Exception:
            same = False
        if not same:
            try:
                with open(path, "w", encoding="utf-8") as f:
                    json.dump(data, f, ensure_ascii=False)
            except Exception:
                pass
        return data
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"user": _config().get("user_name") or os.environ.get("USERNAME", ""), "init": "", "local": local}


def _owner(app) -> str:
    """Jméno člověka, jehož agent pracuje (config.json → jméno uživatele ve Wordu → účet Windows)."""
    name = (_config().get("user_name") or "").strip()
    if not name:
        try:
            name = (_human_identity(app)["user"] or "").strip()
        except Exception:
            name = ""
    return name or os.environ.get("USERNAME", "uživatel")


def _same_person(a: str, b: str) -> bool:
    """„Martin Sirový“ = „Sirový Martin“ = „Ing. Martin Sirový, Ph.D.“ (bez ohledu na pořadí, tituly, diakritiku)."""
    def words(s):
        return {w for w in re.findall(r"[a-z]+", _ascii(s or "").lower()) if w not in TITLES}
    wa, wb = words(a), words(b)
    return bool(wa) and wa == wb


def _is_owner(author: str, owner: str) -> bool:
    aliases = _config().get("owner_aliases") or []
    return _same_person(author, owner) or any(_same_person(author, x) for x in aliases)


# ---------------------------------------------------------------- úkoly v komentářích
# Úkol = komentář (nebo odpověď ve vlákně), který zmiňuje @<agent> (např. @ClaudeMS); od vlastníka agenta
# stačí i obecné @Claude. Agent odpovídá do vlákna se značkami:
#   ⏳ převzato / pracuji,  ✅ hotovo,  ❌ nepodařilo se,  ❓ dotaz na zadavatele (odpoví zase @agent …),
#   ✋ čeká na schválení (úkol zadal někdo jiný než vlastník).
# Úkol od jiného člověka se provede až poté, co vlastník ve vlákně odpoví „@<agent> ok“.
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


def _registry(d) -> dict:
    try:
        raw = d.Variables(REGISTRY).Value
    except Exception:
        return {}
    out = {}
    for part in (raw or "").split(";"):
        if "=" in part:
            k, v = part.split("=", 1)
            out[k.strip()] = v.strip()
    return out


def _save_registry(d, reg: dict):
    val = ";".join(f"{k}={v.replace(';', ',').replace('=', '-')}" for k, v in reg.items())
    try:
        d.Variables(REGISTRY).Value = val
    except Exception:
        d.Variables.Add(REGISTRY, val)


def _doc_authors(d) -> set:
    """Autoři revizí a komentářů – z XML dokumentu (procházení Revisions přes COM trvá u stovek revizí minuty).
    Výsledek se pamatuje 5 min (podle počtu revizí a komentářů), aby hlídání nezatěžovalo Word."""
    try:
        sig = (d.Revisions.Count, d.Comments.Count)
        if not any(sig):
            return set()
        hit = _AUTHORS_CACHE.get(d.FullName)
        if hit and hit[0] == sig and time.time() - hit[1] < 300:
            return hit[2]
        names = {html.unescape(a) for a in re.findall(r'w:author="([^"]*)"', d.Content.WordOpenXML)}
        _AUTHORS_CACHE[d.FullName] = (sig, time.time(), names)
        return names
    except Exception:
        return set()


_AUTHORS_CACHE: dict = {}


def _agent(app, d, register: bool = True, scan: bool = True) -> str:
    """Jméno agenta pro tento dokument podle pravidla Claude<iniciály>[číslo].
    scan=False: bez kontroly autorů revizí (rychlý odhad pro výpis dokumentů)."""
    owner = _owner(app)
    reg = _registry(d)
    for k, v in reg.items():
        if v == owner:
            return k
    cfg_name = (_config().get("agent_name") or "").strip()
    if cfg_name:
        name = cfg_name
    else:
        try:
            ini = _initials(owner) or re.sub(r"[^A-Za-z]", "", _ascii(app.UserInitials or "")).upper()
        except Exception:
            ini = _initials(owner)
        base = _prefix() + (ini or "X")
        # obsazené: jména jiných lidí v registru + jména Claude… v revizích/komentářích bez záznamu v registru
        taken = set(reg) | ({a for a in _doc_authors(d) if a.startswith(base)} if scan else set())
        name, n = base, 1
        while name in taken:
            n += 1
            name = f"{base}{n}"
    if register:
        reg[name] = owner
        try:
            _save_registry(d, reg)
        except Exception:
            pass  # např. chráněný dokument – jméno se použije i bez zápisu do registru
    return name

def _version_kw(version: str = "") -> dict:
    """Verze serveru do odpovědi na initialize (serverInfo.version) – jen SDK, které to umí."""
    import inspect
    try:
        return {"version": version or __version__} if "version" in inspect.signature(FastMCP.__init__).parameters else {}
    except (TypeError, ValueError):
        return {}


mcp = FastMCP(
    "word-live",
    **_version_kw(),
    instructions=(
        "Nástroje pro práci s dokumenty otevřenými v běžícím Microsoft Wordu. "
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
        "⏳ (pracuji) / ✅ (hotovo) / ❓ (dotaz na zadavatele) / ❌ (nepodařilo se). "
        "Komentáře nikdy sám neuzavírej (neoznačuj jako vyřešené) – uzavírá je zadavatel; word_resolve_comment "
        "jen na výslovný pokyn uživatele. Dokument neukládej, pokud o to uživatel výslovně nepožádá."
    ),
)

EXPECTED_ERRORS = ("neběží", "nemá otevřen", "není otevřen", "pozastaven", "_BUSY", "mezitím změnil")
MAX_ERRLOG = 5 * 1024 * 1024


def _log_error(tag: str, name: str, kw: dict, e: Exception) -> None:
    """Zápis neočekávané chyby do state/server-errors.log. Běžné stavy (aplikace neběží – hlídač se ptá každých
    pár sekund –, pozastaveno, text se mezitím změnil) se nezapisují: log jinak rostl o ~1 MB denně. Nad 5 MB se
    přejmenuje na .1 (jedna starší kopie)."""
    import traceback
    if isinstance(e, RuntimeError) and any(m in str(e) for m in EXPECTED_ERRORS):
        return
    try:
        path = _state_path("server-errors.log")
        if os.path.exists(path) and os.path.getsize(path) > MAX_ERRLOG:
            os.replace(path, path + ".1")
        with open(path, "a", encoding="utf-8") as f:
            f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} {tag + ' ' if tag else ''}{name} {kw}\n"
                    f"{traceback.format_exc()}\n")
    except Exception:
        pass


def tool(fn):
    """Registrace nástroje + zápis chyb do state/server-errors.log (pro dohledání problémů hlídače)."""
    import functools
    import traceback

    @functools.wraps(fn)
    def wrapper(*a, **kw):
        try:
            try:
                return fn(*a, **kw)
            except pythoncom.com_error as e:
                if "comment card" in str(e):
                    raise RuntimeError(BUSY_COMMENT) from e
                raise
        except ToolError:
            raise
        except Exception as e:
            _log_error("", fn.__name__, kw, e)
            # mcp 2.x pošle klientovi text chyby jen u ToolError; jinou výjimku nahradí obecným „Error executing
            # tool …“ – agent by se nedozvěděl, že Word neběží nebo že se odstavec mezitím změnil (D. Rot, 1.7.0)
            raise ToolError(str(e)) from e
    return mcp.tool()(wrapper)


# ---------------------------------------------------------------- COM helpers

RETRY_HRESULTS = (-2147418111, -2147417846)  # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER


def _retry(fn, *a, **kw):
    for i in range(20):
        try:
            return fn(*a, **kw)
        except pythoncom.com_error as e:
            if e.hresult in RETRY_HRESULTS and i < 19:
                time.sleep(0.5)
                continue
            raise


_EARLY = {"ok": None}


_HEALED = {"done": False}


def _gen_cache_heal(gencache=None) -> None:
    """Mezipaměť gen_py leží v %TEMP% – úklid Windows (Storage Sense, čištění disku) z ní umí smazat jen část
    souborů, typicky __init__.py. Složka pak vypadá jako modul bez obsahu a každé volání Wordu končí chybou
    „module 'win32com.gen_py.…' has no attribute 'CLSIDToClassMap'“. Neúplné složky proto smazat – EnsureDispatch
    je hned vytvoří znovu (jednou, pár sekund)."""
    import shutil
    if _HEALED["done"]:
        return
    _HEALED["done"] = True
    try:
        if gencache is None:
            from win32com.client import gencache
        gp = gencache.GetGeneratePath()
        broken = [d for d in os.listdir(gp) if os.path.isdir(os.path.join(gp, d))
                  and not os.path.exists(os.path.join(gp, d, "__init__.py"))]
        for d in broken:
            shutil.rmtree(os.path.join(gp, d), ignore_errors=True)
            for m in [m for m in sys.modules if m.startswith("win32com.gen_py." + d)]:
                del sys.modules[m]
        if broken:
            gencache.Rebuild(verbose=0)   # dicts.dat bez odkazů na smazané složky
    except Exception:
        pass


def _bind(obj):
    """Předkompilovaná vazba (early binding, win32com gencache): práce s objekty Wordu je 3–4× rychlejší
    než dynamická. Při jakékoli potíži (poškozená mezipaměť gen_py apod.) zůstane dynamická vazba."""
    if _EARLY["ok"] is False or _config().get("early_binding") is False:
        return obj
    try:
        from win32com.client import gencache
        b = gencache.EnsureDispatch(obj)
        _EARLY["ok"] = True
        return b
    except Exception:
        _EARLY["ok"] = False
        return obj


def _office_sessions(exe: str) -> tuple:
    """(relace Windows, v nichž běží proces exe; relace tohoto serveru) – pro srozumitelnou chybu."""
    import csv
    import ctypes
    from ctypes import wintypes
    mine = wintypes.DWORD(0)
    try:
        ctypes.windll.kernel32.ProcessIdToSessionId(os.getpid(), ctypes.byref(mine))
    except Exception:
        pass
    found = set()
    try:
        out = subprocess.run(["tasklist", "/FO", "CSV", "/NH", "/FI", f"IMAGENAME eq {exe}"], capture_output=True,
                             text=True, timeout=5, creationflags=0x08000000).stdout
        for row in csv.reader(out.splitlines()):
            if len(row) >= 4 and row[0].lower() == exe.lower():
                found.add(row[3].strip())
    except Exception:
        pass
    return found, str(mine.value)


def _not_running(exe: str, app: str, what: str, where: str) -> str:
    """Hláška, když GetActiveObject aplikaci nenajde: neběží / jen úvodní obrazovka / jiná relace (SSH)."""
    found, mine = _office_sessions(exe)
    if not found:
        return f"{app} neběží. Otevři {what} v {where} a zkus to znovu."
    if mine in found:
        return (f"{app} běží, ale nemá otevřený žádný {what} (úvodní obrazovka). "
                f"Otevři nebo vytvoř {what} a zkus to znovu.")
    return (f"{app} běží v jiné relaci Windows než tento server (spuštěný např. přímo přes SSH) – COM vidí jen "
            f"aplikace ve stejné relaci. Pro přístup ze serveru použij most Office-Live "
            f"(install.ps1 -ServerKey …, viz návod).")


def _app():
    pythoncom.CoInitialize()
    _gen_cache_heal()   # už GetActiveObject sahá do gen_py – opravit dřív, než se poprvé použije
    try:
        app = _bind(_retry(win32com.client.GetActiveObject, "Word.Application"))
    except pythoncom.com_error:
        raise RuntimeError(_not_running("WINWORD.EXE", "Word", "dokument", "Wordu"))
    _lease_expire(app)
    return app


def _docs(app):
    return [app.Documents(i) for i in range(1, app.Documents.Count + 1)]


def _activity(doc: str = ""):
    """Zapíše, že server právě pracuje (čte ikona Office-Live)."""
    try:
        tool = sys._getframe(2).f_code.co_name
        with open(_state_path(f"activity-{os.getpid()}.json"), "w", encoding="utf-8") as f:
            json.dump({"pid": os.getpid(), "t": time.time(), "tool": tool, "doc": doc or "",
                       "mode": os.environ.get("WORD_LIVE_ROLE") or "interactive"},  # tray / agent / interactive
                      f, ensure_ascii=False)
    except Exception:
        pass


def _check_paused():
    if os.path.exists(PAUSE_FLAG):
        raise RuntimeError("Office-Live je pozastavený uživatelem (ikona Office-Live) – úpravy dokumentů jsou "
                           "zablokované, čtení funguje. Pokračovat lze po obnovení v ikoně.")


def _agent_window(app, d):
    """Okno, ve kterém agent ukazuje kurzor: vždy první okno dokumentu. Druhé okno si uživatel
    otevře sám (Zobrazení → Nové okno), když chce souběžně psát a nechce, aby mu agent posouval kurzor."""
    if _config().get("cursor") is False:
        return None
    return d.Windows(1)


BUSY_COMMENT = ("WORD_BUSY: kurzor ve Wordu je v rozepsaném komentáři – Word teď nedovolí dokument upravovat. "
                "Dopište / odešlete komentář nebo klikněte do textu dokumentu (Esc); zkusím to znovu.")


def _leave_comment_card(app, d):
    """Když má uživatel kurzor v kartě komentáře, Word blokuje úpravy dokumentu („comment card is selected
    in pane“). U už odeslaného komentáře vrátí kurzor do textu dokumentu k místu komentáře (jako Esc);
    u rozepsaného komentáře (není v d.Comments) nic nemění a ohlásí WORD_BUSY – uživatel ještě píše."""
    try:
        sel = d.Windows(1).Selection
        if sel.StoryType != 4:  # wdCommentsStory
            return
        s = sel.Start
    except Exception:
        return
    target = None
    for k in range(1, d.Comments.Count + 1):
        c = d.Comments(k)
        r = c.Range
        if r.Start <= s <= r.End:
            target = c.Scope.End
            break
    if target is None:
        raise RuntimeError(BUSY_COMMENT)
    try:
        d.Range(target, target).Select()
    except Exception:
        pass
    try:
        if d.Windows(1).Selection.StoryType == 4:
            raise RuntimeError(BUSY_COMMENT)
    except pythoncom.com_error:
        pass


def _cursor(app, d, start: int, end: int | None = None):
    """Přesune kurzor agenta na místo, kde právě pracuje."""
    try:
        _leave_comment_card(app, d)
    except RuntimeError:
        pass  # řeší _edit
    try:
        w = _agent_window(app, d)
        if w is None:
            return
        w.Selection.SetRange(start, start if end is None else end)
        try:
            w.ScrollIntoView(d.Range(start, start), True)
        except Exception:
            pass
    except Exception:
        pass


@atexit.register
def _cleanup():
    try:
        os.remove(os.path.join(STATE, f"activity-{os.getpid()}.json"))
    except Exception:
        pass


def _norm_text(t: str) -> str:
    # řídicí znaky (např. \x05 – značka odkazu, kterou Word dočasně vloží do rozepsaného komentáře) neporovnávat
    return re.sub(r"\s+", " ", re.sub(r"[\x00-\x08\x0e-\x1f]", "", _clean(t))).strip()


def _check_expect(actual: str, expect: str, where: str, rng=None):
    """Optimistická kontrola: text se od načtení nezměnil (nikdo jiný v něm mezitím nepsal).
    Toleruje rozdíly jen ve velikosti písmen (formát Kapitálky) a ve smazaných sledovaných změnách
    (podle zobrazení revizí je Word do textu někdy počítá, word_read je vynechává)."""
    if not expect:
        return
    a, e = _norm_text(actual), _norm_text(expect)
    if a == e or a.casefold() == e.casefold() or (len(e) >= MAX_TEXT - 100 and a.startswith(e[:MAX_TEXT - 200])):
        return
    if rng is not None:
        try:
            t = actual
            for k in range(1, rng.Revisions.Count + 1):
                rv = rng.Revisions(k)
                if rv.Type == 2:  # wdRevisionDelete
                    t = t.replace(rv.Range.Text, "", 1)
            if _norm_text(t).casefold() == e.casefold():
                return
        except Exception:
            pass
    raise RuntimeError(f"{where} se od načtení změnil (někdo v něm mezitím psal) – nic jsem nepřepsal. "
                       f"Načti ho znovu a úpravu zopakuj. Aktuální text: {_clean(actual)[:1500]}")


_DOC_CACHE: dict = {}


def _doc(doc: str | None = None):
    app = _app()
    _activity(doc or "")
    if not app.Documents.Count:
        raise RuntimeError("Ve Wordu není otevřený žádný dokument.")
    if not doc:
        return app, app.ActiveDocument
    hit = _DOC_CACHE.get(doc)  # rychlá cesta: stejný dokument jako minule (nejčastější případ)
    if hit is not None:
        try:
            if hit.FullName:
                return app, hit
        except Exception:
            _DOC_CACHE.pop(doc, None)
    if not doc.isdigit():
        try:  # Documents(<název>) je mnohem rychlejší než procházet všechny dokumenty
            d = app.Documents(os.path.basename(doc))
            if doc.lower() in (d.Name.lower(), d.FullName.lower()):
                _DOC_CACHE[doc] = d
                return app, d
        except Exception:
            pass
    docs = _docs(app)
    if doc.isdigit() and 1 <= int(doc) <= len(docs):
        return app, docs[int(doc) - 1]
    needle = doc.lower()
    hits = [d for d in docs if needle in d.FullName.lower() or needle == d.Name.lower()]
    if len(hits) == 1:
        _DOC_CACHE[doc] = hits[0]
        return app, hits[0]
    if not hits:
        raise RuntimeError(f"Dokument „{doc}“ není otevřený. Otevřené: " + "; ".join(d.Name for d in docs))
    raise RuntimeError(f"„{doc}“ odpovídá více dokumentům: " + "; ".join(d.Name for d in hits))


@contextmanager
def _edit(app, d, label: str, track: bool, comment: bool = False):
    """Sledované změny + autor Claude<iniciály> + jeden krok Zpět; vše vrátí do původního stavu.
    Kvůli rychlosti a blikání: nastavení Wordu mění jen když je to nutné (sledování změn jen při jiné
    hodnotě, iniciály jen u komentářů, UseLocalUserInfo přes zápůjčku) a během úpravy nepřekresluje okno."""
    _check_paused()
    _leave_comment_card(app, d)
    human = _human_identity(app)  # skutečné jméno člověka (i když právě upravuje jiný proces)
    old_user, old_init = human["user"], human["init"]
    agent = _agent(app, d)
    pre = next((p for p in AGENT_PREFIXES if agent.startswith(p)), "")
    agent_init = (pre[:1] + agent[len(pre):]) if pre else agent[:4]
    old_track = bool(d.TrackRevisions)
    change_track = old_track != bool(track)
    undo = None
    try:
        undo = app.UndoRecord
        undo.StartCustomRecord(f"{agent}: {label}"[:60])
    except Exception:
        undo = None
    screen_off = False
    try:
        _lease_begin(app, human["local"])
        app.UserName = agent
        if comment:
            app.UserInitials = agent_init
        if change_track:
            d.TrackRevisions = bool(track)
        # Vypnutí překreslování se nevyplácí: jeho zapnutí (ScreenUpdating=True) vynutí překreslení celého
        # dokumentu (~1 s). Bez něj Word překreslí jen změněné místo. Lze zapnout v config.json.
        if _config().get("screen_freeze", False):
            try:
                app.ScreenUpdating = False
                screen_off = True
            except Exception:
                pass
        yield
    finally:
        try:
            _MODEL_CACHE.pop(d.FullName, None)
        except Exception:
            pass
        try:
            if change_track:
                d.TrackRevisions = old_track
        finally:
            app.UserName = old_user
            if comment:
                app.UserInitials = old_init
            if screen_off:
                try:
                    app.ScreenUpdating = True
                except Exception:
                    pass
            if undo is not None:
                try:
                    undo.EndCustomRecord()
                except Exception:
                    pass


def _clean(t: str) -> str:
    t = (t or "")
    while t.endswith("\r\x07"):
        t = t[:-2]
    return t.replace("\r\x07", " | ").replace("\x07", "").replace("\r", "").replace("\x0b", "\n").strip()


def _para(d, i: int):
    n = d.Paragraphs.Count
    if not 1 <= i <= n:
        raise RuntimeError(f"Odstavec {i} neexistuje (dokument má {n} odstavců).")
    return d.Paragraphs(i)


def _para_index(d, rng) -> int:
    end = min(rng.Start + 1, d.Content.End)
    return d.Range(0, end).Paragraphs.Count


def _body_range(p):
    """Rozsah odstavce bez znaku konce odstavce / buňky."""
    r = p.Range
    end = r.End - 1 if r.End > r.Start else r.End
    return p.Range.Document.Range(r.Start, end)


BOLD = re.compile(r"\*\*(.+?)\*\*", re.S)


def _write(rng, text: str):
    """Zapíše text do rozsahu; **tučně** převede na tučné písmo."""
    plain, spans, pos = [], [], 0
    for m in BOLD.finditer(text):
        plain.append(text[pos:m.start()])
        start = sum(len(x) for x in plain)
        plain.append(m.group(1))
        spans.append((start, start + len(m.group(1))))
        pos = m.end()
    plain.append(text[pos:])
    s = "".join(plain).replace("\n", "\x0b")
    rng.Text = s  # Word posune rozsah na nově vložený text (i při sledovaných změnách)
    d = rng.Document
    new = d.Range(rng.End - len(s), rng.End)
    if spans:
        start = new.Start
        new.Font.Bold = False
        for a, b in spans:
            d.Range(start + a, start + b).Font.Bold = True
    return new


def _style_name(p) -> str:
    try:
        return p.Style.NameLocal
    except Exception:
        return ""


def _info(p, i: int, d) -> dict:
    r = p.Range
    item = {"i": i, "style": _style_name(p), "text": _clean(r.Text)[:MAX_TEXT]}
    lvl = p.OutlineLevel
    if lvl and lvl < 10:
        item["level"] = lvl
    ls = r.ListFormat.ListString
    if ls:
        item["list"] = ls
    if r.Tables.Count:
        try:
            c = r.Cells(1)
            t = r.Tables(1)
            item["table"] = [_table_index(d, t), c.RowIndex, c.ColumnIndex]
        except Exception:
            item["table"] = True
    return item


def _table_index(d, t) -> int:
    start = t.Range.Start
    for k in range(1, d.Tables.Count + 1):
        if d.Tables(k).Range.Start == start:
            return k
    return 0


# ---------------------------------------------------------------- rychlé čtení struktury (WordOpenXML)
# Čtení odstavců po jednom přes COM je u velkých dokumentů velmi pomalé (PMDP, 498 odstavců: osnova 33 s,
# 150 odstavců 28 s) – každý odstavec / rozsah je nový COM objekt a Word ho pokaždé dopočítává. Celý dokument
# jako XML jedním voláním trvá ~0,6 s a rozbor v Pythonu ~0,02 s. Pořadí odstavců odpovídá Word.Paragraphs
# (včetně značek konce řádku tabulky); když se počet neshoduje, použije se pomalá cesta přes COM.
import xml.etree.ElementTree as ET

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_PKG = "{http://schemas.microsoft.com/office/2006/xmlPackage}"
_MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
_WRAP = {_W + "sdt", _W + "sdtContent", _W + "customXml", _W + "smartTag", _W + "ins", _W + "moveTo"}
_TEXT_SKIP = {_W + "txbxContent", _W + "drawing", _W + "pict", _W + "object", _MC + "AlternateContent",
              _W + "del", _W + "moveFrom", _W + "delText", _W + "instrText", _W + "delInstrText", _W + "pPr",
              _W + "rPr", _W + "footnoteReference", _W + "endnoteReference", _W + "commentReference"}
_HEADING_NAME = re.compile(r"^heading ([1-9])$", re.I)
_MODEL_CACHE: dict = {}
MODEL_CACHE_SEC = 15


def _xml_styles(root) -> dict:
    out = {}
    for part in root.iter(_PKG + "part"):
        if part.get(_PKG + "name", "") != "/word/styles.xml":
            continue
        for st in part.iter(_W + "style"):
            if st.get(_W + "type") != "paragraph":
                continue
            name = st.find(_W + "name")
            based = st.find(_W + "basedOn")
            lvl = st.find(f"{_W}pPr/{_W}outlineLvl")
            out[st.get(_W + "styleId")] = {
                "name": name.get(_W + "val") if name is not None else st.get(_W + "styleId"),
                "based": based.get(_W + "val") if based is not None else None,
                "lvl": int(lvl.get(_W + "val")) if lvl is not None else None,
                "num": st.find(f"{_W}pPr/{_W}numPr") is not None,
                "default": st.get(_W + "default") == "1"}
    return out


def _style_level(styles, sid):
    for _ in range(20):
        s = styles.get(sid)
        if not s:
            return None
        if s["lvl"] is not None:
            return s["lvl"]
        m = _HEADING_NAME.match(s["name"] or "")
        if m:
            return int(m.group(1)) - 1
        sid = s["based"]
    return None


def _style_num(styles, sid) -> bool:
    for _ in range(20):
        s = styles.get(sid)
        if not s:
            return False
        if s["num"]:
            return True
        sid = s["based"]
    return False


def _xml_text(el, out: list):
    for ch in el:
        tag = ch.tag
        if tag in _TEXT_SKIP:
            continue
        if tag == _W + "t":
            out.append(ch.text or "")
        elif tag == _W + "tab":
            out.append("\t")
        elif tag in (_W + "br", _W + "cr"):
            out.append("\n")
        elif tag == _W + "noBreakHyphen":
            out.append("‑")
        elif tag == _W + "softHyphen":
            out.append("­")
        else:
            _xml_text(ch, out)


def _xml_model(xml: str):
    """Seznam odstavců v pořadí Word.Paragraphs: {text, style, level, numbered, table, row_end}."""
    root = ET.fromstring(xml)
    styles = _xml_styles(root)
    default = next((k for k, v in styles.items() if v["default"]), None)
    body = None
    for part in root.iter(_PKG + "part"):
        if part.get(_PKG + "name", "") == "/word/document.xml":
            body = part.find(f".//{_W}body")
    if body is None:
        return None
    paras, ntab = [], [0]

    def kids(el, tag):
        for ch in el:
            if ch.tag == tag:
                yield ch
            elif ch.tag in _WRAP:
                yield from kids(ch, tag)

    def walk(el, cell):
        for ch in el:
            if ch.tag == _W + "p":
                add_p(ch, cell)
            elif ch.tag == _W + "tbl":
                if cell is None:
                    ntab[0] += 1
                    walk_tbl(ch, ntab[0], None)
                else:
                    walk_tbl(ch, cell[0], cell)  # vnořená tabulka – souřadnice vnější buňky
            elif ch.tag in _WRAP:
                walk(ch, cell)

    def walk_tbl(tbl, tidx, outer):
        for r, tr in enumerate(kids(tbl, _W + "tr"), 1):
            for c, tc in enumerate(kids(tr, _W + "tc"), 1):
                walk(tc, outer or (tidx, r, c))
            paras.append({"text": "", "style": "", "level": None, "numbered": False,
                          "table": list(outer or (tidx, r, None)), "row_end": True})

    def add_p(p, cell):
        ppr = p.find(_W + "pPr")
        sid, lvl, num = None, None, False
        if ppr is not None:
            ps = ppr.find(_W + "pStyle")
            sid = ps.get(_W + "val") if ps is not None else None
            ol = ppr.find(_W + "outlineLvl")
            lvl = int(ol.get(_W + "val")) if ol is not None else None
            num = ppr.find(_W + "numPr") is not None
        sid = sid or default
        if lvl is None:
            lvl = _style_level(styles, sid)
        txt = []
        _xml_text(p, txt)
        name = styles.get(sid, {}).get("name", sid or "")
        if name and name[0].islower():
            name = name[0].upper() + name[1:]  # „heading 1“ → „Heading 1“ (vestavěný styl, Word přijme)
        paras.append({"text": "".join(txt), "style": name,
                      "level": lvl + 1 if lvl is not None and lvl < 9 else None,
                      "numbered": num or _style_num(styles, sid),
                      "builtin_heading": bool(_HEADING_NAME.match(styles.get(sid, {}).get("name") or "")),
                      "table": list(cell) if cell else None})

    walk(body, None)
    return paras


def _model(d):
    """Model odstavců dokumentu (s mezipamětí); None = nelze použít (pomalá cesta přes COM)."""
    try:
        sig = (d.Content.StoryLength, d.Paragraphs.Count)
    except Exception:
        return None
    key = d.FullName
    hit = _MODEL_CACHE.get(key)
    if hit and hit[0] == sig and time.time() - hit[1] < MODEL_CACHE_SEC:
        return hit[2]
    try:
        m = _xml_model(d.Content.WordOpenXML)
    except Exception:
        m = None
    if not m or len(m) != sig[1]:
        return None
    # skutečná čísla nadpisů od Wordu (1, 2.1 …) – jedním voláním pro všechny vestavěné nadpisy
    try:
        items = list(d.GetCrossReferenceItems(1))  # wdRefTypeHeading
        heads = [p for p in m if p.get("builtin_heading")]
        if len(items) == len(heads):
            for p, it in zip(heads, items):
                it, txt = str(it).strip(), p["text"].strip()
                if txt and it.endswith(txt) and len(it) > len(txt):
                    p["number"] = it[:-len(txt)].strip()
    except Exception:
        pass
    _MODEL_CACHE[key] = (sig, time.time(), m)
    return m


def _model_item(m, i: int) -> dict:
    p = m[i - 1]
    item = {"i": i, "style": p["style"], "text": _clean(p["text"])[:MAX_TEXT]}
    if p["level"]:
        item["level"] = p["level"]
    if p.get("number"):
        item["list"] = p["number"]
    elif p["numbered"]:
        item["list"] = "•"
    if p["table"]:
        item["table"] = p["table"]
    if p.get("row_end"):
        item["row_end"] = True
    return item


# ---------------------------------------------------------------- tools: čtení

@tool
def word_list_documents() -> list[dict]:
    """Seznam dokumentů otevřených ve Wordu (pořadí, název, cesta, uloženo, sledování změn, aktivní)
    a `agent` = jméno, pod kterým v dokumentu vystupuješ (Claude<iniciály>[číslo]); `agents` = jména
    agentů už přidělená v dokumentu a jejich lidé."""
    app = _app()
    _activity()
    try:
        active = app.ActiveDocument.FullName if app.Documents.Count else None
    except Exception:  # např. fokus v podokně komentářů nebo v dialogu
        active = None
    out = []
    for k, d in enumerate(_docs(app), 1):
        try:
            track = bool(d.TrackRevisions)
        except Exception:  # kurzor v kartě komentáře – Word vlastnost dočasně nevydá
            track = None
        out.append({
            "doc": k, "name": d.Name, "path": d.FullName, "saved": bool(d.Saved),
            "track_changes": track, "paragraphs": d.Paragraphs.Count,
            "comments": d.Comments.Count, "revisions": d.Revisions.Count,
            "active": d.FullName == active,
            "agent": _agent(app, d, register=False, scan=False), "agents": _registry(d),
        })
    return out


@tool
def word_outline(doc: str = "") -> list[dict]:
    """Osnova dokumentu: nadpisy s indexem odstavce. `doc` = pořadí, název nebo část cesty (prázdné = aktivní)."""
    _, d = _doc(doc)
    m = _model(d)
    if m is not None:
        return [{"i": i, "level": p["level"], "list": p.get("number", ""), "text": _clean(p["text"])[:200]}
                for i, p in enumerate(m, 1) if p["level"]]
    out = []
    for i, p in enumerate(d.Paragraphs, 1):  # pomalá cesta (enumerace, ne indexování – to je O(n²))
        lvl = p.OutlineLevel
        if lvl and lvl < 10:
            out.append({"i": i, "level": lvl, "list": p.Range.ListFormat.ListString,
                        "text": _clean(p.Range.Text)[:200]})
    return out


@tool
def word_read(doc: str = "", start: int = 1, count: int = 150) -> dict:
    """Načte odstavce `start`..`start+count-1` (index, styl, úroveň, číslování, tabulka [č., řádek, sloupec], text)."""
    _, d = _doc(doc)
    start = max(1, start)
    m = _model(d)
    if m is not None:
        n = len(m)
        end = min(n, start + count - 1)
        paras = [_model_item(m, i) for i in range(start, end + 1)]
    else:
        n = d.Paragraphs.Count
        end = min(n, start + count - 1)
        paras, p = [], (d.Paragraphs(start) if start <= n else None)
        for i in range(start, end + 1):  # pomalá cesta: Next() místo indexování (to je O(n²))
            paras.append(_info(p, i, d))
            p = p.Next()
    return {"doc": d.Name, "total_paragraphs": n, "from": start, "to": end, "paragraphs": paras}


@tool
def word_find(text: str, doc: str = "", match_case: bool = False, max_hits: int = 20) -> list[dict]:
    """Najde výskyty textu a vrátí indexy odstavců s kontextem."""
    _, d = _doc(doc)
    rng = d.Content
    f = rng.Find
    f.ClearFormatting()
    f.Text, f.MatchCase, f.Forward, f.Wrap = text, match_case, True, 0
    hits = []
    while f.Execute() and len(hits) < max_hits:
        i = _para_index(d, rng)
        hits.append({"i": i, "paragraph": _clean(d.Paragraphs(i).Range.Text)[:300]})
        rng.Collapse(0)
    return hits


@tool
def word_get_selection(doc: str = "") -> dict:
    """Co má uživatel ve Wordu právě označené (text a rozsah odstavců)."""
    app, d = _doc(doc)
    try:
        sel = d.ActiveWindow.Selection
    except Exception:
        sel = app.Selection
    r = sel.Range
    a = _para_index(d, r)
    b = _para_index(d, d.Range(r.End, r.End)) if r.End > r.Start else a
    return {"doc": d.Name, "text": _clean(r.Text)[:MAX_TEXT], "from_paragraph": a, "to_paragraph": b,
            "collapsed": r.Start == r.End}


@tool
def word_read_table(table: int, doc: str = "") -> dict:
    """Načte tabulku (číslováno od 1 v pořadí dokumentu) jako matici textů."""
    _, d = _doc(doc)
    if not 1 <= table <= d.Tables.Count:
        raise RuntimeError(f"Tabulka {table} neexistuje (dokument má {d.Tables.Count} tabulek).")
    t = d.Tables(table)
    rows = {}
    for c in t.Range.Cells:
        rows.setdefault(c.RowIndex, {})[c.ColumnIndex] = _clean(c.Range.Text)
    matrix = [[rows[r].get(k, "") for k in sorted(rows[r])] for r in sorted(rows)]
    first = _para_index(d, t.Range)
    return {"table": table, "first_paragraph": first, "rows": matrix}


@tool
def word_list_comments(doc: str = "", include_resolved: bool = False) -> list[dict]:
    """Komentáře v dokumentu: číslo, autor, text, komentovaný text, odstavec, vyřešeno, odpovědi."""
    _, d = _doc(doc)
    out = []
    for k in range(1, d.Comments.Count + 1):
        c = d.Comments(k)
        try:
            if c.Ancestor is not None:
                continue  # odpovědi vypíšeme u rodiče
        except Exception:
            pass
        done = bool(getattr(c, "Done", False))
        if done and not include_resolved:
            continue
        replies = []
        try:
            for j in range(1, c.Replies.Count + 1):
                rp = c.Replies(j)
                replies.append({"author": rp.Author, "text": _clean(rp.Range.Text)})
        except Exception:
            pass
        out.append({"comment": k, "author": c.Author, "text": _clean(c.Range.Text),
                    "scope": _clean(c.Scope.Text)[:500], "paragraph": _para_index(d, c.Scope),
                    "resolved": done, "replies": replies})
    return out


# ---------------------------------------------------------------- tools: úpravy

@tool
def word_replace_paragraph(paragraph: int, text: str, doc: str = "", track_changes: bool = True,
                           expect: str = "") -> dict:
    """Nahradí text odstavce (formát odstavce zůstane). `**text**` = tučně, `\\n` = zalomení řádku.
    `expect` = text odstavce z word_read – když se mezitím změnil (píše v něm někdo jiný), úprava se odmítne."""
    app, d = _doc(doc)
    p = _para(d, paragraph)
    _check_expect(p.Range.Text, expect, f"Odstavec {paragraph}", p.Range)
    body = _body_range(p)
    with _edit(app, d, f"odstavec {paragraph}", track_changes):
        new = _write(body, text)
    _cursor(app, d, new.End)
    return _info(d.Paragraphs(paragraph), paragraph, d)


@tool
def word_replace_text(find: str, replace: str, doc: str = "", paragraph: int = 0, all_occurrences: bool = False,
                      match_case: bool = True, track_changes: bool = True) -> dict:
    """Najde a nahradí text (volitelně jen v odstavci `paragraph`). Vrací počet náhrad."""
    app, d = _doc(doc)
    scope = _para(d, paragraph).Range if paragraph else d.Content  # Range se sám posouvá s úpravami
    cursor = scope.Start
    n = 0
    with _edit(app, d, f"nahradit „{find[:20]}“", track_changes):
        while cursor < scope.End:
            rng = d.Range(cursor, scope.End)
            f = rng.Find
            f.ClearFormatting()
            f.Text, f.MatchCase, f.Forward, f.Wrap = find, match_case, True, 0
            if not f.Execute():
                break
            if track_changes and rng.Revisions.Count and any(
                    rng.Revisions(k).Type == 2 for k in range(1, rng.Revisions.Count + 1)):
                cursor = rng.End  # nález uvnitř již smazaného (sledovaného) textu – přeskočit
                continue
            new = _write(rng, replace)
            n += 1
            cursor = new.End
            if not all_occurrences:
                break
    if n:
        _cursor(app, d, cursor)
    return {"replaced": n}


@tool
def word_insert_paragraphs(after: int, paragraphs: list[str], doc: str = "", style: str = "",
                           track_changes: bool = True) -> dict:
    """Vloží odstavce za odstavec `after` (0 = na začátek). Styl převezme z odstavce `after`,
    nebo použije `style` (název stylu, např. 'Heading 2' / 'Nadpis 2' / 'List Paragraph')."""
    app, d = _doc(doc)
    with _edit(app, d, f"vložit {len(paragraphs)} odst.", track_changes):
        if after == 0:
            first = d.Paragraphs(1).Range
            first.InsertParagraphBefore()
            anchor_idx = 1
            targets = [1]
            _write(_body_range(d.Paragraphs(1)), paragraphs[0])
            rest = paragraphs[1:]
            cur = 1
        else:
            _para(d, after)
            rest, cur = paragraphs, after
            targets = []
        for txt in rest:
            p = d.Paragraphs(cur)
            p.Range.InsertParagraphAfter()
            cur += 1
            _write(_body_range(d.Paragraphs(cur)), txt)
            targets.append(cur)
        if style:
            for i in targets:
                d.Paragraphs(i).Style = style
    if targets:
        _cursor(app, d, _body_range(d.Paragraphs(targets[-1])).End)
    return {"inserted_paragraphs": targets}


@tool
def word_delete_paragraphs(first: int, last: int = 0, doc: str = "", track_changes: bool = True,
                           expect: str = "") -> dict:
    """Smaže odstavce `first`..`last` (last=0 → jen jeden). `expect` = text prvního mazaného odstavce
    z word_read (kontrola, že se mezitím nezměnil a indexy sedí)."""
    app, d = _doc(doc)
    last = last or first
    a, b = _para(d, first), _para(d, last)
    _check_expect(a.Range.Text, expect, f"Odstavec {first}", a.Range)
    start = a.Range.Start
    with _edit(app, d, f"smazat odst. {first}-{last}", track_changes):
        d.Range(start, b.Range.End).Delete()
    _cursor(app, d, start)
    return {"deleted": [first, last]}


@tool
def word_set_style(first: int, style: str, last: int = 0, doc: str = "") -> dict:
    """Nastaví styl odstavců `first`..`last` (formátování se do revizí nepromítá jako text)."""
    app, d = _doc(doc)
    last = last or first
    with _edit(app, d, f"styl {style}", True):
        for i in range(first, last + 1):
            _para(d, i).Style = style
    return {"styled": [first, last], "style": style}


@tool
def word_set_table_cell(table: int, row: int, column: int, text: str, doc: str = "",
                        track_changes: bool = True, expect: str = "") -> dict:
    """Přepíše text buňky tabulky (`**tučně**` podporováno). `expect` = původní text buňky z word_read_table."""
    app, d = _doc(doc)
    c = d.Tables(table).Cell(row, column)
    _check_expect(c.Range.Text, expect, f"Buňka [{row},{column}] tabulky {table}", c.Range)
    with _edit(app, d, f"tabulka {table} [{row},{column}]", track_changes):
        r = c.Range
        new = _write(d.Range(r.Start, r.End - 1), text)
    _cursor(app, d, new.End)
    return {"table": table, "row": row, "column": column, "text": _clean(c.Range.Text)}


@tool
def word_add_table_row(table: int, cells: list[str], after_row: int = 0, doc: str = "",
                       track_changes: bool = True) -> dict:
    """Přidá řádek do tabulky za `after_row` (0 = na konec) a vyplní buňky."""
    app, d = _doc(doc)
    t = d.Tables(table)
    with _edit(app, d, f"řádek tabulky {table}", track_changes):
        if after_row and after_row < t.Rows.Count:
            row = t.Rows.Add(t.Rows(after_row + 1))
        else:
            row = t.Rows.Add()
        new = None
        for k, txt in enumerate(cells, 1):
            if k > row.Cells.Count:
                break
            r = row.Cells(k).Range
            new = _write(d.Range(r.Start, r.End - 1), txt)
    if new is not None:
        _cursor(app, d, new.End)
    return {"table": table, "row": row.Index}


@tool
def word_add_comment(text: str, paragraph: int = 0, anchor_text: str = "", doc: str = "") -> dict:
    """Přidá komentář (autor Claude<iniciály>) k odstavci nebo k prvnímu výskytu `anchor_text` (v odstavci, je-li zadán)."""
    app, d = _doc(doc)
    scope = _para(d, paragraph).Range if paragraph else d.Content
    rng = _body_range(d.Paragraphs(paragraph)) if paragraph else None
    if anchor_text:
        rng = d.Range(scope.Start, scope.End)
        f = rng.Find
        f.Text, f.Forward, f.Wrap = anchor_text, True, 0
        if not f.Execute():
            raise RuntimeError(f"Text „{anchor_text}“ nenalezen.")
    if rng is None:
        raise RuntimeError("Zadej `paragraph` nebo `anchor_text`.")
    _cursor(app, d, rng.Start, rng.End)
    with _edit(app, d, "komentář", False, comment=True):
        c = d.Comments.Add(rng, text)
    return {"comment_added": True, "author": c.Author}


def _comment(d, comment: int, comment_text: str = ""):
    """Komentář podle čísla; s `comment_text` (začátek textu komentáře) ověří, že číslo pořád sedí
    (jiný autor mohl mezitím přidat komentář dřív v dokumentu), a jinak ho dohledá."""
    n = d.Comments.Count
    if not comment_text:
        if not 1 <= comment <= n:
            raise RuntimeError(f"Komentář {comment} neexistuje (dokument má {n} komentářů).")
        return comment, d.Comments(comment)
    key = _norm_text(comment_text)[:60]
    if 1 <= comment <= n and _norm_text(d.Comments(comment).Range.Text).startswith(key):
        return comment, d.Comments(comment)
    for k in range(1, n + 1):
        c = d.Comments(k)
        if _norm_text(c.Range.Text).startswith(key):
            return k, c
    raise RuntimeError(f"Komentář „{comment_text[:60]}“ už v dokumentu není.")


@tool
def word_reply_comment(comment: int, text: str, resolve: bool = False, doc: str = "",
                       comment_text: str = "") -> dict:
    """Odpoví na komentář číslo `comment` (z word_list_comments / word_list_tasks).
    Komentář NEUZAVÍRÁ – vyřešení nechává zadavateli (`resolve` se ignoruje, zůstal kvůli kompatibilitě).
    `comment_text` = začátek textu komentáře (pojistka, kdyby se číslování posunulo)."""
    resolve = False  # pravidlo: agent komentář nikdy sám neuzavírá
    app, d = _doc(doc)
    comment, c = _comment(d, comment, comment_text)
    try:
        if c.Ancestor is not None:
            c = c.Ancestor  # odpověď patří do vlákna k rodiči
    except Exception:
        pass
    _cursor(app, d, c.Scope.Start, c.Scope.End)
    note = ""
    with _edit(app, d, "odpověď na komentář", False, comment=True):
        c.Replies.Add(c.Scope, text)
        if resolve:
            try:
                c.Done = True
            except Exception:
                resolve = False
                note = "Komentář nelze označit jako vyřešený (dokument je v režimu kompatibility starší verze Wordu)."
    out = {"replied": comment, "resolved": resolve}
    if note:
        out["note"] = note
    return out


@tool
def word_resolve_comment(comment: int, doc: str = "", comment_text: str = "") -> dict:
    """Označí komentář jako vyřešený – JEN na výslovný pokyn uživatele v konverzaci („uzavři komentář …“).
    Agent komentáře sám nikdy neuzavírá, ani po splnění úkolu; uzavírá je zadavatel."""
    if os.environ.get("WORD_LIVE_ROLE") in ("agent", "tray"):
        raise RuntimeError("Komentáře uzavírá zadavatel – agent na pozadí je uzavírat nesmí.")
    _, d = _doc(doc)
    _check_paused()
    comment, c = _comment(d, comment, comment_text)
    try:
        c.Done = True
    except Exception:
        raise RuntimeError("Komentář nelze označit jako vyřešený (dokument je v režimu kompatibility "
                           "starší verze Wordu – Soubor → Informace → Převést).")
    return {"resolved": comment}


@tool
def word_list_tasks(doc: str = "", include_done: bool = False) -> list[dict]:
    """Úkoly pro tohoto agenta zadané v komentářích (zmínka @Claude<iniciály>, od vlastníka i obecné @Claude).
    Ve vlákně, kde už agent odpovídal, je úkolem i další zpráva vlastníka bez zmínky (pokračování konverzace);
    vlákno končí, až ho zadavatel uzavře (vyřeší).
    `doc` prázdné = všechny otevřené dokumenty. Stav: new (čeká na zpracování), needs_approval (zadal někdo
    jiný – nejdřív odpověz značkou ✋ a počkej na „@agent ok“ od vlastníka), waiting_approval, in_progress (⏳).
    Vrací i celé vlákno (`thread`) a komentovaný text (`scope`). `editing` = uživatel má kurzor v kartě
    tohoto vlákna (komentář možná ještě píše – zpracovat až po odeslání), `typing` = v kterémkoli komentáři."""
    app = _app()
    _activity(doc or "")
    docs = [_doc(doc)[1]] if doc else _docs(app)
    owner = _owner(app)
    out = []
    for d in docs:
        try:
            n = d.Comments.Count
        except Exception:
            continue
        if not n:
            continue
        # mezipaměť: dokument se znovu prochází jen když se změnily komentáře (počet / délka textu
        # komentářů) nebo po TASK_CACHE_SEC (kvůli vyřešení komentáře, které délku nemění)
        try:
            sig = (n, d.StoryRanges(4).StoryLength, owner)  # 4 = wdCommentsStory
        except Exception:
            sig = None
        ckey = (d.FullName, include_done)
        hit = _TASK_CACHE.get(ckey)
        if sig and hit and hit[0] == sig and time.time() - hit[1] < TASK_CACHE_SEC:
            out.extend(_typing_flags(d, hit[2], sig))
            continue
        first_out = len(out)
        agent = _agent(app, d, register=False, scan=True)  # stejné jméno, jaké pak použije úprava
        for k in range(1, n + 1):
            c = d.Comments(k)
            try:
                if c.Ancestor is not None:
                    continue
            except Exception:
                pass
            done = bool(getattr(c, "Done", False))
            if done and not include_done:
                continue
            msgs = [{"author": c.Author, "text": _clean(c.Range.Text)}]
            spans = []
            try:
                spans.append((c.Range.Start, c.Range.End))
            except Exception:
                pass
            try:
                for j in range(1, c.Replies.Count + 1):
                    rp = c.Replies(j)
                    msgs.append({"author": rp.Author, "text": _clean(rp.Range.Text)})
                    spans.append((rp.Range.Start, rp.Range.End))
            except Exception:
                pass
            state, i = _task_state(msgs, agent, owner)
            if state is None and not include_done:
                continue
            out.append({
                "doc": d.Name, "path": d.FullName, "agent": agent, "owner": owner,
                "comment": k, "comment_text": msgs[0]["text"][:120], "status": state or "done",
                "requested_by": msgs[i]["author"] if i is not None else "",
                "request": msgs[i]["text"] if i is not None else "",
                "message": i,  # pořadí zprávy s požadavkem ve vlákně (0 = komentář)
                "scope": _clean(c.Scope.Text)[:1500], "paragraph": _para_index(d, c.Scope),
                "thread": msgs, "resolved": done, "_spans": spans,
            })
        fresh = out[first_out:]
        if sig:
            _TASK_CACHE[ckey] = (sig, time.time(), fresh)
        out[first_out:] = _typing_flags(d, fresh, sig)
    return out


TASK_CACHE_SEC = 30
_TASK_CACHE: dict = {}


def _typing_flags(d, items: list[dict], sig) -> list[dict]:
    """Doplní k úkolům, zda má uživatel kurzor v kartě komentáře. Word přes COM nerozliší rozepsaný
    komentář od odeslaného (text konceptu je v dokumentu hned při psaní) – ikona proto s převzetím úkolu
    čeká, dokud uživatel kartu neopustí. `typing` = kurzor v kterémkoli komentáři dokumentu, `editing` =
    ve vlákně tohoto úkolu, `comments_len` = délka textu komentářů (ikona podle ní pozná, že se píše)."""
    pos = None
    try:
        for w in range(1, d.Windows.Count + 1):
            sel = d.Windows(w).Selection
            if sel.StoryType == 4:  # wdCommentsStory
                pos = sel.Start
                break
    except Exception:
        pass
    res = []
    for it in items:
        x = {k: v for k, v in it.items() if k != "_spans"}
        x["typing"] = pos is not None
        x["editing"] = pos is not None and any(a <= pos <= b for a, b in it.get("_spans") or [])
        if sig:
            x["comments_len"] = sig[1]
        res.append(x)
    return res


@tool
def word_list_revisions(doc: str = "", author: str = "") -> list[dict]:
    """Sledované změny v dokumentu (číslo, autor, typ, text, odstavec); volitelně jen od autora."""
    _, d = _doc(doc)
    types = {1: "vložení", 2: "odstranění", 3: "vlastnost", 4: "číslo odstavce", 7: "přesun z", 8: "přesun do"}
    out = []
    for k, r in enumerate(d.Revisions, 1):  # enumerace – indexování Revisions(k) je O(n²)
        if author and r.Author != author:
            continue
        out.append({"revision": k, "author": r.Author, "type": types.get(r.Type, r.Type),
                    "text": _clean(r.Range.Text)[:300], "paragraph": _para_index(d, r.Range)})
    return out


@tool
def word_save(doc: str = "") -> dict:
    """Uloží dokument (jen na výslovný pokyn uživatele)."""
    _, d = _doc(doc)
    _check_paused()
    d.Save()
    return {"saved": d.FullName}


def _run_http(port: int, server=None):
    """Režim pro vzdálený Claude Code (SSH tunel z ikony Office-Live): HTTP jen na 127.0.0.1, přístup jen
    s tokenem z proměnné WORD_LIVE_TOKEN (hlavička Authorization: Bearer …)."""
    import hmac
    import uvicorn
    token = os.environ.get("WORD_LIVE_TOKEN", "")
    if len(token) < 16:
        raise SystemExit("WORD_LIVE_TOKEN chybí nebo je příliš krátký")
    try:  # přes tunel přichází Host 127.0.0.1:<vzdálený port> – přístup chrání token, ne kontrola hostitele
        from mcp.server.transport_security import TransportSecuritySettings
        app = (server or mcp).streamable_http_app(
            host="127.0.0.1", transport_security=TransportSecuritySettings(enable_dns_rebinding_protection=False))
    except ImportError:
        app = (server or mcp).streamable_http_app(host="127.0.0.1")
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
