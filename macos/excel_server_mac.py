# -*- coding: utf-8 -*-
"""
excel-live (macOS) – MCP server pro Claude Code, který pracuje se sešity otevřenými v Microsoft Excelu pro Mac
přes AppleScript (osascript). Stejné názvy nástrojů a parametry jako verze pro Windows (excel_server.py), sdílí
jádro s word-live pro Mac (server_mac.py): jméno agenta Claude<iniciály>, pravidla úkolů, pozastavení z ikony.

Excel nemá sledované změny: každou úpravu agenta server zapíše do listu „ClaudeLog“ a excel_undo_last ji umí vrátit.

Rozdíly proti Windows (omezení AppleScriptu Excelu pro Mac):
- moderní komentáře (vlákna) AppleScript nezpřístupňuje – server pracuje s poznámkami (Excel comment); odpověď
  agenta se připíše do poznámky na nový řádek „↳ ✅ ClaudeXY: …“, úkoly se hledají v poznámkách,
- chybové hodnoty (#DIV/0!, #N/A …) se poznají, ale ne jejich druh – vrací se „#ERROR!“,
- sešity jen z jedné instance Excelu.
Pasti AppleScriptu (ověřeno na Excelu 16.115, macOS 27): proměnné s krátkými názvy kolidují se slovníkem
(proto všude předpona wl_), čísla se převádějí na text s desetinnou čárkou (převod v Pythonu), `find`
a `evaluate` s odkazy na buňky nefungují (hledání dělá Python), `activate object` na proměnnou „active sheet“
se vyhodnotí znovu (list se proto aktivuje jménem).
"""
import json
import os
import re
import subprocess
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import server_mac as W  # sdílené jádro word-live pro Mac: _config, _initials, _task_state, stav, pozastavení

try:  # mcp >= 2
    from mcp.server.mcpserver import MCPServer as FastMCP
    from mcp.server.mcpserver.exceptions import ToolError
except ImportError:  # mcp 1.x
    from mcp.server.fastmcp import FastMCP
    from mcp.server.fastmcp.exceptions import ToolError

__version__ = "2.3.1"
LOG_SHEET = "ClaudeLog"
LOG_HEAD = ["Čas", "Agent", "Akce", "List", "Oblast", "Popis", "Stav", "Data (pro vrácení)"]
MAX_JSON = 30000
ERR = "#ERROR!"
US, RS = "\x1f", "\x1e"



def _version_kw() -> dict:
    """Verze serveru do odpovědi na initialize – jen SDK, které to umí."""
    import inspect
    try:
        return {"version": __version__} if "version" in inspect.signature(FastMCP.__init__).parameters else {}
    except (TypeError, ValueError):
        return {}


mcp = FastMCP(
    "excel-live",
    **_version_kw(),
    instructions=(
        "Nástroje pro práci se sešity otevřenými v Microsoft Excelu pro Mac. Postup: excel_list_workbooks → "
        "excel_overview / excel_read → úprava (excel_write, excel_insert_rows, excel_delete_rows). "
        "Excel nemá sledované změny: každá úprava se zapíše do listu ClaudeLog a lze ji vrátit excel_undo_last. "
        "Před přepsáním buněk předej jejich dosavadní hodnoty v parametru `expect` – když je mezitím někdo změnil, "
        "server zápis odmítne (načti znovu). Vzorce zapisuj anglicky s čárkou jako oddělovačem argumentů "
        "(=SUM(A1:A3), =IF(A1>0,1,0)). Agent vystupuje jako Claude<iniciály uživatele> (pole agent ve "
        "excel_list_workbooks). Na Macu jsou komentáře poznámky (bez vláken): odpověď agenta se připíše do "
        "poznámky jako „↳ ✅ ClaudeXY: …“. Chybové hodnoty vzorců vrací server jako #ERROR! (druh chyby na Macu "
        "nelze zjistit). Komentáře adresované jinému agentovi nezpracovávej, komentáře sám nemaž. Sešit "
        "neukládej, pokud o to uživatel výslovně nepožádá."),
)


# ---------------------------------------------------------------- AppleScript

HEAD = r'''
on run argv
  set wlUS to character id 31
  set wlRS to character id 30
  if application "Microsoft Excel" is not running then error "XL_NOT_RUNNING"
  tell application "Microsoft Excel"
    if (count of workbooks) = 0 then error "XL_NO_WORKBOOKS"
    set wl_wbName to item 1 of argv
    if wl_wbName is "" then
      set wl_wb to active workbook
    else
      set wl_wb to workbook wl_wbName
    end if
    set wl_shName to item 2 of argv
    if wl_shName is "" then
      set wl_ws to active sheet of wl_wb
    else
      set wl_ws to worksheet wl_shName of wl_wb
    end if
'''
TAIL = r'''
  end tell
end run

on wlPad(wl_n, wl_w)
  set wl_t to wl_n as string
  repeat while (length of wl_t) < wl_w
    set wl_t to "0" & wl_t
  end repeat
  return wl_t
end wlPad

on wlCell(wl_v)
  if wl_v is missing value then return "e"
  set wl_c to class of wl_v
  if wl_c is real or wl_c is integer then return "n" & (wl_v as string)
  if wl_c is boolean then return "b" & (wl_v as string)
  if wl_c is date then
    set wl_iso to my wlPad(year of wl_v, 4) & "-" & my wlPad((month of wl_v) as integer, 2) & "-" & my wlPad(day of wl_v, 2)
    set wl_tm to time of wl_v
    if wl_tm > 0 then set wl_iso to wl_iso & "T" & my wlPad(wl_tm div 3600, 2) & ":" & my wlPad((wl_tm mod 3600) div 60, 2) & ":" & my wlPad(wl_tm mod 60, 2)
    return "d" & wl_iso
  end if
  return "s" & (wl_v as string)
end wlCell

-- hodnota oblasti (skalár u jedné buňky, jinak seznam řádků) → řádky oddělené RS, buňky US
on wlGrid(wl_v)
  set wlUS to character id 31
  set wlRS to character id 30
  if class of wl_v is not list then return my wlCell(wl_v)
  set wl_rows to {}
  repeat with wl_r in wl_v
    set wl_r to contents of wl_r
    if class of wl_r is list then
      set wl_cells to {}
      repeat with wl_x in wl_r
        set end of wl_cells to my wlCell(contents of wl_x)
      end repeat
    else
      set wl_cells to {my wlCell(wl_r)}
    end if
    set AppleScript's text item delimiters to wlUS
    set end of wl_rows to (wl_cells as string)
  end repeat
  set AppleScript's text item delimiters to wlRS
  return wl_rows as string
end wlGrid

on wlRepl(wl_s, wl_a, wl_b)
  set AppleScript's text item delimiters to wl_a
  set wl_parts to text items of wl_s
  set AppleScript's text item delimiters to wl_b
  return wl_parts as string
end wlRepl

-- text s RS/US → seznam řádků pro „set formula“
on wlSplit(wl_s)
  set wlUS to character id 31
  set wlRS to character id 30
  set AppleScript's text item delimiters to wlRS
  set wl_rows to text items of wl_s
  set wl_out to {}
  repeat with wl_r in wl_rows
    set AppleScript's text item delimiters to wlUS
    set end of wl_out to text items of (contents of wl_r)
  end repeat
  return wl_out
end wlSplit
'''


def _osa(body: str, *args, timeout: int = 120) -> str:
    script = HEAD + body + TAIL
    # bajty, ne text=True: univerzální konce řádků by z \r (oddělovač odstavců) udělaly \n
    p = subprocess.run(["osascript", "-", *[str(a) for a in args]], input=script.encode("utf-8"),
                       capture_output=True, timeout=timeout)
    stdout = p.stdout.decode("utf-8", "replace")
    if p.returncode != 0:
        err = p.stderr.decode("utf-8", "replace").strip()
        if "XL_NOT_RUNNING" in err:
            raise RuntimeError("Excel neběží. Otevři sešit v Excelu a zkus to znovu.")
        if "XL_NO_WORKBOOKS" in err:
            raise RuntimeError("Excel běží, ale nemá otevřený žádný sešit (úvodní obrazovka). "
                               "Otevři nebo vytvoř sešit a zkus to znovu.")
        if "-1743" in err or "Not authorized" in err:
            raise RuntimeError("macOS nepovolil ovládání Excelu. Povolte ho v Nastavení systému → Soukromí a "
                               "zabezpečení → Automatizace (aplikace Claude / Terminál / sshd → Microsoft Excel).")
        if "-1728" in err or "-1719" in err:
            raise RuntimeError("Excel: požadovaný objekt neexistuje (list, sešit nebo oblast) – " + err[-300:])
        raise RuntimeError("AppleScript (Excel): " + err[-600:])
    return stdout[:-1] if stdout.endswith("\n") else stdout


def tool(fn):
    """Registrace nástroje + chyby jako ToolError (text se dostane k agentovi) + zápis do server-errors.log."""
    import functools
    import traceback

    @functools.wraps(fn)
    def wrapper(*a, **kw):
        try:
            return fn(*a, **kw)
        except ToolError:
            raise
        except Exception as e:
            if not (isinstance(e, RuntimeError) and any(m in str(e) for m in (
                    "neběží", "není otevřen", "pozastaven", "mezitím změnil", "od načtení změnila"))):
                try:
                    path = W._state_path("server-errors.log")
                    with open(path, "a", encoding="utf-8") as f:
                        f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} excel {fn.__name__} {kw}\n"
                                f"{traceback.format_exc()}\n")
                except Exception:
                    pass
            raise ToolError(str(e)) from e
    return mcp.tool()(wrapper)


# ---------------------------------------------------------------- pomocné

def _num(s: str):
    s = s.replace(",", ".").replace(" ", "").replace(" ", "")
    try:
        f = float(s)
    except ValueError:
        return s
    return int(f) if f.is_integer() and abs(f) < 1e15 else f


def _dec(tok: str):
    if not tok:
        return None
    k, v = tok[0], tok[1:]
    if k == "e":
        return None
    if k == "n":
        return _num(v)
    if k == "b":
        return v == "true"
    if k == "s":
        return None if v == "" else v
    return v  # d = ISO datum


def _grid(out: str) -> list[list]:
    if out == "":
        return [[None]]
    return [[_dec(c) for c in r.split(US)] for r in out.split(RS)]


def _col_num(letters: str) -> int:
    n = 0
    for ch in letters.upper():
        n = n * 26 + ord(ch) - 64
    return n


def _col_letters(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


CELL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+)$")


def _parse_addr(addr: str):
    """„$B$2:$D$5“ / „B2“ → (r1, c1, r2, c2). Celé řádky/sloupce („3:4“, „A:C“) taky."""
    a = addr.replace("$", "").split("!")[-1]
    parts = a.split(":")
    if len(parts) == 2 and parts[0].isdigit() and parts[1].isdigit():
        return int(parts[0]), 1, int(parts[1]), 16384
    if len(parts) == 2 and parts[0].isalpha() and parts[1].isalpha():
        return 1, _col_num(parts[0]), 1048576, _col_num(parts[1])
    cells = []
    for p in parts:
        m = CELL_RE.match(p)
        if not m:
            raise RuntimeError(f"Neplatná adresa oblasti „{addr}“ (zadejte např. B2 nebo B2:D10).")
        cells.append((int(m.group(2)), _col_num(m.group(1))))
    (r1, c1), (r2, c2) = cells[0], cells[-1]
    return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


def _addr(r1, c1, r2=None, c2=None) -> str:
    a = f"{_col_letters(c1)}{r1}"
    if r2 is not None and (r2, c2) != (r1, c1):
        a += f":{_col_letters(c2)}{r2}"
    return a


def _expand(addrs: str) -> set:
    """„$C$4:$C$5,$E$1“ → {(4,3),(5,3),(1,5)}."""
    out = set()
    for part in re.split(r"[,;]", addrs or ""):
        part = part.strip()
        if not part:
            continue
        r1, c1, r2, c2 = _parse_addr(part)
        if (r2 - r1 + 1) * (c2 - c1 + 1) > 100000:
            continue
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                out.add((r, c))
    return out


def _norm(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float):
        return repr(round(v, 9))
    if isinstance(v, bool):
        return str(v).upper()
    return str(v).strip()


def _fmt_in(v) -> str:
    """Hodnota od agenta → text pro „set formula“ (anglický zápis, desetinná tečka)."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float):
        return repr(v)
    return str(v)


def _pack(rows: list[list]) -> str:
    for r in rows:
        for v in r:
            if isinstance(v, str) and (US in v or RS in v):
                raise RuntimeError("Text obsahuje řídicí znaky \\x1e/\\x1f – nelze zapsat.")
    return RS.join(US.join(_fmt_in(v) for v in r) for r in rows)


def _check_paused():
    if os.path.exists(W.PAUSE_FLAG):
        raise RuntimeError("Úpravy jsou pozastavené uživatelem (ikona Office-Live → Pozastavit všechny úpravy) – "
                           "čtení funguje, zápis ne. Pokračovat lze po obnovení v ikoně.")


def _activity(wb_name: str):
    try:
        with open(W._state_path(f"activity-{os.getpid()}.json"), "w", encoding="utf-8") as f:
            json.dump({"pid": os.getpid(), "t": time.time(), "tool": "excel", "doc": wb_name,
                       "mode": os.environ.get("WORD_LIVE_ROLE") or "interactive"}, f, ensure_ascii=False)
    except Exception:
        pass


def _owner() -> str:
    return W._owner("")


def _agent() -> str:
    fixed = (W._config().get("agent_name") or "").strip()
    if fixed:
        return fixed
    prefix = "Codex" if (W._config().get("agent") or "").lower() == "codex" else "Claude"
    return prefix + (W._initials(_owner()) or "X")


# ---------------------------------------------------------------- sešity

LIST_WB = r'''
    set wl_out to {}
    repeat with wl_i from 1 to count of workbooks
      set wl_b to workbook wl_i
      set wl_sh to {}
      repeat with wl_j from 1 to count of worksheets of wl_b
        set wl_w to worksheet wl_j of wl_b
        set wl_u to ""
        try
          set wl_u to get address of used range of wl_w
        end try
        set end of wl_sh to (name of wl_w) & "=" & wl_u & "=" & ((visible of wl_w) as string)
      end repeat
      set AppleScript's text item delimiters to (character id 29)
      set wl_shs to wl_sh as string
      set wl_act to ""
      try
        set wl_act to name of active sheet of wl_b
      end try
      set end of wl_out to (name of wl_b) & wlUS & (full name of wl_b) & wlUS & ((read only of wl_b) as string) & wlUS & ((saved of wl_b) as string) & wlUS & wl_act & wlUS & wl_shs
    end repeat
    set wl_aname to ""
    try
      set wl_aname to name of active workbook
    end try
    set AppleScript's text item delimiters to wlRS
    return wl_aname & wlRS & (wl_out as string)
'''


def _list_wb():
    out = _osa(LIST_WB, "", "")
    parts = out.split(RS)
    active, rows = parts[0], []
    for r in parts[1:]:
        f = r.split(US)
        sheets = []
        for s in (f[5].split("\x1d") if f[5] else []):
            name, used, vis = (s.split("=") + ["", ""])[:3]
            sheets.append({"name": name, "used": used.replace("$", ""), "visible": vis == "sheet visible"})
        rows.append({"name": f[0], "path": f[1], "read_only": f[2] == "true", "saved": f[3] == "true",
                     "active_sheet": f[4], "sheets": sheets, "active": f[0] == active})
    return active, rows


def _wb(workbook: str = "") -> str:
    """Přesný název sešitu („“ = aktivní)."""
    if not workbook:
        return ""
    _, rows = _list_wb()
    if workbook.isdigit() and 1 <= int(workbook) <= len(rows):
        return rows[int(workbook) - 1]["name"]
    key = workbook.lower()
    for r in rows:
        if key in (r["name"].lower(), r["path"].lower()):
            return r["name"]
    hits = [r["name"] for r in rows if key in r["name"].lower()]
    if len(hits) == 1:
        return hits[0]
    raise RuntimeError(f"Sešit „{workbook}“ není otevřený. Otevřené: " + "; ".join(r["name"] for r in rows))


WHERE = r'''
    set wl_u to ""
    try
      set wl_u to get address of used range of wl_ws
    end try
    return (name of wl_wb) & wlUS & (name of wl_ws) & wlUS & wl_u
'''


def _where(wb: str, sheet: str):
    try:
        n, s, u = _osa(WHERE, wb, sheet).split(US)
    except RuntimeError as e:
        if sheet and "neexistuje" in str(e):
            raise RuntimeError(f"List „{sheet}“ v sešitu {wb or '(aktivní)'} není.") from e
        raise
    return n, s, u.replace("$", "")


READ = r"""
    set wl_r to range (item 3 of argv) of wl_ws
    set wl_v to my wlGrid(value of wl_r)
    set wl_f to ""
    if (item 4 of argv) is "1" then set wl_f to my wlGrid(formula of wl_r)
    return wl_v & (character id 29) & wl_f
"""

# Chybové hodnoty: v seznamu hodnot je Excel pro Mac vrací jako prázdný text, u jedné buňky jako missing value.
# (special cells … value errors vrací u víc oblastí poškozený objekt – nepoužívat.)
ERRCHECK = r"""
    set wl_out to {}
    set AppleScript's text item delimiters to wlUS
    repeat with wl_a in (text items of (item 3 of argv))
      set wl_x to value2 of range (contents of wl_a) of wl_ws
      if wl_x is missing value then set end of wl_out to (contents of wl_a)
    end repeat
    return wl_out as string
"""


def _mark_errors(wb, sheet, r1, c1, vals, forms):
    """Buňky se vzorcem a prázdnou hodnotou ověří jednotlivě; chyba → #ERROR!."""
    cand = [(i, j) for i, row in enumerate(forms or []) for j, f in enumerate(row)
            if isinstance(f, str) and f.startswith("=") and vals[i][j] is None]
    if not cand:
        return []
    cand = cand[:500]
    addrs = [_addr(r1 + i, c1 + j) for i, j in cand]
    bad = set(_osa(ERRCHECK, wb, sheet, US.join(addrs)).split(US)) - {""}
    out = []
    for (i, j), a in zip(cand, addrs):
        if a in bad:
            vals[i][j] = ERR
            out.append(a)
    return out


def _read(wb: str, sheet: str, addr: str, formulas: bool = True):
    """→ (hodnoty, vzorce|None) oblasti; chybové buňky = #ERROR!."""
    v, f = _osa(READ, wb, sheet, addr, "1").split("\x1d")
    vals, forms = _grid(v), _grid(f)
    r1, c1, _, _ = _parse_addr(addr)
    _mark_errors(wb, sheet, r1, c1, vals, forms)
    return vals, (forms if formulas else None)


def _formulas(wb, sheet, addr) -> list:
    out = _osa(r'''
    return my wlGrid(formula of range (item 3 of argv) of wl_ws)
''', wb, sheet, addr)
    return [["" if x is None else x for x in r] for r in _grid(out)]


def _check_expect(wb, sheet, addr, expect):
    if expect is None:
        return
    exp = expect if isinstance(expect, list) else [[expect]]
    if exp and not isinstance(exp[0], list):
        exp = [exp]
    cur, _ = _read(wb, sheet, addr, formulas=False)
    if len(exp) != len(cur) or any(len(a) != len(b) for a, b in zip(exp, cur)):
        raise RuntimeError(f"`expect` má jiný tvar než oblast {addr} ({len(cur)}×{len(cur[0])}).")
    r1, c1, _, _ = _parse_addr(addr)
    for r, (ea, ca) in enumerate(zip(exp, cur)):
        for c, (e, v) in enumerate(zip(ea, ca)):
            if _norm(e) != _norm(v):
                raise RuntimeError(f"Buňka {_addr(r1 + r, c1 + c)} se od načtení změnila (očekáváno „{_norm(e)}“, "
                                   f"je tam „{_norm(v)}“) – někdo v sešitu pracuje. Načti oblast znovu.")


# ---------------------------------------------------------------- log změn (ClaudeLog)

LOG_APPEND = r'''
    set wl_log to missing value
    repeat with wl_i from 1 to count of worksheets of wl_wb
      if name of worksheet wl_i of wl_wb is "ClaudeLog" then set wl_log to worksheet wl_i of wl_wb
    end repeat
    if wl_log is missing value then
      if protect structure of wl_wb then return "PROTECTED"
      set wl_actName to name of active sheet of wl_wb
      set wl_log to make new worksheet at end of wl_wb
      set name of wl_log to "ClaudeLog"
      set wl_log to worksheet "ClaudeLog" of wl_wb  -- odkaz z „make new“ ukazuje na aktivní list
      set number format of range "A:H" of wl_log to "@"
      set value of range "A1:H1" of wl_log to my wlSplit(item 4 of argv)
      set bold of font object of range "A1:H1" of wl_log to true
      set column width of range "A:G" of wl_log to 16
      activate object worksheet wl_actName of wl_wb
    end if
    set wl_row to (first row index of (get end (range "A1048576" of wl_log) direction toward the top)) + 1
    set value of range ("A" & wl_row & ":H" & wl_row) of wl_log to my wlSplit(item 3 of argv)
    return wl_row as string
'''

LOG_READ = r'''
    set wl_log to worksheet "ClaudeLog" of wl_wb
    set wl_last to first row index of (get end (range "A1048576" of wl_log) direction toward the top)
    if wl_last < 2 then return ""
    return (wl_last as string) & (character id 29) & my wlGrid(value of range ("A2:H" & wl_last) of wl_log)
'''

LOG_MARK = r'''
    set value of range ("G" & (item 3 of argv)) of worksheet "ClaudeLog" of wl_wb to (item 4 of argv)
    return "ok"
'''


def _log(wb: str, agent: str, action: str, sheet: str, address: str, note: str, data: dict) -> str:
    if W._config().get("excel_log") is False:
        return "log změn je vypnutý (config.json excel_log) – úpravu nepůjde vrátit excel_undo_last"
    payload = json.dumps(data, ensure_ascii=False, default=str)
    warn = ""
    if len(payload) > MAX_JSON:
        payload, warn = json.dumps({"type": data.get("type"), "too_big": True}), "změna je příliš velká pro vrácení"
    note = ("'" + note) if note[:1] in "=+-@" else note
    row = [time.strftime("%Y-%m-%d %H:%M:%S"), agent, action, sheet, address, note, "provedeno", payload]
    res = _osa(LOG_APPEND, wb, "", _pack([row]), _pack([LOG_HEAD]))
    if res == "PROTECTED":
        return "list ClaudeLog nelze založit (zamčená struktura sešitu) – úpravu nepůjde vrátit excel_undo_last"
    return warn


# ---------------------------------------------------------------- nástroje: čtení

@tool
def excel_list_workbooks() -> list[dict]:
    """Otevřené sešity v Excelu: název, cesta, listy (s použitou oblastí), aktivní list a jméno agenta."""
    _, rows = _list_wb()
    agent = _agent()
    return [{"workbook": i, **r, "agent": agent} for i, r in enumerate(rows, 1)]


OVERVIEW = r'''
    set wl_out to {}
    repeat with wl_j from 1 to count of worksheets of wl_wb
      set wl_w to worksheet wl_j of wl_wb
      set wl_u to ""
      set wl_first to ""
      try
        set wl_ur to used range of wl_w
        set wl_u to get address of wl_ur
        if (count of columns of wl_ur) <= 60 then set wl_first to my wlRepl(my wlGrid(value of (row 1 of wl_ur)), wlUS, character id 27)
      end try
      set wl_tabs to {}
      try
        repeat with wl_k from 1 to count of list objects of wl_w
          set wl_lo to list object wl_k of wl_w
          set wl_hdr to ""
          try
            set wl_hdr to my wlRepl(my wlGrid(value of (header row of wl_lo)), wlUS, character id 27)
          end try
          set end of wl_tabs to (name of wl_lo) & (character id 28) & (get address of (range object of wl_lo)) & (character id 28) & wl_hdr
        end repeat
      end try
      set AppleScript's text item delimiters to (character id 29)
      set wl_tabs to wl_tabs as string
      set wl_nch to 0
      try
        set wl_nch to count of chart objects of wl_w
      end try
      set end of wl_out to (name of wl_w) & wlUS & wl_u & wlUS & wl_first & wlUS & wl_tabs & wlUS & (wl_nch as string) & wlUS & ((visible of wl_w) as string)
    end repeat
    set wl_names to {}
    try
      repeat with wl_k from 1 to count of named items of wl_wb
        set wl_nm to named item wl_k of wl_wb
        try
          if visible of wl_nm then set end of wl_names to (name of wl_nm) & (character id 28) & (references of wl_nm)
        end try
      end repeat
    end try
    set AppleScript's text item delimiters to (character id 29)
    set wl_names to wl_names as string
    set wl_sel to ""
    try
      if name of active workbook is name of wl_wb then set wl_sel to (name of active sheet) & (character id 28) & (get address of selection)
    end try
    set AppleScript's text item delimiters to wlRS
    return (name of wl_wb) & wlRS & (full name of wl_wb) & wlRS & wl_names & wlRS & wl_sel & wlRS & (wl_out as string)
'''


@tool
def excel_overview(workbook: str = "") -> dict:
    """Přehled sešitu: listy s použitou oblastí a prvním řádkem (záhlaví), tabulky (ListObjects), pojmenované
    oblasti, grafy, výběr uživatele."""
    out = _osa(OVERVIEW, _wb(workbook), "").split(RS)
    name, path, names_s, sel_s = out[:4]
    sheets = []
    for r in out[4:]:
        f = r.split(US)
        used = f[1].replace("$", "")
        rows = cols = 0
        if used:
            r1, c1, r2, c2 = _parse_addr(used)
            rows, cols = r2 - r1 + 1, c2 - c1 + 1
        tables = []
        for t in (f[3].split("\x1d") if f[3] else []):
            tn, trng, thdr = (t.split("\x1c") + ["", ""])[:3]
            tr1, _, tr2, _ = _parse_addr(trng)
            tables.append({"name": tn, "range": trng.replace("$", ""), "columns": _grid(thdr.replace("\x1b", US))[0] if thdr else [],
                           "rows": max(0, tr2 - tr1)})
        sheets.append({"name": f[0], "used": used, "rows": rows, "columns": cols,
                       "first_row": _grid(f[2].replace("\x1b", US))[0] if f[2] else [], "tables": tables, "charts": int(f[4] or 0),
                       "visible": f[5] == "sheet visible"})
    names = []
    for n in (names_s.split("\x1d") if names_s else []):
        k, v = (n.split("\x1c") + [""])[:2]
        names.append({"name": k, "refers_to": v})
    sel = {}
    if sel_s:
        s, a = sel_s.split("\x1c")
        sel = {"sheet": s, "address": a.replace("$", "")}
    return {"workbook": name, "path": path, "sheets": sheets, "names": names[:100], "selection": sel,
            "agent": _agent()}


@tool
def excel_read(range: str = "", sheet: str = "", workbook: str = "", max_cells: int = 2000,
               formulas: bool = True) -> dict:
    """Načte oblast (např. „A1:F40“; prázdné = použitá oblast listu). Vrátí hodnoty po řádcích a u buněk se
    vzorcem i vzorec (formulas: {"B5": "=SUM(B2:B4)"}). Velké oblasti se zkrátí na max_cells buněk."""
    wb = _wb(workbook)
    wbn, ws, used = _where(wb, sheet)
    r1, c1, r2, c2 = _parse_addr(range or used or "A1")
    if range and (r2 - r1 + 1) * (c2 - c1 + 1) > 1_000_000 and used:  # celé sloupce/řádky → průnik s použitou
        u1, uc1, u2, uc2 = _parse_addr(used)
        r1, c1, r2, c2 = max(r1, u1), max(c1, uc1), min(r2, u2), min(c2, uc2)
    rows, cols = r2 - r1 + 1, c2 - c1 + 1
    truncated = False
    if rows * cols > max_cells:
        rows, truncated = max(1, max_cells // cols), True
        r2 = r1 + rows - 1
    addr = _addr(r1, c1, r2, c2)
    vals, forms = _read(wb, ws, addr, formulas)
    out = {"workbook": wbn, "sheet": ws, "address": addr, "values": vals, "truncated": truncated}
    if formulas:
        f = {}
        for i, row in enumerate(forms or []):
            for j, v in enumerate(row):
                if isinstance(v, str) and v.startswith("="):
                    f[_addr(r1 + i, c1 + j)] = v
        out["formulas"] = f
    if truncated:
        out["note"] = f"oblast zkrácena na {rows} řádků – další čtěte s parametrem range"
    return out


@tool
def excel_find(text: str, sheet: str = "", workbook: str = "", in_formulas: bool = False,
               match_case: bool = False, max_hits: int = 50) -> list[dict]:
    """Najde buňky obsahující text (v hodnotách, nebo ve vzorcích s in_formulas=True) v listu nebo celém sešitu.
    List ClaudeLog (záznam úprav agenta) se při hledání v celém sešitu vynechává."""
    wb = _wb(workbook)
    _, rows = _list_wb()
    info = next((r for r in rows if r["name"] == wb or (not wb and r["active"])), rows[0])
    sheets = [s for s in info["sheets"] if (s["name"].lower() == sheet.lower() if sheet else s["name"] != LOG_SHEET)]
    if sheet and not sheets:
        raise RuntimeError(f"List „{sheet}“ v sešitu {info['name']} není.")
    needle = text if match_case else text.lower()
    hits = []
    for s in sheets:
        if not s["used"]:
            continue
        r1, c1, r2, c2 = _parse_addr(s["used"])
        r2 = min(r2, r1 + max(1, 50000 // (c2 - c1 + 1)) - 1)
        vals, forms = _read(info["name"], s["name"], _addr(r1, c1, r2, c2), True)
        for i, row in enumerate(vals):
            for j, v in enumerate(row):
                f = forms[i][j] if forms else None
                hay = f if in_formulas else v
                hay = "" if hay is None else str(hay)
                if needle in (hay if match_case else hay.lower()):
                    hits.append({"sheet": s["name"], "cell": _addr(r1 + i, c1 + j), "value": v,
                                 "formula": f if isinstance(f, str) and f.startswith("=") else None})
                    if len(hits) >= max_hits:
                        return hits
    return hits


SELECTION = r'''
    return (name of active workbook) & wlUS & (name of active sheet) & wlUS & (get address of selection)
'''


@tool
def excel_get_selection(workbook: str = "") -> dict:
    """Co má uživatel právě vybrané (list, oblast, hodnoty – nejvýš 200 buněk)."""
    wbn, ws, addr = _osa(SELECTION, "", "").split(US)
    out = {"workbook": wbn, "sheet": ws}
    try:
        a = addr.replace("$", "")
        out["address"] = a
        if "," not in a and ";" not in a:
            r1, c1, r2, c2 = _parse_addr(a)
            if (r2 - r1 + 1) * (c2 - c1 + 1) <= 200:
                out["values"] = _read(wbn, ws, a, formulas=False)[0]
    except Exception:
        out["address"] = None
    return out


# ---------------------------------------------------------------- nástroje: úpravy

WRITE = r"""
    set wl_r to range (item 3 of argv) of wl_ws
    set formula of wl_r to my wlSplit(item 4 of argv)
    return my wlGrid(value of wl_r) & (character id 29) & my wlGrid(formula of wl_r)
"""


@tool
def excel_write(range: str, values: list, sheet: str = "", workbook: str = "", expect: list | None = None,
                note: str = "") -> dict:
    """Zapíše hodnoty nebo vzorce do oblasti. `values` = seznam řádků ([[1, "text"], ["=SUM(A1:A2)", ""]]);
    `range` = levý horní roh („B5“) nebo celá oblast stejného tvaru. Text začínající „=“ je vzorec (anglicky,
    oddělovač čárka). `expect` = dosavadní hodnoty oblasti (z excel_read) – když se mezitím změnily, zápis se
    odmítne. `note` = krátký popis do logu (ClaudeLog). Úpravu lze vrátit excel_undo_last."""
    _check_paused()
    wb = _wb(workbook)
    wbn, ws, _ = _where(wb, sheet)
    vals = values if values and isinstance(values[0], list) else [values]
    nr, nc = len(vals), max(len(r) for r in vals)
    vals = [list(r) + [""] * (nc - len(r)) for r in vals]
    r1, c1, r2, c2 = _parse_addr(range)
    if (r1, c1) == (r2, c2):
        r2, c2 = r1 + nr - 1, c1 + nc - 1
    elif (r2 - r1 + 1, c2 - c1 + 1) != (nr, nc):
        raise RuntimeError(f"Oblast {range} má tvar {r2 - r1 + 1}×{c2 - c1 + 1}, hodnoty {nr}×{nc}.")
    addr = _addr(r1, c1, r2, c2)
    _activity(wbn)
    _check_expect(wb, ws, addr, expect)
    old = _formulas(wb, ws, addr)
    v, f = _osa(WRITE, wb, ws, addr, _pack(vals)).split("\x1d")
    newvals, newf = _grid(v), _grid(f)
    errs = _mark_errors(wb, ws, r1, c1, newvals, newf)
    new = [["" if x is None else x for x in r] for r in newf]
    agent = _agent()
    warn = _log(wb, agent, "zápis", ws, addr, note, {"type": "write", "old": old, "new": new})
    out = {"workbook": wbn, "sheet": ws, "address": addr, "agent": agent, "values": newvals}
    if warn:
        out["warning"] = warn
    if errs:
        out["errors"] = [f"{a}: {ERR}" for a in errs[:20]]
    return out


ROWS = r'''
    set wl_rg to range (item 3 of argv) of wl_ws
    if (item 4 of argv) is "insert" then
      insert into range wl_rg shift shift down
    else
      delete range wl_rg shift shift up
    end if
    return "ok"
'''


@tool
def excel_insert_rows(before_row: int, count: int = 1, sheet: str = "", workbook: str = "", note: str = "") -> dict:
    """Vloží `count` prázdných řádků před řádek `before_row` (celé řádky listu; vzorce a tabulky se posunou)."""
    _check_paused()
    wb = _wb(workbook)
    wbn, ws, _ = _where(wb, sheet)
    _activity(wbn)
    rows = f"{before_row}:{before_row + count - 1}"
    _osa(ROWS, wb, ws, rows, "insert")
    agent = _agent()
    warn = _log(wb, agent, "vložení řádků", ws, rows, note, {"type": "insert_rows", "first": before_row, "count": count})
    out = {"sheet": ws, "inserted": rows, "agent": agent}
    if warn:
        out["warning"] = warn
    return out


@tool
def excel_delete_rows(first_row: int, count: int = 1, sheet: str = "", workbook: str = "", note: str = "",
                      expect_first_values: list | None = None) -> dict:
    """Smaže `count` řádků od `first_row` (celé řádky). Obsah se uloží do ClaudeLog (vrácení obnoví hodnoty
    a vzorce řádků, ne formát ani odkazy jiných vzorců na tyto řádky). `expect_first_values` = hodnoty prvního
    mazaného řádku v použité oblasti (kontrola)."""
    _check_paused()
    wb = _wb(workbook)
    wbn, ws, used = _where(wb, sheet)
    _, c1, _, c2 = _parse_addr(used or "A1")
    if expect_first_values is not None:
        n = max(1, len(expect_first_values))
        _check_expect(wb, ws, _addr(first_row, c1, first_row, c1 + n - 1), [expect_first_values])
    _activity(wbn)
    old = _formulas(wb, ws, _addr(first_row, c1, first_row + count - 1, c2))
    rows = f"{first_row}:{first_row + count - 1}"
    _osa(ROWS, wb, ws, rows, "delete")
    agent = _agent()
    warn = _log(wb, agent, "smazání řádků", ws, rows, note,
                {"type": "delete_rows", "first": first_row, "count": count, "col": c1, "old": old})
    out = {"sheet": ws, "deleted": rows, "agent": agent}
    if warn:
        out["warning"] = warn
    return out


@tool
def excel_undo_last(workbook: str = "", force: bool = False) -> dict:
    """Vrátí poslední úpravu tohoto agenta zapsanou v ClaudeLog (zápis, vložení nebo smazání řádků). Když
    buňky mezitím změnil někdo jiný, vrácení odmítne (force=True vrátí i tak)."""
    _check_paused()
    wb = _wb(workbook)
    agent = _agent()
    try:
        raw = _osa(LOG_READ, wb, "")
    except RuntimeError:
        raise RuntimeError("Sešit nemá list ClaudeLog – není co vracet.")
    if not raw:
        raise RuntimeError("ClaudeLog je prázdný – není co vracet.")
    last_s, grid = raw.split("\x1d", 1)
    rows = _grid(grid)
    for k in range(len(rows) - 1, -1, -1):
        r = [("" if x is None else x) for x in rows[k]] + [""] * 8
        row = k + 2
        if r[1] != agent or r[6] != "provedeno":
            continue
        data = json.loads(r[7] or "{}")
        if data.get("too_big"):
            raise RuntimeError(f"Úprava na řádku {row} logu byla příliš velká pro vrácení.")
        ws, kind = str(r[3]), data.get("type")
        _activity(wb)
        if kind == "write":
            addr = str(r[4])
            if not force and _formulas(wb, ws, addr) != data["new"]:
                raise RuntimeError(f"Oblast {addr} na listu {ws} se od úpravy agenta změnila – vrácení by přepsalo "
                                   f"cizí práci. Zkontrolujte ji, případně použijte force=True.")
            _osa(WRITE, wb, ws, addr, _pack(data["old"]))
        elif kind == "insert_rows":
            first, cnt = data["first"], data["count"]
            _, _, used = _where(wb, ws)
            if not force and used:
                _, c1, _, c2 = _parse_addr(used)
                vals, _ = _read(wb, ws, _addr(first, c1, first + cnt - 1, c2), formulas=False)
                if any(v not in (None, "") for row_ in vals for v in row_):
                    raise RuntimeError(f"Do vložených řádků {first}:{first + cnt - 1} už někdo psal – nevracím "
                                       f"(force=True smaže i tak).")
            _osa(ROWS, wb, ws, f"{first}:{first + cnt - 1}", "delete")
        elif kind == "delete_rows":
            first, cnt, old = data["first"], data["count"], data["old"]
            _osa(ROWS, wb, ws, f"{first}:{first + cnt - 1}", "insert")
            _osa(WRITE, wb, ws, _addr(first, data["col"], first + cnt - 1, data["col"] + len(old[0]) - 1), _pack(old))
        else:
            raise RuntimeError(f"Neznámý typ úpravy v logu: {kind}")
        _osa(LOG_MARK, wb, "", str(row), f"vráceno {time.strftime('%H:%M:%S')}")
        return {"undone": {"time": r[0], "action": r[2], "sheet": ws, "address": r[4], "note": r[5]},
                "log_row": row}
    raise RuntimeError(f"V ClaudeLog není žádná úprava agenta {agent}, kterou by šlo vrátit.")


# ---------------------------------------------------------------- poznámky a úkoly

# Poznámky: special cells (cell type comments) i „parent“ poznámky jsou v Excelu pro Mac nespolehlivé.
# Rámeček poznámky ale leží u své buňky (výchozí poloha: o sloupec vpravo, o řádek výš) → buňka se hledá
# v okolí rámečku podle shody textu, a když tam není (rámeček přesunutý), v použité oblasti listu.
NOTES = r"""
    set wl_out to {}
    repeat with wl_j from 1 to count of worksheets of wl_wb
      set wl_w to worksheet wl_j of wl_wb
      if (item 2 of argv) is "" or (name of wl_w) is (item 2 of argv) then
        repeat with wl_k from 1 to count of Excel comments of wl_w
          set wl_cm to Excel comment wl_k of wl_w
          set wl_t to Excel comment text wl_cm
          set wl_tl to top left cell of (shape object of wl_cm)
          set wl_r0 to first row index of wl_tl
          set wl_c0 to first column index of wl_tl
          set wl_found to ""
          set wl_cands to {}
          repeat with wl_dr in {1, 0, 2, -1, 3}
            repeat with wl_dc in {-1, -2, 0, -3, -4}
              set wl_rr to wl_r0 + wl_dr
              set wl_cc to wl_c0 + wl_dc
              if wl_rr >= 1 and wl_cc >= 1 then set end of wl_cands to {wl_rr, wl_cc}
            end repeat
          end repeat
          repeat with wl_p in wl_cands
            try
              set wl_cell to cell (item 1 of wl_p) of column (item 2 of wl_p) of wl_w
              if (Excel comment text (Excel comment of wl_cell)) is wl_t then
                set wl_found to get address of wl_cell
                exit repeat
              end if
            end try
          end repeat
          if wl_found is "" then
            set wl_ur to used range of wl_w
            set wl_ra to first row index of wl_ur
            set wl_ca to first column index of wl_ur
            set wl_nr to (count of rows of wl_ur) + 5
            set wl_nc to (count of columns of wl_ur) + 5
            if wl_nr * wl_nc <= 20000 then
              repeat with wl_i from wl_ra to wl_ra + wl_nr - 1
                repeat with wl_jj from wl_ca to wl_ca + wl_nc - 1
                  try
                    set wl_cell to cell wl_i of column wl_jj of wl_w
                    if (Excel comment text (Excel comment of wl_cell)) is wl_t then
                      set wl_found to get address of wl_cell
                      exit repeat
                    end if
                  end try
                end repeat
                if wl_found is not "" then exit repeat
              end repeat
            end if
          end if
          set end of wl_out to (name of wl_w) & wlUS & wl_found & wlUS & (author of wl_cm) & wlUS & wl_t
        end repeat
      end if
    end repeat
    set wl_un to ""
    try
      set wl_un to user name
    end try
    set AppleScript's text item delimiters to wlRS
    return wl_un & wlRS & (wl_out as string)
"""


def _notes(wb: str, sheet: str = ""):
    parts = _osa(NOTES, wb, sheet, timeout=300).split(RS)
    app_user, out = parts[0], []
    for r in parts[1:]:
        f = r.split(US, 3)
        if len(f) == 4:
            out.append({"sheet": f[0], "cell": f[1].replace("$", "") or None, "author": f[2], "text": f[3]})
    return app_user, out


MARKS = "⏳✅❌✋❓"
AGENT_LINE = re.compile(rf"^\s*(?:[{MARKS}]️?\s*)?((?:Claude|Codex)[A-Za-z]+\d*):")


def _msgs(note: dict, app_user: str, owner: str) -> list[dict]:
    """Text poznámky → zprávy vlákna. Odpovědi jsou řádky začínající „↳“; autor odpovědi = agent z podpisu
    „ClaudeXY:“, jinak vlastník. Autor poznámky = účet Excelu (u Office bez přihlášení „Microsoft Office User“)
    → bere se jako vlastník."""
    text = (note["text"] or "").replace("\r", "\n")
    chunks = re.split(r"\n\s*↳\s*", text)
    first_author = note["author"]
    first = chunks[0]
    m = re.match(r"^([^\n:]{2,60}):\n", first)  # Excel UI vkládá „Jméno:“ na první řádek poznámky
    if m and not AGENT_LINE.match(first):
        first_author, first = m.group(1), first[m.end():]
    if first_author == app_user or not first_author:
        first_author = owner
    msgs = [{"author": first_author, "text": first.strip()}]
    for ch in chunks[1:]:
        am = AGENT_LINE.match(ch)
        msgs.append({"author": am.group(1) if am else owner, "text": ch.strip()})
    return msgs


def _sign(agent: str, text: str) -> str:
    t = text.strip()
    if re.match(rf"^\W*\s*{re.escape(agent)}:", t):
        return t
    m = re.match(rf"^([{MARKS}]️?)\s*(.*)$", t, re.S)
    return f"{m.group(1)} {agent}: {m.group(2)}" if m else f"{agent}: {t}"


@tool
def excel_list_comments(workbook: str = "", sheet: str = "", include_resolved: bool = False) -> list[dict]:
    """Komentáře (na Macu poznámky) v sešitu: list, buňka, autor, text, odpovědi („↳“ řádky)."""
    app_user, notes = _notes(_wb(workbook), sheet)
    owner = _owner()
    out = []
    for n in notes:
        msgs = _msgs(n, app_user, owner)
        out.append({"kind": "note", "sheet": n["sheet"], "cell": n["cell"], "author": msgs[0]["author"],
                    "text": msgs[0]["text"], "replies": msgs[1:]})
    return out


ADD_NOTE = r'''
    set wl_c to range (item 3 of argv) of wl_ws
    add comment wl_c comment text (item 4 of argv)
    return "ok"
'''

REPLY_NOTE = r'''
    set wl_cm to Excel comment of (range (item 3 of argv) of wl_ws)
    set wl_t to Excel comment text wl_cm
    Excel comment text wl_cm text (linefeed & "↳ " & (item 4 of argv)) start ((count of characters of wl_t) + 1)
    return "ok"
'''


def _has_note(wb, ws, cell) -> bool:
    _, notes = _notes(wb, ws)
    return any(n["cell"] == cell for n in notes)


@tool
def excel_add_comment(cell: str, text: str, sheet: str = "", workbook: str = "") -> dict:
    """Přidá komentář (na Macu poznámku) k buňce. Text se podepíše jménem agenta („ClaudeMS: …“)."""
    _check_paused()
    wb = _wb(workbook)
    wbn, ws, _ = _where(wb, sheet)
    r1, c1, _, _ = _parse_addr(cell)
    a = _addr(r1, c1)
    if _has_note(wb, ws, a):
        raise RuntimeError(f"Buňka {a} už komentář má – odpovězte do něj (excel_reply_comment).")
    _activity(wbn)
    _osa(ADD_NOTE, wb, ws, a, _sign(_agent(), text))
    return {"sheet": ws, "cell": a, "agent": _agent()}


@tool
def excel_reply_comment(cell: str, text: str, sheet: str = "", workbook: str = "") -> dict:
    """Odpoví do komentáře na buňce (na Macu: připíše řádek „↳ …“ do poznámky). Text se podepíše jménem
    agenta; u úkolů začínejte značkou ⏳ / ✅ / ❓ / ❌ („✅ hotovo – doplnil jsem …“). Komentář agent nikdy
    neuzavírá ani nemaže."""
    _check_paused()
    wb = _wb(workbook)
    wbn, ws, _ = _where(wb, sheet)
    r1, c1, _, _ = _parse_addr(cell)
    a = _addr(r1, c1)
    if not _has_note(wb, ws, a):
        raise RuntimeError(f"Na buňce {a} listu {ws} není komentář (poznámka).")
    _activity(wbn)
    _osa(REPLY_NOTE, wb, ws, a, _sign(_agent(), text))
    app_user, notes = _notes(wb, ws)
    n = next(x for x in notes if x["cell"] == a)
    return {"sheet": ws, "cell": a, "replies": len(_msgs(n, app_user, _owner())) - 1}


@tool
def excel_list_tasks(workbook: str = "") -> list[dict]:
    """Úkoly pro agenta v komentářích (na Macu v poznámkách): kde vlastník (nebo kolega) zmiňuje
    @Claude<iniciály> / @Claude. Stejná pravidla jako ve Wordu: úkol od kolegy čeká na „@agent ok“ vlastníka,
    pokračování (bez @) navazuje, agent komentář neuzavírá. status: new / needs_approval / in_progress /
    waiting_approval."""
    agent, owner = _agent(), _owner()
    _, rows = _list_wb()
    names = [_wb(workbook)] if workbook else [r["name"] for r in rows]
    out = []
    for name in names:
        name = name or next((r["name"] for r in rows if r["active"]), rows[0]["name"])
        path = next((r["path"] for r in rows if r["name"] == name), name)
        app_user, notes = _notes(name, "")
        for n in notes:
            msgs = _msgs(n, app_user, owner)
            state, i = W._task_state(msgs, agent, owner)
            if state is None:
                continue
            req = msgs[i]
            try:
                cv = _read(name, n["sheet"], n["cell"], formulas=False)[0][0][0]
            except Exception:
                cv = None
            out.append({"workbook": name, "path": path, "sheet": n["sheet"], "cell": n["cell"], "status": state,
                        "requested_by": req["author"], "request": req["text"], "thread": msgs, "agent": agent,
                        "owner": owner, "cell_value": cv})
    return out


@tool
def excel_save(workbook: str = "") -> dict:
    """Uloží sešit (jen na výslovný pokyn uživatele)."""
    _check_paused()
    wb = _wb(workbook)
    out = _osa(r'''
    save wl_wb
    return full name of wl_wb
''', wb, "")
    return {"saved": out}


if __name__ == "__main__":
    mcp.run()
