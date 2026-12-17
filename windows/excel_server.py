# -*- coding: utf-8 -*-
"""
excel-live – MCP server pro Claude Code, který pracuje se sešity otevřenými v běžícím Microsoft Excelu
(Windows, COM). Změny se projeví okamžitě v otevřeném okně. Sdílí jádro s word-live (server.py ve stejné
složce): jméno agenta Claude<iniciály>, pravidla úkolů v komentářích, pozastavení z ikony Office-Live.

Excel nemá sledované změny a úpravy přes COM nejdou vrátit přes Ctrl+Z. Proto každou úpravu agenta zapíše do
listu „ClaudeLog“ (čas, agent, list, oblast, původní a nový obsah) a excel_undo_last ji umí vrátit.
Moderní komentáře (vlákna) podepisuje Excel vždy účtem uživatele – odpovědi agenta proto začínají „ClaudeXY:“.
"""
import datetime as _dt
import json
import os
import re
import sys
import time

import pythoncom
import win32com.client

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import server as W  # sdílené jádro word-live: _initials, _config, _task_state, pozastavení, stav

try:  # mcp >= 2
    from mcp.server.mcpserver import MCPServer as FastMCP
    from mcp.server.mcpserver.exceptions import ToolError
except ImportError:  # mcp 1.x
    from mcp.server.fastmcp import FastMCP
    from mcp.server.fastmcp.exceptions import ToolError

__version__ = "2.3.2"
LOG_SHEET = "ClaudeLog"
LOG_HEAD = ["Čas", "Agent", "Akce", "List", "Oblast", "Popis", "Stav", "Data (pro vrácení)"]
MAX_JSON = 30000          # limit textu v buňce Excelu je 32 767 znaků
BUSY_HRESULTS = (-2146777998, -2147418111, -2147417846)  # 0x800AC472 (editace buňky / dialog), call rejected
XL_ERRORS = {-2146826281: "#DIV/0!", -2146826246: "#N/A", -2146826259: "#NAME?", -2146826288: "#NULL!",
             -2146826252: "#NUM!", -2146826265: "#REF!", -2146826273: "#VALUE!", -2146826245: "#GETTING_DATA",
             -2146826238: "#SPILL!", -2146826215: "#CALC!"}

mcp = FastMCP(
    "excel-live",
    **W._version_kw(__version__),
    instructions=(
        "Nástroje pro práci se sešity otevřenými v běžícím Microsoft Excelu. Postup: excel_list_workbooks → "
        "excel_overview / excel_read → úprava (excel_write, excel_insert_rows, excel_delete_rows). "
        "Excel nemá sledované změny: každá úprava se zapíše do listu ClaudeLog a lze ji vrátit excel_undo_last. "
        "Před přepsáním buněk předej jejich dosavadní hodnoty v parametru `expect` – když je mezitím někdo změnil, "
        "server zápis odmítne (načti znovu). Vzorce zapisuj anglicky s čárkou jako oddělovačem argumentů "
        "(=SUM(A1:A3), =IF(A1>0,1,0)). Agent vystupuje jako Claude<iniciály uživatele> (pole agent ve "
        "excel_list_workbooks); komentáře agenta začínají „ClaudeXY:“. Komentáře adresované jinému agentovi "
        "nezpracovávej, komentáře sám neuzavírej. Sešit neukládej, pokud o to uživatel výslovně nepožádá."),
)


# ---------------------------------------------------------------- pomocné

def tool(fn):
    """Registrace nástroje: COM „Excel je zaneprázdněný“ → srozumitelná chyba; chyby jako ToolError (text
    se dostane k agentovi), zápis do state/server-errors.log."""
    import functools
    import traceback

    @functools.wraps(fn)
    def wrapper(*a, **kw):
        try:
            return fn(*a, **kw)
        except ToolError:
            raise
        except Exception as e:
            msg = str(e)
            if isinstance(e, pythoncom.com_error) and e.hresult in BUSY_HRESULTS:
                msg = ("EXCEL_BUSY: v Excelu se právě edituje buňka nebo je otevřený dialog – Excel teď nepřijímá "
                       "příkazy. Dokončete úpravu buňky (Enter / Esc) nebo zavřete dialog a zkuste to znovu.")
            elif isinstance(e, pythoncom.com_error):
                exc = e.excepinfo[2] if e.excepinfo and len(e.excepinfo) > 2 else None
                msg = f"Excel: {exc or e.strerror}"
            W._log_error("excel", fn.__name__, kw, e)
            raise ToolError(msg) from e
    return mcp.tool()(wrapper)


def _retry(fn, *a, **kw):
    """Excel odmítá volání, dokud uživatel edituje buňku – krátce počkat a zkusit znovu (max ~5 s)."""
    for i in range(10):
        try:
            return fn(*a, **kw)
        except pythoncom.com_error as e:
            if e.hresult in BUSY_HRESULTS and i < 9:
                time.sleep(0.5)
                continue
            raise


def _app():
    pythoncom.CoInitialize()
    W._gen_cache_heal()   # poškozená mezipaměť gen_py (úklid %TEMP%) by shodila i dynamická volání
    try:
        return _retry(win32com.client.GetActiveObject, "Excel.Application")
    except pythoncom.com_error:
        raise RuntimeError(W._not_running("EXCEL.EXE", "Excel", "sešit", "Excelu"))


def _workbooks(app) -> list:
    """Otevřené sešity (viditelné; bez PERSONAL.XLSB). Sešity z dalších instancí Excelu přes ROT."""
    out, seen = [], set()
    for wb in app.Workbooks:
        try:
            if not any(w.Visible for w in wb.Windows):
                continue
        except Exception:
            pass
        out.append(wb)
        seen.add(wb.FullName.lower())
    try:  # další instance Excelu (každá registruje své sešity v Running Object Table)
        rot, ctx = pythoncom.GetRunningObjectTable(), pythoncom.CreateBindCtx(0)
        for mk in rot:
            name = mk.GetDisplayName(ctx, None)
            if name.lower() in seen or not re.search(r"\.xls[xmb]?$", name, re.I):  # bez doplňků .xla/.xlam
                continue
            try:
                wb = win32com.client.Dispatch(rot.GetObject(mk).QueryInterface(pythoncom.IID_IDispatch))
                if wb.FullName.lower() not in seen and not wb.IsAddin:
                    out.append(wb)
                    seen.add(wb.FullName.lower())
            except Exception:
                pass
    except Exception:
        pass
    return out


def _wb(workbook: str = ""):
    app = _app()
    wbs = _workbooks(app)
    if not wbs:
        raise RuntimeError("Excel běží, ale nemá otevřený žádný sešit (úvodní obrazovka). "
                           "Otevři nebo vytvoř sešit a zkus to znovu.")
    if not workbook:
        try:
            return app, app.ActiveWorkbook or wbs[0]
        except Exception:
            return app, wbs[0]
    if workbook.isdigit() and 1 <= int(workbook) <= len(wbs):
        return app, wbs[int(workbook) - 1]
    key = workbook.lower()
    for wb in wbs:
        if key in (wb.Name.lower(), wb.FullName.lower()):
            return app, wb
    for wb in wbs:
        if key in wb.Name.lower():
            return app, wb
    raise RuntimeError(f"Sešit „{workbook}“ není otevřený. Otevřené: " + "; ".join(w.Name for w in wbs))


def _ws(wb, sheet: str = ""):
    if not sheet:
        return wb.ActiveSheet
    for ws in wb.Worksheets:
        if ws.Name.lower() == sheet.lower():
            return ws
    raise RuntimeError(f"List „{sheet}“ v sešitu {wb.Name} není. Listy: " + ", ".join(w.Name for w in wb.Worksheets))


def _owner(app) -> str:
    name = (W._config().get("user_name") or "").strip()
    if not name:
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Office\Common\UserInfo") as k:
                name = (winreg.QueryValueEx(k, "UserName")[0] or "").strip()
        except Exception:
            name = ""
    if not name:
        try:
            name = (app.UserName or "").strip()
        except Exception:
            pass
    return name or os.environ.get("USERNAME", "uživatel")


def _agent(app) -> str:
    fixed = (W._config().get("agent_name") or "").strip()
    return fixed or W._prefix() + (W._initials(_owner(app)) or "X")


def _activity(wb_name: str):
    """Ikona Office-Live ukáže „Claude Code pracuje: <sešit>“ (sdílený adresář stavu s word-live)."""
    try:
        W._write_json(W._state_path(f"activity-{os.getpid()}.json"),
                      {"pid": os.getpid(), "t": time.time(), "tool": "excel", "doc": wb_name,
                       "mode": os.environ.get("WORD_LIVE_ROLE") or "interactive"})
    except Exception:
        pass


def _check_paused():
    if os.path.exists(W.PAUSE_FLAG):
        raise RuntimeError("Úpravy jsou pozastavené uživatelem (ikona Office-Live → Pozastavit všechny úpravy) – "
                           "čtení funguje, zápis ne. Pokračovat lze po obnovení v ikoně.")


def _cell(v):
    """Hodnota z COM → JSON (datum ISO, chyby #N/A …, celá čísla bez .0)."""
    if v is None:
        return None
    if isinstance(v, bool):
        return v
    if isinstance(v, int):
        return XL_ERRORS.get(v, v)
    if isinstance(v, float):
        return int(v) if v.is_integer() and abs(v) < 1e15 else v
    if isinstance(v, _dt.datetime) or hasattr(v, "isoformat"):
        s = v.isoformat()
        return s.split("+")[0].removesuffix("T00:00:00")
    return v


def _grid(raw) -> list:
    """Value/Formula z COM (skalár nebo n-tice n-tic) → seznam řádků."""
    if not isinstance(raw, tuple):
        return [[raw]]
    return [list(r) for r in raw]


def _area(rng):
    """Jedna souvislá oblast (vícenásobný výběr nepodporujeme)."""
    if rng.Areas.Count > 1:
        raise RuntimeError("Oblast se skládá z více částí – zadejte jednu souvislou oblast (např. B2:D10).")
    return rng


def _addr(rng) -> str:
    return rng.Address.replace("$", "")


def _norm(v) -> str:
    v = _cell(v)
    if v is None:
        return ""
    if isinstance(v, float):
        return repr(round(v, 9))
    return str(v).strip()


def _check_expect(rng, expect):
    if expect is None:
        return
    exp = expect if isinstance(expect, list) else [[expect]]
    if exp and not isinstance(exp[0], list):
        exp = [exp]
    cur = _grid(rng.Value)
    if len(exp) != len(cur) or any(len(a) != len(b) for a, b in zip(exp, cur)):
        raise RuntimeError(f"`expect` má jiný tvar než oblast {_addr(rng)} ({len(cur)}×{len(cur[0])}).")
    for r, (ea, ca) in enumerate(zip(exp, cur)):
        for c, (e, v) in enumerate(zip(ea, ca)):
            if _norm(e) != _norm(v):
                cell = rng.Cells(r + 1, c + 1)
                raise RuntimeError(f"Buňka {_addr(cell)} se od načtení změnila (očekáváno „{_norm(e)}“, je tam "
                                   f"„{_norm(v)}“) – někdo v sešitu pracuje. Načti oblast znovu a úpravu přizpůsob.")


# ---------------------------------------------------------------- log změn (ClaudeLog)

def _log_sheet(wb, create=True):
    for ws in wb.Worksheets:
        if ws.Name == LOG_SHEET:
            return ws
    if not create:
        return None
    if wb.ProtectStructure:
        return None
    active = wb.ActiveSheet
    ws = wb.Worksheets.Add(None, wb.Worksheets(wb.Worksheets.Count))  # za poslední list (Before=None)
    ws.Name = LOG_SHEET
    ws.Range("A:H").NumberFormat = "@"  # vše jako text – jinak Excel z času / „3:4“ udělá datum
    ws.Range("A1:H1").Value = (tuple(LOG_HEAD),)
    ws.Range("A1:H1").Font.Bold = True
    ws.Tab.Color = 0x2E79E3  # oranžová (BGR)
    ws.Columns("A:G").ColumnWidth = 16
    try:
        active.Activate()  # založení listu nesmí uživateli přepnout list
    except Exception:
        pass
    return ws


def _log(wb, agent: str, action: str, sheet: str, address: str, note: str, data: dict) -> str:
    """Zapíše úpravu do ClaudeLog. Vrátí upozornění, když to nejde (zamčená struktura sešitu apod.)."""
    if W._config().get("excel_log") is False:
        return "log změn je vypnutý (config.json excel_log) – úpravu nepůjde vrátit excel_undo_last"
    ws = _log_sheet(wb)
    if ws is None:
        return "list ClaudeLog nelze založit (zamčená struktura sešitu) – úpravu nepůjde vrátit excel_undo_last"
    payload = json.dumps(data, ensure_ascii=False, default=str)
    if len(payload) > MAX_JSON:
        payload, warn = json.dumps({"type": data.get("type"), "too_big": True}), "změna je příliš velká pro vrácení"
    else:
        warn = ""
    row = ws.Cells(ws.Rows.Count, 1).End(-4162).Row + 1  # xlUp
    note = ("'" + note) if note[:1] in "=+-@" else note
    ws.Range(f"A{row}:H{row}").Value = ((time.strftime("%Y-%m-%d %H:%M:%S"), agent, action, sheet, address,
                                         note, "provedeno", payload),)
    return warn


def _formulas(rng) -> list:
    return [[_cell(v) for v in r] for r in _grid(rng.Formula)]


# ---------------------------------------------------------------- nástroje: čtení

@tool
def excel_list_workbooks() -> list[dict]:
    """Otevřené sešity v Excelu: název, cesta, listy (s použitou oblastí), aktivní list a jméno agenta."""
    app = _app()
    agent, active = _agent(app), ""
    try:
        active = app.ActiveWorkbook.FullName
    except Exception:
        pass
    out = []
    for i, wb in enumerate(_workbooks(app), 1):
        sheets = []
        for ws in wb.Worksheets:
            try:
                used = _addr(ws.UsedRange)
            except Exception:
                used = ""
            sheets.append({"name": ws.Name, "used": used, "visible": ws.Visible == -1})
        try:
            act_sheet = wb.ActiveSheet.Name
        except Exception:
            act_sheet = ""
        out.append({"workbook": i, "name": wb.Name, "path": wb.FullName, "active": wb.FullName == active,
                    "active_sheet": act_sheet, "sheets": sheets, "agent": agent,
                    "read_only": bool(wb.ReadOnly), "saved": bool(wb.Saved)})
    return out


@tool
def excel_overview(workbook: str = "") -> dict:
    """Přehled sešitu: listy s použitou oblastí a prvním řádkem (záhlaví), tabulky (ListObjects), pojmenované
    oblasti, grafy, výběr uživatele."""
    app, wb = _wb(workbook)
    sheets = []
    for ws in wb.Worksheets:
        u = ws.UsedRange
        head = []
        try:
            first = u.Rows(1)
            if first.Cells.Count <= 60:
                head = [_cell(v) for v in _grid(first.Value)[0]]
        except Exception:
            pass
        tables = []
        for t in ws.ListObjects:
            try:
                hdr = [_cell(v) for v in _grid(t.HeaderRowRange.Value)[0]]
            except Exception:
                hdr = []
            tables.append({"name": t.Name, "range": _addr(t.Range), "columns": hdr,
                           "rows": t.ListRows.Count})
        sheets.append({"name": ws.Name, "used": _addr(u), "rows": u.Rows.Count, "columns": u.Columns.Count,
                       "first_row": head, "tables": tables, "charts": ws.ChartObjects().Count,
                       "visible": ws.Visible == -1})
    names = []
    for n in wb.Names:
        try:
            if n.Visible:
                names.append({"name": n.Name, "refers_to": n.RefersTo})
        except Exception:
            pass
    sel = {}
    try:
        if app.ActiveWorkbook.FullName == wb.FullName:
            sel = {"sheet": app.ActiveSheet.Name, "address": _addr(app.Selection)}
    except Exception:
        pass
    return {"workbook": wb.Name, "path": wb.FullName, "sheets": sheets, "names": names[:100], "selection": sel,
            "agent": _agent(app)}


@tool
def excel_read(range: str = "", sheet: str = "", workbook: str = "", max_cells: int = 2000,
               formulas: bool = True) -> dict:
    """Načte oblast (např. „A1:F40“; prázdné = použitá oblast listu). Vrátí hodnoty po řádcích a u buněk se
    vzorcem i vzorec (formulas: {"B5": "=SUM(B2:B4)"}). Velké oblasti se zkrátí na max_cells buněk."""
    app, wb = _wb(workbook)
    ws = _ws(wb, sheet)
    rng = _area(ws.Range(range) if range else ws.UsedRange)
    rows, cols = rng.Rows.Count, rng.Columns.Count
    truncated = False
    if rows * cols > max_cells:
        rows, truncated = max(1, max_cells // cols), True
        rng = rng.Worksheet.Range(rng.Cells(1, 1), rng.Cells(rows, cols))
    vals = [[_cell(v) for v in r] for r in _grid(rng.Value)]
    out = {"workbook": wb.Name, "sheet": ws.Name, "address": _addr(rng), "values": vals, "truncated": truncated}
    if formulas and rng.HasFormula is not False:
        f = {}
        for r, row in enumerate(_grid(rng.Formula)):
            for c, v in enumerate(row):
                if isinstance(v, str) and v.startswith("="):
                    f[_addr(rng.Cells(r + 1, c + 1))] = v
        out["formulas"] = f
    if truncated:
        out["note"] = f"oblast zkrácena na {rows} řádků – další čtěte s parametrem range"
    return out


@tool
def excel_find(text: str, sheet: str = "", workbook: str = "", in_formulas: bool = False,
               match_case: bool = False, max_hits: int = 50) -> list[dict]:
    """Najde buňky obsahující text (v hodnotách, nebo ve vzorcích s in_formulas=True) v listu nebo celém sešitu.
    List ClaudeLog (záznam úprav agenta) se při hledání v celém sešitu vynechává."""
    app, wb = _wb(workbook)
    sheets = [_ws(wb, sheet)] if sheet else [ws for ws in wb.Worksheets if ws.Name != LOG_SHEET]
    hits = []
    for ws in sheets:
        u = ws.UsedRange
        f = u.Find(What=text, LookIn=-4123 if in_formulas else -4163, LookAt=2, MatchCase=match_case)
        first = None
        while f is not None and len(hits) < max_hits:
            a = _addr(f)
            if a == first:
                break
            first = first or a
            hits.append({"sheet": ws.Name, "cell": a, "value": _cell(f.Value),
                         "formula": f.Formula if f.HasFormula else None})
            f = u.FindNext(f)
    return hits


@tool
def excel_get_selection(workbook: str = "") -> dict:
    """Co má uživatel právě vybrané (list, oblast, hodnoty – nejvýš 200 buněk)."""
    app, wb = _wb(workbook)
    sel = app.Selection
    out = {"workbook": app.ActiveWorkbook.Name, "sheet": app.ActiveSheet.Name}
    try:
        out["address"] = _addr(sel)
        if sel.Cells.Count <= 200:
            out["values"] = [[_cell(v) for v in r] for r in _grid(sel.Value)]
    except Exception:
        out["address"] = None  # vybraný graf / obrázek
    return out


# ---------------------------------------------------------------- nástroje: úpravy

@tool
def excel_write(range: str, values: list, sheet: str = "", workbook: str = "", expect: list | None = None,
                note: str = "") -> dict:
    """Zapíše hodnoty nebo vzorce do oblasti. `values` = seznam řádků ([[1, "text"], ["=SUM(A1:A2)", ""]]);
    `range` = levý horní roh („B5“) nebo celá oblast stejného tvaru. Text začínající „=“ je vzorec (anglicky,
    oddělovač čárka). `expect` = dosavadní hodnoty oblasti (z excel_read) – když se mezitím změnily, zápis se
    odmítne. `note` = krátký popis do logu (ClaudeLog). Úpravu lze vrátit excel_undo_last."""
    _check_paused()
    app, wb = _wb(workbook)
    ws = _ws(wb, sheet)
    vals = values if values and isinstance(values[0], list) else [values]
    nr, nc = len(vals), max(len(r) for r in vals)
    vals = [list(r) + [""] * (nc - len(r)) for r in vals]
    rng = _area(ws.Range(range))
    if rng.Cells.Count == 1:
        rng = ws.Range(rng.Cells(1, 1), rng.Cells(nr, nc))  # Resize(r, c) by dynamická vazba vzala jako Item
    elif (rng.Rows.Count, rng.Columns.Count) != (nr, nc):
        raise RuntimeError(f"Oblast {_addr(rng)} má tvar {rng.Rows.Count}×{rng.Columns.Count}, hodnoty {nr}×{nc}.")
    _activity(wb.Name)
    _check_expect(rng, expect)
    old = _formulas(rng)
    new = [["" if v is None else v for v in r] for r in vals]
    rng.Formula = tuple(tuple(r) for r in new)
    agent = _agent(app)
    if W._config().get("excel_highlight"):
        rng.Interior.Color = 0xCCF2FF  # světle žlutá
    warn = _log(wb, agent, "zápis", ws.Name, _addr(rng), note, {"type": "write", "old": old, "new": _formulas(rng)})
    out = {"workbook": wb.Name, "sheet": ws.Name, "address": _addr(rng), "agent": agent,
           "values": [[_cell(v) for v in r] for r in _grid(rng.Value)]}
    if warn:
        out["warning"] = warn
    errs = [f"{_addr(rng.Cells(r + 1, c + 1))}: {v}" for r, row in enumerate(out["values"])
            for c, v in enumerate(row) if isinstance(v, str) and v.startswith("#") and v in XL_ERRORS.values()]
    if errs:
        out["errors"] = errs[:20]
    return out


@tool
def excel_insert_rows(before_row: int, count: int = 1, sheet: str = "", workbook: str = "", note: str = "") -> dict:
    """Vloží `count` prázdných řádků před řádek `before_row` (celé řádky listu; vzorce a tabulky se posunou)."""
    _check_paused()
    app, wb = _wb(workbook)
    ws = _ws(wb, sheet)
    _activity(wb.Name)
    ws.Rows(f"{before_row}:{before_row + count - 1}").Insert(Shift=-4121)  # xlDown
    agent = _agent(app)
    warn = _log(wb, agent, "vložení řádků", ws.Name, f"{before_row}:{before_row + count - 1}", note,
                {"type": "insert_rows", "first": before_row, "count": count})
    out = {"sheet": ws.Name, "inserted": f"{before_row}:{before_row + count - 1}", "agent": agent}
    if warn:
        out["warning"] = warn
    return out


@tool
def excel_delete_rows(first_row: int, count: int = 1, sheet: str = "", workbook: str = "", note: str = "",
                      expect_first_values: list | None = None) -> dict:
    """Smaže `count` řádků od `first_row` (celé řádky). Obsah se uloží do ClaudeLog (vrácení obnoví hodnoty
    a vzorce řádků, ne formát ani odkazy jiných vzorců na tyto řádky – na ty server upozorní). `expect_first_values` = hodnoty prvního mazaného řádku v použité oblasti (kontrola)."""
    _check_paused()
    app, wb = _wb(workbook)
    ws = _ws(wb, sheet)
    u = ws.UsedRange
    c1, nc = u.Column, u.Columns.Count
    block = ws.Range(ws.Cells(first_row, c1), ws.Cells(first_row + count - 1, c1 + nc - 1))
    if expect_first_values is not None:  # porovnat jen tolik buněk prvního řádku, kolik je zadáno
        n = max(1, len(expect_first_values))
        _check_expect(ws.Range(ws.Cells(first_row, c1), ws.Cells(first_row, c1 + n - 1)), [expect_first_values])
    _activity(wb.Name)
    old = _formulas(block)
    try:  # vzorce jinde, které na mazané řádky odkazují – po smazání je Excel přepíše a vrácení je neobnoví
        deps = block.Dependents.Count
    except Exception:
        deps = 0
    ws.Rows(f"{first_row}:{first_row + count - 1}").Delete(Shift=-4162)  # xlUp
    agent = _agent(app)
    warn = _log(wb, agent, "smazání řádků", ws.Name, f"{first_row}:{first_row + count - 1}", note,
                {"type": "delete_rows", "first": first_row, "count": count, "col": c1, "old": old})
    out = {"sheet": ws.Name, "deleted": f"{first_row}:{first_row + count - 1}", "agent": agent}
    if deps:
        warn = (warn + "; " if warn else "") + (f"na smazané řádky odkazovaly vzorce ({deps} buněk) – Excel je "
                                                 "přepsal a excel_undo_last vrátí jen obsah řádků, ne tyto odkazy")
    if warn:
        out["warning"] = warn
    return out


@tool
def excel_undo_last(workbook: str = "", force: bool = False) -> dict:
    """Vrátí poslední úpravu tohoto agenta zapsanou v ClaudeLog (zápis, vložení nebo smazání řádků). Když
    buňky mezitím změnil někdo jiný, vrácení odmítne (force=True vrátí i tak)."""
    _check_paused()
    app, wb = _wb(workbook)
    agent = _agent(app)
    log = _log_sheet(wb, create=False)
    if log is None:
        raise RuntimeError("Sešit nemá list ClaudeLog – není co vracet.")
    last = log.Cells(log.Rows.Count, 1).End(-4162).Row
    for row in range(last, 1, -1):
        r = _grid(log.Range(f"A{row}:H{row}").Value)[0]
        if r[1] != agent or r[6] != "provedeno":
            continue
        data = json.loads(r[7] or "{}")
        if data.get("too_big"):
            raise RuntimeError(f"Úprava na řádku {row} logu byla příliš velká pro vrácení.")
        ws = _ws(wb, r[3])
        kind = data.get("type")
        _activity(wb.Name)
        if kind == "write":
            rng = ws.Range(r[4])
            if not force and _formulas(rng) != data["new"]:
                raise RuntimeError(f"Oblast {r[4]} na listu {r[3]} se od úpravy agenta změnila – vrácení by "
                                   f"přepsalo cizí práci. Zkontrolujte ji, případně použijte force=True.")
            rng.Formula = tuple(tuple("" if v is None else v for v in row_) for row_ in data["old"])
        elif kind == "insert_rows":
            first, cnt = data["first"], data["count"]
            if not force and app.WorksheetFunction.CountA(ws.Rows(f"{first}:{first + cnt - 1}")) > 0:
                raise RuntimeError(f"Do vložených řádků {first}:{first + cnt - 1} už někdo psal – nevracím "
                                   f"(force=True smaže i tak).")
            ws.Rows(f"{first}:{first + cnt - 1}").Delete(Shift=-4162)
        elif kind == "delete_rows":
            first, cnt = data["first"], data["count"]
            ws.Rows(f"{first}:{first + cnt - 1}").Insert(Shift=-4121)
            old = data["old"]
            ws.Range(ws.Cells(first, data["col"]), ws.Cells(first + cnt - 1, data["col"] + len(old[0]) - 1)).Formula = \
                tuple(tuple("" if v is None else v for v in row_) for row_ in old)
        else:
            raise RuntimeError(f"Neznámý typ úpravy v logu: {kind}")
        log.Cells(row, 7).Value = f"vráceno {time.strftime('%H:%M:%S')}"
        return {"undone": {"time": r[0], "action": r[2], "sheet": r[3], "address": r[4], "note": r[5]},
                "log_row": row}
    raise RuntimeError(f"V ClaudeLog není žádná úprava agenta {agent}, kterou by šlo vrátit.")


# ---------------------------------------------------------------- komentáře a úkoly

def _threads(wb, sheet: str = ""):
    sheets = [_ws(wb, sheet)] if sheet else list(wb.Worksheets)
    for ws in sheets:
        try:
            cts = ws.CommentsThreaded
        except Exception:
            continue
        for i in range(1, cts.Count + 1):
            yield ws, cts.Item(i)


def _msgs(ct) -> list[dict]:
    msgs = [{"author": ct.Author.Name, "text": ct.Text(), "date": str(ct.Date)[:16]}]
    for j in range(1, ct.Replies.Count + 1):
        rp = ct.Replies.Item(j)
        msgs.append({"author": rp.Author.Name, "text": rp.Text(), "date": str(rp.Date)[:16]})
    return msgs


def _find_thread(wb, sheet: str, cell: str):
    ws = _ws(wb, sheet)
    target = _addr(ws.Range(cell))
    for w, ct in _threads(wb, ws.Name):
        if _addr(ct.Parent) == target:
            return w, ct
    raise RuntimeError(f"Na buňce {target} listu {ws.Name} není komentář (vlákno).")


def _sign(agent: str, text: str) -> str:
    """Excel podepisuje komentáře účtem uživatele – text agenta proto nese jméno („✅ ClaudeMS: …“)."""
    t = text.strip()
    if re.match(rf"^\W*\s*{re.escape(agent)}:", t):
        return t
    m = re.match(r"^([⏳✅❌✋❓]️?)\s*(.*)$", t, re.S)
    return f"{m.group(1)} {agent}: {m.group(2)}" if m else f"{agent}: {t}"


@tool
def excel_list_comments(workbook: str = "", sheet: str = "", include_resolved: bool = False) -> list[dict]:
    """Komentáře (vlákna) a starší poznámky v sešitu: list, buňka, autor, text, odpovědi."""
    app, wb = _wb(workbook)
    out = []
    for ws, ct in _threads(wb, sheet):
        if ct.Resolved and not include_resolved:
            continue
        msgs = _msgs(ct)
        out.append({"kind": "comment", "sheet": ws.Name, "cell": _addr(ct.Parent), "resolved": bool(ct.Resolved),
                    "author": msgs[0]["author"], "text": msgs[0]["text"], "replies": msgs[1:]})
    for ws in ([_ws(wb, sheet)] if sheet else wb.Worksheets):
        for i in range(1, ws.Comments.Count + 1):
            n = ws.Comments.Item(i)
            try:
                if n.Parent.CommentThreaded is not None:
                    continue  # poznámka-stín moderního komentáře
            except Exception:
                pass
            out.append({"kind": "note", "sheet": ws.Name, "cell": _addr(n.Parent), "author": n.Author,
                        "text": n.Text()})
    return out


@tool
def excel_add_comment(cell: str, text: str, sheet: str = "", workbook: str = "") -> dict:
    """Přidá komentář (vlákno) k buňce. Text se podepíše jménem agenta („ClaudeMS: …“)."""
    _check_paused()
    app, wb = _wb(workbook)
    ws = _ws(wb, sheet)
    rng = ws.Range(cell)
    if rng.CommentThreaded is not None:
        raise RuntimeError(f"Buňka {_addr(rng)} už komentář má – odpovězte do něj (excel_reply_comment).")
    _activity(wb.Name)
    rng.AddCommentThreaded(_sign(_agent(app), text))
    return {"sheet": ws.Name, "cell": _addr(rng), "agent": _agent(app)}


@tool
def excel_reply_comment(cell: str, text: str, sheet: str = "", workbook: str = "") -> dict:
    """Odpoví do vlákna komentáře na buňce. Text se podepíše jménem agenta; u úkolů začínejte značkou
    ⏳ / ✅ / ❓ / ❌ („✅ hotovo – doplnil jsem …“). Komentář agent nikdy neuzavírá."""
    _check_paused()
    app, wb = _wb(workbook)
    ws, ct = _find_thread(wb, sheet, cell)
    _activity(wb.Name)
    ct.AddReply(_sign(_agent(app), text))
    return {"sheet": ws.Name, "cell": _addr(ct.Parent), "replies": ct.Replies.Count}


@tool
def excel_list_tasks(workbook: str = "") -> list[dict]:
    """Úkoly pro agenta v komentářích: vlákna, kde vlastník (nebo kolega) zmiňuje @Claude<iniciály> / @Claude.
    Stejná pravidla jako ve Wordu: úkol od kolegy čeká na „@agent ok“ vlastníka, pokračování ve vlákně
    (bez @) navazuje, agent komentář neuzavírá. status: new / needs_approval / in_progress / waiting_approval."""
    app = _app()
    agent, owner = _agent(app), _owner(app)
    wbs = [_wb(workbook)[1]] if workbook else _workbooks(app)
    out = []
    for wb in wbs:
        for ws, ct in _threads(wb):
            if ct.Resolved:
                continue
            msgs = _msgs(ct)
            state, i = W._task_state(msgs, agent, owner)
            if state is None:
                continue
            req = msgs[i]
            out.append({"workbook": wb.Name, "path": wb.FullName, "sheet": ws.Name, "cell": _addr(ct.Parent),
                        "status": state, "requested_by": req["author"], "request": req["text"],
                        "thread": msgs, "agent": agent, "owner": owner,
                        "cell_value": _cell(ct.Parent.Value)})
    return out


@tool
def excel_save(workbook: str = "") -> dict:
    """Uloží sešit (jen na výslovný pokyn uživatele)."""
    _check_paused()
    app, wb = _wb(workbook)
    wb.Save()
    return {"saved": wb.FullName}


if __name__ == "__main__":
    if "--http" in sys.argv:  # pro vzdálený Claude Code přes SSH tunel (spouští ikona Office-Live)
        W._run_http(int(sys.argv[sys.argv.index("--http") + 1]), mcp)
    else:
        mcp.run()
