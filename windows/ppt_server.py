# -*- coding: utf-8 -*-
"""
ppt-live – MCP server pro Claude Code, který pracuje s prezentacemi otevřenými v běžícím Microsoft PowerPointu
(Windows, COM). Změny se projeví okamžitě v otevřeném okně. Sdílí jádro s word-live (server.py ve stejné
složce): jméno agenta Claude<iniciály>, pravidla úkolů v komentářích, pozastavení z ikony Office-Live.

PowerPoint nemá sledované změny a úpravy přes COM nejdou spolehlivě vrátit přes Ctrl+Z. Každou úpravu agenta
proto zapíše do logu změn (state/ppt-log-<id prezentace>.json; id je ve značce prezentace OFFICELIVE_ID, takže
přežije uložení pod jiným jménem) a ppt_undo_last ji umí vrátit – u smazaného snímku z kopie prezentace pořízené
těsně před smazáním. Moderní komentáře podepisuje PowerPoint účtem uživatele – text agenta proto začíná „ClaudeXY:“.
"""
import json
import os
import re
import sys
import time
import uuid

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

__version__ = "2.4.2"
TRUE = -1                   # msoTrue
ID_TAG = "OFFICELIVE_ID"
BUSY_HRESULTS = (-2147418111, -2147417846, -2147188160)  # call rejected / retry later / PowerPoint zaneprázdněn
PH_TITLE = (1, 3)           # ppPlaceholderTitle, ppPlaceholderCenterTitle
PH_BODY = (2, 7)            # ppPlaceholderBody, ppPlaceholderObject
MAX_LOG = 200               # záznamů v logu jedné prezentace

mcp = FastMCP(
    "ppt-live",
    **W._version_kw(__version__),
    instructions=(
        "Nástroje pro práci s prezentacemi otevřenými v běžícím Microsoft PowerPointu. Postup: ppt_list_presentations "
        "→ ppt_overview / ppt_read_slide → úprava (ppt_set_text, ppt_replace_text, ppt_set_table_cell, ppt_set_notes, "
        "ppt_add_slide, ppt_delete_slide, ppt_move_slide). Prezentaci adresuj cestou (pole path) – název neuložené "
        "prezentace PowerPoint mění podle nadpisu. Snímky se adresují pořadím (1 = první), tvary názvem, "
        "pořadím na snímku nebo id:<číslo> z ppt_read_slide. Text tvaru: odstavce oddělené \\n, úroveň odrážky "
        "tabulátory na začátku řádku (\\t = 2. úroveň), **tučně**. PowerPoint nemá sledované změny: každá úprava se "
        "zapíše do logu a lze ji vrátit ppt_undo_last. Před přepsáním textu předej jeho dosavadní znění v `expect` – "
        "když ho mezitím někdo změnil, server zápis odmítne (načti znovu). Agent vystupuje jako Claude<iniciály "
        "uživatele> (pole agent v ppt_list_presentations); komentáře agenta začínají „ClaudeXY:“. Komentáře "
        "adresované jinému agentovi nezpracovávej, komentáře sám neuzavírej. Prezentaci neukládej, pokud o to "
        "uživatel výslovně nepožádá."),
)


# ---------------------------------------------------------------- pomocné

def tool(fn):
    """Registrace nástroje: chyby COM srozumitelně a jako ToolError (text se dostane k agentovi), zápis do
    state/server-errors.log."""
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
                msg = ("PPT_BUSY: PowerPoint teď nepřijímá příkazy (otevřený dialog, úprava textu v režimu, "
                       "prezentace se právě spouští). Zavřete dialog a zkuste to znovu.")
            elif isinstance(e, pythoncom.com_error):
                exc = e.excepinfo[2] if e.excepinfo and len(e.excepinfo) > 2 else None
                msg = f"PowerPoint: {exc or e.strerror}"
            W._log_error("ppt", fn.__name__, kw, e)
            raise ToolError(msg) from e
    return mcp.tool()(wrapper)


def _retry(fn, *a, **kw):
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
    W._gen_cache_heal()
    try:
        return _retry(win32com.client.GetActiveObject, "PowerPoint.Application")
    except pythoncom.com_error:
        raise RuntimeError(W._not_running("POWERPNT.EXE", "PowerPoint", "prezentaci", "PowerPointu"))


def _presentations(app) -> list:
    out = []
    for i in range(1, app.Presentations.Count + 1):
        p = app.Presentations.Item(i)
        try:
            if p.Windows.Count == 0 and not p.FullName.lower().endswith((".pptx", ".ppt", ".pptm", ".potx")):
                continue  # doplněk / skrytá prezentace bez okna
        except Exception:
            pass
        out.append(p)
    return out


def _pres(presentation: str = ""):
    app = _app()
    ps = _presentations(app)
    if not ps:
        raise RuntimeError("PowerPoint běží, ale nemá otevřenou žádnou prezentaci (úvodní obrazovka). "
                           "Otevři nebo vytvoř prezentaci a zkus to znovu.")
    if not presentation:
        try:
            return app, app.ActivePresentation
        except Exception:
            return app, ps[0]
    if presentation.isdigit() and 1 <= int(presentation) <= len(ps):
        return app, ps[int(presentation) - 1]
    key = presentation.lower()
    for p in ps:
        if key in (p.Name.lower(), p.FullName.lower()):
            return app, p
    for p in ps:
        if key in p.Name.lower():
            return app, p
    raise RuntimeError(f"Prezentace „{presentation}“ není otevřená. Otevřené: " + ", ".join(p.Name for p in ps))


def _slide(pres, slide: int):
    n = pres.Slides.Count
    if not 1 <= int(slide) <= n:
        raise RuntimeError(f"Snímek {slide} neexistuje – prezentace {pres.Name} má {n} snímků.")
    return pres.Slides.Item(int(slide))


def _shapes(slide) -> list:
    return [slide.Shapes.Item(i) for i in range(1, slide.Shapes.Count + 1)]


def _shape(slide, shape):
    """Tvar podle názvu, pořadí na snímku (1 = první) nebo id:<Shape.Id>."""
    s = str(shape).strip()
    shapes = _shapes(slide)
    if s.lower().startswith("id:") and s[3:].strip().isdigit():
        sid = int(s[3:])
        for sh in shapes:
            if sh.Id == sid:
                return sh
    elif s.isdigit() and 1 <= int(s) <= len(shapes):
        return shapes[int(s) - 1]
    for sh in shapes:
        if sh.Name.lower() == s.lower():
            return sh
    if s.lower() in ("title", "nadpis") and slide.Shapes.HasTitle:
        return slide.Shapes.Title
    raise RuntimeError(f"Tvar „{shape}“ na snímku {slide.SlideIndex} není. Tvary: "
                       + ", ".join(f"{i}={sh.Name} (id:{sh.Id})" for i, sh in enumerate(shapes, 1)))


def _has_text(sh) -> bool:
    try:
        return sh.HasTextFrame == TRUE
    except Exception:
        return False


def _clean(t: str) -> str:
    return (t or "").replace("\x0b", "\n").replace("\r", "\n").strip("\n")


def _paras(tr) -> list[dict]:
    out = []
    n = tr.Paragraphs().Count
    for i in range(1, n + 1):
        p = tr.Paragraphs(i)
        out.append({"text": p.Text.rstrip("\r").replace("\x0b", "\n"), "level": int(p.IndentLevel)})
    return out


def _para_text(paras: list[dict]) -> str:
    return "\n".join("\t" * (p.get("level", 1) - 1) + p["text"] for p in paras)


def _norm(t: str) -> str:
    return re.sub(r"\s+", " ", (t or "").replace("**", "")).strip()


def _check_expect(actual: str, expect, where: str):
    if expect is None:
        return
    if _norm(actual) != _norm(expect):
        raise RuntimeError(f"Text {where} se mezitím změnil (někdo v něm píše) – načti ho znovu a úpravu přizpůsob. "
                           f"Teď je tam: «{_clean(actual)[:400]}»")


def _parse(text: str, keep_levels: list[int] | None = None):
    """Vstup agenta → (odstavce, úrovně, tučné úseky). Tabulátory na začátku řádku = úroveň odrážky (bez nich se
    ponechá úroveň odstavce na stejném místě), **tučně** se převede na formát."""
    lines = (text or "").replace("\r\n", "\n").split("\n")
    paras, levels = [], []
    for i, ln in enumerate(lines):
        m = re.match(r"^(\t+)", ln)
        if m:
            levels.append(min(9, len(m.group(1)) + 1))
            ln = ln[len(m.group(1)):]
        else:
            levels.append(keep_levels[i] if keep_levels and i < len(keep_levels) else 1)
        paras.append(ln)
    full, bold, pos = [], [], 0
    for k, p in enumerate(paras):
        plain, j = "", 0
        for part in re.split(r"(\*\*.+?\*\*)", p):
            if part.startswith("**") and part.endswith("**") and len(part) > 4:
                inner = part[2:-2]
                bold.append((pos + len(plain) + 1, len(inner)))  # Characters() je od 1
                plain += inner
            else:
                plain += part
        full.append(plain)
        pos += len(plain) + 1  # + oddělovač odstavce \r
    return full, levels, bold


def _write(tr, text: str, keep_levels=None):
    paras, levels, bold = _parse(text, keep_levels)
    tr.Text = "\r".join(paras)
    if bold:  # jen když agent tučné písmo vyznačil – jinak zůstane formát textu / šablony (tučné nadpisy)
        tr.Font.Bold = 0
    for i, lvl in enumerate(levels, 1):
        try:
            if i <= tr.Paragraphs().Count:
                tr.Paragraphs(i).IndentLevel = lvl
        except Exception:
            pass
    for start, length in bold:
        try:
            tr.Characters(start, length).Font.Bold = TRUE
        except Exception:
            pass


def _owner(app) -> str:
    name = (W._config().get("user_name") or "").strip()
    if not name:
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Office\Common\UserInfo") as k:
                name = (winreg.QueryValueEx(k, "UserName")[0] or "").strip()
        except Exception:
            name = ""
    return name or os.environ.get("USERNAME", "uživatel")


def _agent(app) -> str:
    fixed = (W._config().get("agent_name") or "").strip()
    return fixed or W._prefix() + (W._initials(_owner(app)) or "X")


def _activity(name: str):
    """Ikona Office-Live ukáže „agent pracuje: <prezentace>“."""
    try:
        W._write_json(W._state_path(f"activity-{os.getpid()}.json"),
                      {"pid": os.getpid(), "t": time.time(), "tool": "ppt", "doc": name,
                       "mode": os.environ.get("WORD_LIVE_ROLE") or "interactive"})
    except Exception:
        pass


def _check_paused():
    if os.path.exists(W.PAUSE_FLAG):
        raise RuntimeError("Úpravy jsou pozastavené uživatelem (ikona Office-Live → Pozastavit všechny úpravy) – "
                           "čtení funguje, zápis ne. Pokračovat lze po obnovení v ikoně.")


def _shape_info(sh, i: int | None = None, full: bool = True) -> dict:
    d = {"shape": i, "id": sh.Id, "name": sh.Name}
    try:
        if sh.Type == 14:  # msoPlaceholder
            d["placeholder"] = {1: "title", 3: "title", 2: "body", 7: "object", 4: "subtitle",
                                13: "slide_number", 15: "footer", 16: "date"}.get(sh.PlaceholderFormat.Type,
                                                                                     sh.PlaceholderFormat.Type)
    except Exception:
        pass
    if full:
        d["box"] = [round(sh.Left), round(sh.Top), round(sh.Width), round(sh.Height)]
    try:
        if sh.HasTable == TRUE:
            t = sh.Table
            d["table"] = [[_clean(t.Cell(r, c).Shape.TextFrame.TextRange.Text) for c in range(1, t.Columns.Count + 1)]
                          for r in range(1, t.Rows.Count + 1)]
            return d
    except Exception:
        pass
    try:
        if sh.Type == 6:  # msoGroup
            d["group"] = [_shape_info(sh.GroupItems.Item(j), None, False) for j in range(1, sh.GroupItems.Count + 1)]
            return d
    except Exception:
        pass
    if _has_text(sh) and sh.TextFrame.HasText:
        paras = _paras(sh.TextFrame.TextRange)
        d["text"] = _para_text(paras)
        if any(p["level"] > 1 for p in paras):
            d["levels"] = [p["level"] for p in paras]
    elif not _has_text(sh):
        try:
            d["kind"] = {13: "picture", 3: "chart", 24: "graphic", 1: "autoshape", 7: "embedded",
                         16: "media", 28: "graphic"}.get(sh.Type, f"type {sh.Type}")
        except Exception:
            pass
    return d


def _notes_shape(slide):
    try:
        shapes = slide.NotesPage.Shapes
        for i in range(1, shapes.Placeholders.Count + 1):
            ph = shapes.Placeholders.Item(i)
            if ph.PlaceholderFormat.Type == 2:  # ppPlaceholderBody
                return ph
    except Exception:
        pass
    return None


def _notes(slide) -> str:
    ph = _notes_shape(slide)
    try:
        return _clean(ph.TextFrame.TextRange.Text) if ph is not None else ""
    except Exception:
        return ""


def _title(slide) -> str:
    try:
        if slide.Shapes.HasTitle:
            return _clean(slide.Shapes.Title.TextFrame.TextRange.Text)
    except Exception:
        pass
    return ""


# ---------------------------------------------------------------- log změn

def _pres_id(pres) -> str:
    try:
        v = pres.Tags.Item(ID_TAG)
        if v:
            return v
    except Exception:
        pass
    v = uuid.uuid4().hex[:12]
    try:
        pres.Tags.Add(ID_TAG, v)
    except Exception:
        return re.sub(r"[^\w.-]+", "_", pres.FullName)[-60:]
    return v


def _log_path(pres) -> str:
    return W._state_path(f"ppt-log-{_pres_id(pres)}.json")


def _log(pres, agent: str, action: str, slide, note: str, data: dict) -> int:
    path = _log_path(pres)
    entries = W._read_json(path) or []
    entries.append({"time": time.strftime("%Y-%m-%d %H:%M:%S"), "agent": agent, "action": action,
                    "presentation": pres.FullName, "slide": slide, "note": note, "state": "provedeno",
                    "data": data})
    W._write_json(path, entries[-MAX_LOG:])
    return len(entries)


def _by_id(pres, slide_id: int):
    try:
        return pres.Slides.FindBySlideID(int(slide_id))
    except Exception:
        raise RuntimeError("Snímek z logu už v prezentaci není (smazaný?) – úpravu nelze vrátit.")


def _shape_by_id(slide, shape_id: int):
    for sh in _shapes(slide):
        if sh.Id == int(shape_id):
            return sh
    raise RuntimeError("Tvar z logu už na snímku není – úpravu nelze vrátit.")


def _text_target(slide, shape, row=None, column=None):
    """TextRange tvaru (nebo buňky tabulky) a popis místa."""
    sh = _shape(slide, shape)
    if row is not None:
        if sh.HasTable != TRUE:
            raise RuntimeError(f"Tvar {sh.Name} není tabulka.")
        t = sh.Table
        if not (1 <= row <= t.Rows.Count and 1 <= column <= t.Columns.Count):
            raise RuntimeError(f"Tabulka {sh.Name} má {t.Rows.Count}×{t.Columns.Count} buněk.")
        return sh, t.Cell(row, column).Shape.TextFrame.TextRange, f"buňky [{row},{column}] tabulky {sh.Name}"
    if not _has_text(sh):
        raise RuntimeError(f"Tvar {sh.Name} nemá text (obrázek, graf …).")
    return sh, sh.TextFrame.TextRange, f"tvaru {sh.Name}"


# ---------------------------------------------------------------- nástroje: čtení

@tool
def ppt_list_presentations() -> list[dict]:
    """Otevřené prezentace: název, cesta, počet snímků, uložení, aktivní snímek a jméno agenta."""
    app = _app()
    out = []
    agent = _agent(app)
    try:
        active = app.ActivePresentation.FullName
    except Exception:
        active = ""
    for i, p in enumerate(_presentations(app), 1):
        d = {"presentation": i, "name": p.Name, "path": p.FullName, "slides": p.Slides.Count,
             "saved": p.Saved == TRUE, "active": p.FullName == active, "agent": agent}
        try:
            if p.Windows.Count:
                d["current_slide"] = p.Windows.Item(1).View.Slide.SlideIndex
        except Exception:
            pass
        try:
            d["read_only"] = p.ReadOnly == TRUE
        except Exception:
            pass
        out.append(d)
    return out


@tool
def ppt_overview(presentation: str = "") -> dict:
    """Přehled prezentace: snímky (pořadí, nadpis, rozložení, počet tvarů, poznámky, komentáře, skrytý),
    dostupná rozložení pro ppt_add_slide a rozměr snímku."""
    app, pres = _pres(presentation)
    slides = []
    for i in range(1, pres.Slides.Count + 1):
        s = pres.Slides.Item(i)
        d = {"slide": i, "id": s.SlideID, "title": _title(s)[:120], "layout": s.CustomLayout.Name,
             "shapes": s.Shapes.Count}
        n = _notes(s)
        if n:
            d["notes"] = n[:120]
        try:
            if s.Comments.Count:
                d["comments"] = s.Comments.Count
        except Exception:
            pass
        try:
            if s.SlideShowTransition.Hidden == TRUE:
                d["hidden"] = True
        except Exception:
            pass
        slides.append(d)
    layouts = []
    try:
        cl = pres.SlideMaster.CustomLayouts
        layouts = [cl.Item(i).Name for i in range(1, cl.Count + 1)]
    except Exception:
        pass
    return {"name": pres.Name, "path": pres.FullName, "slides": slides, "layouts": layouts,
            "size": [round(pres.PageSetup.SlideWidth), round(pres.PageSetup.SlideHeight)], "agent": _agent(app)}


@tool
def ppt_read_slide(slide: int, presentation: str = "", include_notes: bool = True) -> dict:
    """Obsah snímku: tvary (pořadí, id, název, zástupný symbol, poloha [x, y, šířka, výška] v bodech, text s
    úrovněmi odrážek jako tabulátory, tabulky, skupiny, obrázky) a poznámky řečníka."""
    app, pres = _pres(presentation)
    s = _slide(pres, slide)
    out = {"slide": s.SlideIndex, "id": s.SlideID, "layout": s.CustomLayout.Name, "title": _title(s),
           "shapes": [_shape_info(sh, i) for i, sh in enumerate(_shapes(s), 1)]}
    if include_notes:
        out["notes"] = _notes(s)
    return out


@tool
def ppt_find(text: str, presentation: str = "", match_case: bool = False, max_hits: int = 50) -> list[dict]:
    """Najde text v tvarech, tabulkách a poznámkách všech snímků."""
    app, pres = _pres(presentation)
    needle = text if match_case else text.lower()
    hits = []

    def hit(s, where, t):
        hay = t if match_case else t.lower()
        k = hay.find(needle)
        if k >= 0 and len(hits) < max_hits:
            hits.append({"slide": s.SlideIndex, **where, "context": _clean(t[max(0, k - 60):k + len(text) + 60])})

    for i in range(1, pres.Slides.Count + 1):
        s = pres.Slides.Item(i)
        for j, sh in enumerate(_shapes(s), 1):
            try:
                if sh.HasTable == TRUE:
                    t = sh.Table
                    for r in range(1, t.Rows.Count + 1):
                        for c in range(1, t.Columns.Count + 1):
                            hit(s, {"shape": j, "name": sh.Name, "cell": [r, c]},
                                t.Cell(r, c).Shape.TextFrame.TextRange.Text)
                    continue
            except Exception:
                pass
            if _has_text(sh):
                hit(s, {"shape": j, "name": sh.Name}, sh.TextFrame.TextRange.Text)
        n = _notes(s)
        if n:
            hit(s, {"notes": True}, n)
    return hits


@tool
def ppt_get_selection(presentation: str = "") -> dict:
    """Co má uživatel v PowerPointu právě vybrané: aktuální snímek, vybrané snímky / tvary / text."""
    app, pres = _pres(presentation)
    out = {"presentation": pres.Name}
    try:
        win = app.ActiveWindow
        try:
            out["slide"] = win.View.Slide.SlideIndex
        except Exception:
            pass
        sel = win.Selection
        out["type"] = {0: "none", 1: "slides", 2: "shapes", 3: "text"}.get(sel.Type, sel.Type)
        if sel.Type == 1:
            out["slides"] = [sel.SlideRange.Item(i).SlideIndex for i in range(1, sel.SlideRange.Count + 1)]
        if sel.Type in (2, 3):
            out["shapes"] = [sel.ShapeRange.Item(i).Name for i in range(1, sel.ShapeRange.Count + 1)]
        if sel.Type == 3:
            out["text"] = _clean(sel.TextRange.Text)[:2000]
    except Exception:
        out["type"] = "none"
    return out


# ---------------------------------------------------------------- nástroje: úpravy

@tool
def ppt_set_text(slide: int, shape: str, text: str, presentation: str = "", expect: str | None = None,
                 note: str = "") -> dict:
    """Nahradí text tvaru (zástupný symbol, textové pole). Odstavce oddělené \\n, úroveň odrážky tabulátory na
    začátku řádku (bez nich zůstane úroveň odstavce na stejném místě), **tučně**. Dosavadní text tvaru předej
    v `expect` (z ppt_read_slide). Úprava se zapíše do logu (ppt_undo_last)."""
    _check_paused()
    app, pres = _pres(presentation)
    s = _slide(pres, slide)
    sh, tr, where = _text_target(s, shape)
    old = _paras(tr) if tr.Text else []
    _check_expect(_para_text(old), expect, where)
    _activity(pres.Name)
    _write(tr, text, [p["level"] for p in old])
    new = _paras(tr)
    _log(pres, _agent(app), "text", s.SlideIndex, note or where,
         {"type": "text", "slide_id": s.SlideID, "shape_id": sh.Id, "old": old, "new": new})
    return {"slide": s.SlideIndex, "shape": sh.Name, "id": sh.Id, "text": _para_text(new)}


@tool
def ppt_set_table_cell(slide: int, shape: str, row: int, column: int, text: str, presentation: str = "",
                       expect: str | None = None) -> dict:
    """Zapíše text do buňky tabulky na snímku (řádek, sloupec od 1). Dosavadní text předej v `expect`."""
    _check_paused()
    app, pres = _pres(presentation)
    s = _slide(pres, slide)
    sh, tr, where = _text_target(s, shape, row, column)
    old = _paras(tr) if tr.Text else []
    _check_expect(_para_text(old), expect, where)
    _activity(pres.Name)
    _write(tr, text, [p["level"] for p in old])
    _log(pres, _agent(app), "table_cell", s.SlideIndex, where,
         {"type": "cell", "slide_id": s.SlideID, "shape_id": sh.Id, "row": row, "column": column,
          "old": old, "new": _paras(tr)})
    return {"slide": s.SlideIndex, "shape": sh.Name, "cell": [row, column], "text": _clean(tr.Text)}


@tool
def ppt_set_notes(slide: int, text: str, presentation: str = "", expect: str | None = None) -> dict:
    """Nahradí poznámky řečníka snímku. Dosavadní poznámky předej v `expect`."""
    _check_paused()
    app, pres = _pres(presentation)
    s = _slide(pres, slide)
    ph = _notes_shape(s)
    if ph is None:
        raise RuntimeError(f"Snímek {slide} nemá pole pro poznámky.")
    tr = ph.TextFrame.TextRange
    old = _clean(tr.Text)
    _check_expect(old, expect, f"poznámek snímku {slide}")
    _activity(pres.Name)
    tr.Text = (text or "").replace("\r\n", "\n").replace("\n", "\r")
    _log(pres, _agent(app), "notes", s.SlideIndex, f"poznámky snímku {slide}",
         {"type": "notes", "slide_id": s.SlideID, "old": old, "new": _clean(tr.Text)})
    return {"slide": s.SlideIndex, "notes": _clean(tr.Text)}


@tool
def ppt_replace_text(find: str, replace: str, presentation: str = "", slide: int = 0, match_case: bool = False,
                     whole_words: bool = False) -> dict:
    """Nahradí text ve všech tvarech a tabulkách prezentace (nebo jen na snímku `slide`). Formát okolního textu
    zůstane. Úprava se zapíše do logu (ppt_undo_last vrátí všechna nahrazení najednou)."""
    _check_paused()
    if not find:
        raise RuntimeError("Prázdný hledaný text.")
    app, pres = _pres(presentation)
    slides = [_slide(pres, slide)] if slide else [pres.Slides.Item(i) for i in range(1, pres.Slides.Count + 1)]
    changes, count = [], 0
    _activity(pres.Name)

    def do(s, sh, tr, rc=None):
        nonlocal count
        if (find if match_case else find.lower()) not in (tr.Text if match_case else tr.Text.lower()):
            return
        old = _paras(tr)
        after, n = 0, 0
        while n < 500:
            r = tr.Replace(find, replace, after, TRUE if match_case else 0, TRUE if whole_words else 0)
            if r is None:
                break
            n += 1
            after = r.Start + r.Length - 1
        if n:
            count += n
            changes.append({"slide_id": s.SlideID, "shape_id": sh.Id, "cell": rc, "old": old, "new": _paras(tr)})

    for s in slides:
        for sh in _shapes(s):
            try:
                if sh.HasTable == TRUE:
                    t = sh.Table
                    for r in range(1, t.Rows.Count + 1):
                        for c in range(1, t.Columns.Count + 1):
                            do(s, sh, t.Cell(r, c).Shape.TextFrame.TextRange, [r, c])
                    continue
            except Exception:
                pass
            if _has_text(sh) and sh.TextFrame.HasText:
                do(s, sh, sh.TextFrame.TextRange)
    if changes:
        _log(pres, _agent(app), "replace", slide or None, f"„{find}“ → „{replace}“ ({count}×)",
             {"type": "replace", "changes": changes})
    return {"replaced": count, "shapes": len(changes)}


@tool
def ppt_add_slide(after: int, title: str = "", body: str = "", layout: str = "", presentation: str = "",
                  notes: str = "") -> dict:
    """Vloží nový snímek za snímek `after` (0 = na začátek). Rozložení `layout` podle názvu z ppt_overview
    (např. „Nadpis a obsah“) nebo pořadí; bez něj stejné jako snímek `after` (za úvodním snímkem druhé rozložení).
    Vyplní nadpis, obsah (odstavce \\n, úrovně tabulátory, **tučně**) a poznámky."""
    _check_paused()
    app, pres = _pres(presentation)
    n = pres.Slides.Count
    if not 0 <= after <= n:
        raise RuntimeError(f"after musí být 0–{n}.")
    ref = pres.Slides.Item(after if after else 1) if n else None
    try:
        layouts = ref.Design.SlideMaster.CustomLayouts if ref is not None else pres.SlideMaster.CustomLayouts
    except Exception:
        layouts = pres.SlideMaster.CustomLayouts
    names = [layouts.Item(i).Name for i in range(1, layouts.Count + 1)]
    if layout:
        if layout.isdigit() and 1 <= int(layout) <= len(names):
            cl = layouts.Item(int(layout))
        else:
            k = next((i for i, nm in enumerate(names, 1) if nm.lower() == layout.lower()), None) or \
                next((i for i, nm in enumerate(names, 1) if layout.lower() in nm.lower()), None)
            if not k:
                raise RuntimeError(f"Rozložení „{layout}“ není. Dostupná: " + ", ".join(names))
            cl = layouts.Item(k)
    elif ref is not None and after and ref.CustomLayout.Index != 1:
        cl = ref.CustomLayout
    else:
        cl = layouts.Item(min(2, layouts.Count))
    _activity(pres.Name)
    s = pres.Slides.AddSlide(after + 1, cl)
    filled = []
    for sh in _shapes(s):
        try:
            t = sh.PlaceholderFormat.Type
        except Exception:
            continue
        if title and t in PH_TITLE and "title" not in filled:
            _write(sh.TextFrame.TextRange, title)
            filled.append("title")
        elif body and t in PH_BODY and "body" not in filled:
            _write(sh.TextFrame.TextRange, body)
            filled.append("body")
    if notes:
        ph = _notes_shape(s)
        if ph is not None:
            ph.TextFrame.TextRange.Text = notes.replace("\n", "\r")
    warn = []
    if title and "title" not in filled:
        warn.append("rozložení nemá nadpis")
    if body and "body" not in filled:
        warn.append("rozložení nemá pole pro obsah – použij jiné rozložení nebo ppt_set_text")
    _log(pres, _agent(app), "add_slide", s.SlideIndex, title[:80], {"type": "add", "slide_id": s.SlideID})
    out = {"slide": s.SlideIndex, "id": s.SlideID, "layout": cl.Name}
    if warn:
        out["warning"] = "; ".join(warn)
    return out


@tool
def ppt_delete_slide(slide: int, presentation: str = "", note: str = "") -> dict:
    """Smaže snímek. Předtím uloží kopii prezentace (state/ppt-undo), z níž ppt_undo_last snímek vrátí."""
    _check_paused()
    app, pres = _pres(presentation)
    s = _slide(pres, slide)
    fname = f"{_pres_id(pres)}-{time.strftime('%Y%m%d-%H%M%S')}-{s.SlideID}.pptx"
    _activity(pres.Name)
    backup = None
    # záloha pro vrácení; SaveCopyAs do některých složek (synchronizovaných se SharePointem) tiše neuloží nic
    for d in (W._state_path("ppt-undo"), os.path.join(os.environ.get("TEMP", W.STATE), "office-live-ppt-undo")):
        try:
            os.makedirs(d, exist_ok=True)
            pres.SaveCopyAs(os.path.join(d, fname))
            if os.path.exists(os.path.join(d, fname)):
                backup = os.path.join(d, fname)
                break
        except Exception:
            pass
    if not backup:
        raise RuntimeError("Zálohu prezentace pro vrácení se nepodařilo uložit – snímek jsem nesmazal.")
    title = _title(s)
    idx = s.SlideIndex
    s.Delete()
    _log(pres, _agent(app), "delete_slide", idx, note or title[:80],
         {"type": "delete", "index": idx, "backup": backup, "title": title})
    return {"deleted": idx, "title": title, "slides": pres.Slides.Count}


@tool
def ppt_move_slide(slide: int, to: int, presentation: str = "") -> dict:
    """Přesune snímek na pozici `to`."""
    _check_paused()
    app, pres = _pres(presentation)
    s = _slide(pres, slide)
    if not 1 <= to <= pres.Slides.Count:
        raise RuntimeError(f"to musí být 1–{pres.Slides.Count}.")
    _activity(pres.Name)
    s.MoveTo(to)
    _log(pres, _agent(app), "move_slide", to, f"snímek {slide} → {to}",
         {"type": "move", "slide_id": s.SlideID, "from": slide, "to": to})
    return {"slide": s.SlideIndex, "id": s.SlideID}


@tool
def ppt_undo_last(presentation: str = "", force: bool = False) -> dict:
    """Vrátí poslední úpravu tohoto agenta z logu (text, buňka, poznámky, nahrazení, nový / smazaný / přesunutý
    snímek). Když místo mezitím změnil někdo jiný, vrácení odmítne (force=True vrátí i tak). U textu se vrátí
    znění a úrovně odrážek; zvláštní formát jednotlivých slov (barvy, odkazy) se nevrací."""
    _check_paused()
    app, pres = _pres(presentation)
    agent = _agent(app)
    path = _log_path(pres)
    entries = W._read_json(path) or []
    for e in reversed(entries):
        if e.get("agent") != agent or e.get("state") != "provedeno":
            continue
        d, kind = e["data"], e["data"].get("type")
        _activity(pres.Name)

        def restore(tr, old, new):
            if not force and _norm(_para_text(_paras(tr))) != _norm(_para_text(new)):
                raise RuntimeError("Text se od úpravy agenta změnil – vrácení by přepsalo cizí práci. "
                                   "Zkontrolujte ho, případně použijte force=True.")
            _write(tr, _para_text(old))

        if kind in ("text", "cell"):
            s = _by_id(pres, d["slide_id"])
            sh = _shape_by_id(s, d["shape_id"])
            tr = sh.Table.Cell(d["row"], d["column"]).Shape.TextFrame.TextRange if kind == "cell" \
                else sh.TextFrame.TextRange
            restore(tr, d["old"], d["new"])
        elif kind == "replace":
            for c in d["changes"]:
                s = _by_id(pres, c["slide_id"])
                sh = _shape_by_id(s, c["shape_id"])
                tr = sh.Table.Cell(*c["cell"]).Shape.TextFrame.TextRange if c.get("cell") else sh.TextFrame.TextRange
                restore(tr, c["old"], c["new"])
        elif kind == "notes":
            s = _by_id(pres, d["slide_id"])
            tr = _notes_shape(s).TextFrame.TextRange
            if not force and _norm(tr.Text) != _norm(d["new"]):
                raise RuntimeError("Poznámky se od úpravy agenta změnily – použijte force=True.")
            tr.Text = d["old"].replace("\n", "\r")
        elif kind == "add":
            s = _by_id(pres, d["slide_id"])
            s.Delete()
        elif kind == "delete":
            if not os.path.exists(d["backup"]):
                raise RuntimeError("Záložní kopie se smazaným snímkem už neexistuje.")
            idx = min(d["index"], pres.Slides.Count + 1)
            pres.Slides.InsertFromFile(d["backup"], idx - 1, d["index"], d["index"])
        elif kind == "move":
            s = _by_id(pres, d["slide_id"])
            s.MoveTo(min(d["from"], pres.Slides.Count))
        else:
            raise RuntimeError(f"Neznámý typ úpravy v logu: {kind}")
        e["state"] = f"vráceno {time.strftime('%H:%M:%S')}"
        W._write_json(path, entries)
        return {"undone": {k: e.get(k) for k in ("time", "action", "slide", "note")}}
    raise RuntimeError(f"V logu prezentace není žádná úprava agenta {agent}, kterou by šlo vrátit.")


@tool
def ppt_list_changes(presentation: str = "", limit: int = 30) -> list[dict]:
    """Log úprav agentů v prezentaci (nejnovější poslední): čas, agent, akce, snímek, popis, stav."""
    app, pres = _pres(presentation)
    entries = W._read_json(_log_path(pres)) or []
    return [{k: e.get(k) for k in ("time", "agent", "action", "slide", "note", "state")} for e in entries[-limit:]]


# ---------------------------------------------------------------- komentáře a úkoly

def _msgs(c) -> list[dict]:
    def one(x):
        return {"author": x.Author, "text": x.Text, "date": str(x.DateTime)[:16]}
    msgs = [one(c)]
    try:
        for j in range(1, c.Replies.Count + 1):
            msgs.append(one(c.Replies.Item(j)))
    except Exception:
        pass
    return msgs


def _comment(pres, slide: int, comment: int, comment_text: str = ""):
    s = _slide(pres, slide)
    n = s.Comments.Count
    if comment_text:  # přednost má shoda textu (pořadí se mění, když někdo přidá / smaže komentář)
        for i in range(1, n + 1):
            if _norm(s.Comments.Item(i).Text).startswith(_norm(comment_text)[:40]):
                return s, s.Comments.Item(i), i
    if not 1 <= comment <= n:
        raise RuntimeError(f"Na snímku {slide} je {n} komentářů.")
    return s, s.Comments.Item(comment), comment


def _sign(agent: str, text: str) -> str:
    """PowerPoint podepisuje komentáře účtem uživatele – text agenta proto nese jméno („✅ ClaudeMS: …“)."""
    t = text.strip()
    if re.match(rf"^\W*\s*{re.escape(agent)}:", t):
        return t
    m = re.match(r"^([⏳✅❌✋❓]️?)\s*(.*)$", t, re.S)
    return f"{m.group(1)} {agent}: {m.group(2)}" if m else f"{agent}: {t}"


def _add_comment(coll, left, top, author, initials, text):
    try:  # moderní komentáře (Microsoft 365)
        return coll.Add2(left, top, author, initials, text, "", "")
    except Exception:
        return coll.Add(left, top, author, initials, text)


@tool
def ppt_list_comments(presentation: str = "", slide: int = 0) -> list[dict]:
    """Komentáře v prezentaci (nebo na snímku): snímek, pořadí komentáře, autor, text, odpovědi."""
    app, pres = _pres(presentation)
    slides = [_slide(pres, slide)] if slide else [pres.Slides.Item(i) for i in range(1, pres.Slides.Count + 1)]
    out = []
    for s in slides:
        for i in range(1, s.Comments.Count + 1):
            msgs = _msgs(s.Comments.Item(i))
            out.append({"slide": s.SlideIndex, "comment": i, "author": msgs[0]["author"], "text": msgs[0]["text"],
                        "replies": msgs[1:]})
    return out


@tool
def ppt_add_comment(slide: int, text: str, presentation: str = "", shape: str = "") -> dict:
    """Přidá komentář na snímek (u tvaru `shape`, jinak vlevo nahoře). Text se podepíše jménem agenta."""
    _check_paused()
    app, pres = _pres(presentation)
    s = _slide(pres, slide)
    left = top = 10
    if shape:
        sh = _shape(s, shape)
        left, top = sh.Left, sh.Top
    agent = _agent(app)
    _activity(pres.Name)
    _add_comment(s.Comments, left, top, agent, agent[-2:], _sign(agent, text))
    return {"slide": s.SlideIndex, "comment": s.Comments.Count, "agent": agent}


@tool
def ppt_reply_comment(slide: int, comment: int, text: str, presentation: str = "", comment_text: str = "") -> dict:
    """Odpoví do vlákna komentáře (snímek, pořadí komentáře z ppt_list_comments; comment_text = začátek textu
    komentáře pro jistotu). U úkolů začínejte značkou ⏳ / ✅ / ❓ / ❌. Komentář agent nikdy neuzavírá."""
    _check_paused()
    app, pres = _pres(presentation)
    s, c, i = _comment(pres, slide, comment, comment_text)
    agent = _agent(app)
    _activity(pres.Name)
    _add_comment(c.Replies, c.Left, c.Top, agent, agent[-2:], _sign(agent, text))
    return {"slide": s.SlideIndex, "comment": i, "replies": c.Replies.Count}


@tool
def ppt_list_tasks(presentation: str = "") -> list[dict]:
    """Úkoly pro agenta v komentářích: vlákna, kde vlastník (nebo kolega) zmiňuje @Claude<iniciály> / @Claude.
    Stejná pravidla jako ve Wordu: úkol od kolegy čeká na „@agent ok“ vlastníka, pokračování ve vlákně
    (bez @) navazuje, agent komentář neuzavírá. status: new / needs_approval / in_progress / waiting_approval."""
    app = _app()
    agent, owner = _agent(app), _owner(app)
    ps = [_pres(presentation)[1]] if presentation else _presentations(app)
    out = []
    for p in ps:
        for k in range(1, p.Slides.Count + 1):
            s = p.Slides.Item(k)
            for i in range(1, s.Comments.Count + 1):
                msgs = _msgs(s.Comments.Item(i))
                state, j = W._task_state(msgs, agent, owner)
                if state is None:
                    continue
                req = msgs[j]
                out.append({"presentation": p.Name, "path": p.FullName, "slide": k, "slide_id": s.SlideID,
                            "comment": i, "comment_text": msgs[0]["text"][:80], "status": state,
                            "requested_by": req["author"], "request": req["text"], "thread": msgs,
                            "agent": agent, "owner": owner, "slide_title": _title(s)[:120]})
    return out


@tool
def ppt_save(presentation: str = "") -> dict:
    """Uloží prezentaci (jen na výslovný pokyn uživatele)."""
    _check_paused()
    app, pres = _pres(presentation)
    pres.Save()
    return {"saved": pres.FullName}


if __name__ == "__main__":
    if "--http" in sys.argv:  # pro vzdálený Claude Code přes SSH tunel (spouští ikona Office-Live)
        W._run_http(int(sys.argv[sys.argv.index("--http") + 1]), mcp)
    else:
        mcp.run()
