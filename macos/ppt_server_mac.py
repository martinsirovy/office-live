# -*- coding: utf-8 -*-
"""
ppt-live (macOS) – MCP server pro Claude Code, který pracuje s prezentacemi otevřenými v Microsoft PowerPointu pro
Mac přes AppleScript (osascript). Stejné názvy nástrojů a parametry jako verze pro Windows (ppt_server.py), sdílí
jádro s word-live pro Mac (server_mac.py): jméno agenta Claude<iniciály>, pozastavení z ikony Office-Live.

PowerPoint nemá sledované změny: každou úpravu agenta server zapíše do logu změn (state/ppt-log-<prezentace>.json)
a ppt_undo_last ji umí vrátit.

Rozdíly proti Windows (omezení AppleScriptu PowerPointu pro Mac):
- komentáře AppleScript nezpřístupňuje → nástroje ppt_*_comment(s) a ppt_list_tasks na Macu nejsou,
- tvary nemají id → adresují se pořadím na snímku nebo názvem (log si pamatuje obojí a před vrácením ověří název),
- vlastní rozložení (názvy z předlohy) nejdou vypsat ani použít → ppt_add_slide bere vestavěná rozložení
  (Úvodní snímek, Nadpis a obsah, Pouze nadpis, Prázdný, Dva obsahy, Záhlaví oddílu, Porovnání …),
- smazaný snímek vrátí ppt_undo_last jako nový snímek se stejným rozložením, texty zástupných symbolů a poznámkami
  (obrázky, grafy a volné tvary se nevrátí – na to server při mazání upozorní).
Pasti AppleScriptu (PowerPoint 16.115, macOS 27): krátké názvy proměnných (out, x …) kolidují se slovníkem → všude
předpona wl_; `whose slide ID is …` nefunguje (hledá se smyčkou); `duplicate` snímku nefunguje.
"""
import json
import os
import re
import subprocess
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import server_mac as W  # sdílené jádro word-live pro Mac: _config, _initials, _owner, stav, pozastavení

try:  # mcp >= 2
    from mcp.server.mcpserver import MCPServer as FastMCP
    from mcp.server.mcpserver.exceptions import ToolError
except ImportError:  # mcp 1.x
    from mcp.server.fastmcp import FastMCP
    from mcp.server.fastmcp.exceptions import ToolError

__version__ = "2.3.1"
MAX_LOG = 200
US, RS, GS, FS = "\x1f", "\x1e", "\x1d", "\x1c"

# vestavěná rozložení: název pro agenta → výčet AppleScriptu (bez „slide layout “)
LAYOUTS = [
    ("Úvodní snímek", "Title Slide", "title slide"),
    ("Nadpis a obsah", "Title and Content", "text slide"),
    ("Záhlaví oddílu", "Section Header", "section header"),
    ("Dva obsahy", "Two Content", "two column text"),
    ("Porovnání", "Comparison", "comparison"),
    ("Pouze nadpis", "Title Only", "title only"),
    ("Prázdný", "Blank", "blank"),
    ("Obsah s titulkem", "Content with Caption", "content with caption"),
    ("Obrázek s titulkem", "Picture with Caption", "picture with caption"),
    ("Objekt", "Object", "object"),
    ("Tabulka", "Table", "table"),
]
ENUM_NAME = {e: cz for cz, _, e in LAYOUTS}
PH_TITLE = ("title placeholder", "center title placeholder", "vertical title placeholder")
PH_BODY = ("body placeholder", "object placeholder", "vertical body placeholder", "vertical object placeholder")


def _version_kw() -> dict:
    import inspect
    try:
        return {"version": __version__} if "version" in inspect.signature(FastMCP.__init__).parameters else {}
    except (TypeError, ValueError):
        return {}


mcp = FastMCP(
    "ppt-live",
    **_version_kw(),
    instructions=(
        "Nástroje pro práci s prezentacemi otevřenými v Microsoft PowerPointu pro Mac. Postup: ppt_list_presentations "
        "→ ppt_overview / ppt_read_slide → úprava (ppt_set_text, ppt_replace_text, ppt_set_table_cell, ppt_set_notes, "
        "ppt_add_slide, ppt_delete_slide, ppt_move_slide). Snímky se adresují pořadím (1 = první), tvary pořadím na "
        "snímku nebo názvem z ppt_read_slide (na Macu tvary nemají id). Text tvaru: odstavce oddělené \\n, úroveň "
        "odrážky tabulátory na začátku řádku (\\t = 2. úroveň), **tučně**. PowerPoint nemá sledované změny: každá "
        "úprava se zapíše do logu a lze ji vrátit ppt_undo_last. Před přepsáním textu předej jeho dosavadní znění "
        "v `expect` – když ho mezitím někdo změnil, server zápis odmítne (načti znovu). Komentáře v PowerPointu pro "
        "Mac AppleScript nezpřístupňuje – úkoly v komentářích tu nejsou. Agent vystupuje jako Claude<iniciály "
        "uživatele> (pole agent v ppt_list_presentations). Prezentaci neukládej, pokud o to uživatel výslovně "
        "nepožádá."),
)


# ---------------------------------------------------------------- AppleScript

HEAD = r'''
on run argv
  set wlUS to character id 31
  set wlRS to character id 30
  set wlGS to character id 29
  set wlFS to character id 28
  if application "Microsoft PowerPoint" is not running then error "PPT_NOT_RUNNING"
  tell application "Microsoft PowerPoint"
    if (count of presentations) = 0 then error "PPT_NO_PRES"
    set wl_pName to item 1 of argv
    if wl_pName is "" then
      set wl_p to active presentation
    else
      set wl_p to presentation wl_pName
    end if
'''
TAIL = r'''
  end tell
end run

on wlJoin(wl_l, wl_d)
  set AppleScript's text item delimiters to wl_d
  set wl_s to wl_l as string
  set AppleScript's text item delimiters to ""
  return wl_s
end wlJoin

on wlSplit(wl_s, wl_d)
  set AppleScript's text item delimiters to wl_d
  set wl_l to text items of wl_s
  set AppleScript's text item delimiters to ""
  return wl_l
end wlSplit

-- odstavce textového rozsahu → „úroveň FS text“ oddělené GS
on wlParas(wl_tr)
  tell application "Microsoft PowerPoint"
    set wl_out to {}
    set wl_n to count of paragraphs of wl_tr
    repeat with wl_k from 1 to wl_n
      set wl_pp to paragraph wl_k of wl_tr
      set wl_t to content of wl_pp
      if wl_t is missing value then set wl_t to ""
      set end of wl_out to ((indent level of wl_pp) as string) & (character id 28) & wl_t
    end repeat
  end tell
  return my wlJoin(wl_out, character id 29)
end wlParas

on wlSlide(wl_p, wl_i)
  tell application "Microsoft PowerPoint"
    set wl_n to count of slides of wl_p
    if wl_i < 1 or wl_i > wl_n then error "PPT_NO_SLIDE " & wl_n
    return slide wl_i of wl_p
  end tell
end wlSlide

on wlNotesShape(wl_s)
  tell application "Microsoft PowerPoint"
    set wl_np to notes page of wl_s
    repeat with wl_k from 1 to count of shapes of wl_np
      set wl_sh to shape wl_k of wl_np
      try
        if (placeholder type of placeholder format of wl_sh) is placeholder type body placeholder then return wl_sh
      end try
    end repeat
  end tell
  return missing value
end wlNotesShape

-- cíl textu: kind = shape / cell / notes
on wlTarget(wl_s, wl_kind, wl_shi, wl_row, wl_col)
  tell application "Microsoft PowerPoint"
    if wl_kind is "notes" then
      set wl_ns to my wlNotesShape(wl_s)
      if wl_ns is missing value then error "PPT_NO_NOTES"
      return text range of text frame of wl_ns
    end if
    set wl_sh to shape wl_shi of wl_s
    if wl_kind is "cell" then
      set wl_c to get cell from (table object of wl_sh) row wl_row column wl_col
      return text range of text frame of (shape of wl_c)
    end if
    if not (has text frame of wl_sh) then error "PPT_NO_TEXT"
    return text range of text frame of wl_sh
  end tell
end wlTarget

on wlPh(wl_sh)
  tell application "Microsoft PowerPoint"
    try
      set wl_t to (placeholder type of placeholder format of wl_sh) as string
      if wl_t starts with "placeholder type " then set wl_t to text 18 thru -1 of wl_t
      if wl_t is "missing value" or wl_t is "unset" then return ""
      return wl_t
    end try
  end tell
  return ""
end wlPh

on wlTitle(wl_s)
  tell application "Microsoft PowerPoint"
    repeat with wl_k from 1 to count of shapes of wl_s
      set wl_sh to shape wl_k of wl_s
      set wl_t to my wlPh(wl_sh)
      if wl_t is "title placeholder" or wl_t is "center title placeholder" or wl_t is "vertical title placeholder" then
        try
          return content of text range of text frame of wl_sh
        end try
      end if
    end repeat
  end tell
  return ""
end wlTitle

on wlNotes(wl_s)
  tell application "Microsoft PowerPoint"
    try
      set wl_ns to my wlNotesShape(wl_s)
      if wl_ns is not missing value then return content of text range of text frame of wl_ns
    end try
  end tell
  return ""
end wlNotes
'''


def _osa(body: str, *args, timeout: int = 120) -> str:
    script = HEAD + body + TAIL
    # bajty, ne text=True: univerzální konce řádků by z \r (oddělovač odstavců) udělaly \n
    p = subprocess.run(["osascript", "-", *[str(a) for a in args]], input=script.encode("utf-8"),
                       capture_output=True, timeout=timeout)
    stdout = p.stdout.decode("utf-8", "replace")
    if p.returncode != 0:
        err = p.stderr.decode("utf-8", "replace").strip()
        if "PPT_NOT_RUNNING" in err:
            raise RuntimeError("PowerPoint neběží. Otevři prezentaci v PowerPointu a zkus to znovu.")
        if "PPT_NO_PRES" in err:
            raise RuntimeError("PowerPoint běží, ale nemá otevřenou žádnou prezentaci. Otevři nebo vytvoř prezentaci.")
        m = re.search(r"PPT_NO_SLIDE (\d+)", err)
        if m:
            raise RuntimeError(f"Snímek neexistuje – prezentace má {m.group(1)} snímků.")
        if "PPT_NO_NOTES" in err:
            raise RuntimeError("Snímek nemá pole pro poznámky.")
        if "PPT_NO_TEXT" in err:
            raise RuntimeError("Tvar nemá text (obrázek, graf …).")
        if "-1743" in err or "Not authorized" in err:
            raise RuntimeError("macOS nepovolil ovládání PowerPointu. Povolte ho v Nastavení systému → Soukromí a "
                               "zabezpečení → Automatizace (aplikace Claude / Terminál / sshd → Microsoft PowerPoint).")
        raise RuntimeError("AppleScript (PowerPoint): " + err[-600:])
    return stdout[:-1] if stdout.endswith("\n") else stdout


def tool(fn):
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
                    "neběží", "není otevřen", "pozastaven", "mezitím změnil"))):
                try:
                    with open(W._state_path("server-errors.log"), "a", encoding="utf-8") as f:
                        f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} ppt {fn.__name__} {kw}\n"
                                f"{traceback.format_exc()}\n")
                except Exception:
                    pass
            raise ToolError(str(e)) from e
    return mcp.tool()(wrapper)


# ---------------------------------------------------------------- pomocné

def _read_json(path):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None


def _write_json(path, data):
    tmp = f"{path}.{os.getpid()}.tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    os.replace(tmp, path)


def _check_paused():
    if os.path.exists(W.PAUSE_FLAG):
        raise RuntimeError("Úpravy jsou pozastavené uživatelem (ikona Office-Live → Pozastavit všechny úpravy) – "
                           "čtení funguje, zápis ne. Pokračovat lze po obnovení v ikoně.")


def _activity(name: str):
    try:
        _write_json(W._state_path(f"activity-{os.getpid()}.json"),
                    {"pid": os.getpid(), "t": time.time(), "tool": "ppt", "doc": name,
                     "mode": os.environ.get("WORD_LIVE_ROLE") or "interactive"})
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


def _clean(t: str) -> str:
    return (t or "").replace("\x0b", "\n").replace("\r", "\n").strip("\n")


def _paras_dec(s: str) -> list[dict]:
    if not s:
        return []
    out = []
    for p in s.split(GS):
        lvl, _, txt = p.partition(FS)
        out.append({"text": txt.rstrip("\r\n").replace("\x0b", "\n"), "level": int(lvl or 1)})
    if len(out) == 1 and out[0]["text"] == "":
        return []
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
    """Vstup agenta → (odstavce, úrovně, tučné úseky [(start od 1, délka)])."""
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
    for p in paras:
        plain = ""
        for part in re.split(r"(\*\*.+?\*\*)", p):
            if part.startswith("**") and part.endswith("**") and len(part) > 4:
                inner = part[2:-2]
                bold.append((pos + len(plain) + 1, len(inner)))
                plain += inner
            else:
                plain += part
        full.append(plain)
        pos += len(plain) + 1
    return full, levels, bold


# ---------------------------------------------------------------- prezentace

LIST_PRES = r'''
    set wl_out to {}
    repeat with wl_i from 1 to count of presentations
      set wl_q to presentation wl_i
      set wl_ro to "false"
      try
        set wl_ro to (read only of wl_q) as string
      end try
      set end of wl_out to (name of wl_q) & wlUS & (full name of wl_q) & wlUS & ((count of slides of wl_q) as string) & wlUS & ((saved of wl_q) as string) & wlUS & wl_ro
    end repeat
    set wl_an to ""
    set wl_cur to ""
    try
      set wl_an to name of active presentation
      set wl_cur to (slide index of slide of view of active window) as string
    end try
    return wl_an & wlUS & wl_cur & wlRS & my wlJoin(wl_out, wlRS)
'''


def _list_pres():
    head, *rows = _osa(LIST_PRES, "").split(RS)
    active, cur = (head.split(US) + [""])[:2]
    out = []
    for r in rows:
        f = r.split(US)
        if len(f) < 5:
            continue
        out.append({"name": f[0], "path": f[1], "slides": int(f[2]), "saved": f[3] == "true",
                    "read_only": f[4] == "true", "active": f[0] == active,
                    **({"current_slide": int(cur)} if f[0] == active and cur.isdigit() else {})})
    return out


def _pres(presentation: str = "") -> str:
    """Přesný název prezentace („“ = aktivní)."""
    if not presentation:
        return ""
    rows = _list_pres()
    if presentation.isdigit() and 1 <= int(presentation) <= len(rows):
        return rows[int(presentation) - 1]["name"]
    key = presentation.lower()
    for r in rows:
        if key in (r["name"].lower(), r["path"].lower()):
            return r["name"]
    hits = [r["name"] for r in rows if key in r["name"].lower() or key in r["path"].lower()]
    if len(hits) == 1:
        return hits[0]
    raise RuntimeError(f"Prezentace „{presentation}“ není otevřená. Otevřené: " + ", ".join(r["name"] for r in rows))


def _pres_info(pname: str) -> dict:
    rows = _list_pres()
    for r in rows:
        if (pname and r["name"] == pname) or (not pname and r["active"]):
            return r
    return rows[0]


READ_SLIDE = r'''
    set wl_s to my wlSlide(wl_p, (item 2 of argv) as integer)
    set wl_out to {}
    repeat with wl_i from 1 to count of shapes of wl_s
      set wl_sh to shape wl_i of wl_s
      set wl_kind to ""
      try
        set wl_kind to (shape type of wl_sh) as string
      end try
      set wl_txt to ""
      set wl_tab to ""
      set wl_ht to false
      try
        set wl_ht to has table of wl_sh
      end try
      if wl_ht then
        set wl_tb to table object of wl_sh
        set wl_rows to {}
        repeat with wl_r from 1 to count of rows of wl_tb
          set wl_cells to {}
          repeat with wl_c from 1 to count of columns of wl_tb
            set wl_ct to ""
            try
              set wl_ct to content of text range of text frame of (shape of (get cell from wl_tb row wl_r column wl_c))
            end try
            set end of wl_cells to wl_ct
          end repeat
          set end of wl_rows to my wlJoin(wl_cells, wlFS)
        end repeat
        set wl_tab to my wlJoin(wl_rows, wlGS)
      else
        try
          if has text frame of wl_sh then set wl_txt to my wlParas(text range of text frame of wl_sh)
        end try
      end if
      set wl_box to ""
      try
        set wl_box to ((left position of wl_sh) as string) & ";" & ((top of wl_sh) as string) & ";" & ((width of wl_sh) as string) & ";" & ((height of wl_sh) as string)
      end try
      set end of wl_out to (wl_i as string) & wlUS & (name of wl_sh) & wlUS & wl_kind & wlUS & my wlPh(wl_sh) & wlUS & wl_box & wlUS & wl_txt & wlUS & wl_tab
    end repeat
    set wl_lay to ""
    try
      set wl_lay to (layout of wl_s) as string
    end try
    return ((slide index of wl_s) as string) & wlUS & ((slide ID of wl_s) as string) & wlUS & wl_lay & wlUS & my wlNotes(wl_s) & wlRS & my wlJoin(wl_out, wlRS)
'''

KINDS = {"shape type picture": "picture", "shape type chart": "chart", "shape type group": "group",
         "shape type media": "media", "shape type embedded OLE object": "embedded", "shape type smart art": "graphic"}


def _num(s: str) -> int:
    try:
        return round(float(s.replace(",", ".")))
    except ValueError:
        return 0


def _layout_name(enum_str: str) -> str:
    e = (enum_str or "").removeprefix("slide layout ").strip()
    return ENUM_NAME.get(e, e)


def _slide_data(pname: str, slide: int) -> dict:
    head, *rows = _osa(READ_SLIDE, pname, int(slide)).split(RS)
    idx, sid, lay, notes = (head.split(US, 3) + ["", "", "", ""])[:4]
    shapes = []
    for r in rows:
        f = r.split(US)
        if len(f) < 7:
            continue
        d = {"shape": int(f[0]), "name": f[1]}
        if f[3]:
            ph = f[3].removesuffix(" placeholder")
            d["placeholder"] = {"center title": "title", "vertical title": "title"}.get(ph, ph)
        if f[4]:
            d["box"] = [_num(x) for x in f[4].split(";")]
        if f[6]:
            d["table"] = [[_clean(c) for c in row.split(FS)] for row in f[6].split(GS)]
        else:
            paras = _paras_dec(f[5])
            if paras:
                d["text"] = _para_text(paras)
                if any(p["level"] > 1 for p in paras):
                    d["levels"] = [p["level"] for p in paras]
                d["_paras"] = paras
            elif f[2] in KINDS:
                d["kind"] = KINDS[f[2]]
        d["_ph"] = f[3]
        shapes.append(d)
    return {"slide": int(idx), "id": int(sid), "layout": _layout_name(lay), "_layout_enum": lay.removeprefix("slide layout "),
            "notes": _clean(notes), "shapes": shapes}


def _public(sd: dict) -> dict:
    return {**{k: v for k, v in sd.items() if not k.startswith("_")},
            "shapes": [{k: v for k, v in s.items() if not k.startswith("_")} for s in sd["shapes"]]}


def _shape(sd: dict, shape) -> dict:
    """Tvar podle pořadí na snímku, názvu nebo „title“."""
    s = str(shape).strip()
    shapes = sd["shapes"]
    if s.isdigit() and 1 <= int(s) <= len(shapes):
        return shapes[int(s) - 1]
    for sh in shapes:
        if sh["name"].lower() == s.lower():
            return sh
    if s.lower() in ("title", "nadpis"):
        for sh in shapes:
            if sh["_ph"] in PH_TITLE:
                return sh
    if s.lower().startswith("id:"):
        raise RuntimeError("Na Macu tvary nemají id – adresujte tvar pořadím nebo názvem z ppt_read_slide.")
    raise RuntimeError(f"Tvar „{shape}“ na snímku {sd['slide']} není. Tvary: "
                       + ", ".join(f"{x['shape']}={x['name']}" for x in shapes))


SLIDE_IDS = r'''
    set wl_out to {}
    repeat with wl_i from 1 to count of slides of wl_p
      set end of wl_out to (slide ID of slide wl_i of wl_p) as string
    end repeat
    return my wlJoin(wl_out, wlUS)
'''


def _index_by_id(pname: str, slide_id: int) -> int:
    ids = [int(x) for x in _osa(SLIDE_IDS, pname).split(US) if x]
    if int(slide_id) not in ids:
        raise RuntimeError("Snímek z logu už v prezentaci není (smazaný?) – úpravu nelze vrátit.")
    return ids.index(int(slide_id)) + 1


# ---------------------------------------------------------------- zápis textu

GET_TEXT = r'''
    set wl_s to my wlSlide(wl_p, (item 2 of argv) as integer)
    set wl_tr to my wlTarget(wl_s, item 3 of argv, (item 4 of argv) as integer, (item 5 of argv) as integer, (item 6 of argv) as integer)
    return my wlParas(wl_tr)
'''

SET_TEXT = r'''
    set wl_s to my wlSlide(wl_p, (item 2 of argv) as integer)
    set wl_tr to my wlTarget(wl_s, item 3 of argv, (item 4 of argv) as integer, (item 5 of argv) as integer, (item 6 of argv) as integer)
    set content of wl_tr to (item 7 of argv)
    set wl_lv to my wlSplit(item 8 of argv, ",")
    set wl_n to count of paragraphs of wl_tr
    repeat with wl_k from 1 to count of wl_lv
      if wl_k <= wl_n and (item wl_k of wl_lv) is not "" then
        try
          set indent level of paragraph wl_k of wl_tr to ((item wl_k of wl_lv) as integer)
        end try
      end if
    end repeat
    if (item 9 of argv) is not "" then
      set bold of font of wl_tr to false
      repeat with wl_b in my wlSplit(item 9 of argv, ",")
        set wl_se to my wlSplit(contents of wl_b, ":")
        set wl_a to (item 1 of wl_se) as integer
        set wl_z to wl_a + ((item 2 of wl_se) as integer) - 1
        try
          set bold of font of (characters wl_a thru wl_z of wl_tr) to true
        end try
      end repeat
    end if
    return my wlParas(wl_tr)
'''

# nahrazení úseků (od konce, ať sedí pozice): seznam „start:délka“ oddělený čárkou
REPLACE_AT = r'''
    set wl_s to my wlSlide(wl_p, (item 2 of argv) as integer)
    set wl_tr to my wlTarget(wl_s, item 3 of argv, (item 4 of argv) as integer, (item 5 of argv) as integer, (item 6 of argv) as integer)
    repeat with wl_b in my wlSplit(item 7 of argv, ",")
      set wl_se to my wlSplit(contents of wl_b, ":")
      set wl_a to (item 1 of wl_se) as integer
      set wl_z to wl_a + ((item 2 of wl_se) as integer) - 1
      set content of (characters wl_a thru wl_z of wl_tr) to (item 8 of argv)
    end repeat
    return my wlParas(wl_tr)
'''


def _tgt(slide: int, kind: str = "shape", shape_idx: int = 0, row: int = 0, col: int = 0):
    return (int(slide), kind, int(shape_idx), int(row), int(col))


def _get(pname, tgt) -> list[dict]:
    return _paras_dec(_osa(GET_TEXT, pname, *tgt))


def _write(pname, tgt, text: str, keep_levels=None) -> list[dict]:
    paras, levels, bold = _parse(text, keep_levels)
    if any(ch in "".join(paras) for ch in (US, RS, GS, FS)):
        raise RuntimeError("Text obsahuje řídicí znaky \\x1c–\\x1f – nelze zapsat.")
    out = _osa(SET_TEXT, pname, *tgt, "\r".join(paras), ",".join(str(x) for x in levels),
               ",".join(f"{a}:{n}" for a, n in bold))
    return _paras_dec(out)


def _restore(pname, tgt, paras: list[dict]) -> list[dict]:
    return _write(pname, tgt, _para_text(paras))


# ---------------------------------------------------------------- log změn

def _log_path(pname: str) -> str:
    info = _pres_info(pname)
    key = re.sub(r"[^\w.-]+", "_", info["path"] or info["name"])[-80:]
    return W._state_path(f"ppt-log-{key}.json")


def _log(pname: str, agent: str, action: str, slide, note: str, data: dict):
    path = _log_path(pname)
    entries = _read_json(path) or []
    info = _pres_info(pname)
    entries.append({"time": time.strftime("%Y-%m-%d %H:%M:%S"), "agent": agent, "action": action,
                    "presentation": info["path"], "slide": slide, "note": note, "state": "provedeno", "data": data})
    _write_json(path, entries[-MAX_LOG:])


# ---------------------------------------------------------------- nástroje: čtení

@tool
def ppt_list_presentations() -> list[dict]:
    """Otevřené prezentace: název, cesta, počet snímků, uložení, aktivní snímek a jméno agenta."""
    agent = _agent()
    return [{"presentation": i, **r, "agent": agent} for i, r in enumerate(_list_pres(), 1)]


OVERVIEW = r'''
    set wl_out to {}
    repeat with wl_i from 1 to count of slides of wl_p
      set wl_s to slide wl_i of wl_p
      set wl_hid to "false"
      try
        set wl_hid to (hidden of slide show transition of wl_s) as string
      end try
      set wl_lay to ""
      try
        set wl_lay to (layout of wl_s) as string
      end try
      set end of wl_out to (wl_i as string) & wlUS & ((slide ID of wl_s) as string) & wlUS & my wlTitle(wl_s) & wlUS & wl_lay & wlUS & ((count of shapes of wl_s) as string) & wlUS & my wlNotes(wl_s) & wlUS & wl_hid
    end repeat
    return (name of wl_p) & wlUS & (full name of wl_p) & wlRS & my wlJoin(wl_out, wlRS)
'''


@tool
def ppt_overview(presentation: str = "") -> dict:
    """Přehled prezentace: snímky (pořadí, nadpis, rozložení, počet tvarů, poznámky, skrytý) a dostupná
    rozložení pro ppt_add_slide (na Macu vestavěná rozložení)."""
    head, *rows = _osa(OVERVIEW, _pres(presentation)).split(RS)
    name, path = head.split(US)
    slides = []
    for r in rows:
        f = r.split(US)
        if len(f) < 7:
            continue
        d = {"slide": int(f[0]), "id": int(f[1]), "title": _clean(f[2])[:120], "layout": _layout_name(f[3]),
             "shapes": int(f[4])}
        if _clean(f[5]):
            d["notes"] = _clean(f[5])[:120]
        if f[6] == "true":
            d["hidden"] = True
        slides.append(d)
    return {"name": name, "path": path, "slides": slides, "layouts": [cz for cz, _, _ in LAYOUTS], "agent": _agent()}


@tool
def ppt_read_slide(slide: int, presentation: str = "", include_notes: bool = True) -> dict:
    """Obsah snímku: tvary (pořadí, název, zástupný symbol, poloha [x, y, šířka, výška] v bodech, text s
    úrovněmi odrážek jako tabulátory, tabulky, obrázky) a poznámky řečníka."""
    full = _slide_data(_pres(presentation), slide)
    sd = _public(full)
    sd["title"] = next((_clean(s.get("text", "")) for s in full["shapes"] if s["_ph"] in PH_TITLE), "")
    if not include_notes:
        sd.pop("notes", None)
    return sd


ALL_TEXT = r'''
    set wl_out to {}
    repeat with wl_i from 1 to count of slides of wl_p
      set wl_s to slide wl_i of wl_p
      repeat with wl_j from 1 to count of shapes of wl_s
        set wl_sh to shape wl_j of wl_s
        set wl_ht to false
        try
          set wl_ht to has table of wl_sh
        end try
        if wl_ht then
          set wl_tb to table object of wl_sh
          repeat with wl_r from 1 to count of rows of wl_tb
            repeat with wl_c from 1 to count of columns of wl_tb
              try
                set wl_t to content of text range of text frame of (shape of (get cell from wl_tb row wl_r column wl_c))
                if wl_t is not "" then set end of wl_out to (wl_i as string) & wlUS & (wl_j as string) & wlUS & (name of wl_sh) & wlUS & (wl_r as string) & wlUS & (wl_c as string) & wlUS & wl_t
              end try
            end repeat
          end repeat
        else
          try
            if has text frame of wl_sh then
              set wl_t to content of text range of text frame of wl_sh
              if wl_t is not "" then set end of wl_out to (wl_i as string) & wlUS & (wl_j as string) & wlUS & (name of wl_sh) & wlUS & "0" & wlUS & "0" & wlUS & wl_t
            end if
          end try
        end if
      end repeat
      set wl_n to my wlNotes(wl_s)
      if wl_n is not "" then set end of wl_out to (wl_i as string) & wlUS & "0" & wlUS & "" & wlUS & "0" & wlUS & "0" & wlUS & wl_n
    end repeat
    return my wlJoin(wl_out, wlRS)
'''


def _all_text(pname: str) -> list[dict]:
    out = []
    raw = _osa(ALL_TEXT, pname, timeout=300)
    for r in raw.split(RS) if raw else []:
        f = r.split(US, 5)
        if len(f) == 6:
            out.append({"slide": int(f[0]), "shape": int(f[1]), "name": f[2], "row": int(f[3]), "col": int(f[4]),
                        "text": f[5]})
    return out


@tool
def ppt_find(text: str, presentation: str = "", match_case: bool = False, max_hits: int = 50) -> list[dict]:
    """Najde text v tvarech, tabulkách a poznámkách všech snímků."""
    needle = text if match_case else text.lower()
    hits = []
    for t in _all_text(_pres(presentation)):
        hay = t["text"] if match_case else t["text"].lower()
        k = hay.find(needle)
        if k < 0:
            continue
        where = {"notes": True} if t["shape"] == 0 else {"shape": t["shape"], "name": t["name"]}
        if t["row"]:
            where["cell"] = [t["row"], t["col"]]
        hits.append({"slide": t["slide"], **where,
                     "context": _clean(t["text"][max(0, k - 60):k + len(text) + 60])})
        if len(hits) >= max_hits:
            break
    return hits


SELECTION = r'''
    set wl_w to active window
    set wl_si to ""
    try
      set wl_si to (slide index of slide of view of wl_w) as string
    end try
    set wl_sel to selection of wl_w
    set wl_ty to (selection type of wl_sel) as string
    set wl_names to {}
    set wl_txt to ""
    try
      set wl_sr to shape range of wl_sel
      repeat with wl_k from 1 to count of shapes of wl_sr
        set end of wl_names to name of shape wl_k of wl_sr
      end repeat
    end try
    try
      set wl_txt to content of text range of wl_sel
      if wl_txt is missing value then set wl_txt to ""
    end try
    return (name of presentation of wl_w) & wlUS & wl_si & wlUS & wl_ty & wlUS & my wlJoin(wl_names, wlGS) & wlUS & wl_txt
'''


@tool
def ppt_get_selection(presentation: str = "") -> dict:
    """Co má uživatel v PowerPointu právě vybrané: aktuální snímek, vybrané tvary / text."""
    f = (_osa(SELECTION, "").split(US) + [""] * 5)[:5]
    out = {"presentation": f[0]}
    if f[1].isdigit():
        out["slide"] = int(f[1])
    out["type"] = f[2].removeprefix("selection type ") or "none"
    if f[3]:
        out["shapes"] = f[3].split(GS)
    if f[4]:
        out["text"] = _clean(f[4])[:2000]
    return out


# ---------------------------------------------------------------- nástroje: úpravy

@tool
def ppt_set_text(slide: int, shape: str, text: str, presentation: str = "", expect: str | None = None,
                 note: str = "") -> dict:
    """Nahradí text tvaru (zástupný symbol, textové pole). Odstavce oddělené \\n, úroveň odrážky tabulátory na
    začátku řádku (bez nich zůstane úroveň odstavce na stejném místě), **tučně**. Dosavadní text tvaru předej
    v `expect` (z ppt_read_slide). Úprava se zapíše do logu (ppt_undo_last)."""
    _check_paused()
    pname = _pres(presentation)
    sd = _slide_data(pname, slide)
    sh = _shape(sd, shape)
    if "table" in sh:
        raise RuntimeError(f"Tvar {sh['name']} je tabulka – použijte ppt_set_table_cell.")
    tgt = _tgt(slide, "shape", sh["shape"])
    old = _get(pname, tgt)
    _check_expect(_para_text(old), expect, f"tvaru {sh['name']}")
    _activity(pname)
    new = _write(pname, tgt, text, [p["level"] for p in old])
    _log(pname, _agent(), "text", sd["slide"], note or f"tvar {sh['name']}",
         {"type": "text", "slide_id": sd["id"], "shape": sh["shape"], "name": sh["name"], "old": old, "new": new})
    return {"slide": sd["slide"], "shape": sh["name"], "text": _para_text(new)}


@tool
def ppt_set_table_cell(slide: int, shape: str, row: int, column: int, text: str, presentation: str = "",
                       expect: str | None = None) -> dict:
    """Zapíše text do buňky tabulky na snímku (řádek, sloupec od 1). Dosavadní text předej v `expect`."""
    _check_paused()
    pname = _pres(presentation)
    sd = _slide_data(pname, slide)
    sh = _shape(sd, shape)
    if "table" not in sh:
        raise RuntimeError(f"Tvar {sh['name']} není tabulka.")
    t = sh["table"]
    if not (1 <= row <= len(t) and 1 <= column <= len(t[0])):
        raise RuntimeError(f"Tabulka {sh['name']} má {len(t)}×{len(t[0])} buněk.")
    tgt = _tgt(slide, "cell", sh["shape"], row, column)
    old = _get(pname, tgt)
    _check_expect(_para_text(old), expect, f"buňky [{row},{column}] tabulky {sh['name']}")
    _activity(pname)
    new = _write(pname, tgt, text, [p["level"] for p in old])
    _log(pname, _agent(), "table_cell", sd["slide"], f"buňka [{row},{column}] tabulky {sh['name']}",
         {"type": "cell", "slide_id": sd["id"], "shape": sh["shape"], "name": sh["name"], "row": row,
          "column": column, "old": old, "new": new})
    return {"slide": sd["slide"], "shape": sh["name"], "cell": [row, column], "text": _para_text(new)}


@tool
def ppt_set_notes(slide: int, text: str, presentation: str = "", expect: str | None = None) -> dict:
    """Nahradí poznámky řečníka snímku. Dosavadní poznámky předej v `expect`."""
    _check_paused()
    pname = _pres(presentation)
    sd = _slide_data(pname, slide)
    tgt = _tgt(slide, "notes")
    old = _get(pname, tgt)
    _check_expect(_para_text(old), expect, f"poznámek snímku {slide}")
    _activity(pname)
    new = _write(pname, tgt, text)
    _log(pname, _agent(), "notes", sd["slide"], f"poznámky snímku {slide}",
         {"type": "notes", "slide_id": sd["id"], "old": old, "new": new})
    return {"slide": sd["slide"], "notes": _para_text(new)}


@tool
def ppt_replace_text(find: str, replace: str, presentation: str = "", slide: int = 0, match_case: bool = False,
                     whole_words: bool = False) -> dict:
    """Nahradí text ve všech tvarech a tabulkách prezentace (nebo jen na snímku `slide`). Formát okolního textu
    zůstane. Úprava se zapíše do logu (ppt_undo_last vrátí všechna nahrazení najednou)."""
    _check_paused()
    if not find:
        raise RuntimeError("Prázdný hledaný text.")
    pname = _pres(presentation)
    flags = 0 if match_case else re.I
    pat = re.compile((r"(?<!\w)" + re.escape(find) + r"(?!\w)") if whole_words else re.escape(find), flags)
    changes, count, warn = [], 0, []
    _activity(pname)
    ids = None
    for t in _all_text(pname):
        if t["shape"] == 0 or (slide and t["slide"] != slide):
            continue
        content = t["text"].replace("\n", "\r")
        spans = [(m.start() + 1, m.end() - m.start()) for m in pat.finditer(content)]
        if not spans:
            continue
        kind = "cell" if t["row"] else "shape"
        tgt = _tgt(t["slide"], kind, t["shape"], t["row"], t["col"])
        old = _get(pname, tgt)
        new = _paras_dec(_osa(REPLACE_AT, pname, *tgt, ",".join(f"{a}:{n}" for a, n in reversed(spans)), replace))
        expected = pat.sub(lambda m: replace, content)
        if _norm(_para_text(new).replace("\t", "")) != _norm(expected.replace("\r", "\n")):
            warn.append(f"snímek {t['slide']} tvar {t['name']}: výsledek nesedí s očekáváním – zkontrolujte")
        if ids is None:
            ids = [int(x) for x in _osa(SLIDE_IDS, pname).split(US) if x]
        changes.append({"slide_id": ids[t["slide"] - 1], "shape": t["shape"], "name": t["name"],
                        "cell": [t["row"], t["col"]] if t["row"] else None, "old": old, "new": new})
        count += len(spans)
    if changes:
        _log(pname, _agent(), "replace", slide or None, f"„{find}“ → „{replace}“ ({count}×)",
             {"type": "replace", "changes": changes})
    out = {"replaced": count, "shapes": len(changes)}
    if warn:
        out["warning"] = "; ".join(warn)
    return out


ADD_SLIDE = r'''
    set wl_n to make new slide at end of wl_p with properties {layout:__LAYOUT__}
    -- odkaz z „make new“ je poziční (poslední snímek) → ID hned, přesun podle pořadí
    set wl_cnt to count of slides of wl_p
    set wl_id to slide ID of slide wl_cnt of wl_p
    set wl_after to (item 2 of argv) as integer
    if wl_after = 0 and wl_cnt > 1 then
      move slide wl_cnt of wl_p to before slide 1 of wl_p
    else if wl_after < wl_cnt - 1 then
      move slide wl_cnt of wl_p to after slide wl_after of wl_p
    end if
    set wl_idx to 0
    repeat with wl_i from 1 to count of slides of wl_p
      if (slide ID of slide wl_i of wl_p) = wl_id then set wl_idx to wl_i
    end repeat
    return (wl_idx as string) & wlUS & (wl_id as string)
'''


def _layout_enum(layout: str) -> str | None:
    key = (layout or "").strip().lower()
    if not key:
        return None
    if key.isdigit() and 1 <= int(key) <= len(LAYOUTS):
        return LAYOUTS[int(key) - 1][2]
    for cz, en, e in LAYOUTS:
        if key in (cz.lower(), en.lower(), e):
            return e
    for cz, en, e in LAYOUTS:
        if key in cz.lower() or key in en.lower():
            return e
    raise RuntimeError(f"Rozložení „{layout}“ není. Dostupná: " + ", ".join(cz for cz, _, _ in LAYOUTS))


def _new_slide(pname: str, after: int, enum: str) -> tuple[int, int]:
    if enum not in {e for _, _, e in LAYOUTS}:
        raise RuntimeError(f"Neznámé rozložení {enum}")
    idx, sid = _osa(ADD_SLIDE.replace("__LAYOUT__", "slide layout " + enum), pname, int(after)).split(US)
    return int(idx), int(sid)


def _fill(pname: str, sd: dict, title: str, body: str, notes: str) -> list[str]:
    filled, warn = [], []
    for sh in sd["shapes"]:
        if title and sh["_ph"] in PH_TITLE and "title" not in filled:
            _write(pname, _tgt(sd["slide"], "shape", sh["shape"]), title)
            filled.append("title")
        elif body and sh["_ph"] in PH_BODY and "body" not in filled:
            _write(pname, _tgt(sd["slide"], "shape", sh["shape"]), body)
            filled.append("body")
    if body and "body" not in filled:  # úvodní snímek: podnadpis
        for sh in sd["shapes"]:
            if sh["_ph"] == "subtitle placeholder":
                _write(pname, _tgt(sd["slide"], "shape", sh["shape"]), body)
                filled.append("body")
                break
    if notes:
        _write(pname, _tgt(sd["slide"], "notes"), notes)
    if title and "title" not in filled:
        warn.append("rozložení nemá nadpis")
    if body and "body" not in filled:
        warn.append("rozložení nemá pole pro obsah – použij jiné rozložení nebo ppt_set_text")
    return warn


@tool
def ppt_add_slide(after: int, title: str = "", body: str = "", layout: str = "", presentation: str = "",
                  notes: str = "") -> dict:
    """Vloží nový snímek za snímek `after` (0 = na začátek). Rozložení `layout` podle názvu z ppt_overview
    (např. „Nadpis a obsah“) nebo pořadí; bez něj stejné jako snímek `after` (za úvodním snímkem „Nadpis a obsah“).
    Vyplní nadpis, obsah (odstavce \\n, úrovně tabulátory, **tučně**) a poznámky."""
    _check_paused()
    pname = _pres(presentation)
    n = _pres_info(pname)["slides"]
    if not 0 <= after <= n:
        raise RuntimeError(f"after musí být 0–{n}.")
    enum = _layout_enum(layout)
    if enum is None:
        enum = "text slide"
        if after:
            ref = _slide_data(pname, after)["_layout_enum"]
            if ref and ref != "title slide" and ref in {e for _, _, e in LAYOUTS}:
                enum = ref
    _activity(pname)
    idx, sid = _new_slide(pname, after, enum)
    warn = _fill(pname, _slide_data(pname, idx), title, body, notes)
    _log(pname, _agent(), "add_slide", idx, title[:80], {"type": "add", "slide_id": sid})
    out = {"slide": idx, "id": sid, "layout": ENUM_NAME.get(enum, enum)}
    if warn:
        out["warning"] = "; ".join(warn)
    return out


DELETE_SLIDE = r'''
    delete (my wlSlide(wl_p, (item 2 of argv) as integer))
    return (count of slides of wl_p) as string
'''


@tool
def ppt_delete_slide(slide: int, presentation: str = "", note: str = "") -> dict:
    """Smaže snímek. Do logu uloží jeho rozložení, texty zástupných symbolů a poznámky – ppt_undo_last z nich
    snímek znovu vytvoří (na Macu se obrázky, grafy a volné tvary nevrátí)."""
    _check_paused()
    pname = _pres(presentation)
    sd = _slide_data(pname, slide)
    title = next((_clean(s.get("text", "")) for s in sd["shapes"] if s["_ph"] in PH_TITLE), "")
    keep = [{"ph": s["_ph"], "name": s["name"], "paras": s.get("_paras", [])} for s in sd["shapes"] if s["_ph"]]
    lost = [s["name"] for s in sd["shapes"] if not s["_ph"] or "table" in s]
    _activity(pname)
    left = int(_osa(DELETE_SLIDE, pname, int(slide)))
    _log(pname, _agent(), "delete_slide", sd["slide"], note or title[:80],
         {"type": "delete", "index": sd["slide"], "slide_id": sd["id"], "layout": sd["_layout_enum"], "title": title,
          "placeholders": keep, "notes": sd["notes"]})
    out = {"deleted": sd["slide"], "title": title, "slides": left}
    if lost:
        out["warning"] = ("vrácení (ppt_undo_last) obnoví rozložení, texty zástupných symbolů a poznámky; "
                          "tyto tvary se nevrátí: " + ", ".join(lost))
    return out


MOVE_SLIDE = r'''
    set wl_from to (item 2 of argv) as integer
    set wl_to to (item 3 of argv) as integer
    set wl_s to my wlSlide(wl_p, wl_from)
    if wl_to < wl_from then
      move wl_s to before slide wl_to of wl_p
    else if wl_to > wl_from then
      move wl_s to after slide wl_to of wl_p
    end if
    return "ok"
'''


@tool
def ppt_move_slide(slide: int, to: int, presentation: str = "") -> dict:
    """Přesune snímek na pozici `to`."""
    _check_paused()
    pname = _pres(presentation)
    n = _pres_info(pname)["slides"]
    if not 1 <= slide <= n:
        raise RuntimeError(f"Snímek {slide} neexistuje – prezentace má {n} snímků.")
    if not 1 <= to <= n:
        raise RuntimeError(f"to musí být 1–{n}.")
    ids = [int(x) for x in _osa(SLIDE_IDS, pname).split(US) if x]
    sid = ids[slide - 1]
    _activity(pname)
    _osa(MOVE_SLIDE, pname, slide, to)
    _log(pname, _agent(), "move_slide", to, f"snímek {slide} → {to}",
         {"type": "move", "slide_id": sid, "from": slide, "to": to})
    return {"slide": _index_by_id(pname, sid), "id": sid}


@tool
def ppt_undo_last(presentation: str = "", force: bool = False) -> dict:
    """Vrátí poslední úpravu tohoto agenta z logu (text, buňka, poznámky, nahrazení, nový / smazaný / přesunutý
    snímek). Když místo mezitím změnil někdo jiný, vrácení odmítne (force=True vrátí i tak). U textu se vrátí
    znění a úrovně odrážek; zvláštní formát jednotlivých slov (barvy, odkazy) se nevrací."""
    _check_paused()
    pname = _pres(presentation)
    agent = _agent()
    path = _log_path(pname)
    entries = _read_json(path) or []
    for e in reversed(entries):
        if e.get("agent") != agent or e.get("state") != "provedeno":
            continue
        d, kind = e["data"], e["data"].get("type")
        _activity(pname)

        def target(slide_id, shape_no, name, cell=None, notes=False):
            idx = _index_by_id(pname, slide_id)
            if notes:
                return _tgt(idx, "notes")
            sd = _slide_data(pname, idx)
            if not 1 <= shape_no <= len(sd["shapes"]) or sd["shapes"][shape_no - 1]["name"] != name:
                raise RuntimeError(f"Tvar {name} už na snímku {idx} není na svém místě – úpravu nelze vrátit.")
            return _tgt(idx, "cell", shape_no, *cell) if cell else _tgt(idx, "shape", shape_no)

        def restore(tgt, old, new):
            if not force and _norm(_para_text(_get(pname, tgt))) != _norm(_para_text(new)):
                raise RuntimeError("Text se od úpravy agenta změnil – vrácení by přepsalo cizí práci. "
                                   "Zkontrolujte ho, případně použijte force=True.")
            _restore(pname, tgt, old)

        if kind == "text":
            restore(target(d["slide_id"], d["shape"], d["name"]), d["old"], d["new"])
        elif kind == "cell":
            restore(target(d["slide_id"], d["shape"], d["name"], [d["row"], d["column"]]), d["old"], d["new"])
        elif kind == "notes":
            restore(target(d["slide_id"], 0, "", notes=True), d["old"], d["new"])
        elif kind == "replace":
            for c in d["changes"]:
                restore(target(c["slide_id"], c["shape"], c["name"], c.get("cell")), c["old"], c["new"])
        elif kind == "add":
            _osa(DELETE_SLIDE, pname, _index_by_id(pname, d["slide_id"]))
        elif kind == "delete":
            n = _pres_info(pname)["slides"]
            after = min(d["index"] - 1, n)
            enum = d.get("layout") if d.get("layout") in {x for _, _, x in LAYOUTS} else "text slide"
            idx, new_id = _new_slide(pname, after, enum)
            sd = _slide_data(pname, idx)
            old_id = d.get("slide_id")
            if old_id is not None:  # starší záznamy logu ukazují na smazaný snímek → na nový
                for x in entries:
                    xd = x.get("data") or {}
                    if xd.get("slide_id") == old_id:
                        xd["slide_id"] = new_id
                    for c in xd.get("changes") or []:
                        if c.get("slide_id") == old_id:
                            c["slide_id"] = new_id
            used = set()
            for ph in d.get("placeholders", []):
                if not ph["paras"]:
                    continue
                for sh in sd["shapes"]:
                    if sh["shape"] not in used and sh["_ph"] == ph["ph"]:
                        _restore(pname, _tgt(idx, "shape", sh["shape"]), ph["paras"])
                        used.add(sh["shape"])
                        break
            if d.get("notes"):
                _write(pname, _tgt(idx, "notes"), d["notes"])
        elif kind == "move":
            idx = _index_by_id(pname, d["slide_id"])
            _osa(MOVE_SLIDE, pname, idx, min(d["from"], _pres_info(pname)["slides"]))
        else:
            raise RuntimeError(f"Neznámý typ úpravy v logu: {kind}")
        e["state"] = f"vráceno {time.strftime('%H:%M:%S')}"
        _write_json(path, entries)
        return {"undone": {k: e.get(k) for k in ("time", "action", "slide", "note")}}
    raise RuntimeError(f"V logu prezentace není žádná úprava agenta {agent}, kterou by šlo vrátit.")


@tool
def ppt_list_changes(presentation: str = "", limit: int = 30) -> list[dict]:
    """Log úprav agentů v prezentaci (nejnovější poslední): čas, agent, akce, snímek, popis, stav."""
    entries = _read_json(_log_path(_pres(presentation))) or []
    return [{k: e.get(k) for k in ("time", "agent", "action", "slide", "note", "state")} for e in entries[-limit:]]


@tool
def ppt_save(presentation: str = "") -> dict:
    """Uloží prezentaci (jen na výslovný pokyn uživatele)."""
    _check_paused()
    out = _osa(r'''
    save wl_p
    return full name of wl_p
''', _pres(presentation))
    return {"saved": out}


if __name__ == "__main__":
    mcp.run()
