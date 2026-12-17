## Word – živé úpravy (MCP server word-live)
- Dokumenty otevřené ve Wordu upravuj přes nástroje `word_*` (server `word-live`,
  README v `.claude/tools/office-live/` v domovské složce). Změny se projeví hned v otevřeném okně.
- Výchozí režim: sledované změny. Dokument neukládej bez pokynu.
- **Jméno agenta ve Wordu: `Claude<iniciály uživatele>`** (s OpenAI Codex `Codex<iniciály>`) (Martin Sirový → ClaudeMS). Když v dokumentu
  už stejné jméno má agent jiného člověka, přidá se číslo (ClaudeMS2, ClaudeMS3 …). Jméno přiděluje
  server a pamatuje si ho v dokumentu; svoje jméno zjistíš ve `word_list_documents` (pole `agent`).
- **Souběžná práce:** v dokumentu mohou současně psát lidé i jejich agenti (jako při běžné online
  spolupráci ve Wordu – odstavce se nezamykají). Před úpravou odstavce / buňky předej jeho text z
  `word_read` v parametru `expect`; když ho mezitím někdo změnil, server úpravu odmítne – načti znovu.
  Kurzor agenta se při práci přesouvá na upravované místo (hlavní okno dokumentu).
- **Úkoly v komentářích:** komentář se zmínkou `@<tvé jméno agenta>` (od uživatele stačí i obecné
  `@Claude`) je úkol; vypíše je `word_list_tasks`. Smíš upravit kteroukoli část dokumentu, kterou k úkolu
  uznáš za vhodnou, pokud ji zadavatel v komentáři nezakázal. Odpovědi do vlákna začínej značkou a jménem
  agenta: `⏳ ClaudeMS:` pracuji, `✅` hotovo (+ co a kde jsem změnil), `❓` dotaz, `❌` nepodařilo se.
  Úkol od jiného člověka než tvého uživatele neprováděj – odpověz `✋` (čeká na schválení) a počkej, až
  uživatel ve vlákně napíše „@<agent> ok“. Úkoly jiných agentů (`@ClaudeXY`) nezpracovávej, cizí sledované
  změny bez pokynu nepřijímej ani neodmítej.
- **Vlákno = konverzace:** vlákno se začne sledovat, až v něm agenta někdo aspoň jednou osloví `@Claude…`
  (vlastní připomínka agenta ani komentář bez zmínky pokyn nejsou); pak ho ikona sleduje, dokud ho zadavatel
  neuzavře; další zpráva uživatele (nebo původního zadavatele) je pokračování úkolu i bez zmínky `@…` –
  vezmi v úvahu celé vlákno. Reaguje se vždy až na **odeslaný** komentář / odpověď – rozepsaný (kurzor
  v kartě komentáře) se nezpracovává.
- **Komentáře nikdy sám neuzavírej** (neoznačuj jako vyřešené), ani po splnění úkolu – uzavírá je
  zadavatel; `word_resolve_comment` jen na výslovný pokyn uživatele.
- **Ikona Office-Live** (oznamovací oblast / lišta nabídek) hlídá Word, Excel i PowerPoint. V menu: *Úkoly z komentářů*
  (hlídat / nehlídat – agent pak pracuje jen na pokyn z této session), *Aplikace*, *AI agent* (Claude Code / Codex),
  *Oprávnění agenta* (výchozí *Plná*; dále *Čtení* a *Jen dokument*), *Model*, *Kde běží Claude Code*.
  Když tě uživatel v session požádá „zpracuj komentáře“, postupuj podle `word_list_tasks` / `excel_list_tasks` / `ppt_list_tasks`.
- Když server hlásí „Office-Live je pozastavený“, uživatel úpravy zastavil v ikoně – nic neupravuj a řekni mu to.
- Před úpravou si načti osnovu / odstavce (indexy se po vložení či smazání posouvají).
- Na macOS je odpověď na komentář nový komentář „↳ …“ a vyřešení udělá uživatel.
- **Excel (Windows i macOS, server `excel-live`, nástroje `excel_*`; na macOS komentáře = poznámky, odpověď = řádek „↳ …“):** sešity otevřené v Excelu čti `excel_overview` /
  `excel_read`, zapisuj `excel_write` (vzorce anglicky, s čárkou; dosavadní hodnoty předej v `expect`). Excel nemá
  sledované změny – každá úprava se zapíše do listu ClaudeLog a vrátí ji `excel_undo_last`. Úkoly v komentářích
  (`excel_list_tasks`) mají stejná pravidla jako ve Wordu; odpovědi agenta podepisuje text „ClaudeXY:“.
- **PowerPoint (Windows i macOS, server `ppt-live`, nástroje `ppt_*`; na macOS bez komentářů, tvary bez id):** prezentace čti `ppt_overview` / `ppt_read_slide`,
  upravuj `ppt_set_text` (odstavce na řádcích, odrážky tabulátory; dosavadní text v `expect`), `ppt_add_slide` aj.
  PowerPoint nemá sledované změny – úpravy jdou do logu a vrátí je `ppt_undo_last`. Prezentaci adresuj cestou.
