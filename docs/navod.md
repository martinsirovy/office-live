# Office-Live 2.0.0 – AI agent Claude živě ve Wordu a Excelu (word-live + excel-live)

Doplněk (MCP server) pro **Claude Code**, který umožní Claudovi číst a upravovat dokumenty
**otevřené v Microsoft Wordu**. Změny se objeví okamžitě v otevřeném okně – bez zavírání
a znovuotevírání souboru. Funguje i s dokumenty na SharePointu/OneDrivu se zapnutým AutoSave.

Autor: Martin Sirový (KEE FEL ZČU). 1.0.0 (Windows) 2026-11-18, 1.1.0 (+ macOS beta) 2026-11-23, 1.2.0 (jména agentů Claude<iniciály> pro společnou práci) 2026-11-23, 1.3.0 (úkoly v komentářích, ikona Office-Live, souběžná práce) 2026-11-23, 1.3.1 (úkoly se zpracují i když kurzor zůstal v kartě komentáře) 2026-11-23, 1.4.0 (přepínač režimu, vlákno jako konverzace, agent komentáře neuzavírá) 2026-11-23, 1.4.1 (rychlejší úpravy bez blikání, levnější hlídání) 2026-11-23, 1.5.0 (rychlé čtení dokumentu, úkol z komentáře ~20 s místo ~60 s) 2026-11-23, 1.6.0 (oprávnění agenta: výchozí plná jako Claude Code – e-mail, kalendář, soubory) 2026-11-23, 1.6.1 (ikona najde Claude Code i po aktualizaci VS Code / aplikace Claude) 2026-11-23, 1.7.0 (Claude Code na vzdáleném serveru přes SSH; instalace funguje i s diakritikou v cestě, Python lze nainstalovat do Program Files; opravy verze pro Mac otestované na skutečném Macu – David Rot; agent dostává text chyb nástrojů; instalátor nepřepisuje ručně upravený pokyn v CLAUDE.md) 2026-11-27, 1.7.1 (repozitář rozdělený na windows/, macos/, common/; balíčky ke stažení se stálým odkazem na nejnovější verzi; výchozí oprávnění agenta *Plná – jako Claude Code*) 2026-11-27, 1.8.0 (excel-live: živá práce se sešity v Excelu, log změn ClaudeLog s vrácením) 2026-11-27, **2.0.0 – Office-Live** (jedna aplikace pro Word i Excel: ikona Office-Live hlídá komentáře v obou, menu *Aplikace*, tunel SSH i pro Excel; instalace do `.claude/tools/office-live`, převezme nastavení z word-live) 2026-11-27, **2.1.0** (podpora OpenAI Codex místo Claude Code – agent CodexXY; nová duhová ikona) 2026-11-27, 2.1.1 (přehlednější menu ikony přizpůsobené zvolenému agentovi, barvy ikony) 2026-11-27, **2.2.0** (podle testu
D. Rota: přístup „server volá tento počítač“ v instalátoru – most pro Windows a omezený klíč; registrace na serveru se
jménem počítače; excel_find vynechává list ClaudeLog; srozumitelná hláška, když je Word/Excel jen na úvodní obrazovce
nebo v jiné relaci; server hlásí svou verzi; samooprava mezipaměti gen_py po úklidu složky TEMP; oprava selftestu na
Macu, který shazoval Word) 2026-12-04, **2.3.0** (PowerPoint – ppt-live: čtení a úpravy snímků, textů, tabulek a
poznámek s logem změn a vrácením, úkoly v komentářích v ikoně Office-Live) 2026-12-04, 2.3.1 (ikona spuštěná
instalátorem nebo z Claude Code se přesune mimo spouštějící aplikaci – dřív ji ukončila aktualizace aplikace Claude;
server-errors.log bez běžných hlášek „aplikace neběží“ a nejvýš 5 MB) 2026-12-07, 2.3.2 (úkol z komentáře až po odeslání – ne při psaní; vlákno se sleduje bez nutnosti psát @Claude; srozumitelná chyba, když Claude Code není přihlášený) 2026-12-17, 2.3.3 (čekání na dopsání komentáře zkráceno na 15 s; úkol se převezme i když Word v rozepsaném komentáři dočasně vloží skrytý řídicí znak) 2026-12-17, 2.3.4 (úkol přerušený časovým limitem nebo zastavený z ikony dostane ve vlákně odpověď ⏸ a „pokračuj“ ho spustí znovu – dřív skončil bez odpovědi a hlásil se jako hotový; vlákno, kde agent už odpověděl značkou, se sleduje i když zadavatel úvodní @zmínku přepsal; zmínka s překlepem od vlastníka (@CaudeMS, @Cluade) platí; prázdná odpověď (otevřená karta) není pokyn; časový limit úkolu 40 min místo 20) 2026-12-18. 2.4.0 (více účtů Claude – menu *Účet Claude*; když dojde limit využití, ikona to ohlásí a v okně se zeptá, zda počkat do obnovení limitu, nebo pokračovat s jiným přihlášeným účtem Claude či s Codexem) 2026-12-19. 2.4.1 (klíč API ANTHROPIC_API_KEY jako samostatný účet – u přihlášených účtů se z prostředí agenta odebere; došlý kredit API = limit; verze pro Mac převzala úpravy vláken z 2.3.4) 2026-12-19. 2.4.2 (přihlášení kteréhokoli účtu z menu; Excel na úvodní obrazovce nezastaví hlídání Wordu) 2026-12-19. 2.4.3 (oprava: přihlášení účtu otevřelo jen okno s chybou) 2026-12-19. 2.4.4 (rozpoznání týdenního limitu, kontrola účtu a červená ikona, klíč API ve vlastní složce) 2026-12-19.

Zdrojový kód: https://github.com/martinsirovy/office-live (historie změn včetně oprav pro Mac od Davida Rota).
Ke stažení: [releases](https://github.com/martinsirovy/office-live/releases/latest) (zipy pro Windows a Mac).

**Návodné video (2 min):** [česky](https://github.com/martinsirovy/office-live/releases/latest/download/word-live-navod.mp4) ·
[English](https://github.com/martinsirovy/office-live/releases/latest/download/word-live-guide-en.mp4)

| Systém | Stav | Instalace |
|---|---|---|
| Windows 10/11 | ověřeno | `install.cmd` |
| macOS | beta – ověřeno na Macu (D. Rot, 2026-11-23) | `bash install.sh` (viz níže) |

## Požadavky
- Desktopový **Microsoft Word** (Microsoft 365 / Office 2016+, na Macu Word 16+).
- **Claude Code** – desktopová aplikace Claude (karta Code) nebo `claude` v terminálu – **nebo OpenAI Codex**
  (aplikace Codex / `codex` CLI, viz kapitola *OpenAI Codex místo Claude Code*).
- **Python 3.10+**
  - Windows: když chybí, instalátor nabídne instalaci Pythonu 3.13 **pro všechny uživatele do
    `C:\Program Files\Python313`** (winget; Windows si vyžádá potvrzení správce; bez dotazu `-InstallPython`).
    Ručně: python.org → *Customize installation* → *Install Python for all users* (ne Microsoft Store).
    Diakritika ve jméně uživatele či v cestě (např. `C:\Users\Dvořák`) od 1.7.0 nevadí,
  - macOS: `brew install python@3.13` nebo python.org (systémový python3 3.9 nestačí).

## Instalace – Windows
1. Rozbalte **`office-live-windows.zip`** kamkoli k sobě (vznikne složka `office-live-windows`).
2. Dvakrát klikněte na **`install.cmd`**.
3. Spusťte **novou session** Claude Code a zeptejte se: *„Jaké dokumenty mám otevřené ve Wordu?“*

Instalátor:
- najde Python a nainstaluje balíčky `mcp` 2.x, `pywin32`, `pystray` a `pillow` (už nainstalovaný Pillow nepovyšuje),
- zkopíruje server a ikonu do `%USERPROFILE%\.claude\tools\office-live\`,
- zaregistruje ho v `%USERPROFILE%\.claude.json` (pro všechny projekty; předtím udělá zálohu),
- ověří, že server naběhne,
- vypíše jméno agenta ve Wordu (Claude + iniciály, viz níže),
- doplní nebo aktualizuje krátký pokyn v `%USERPROFILE%\.claude\CLAUDE.md` – sekci, kterou jste si upravili
  ručně, od 1.7.0 nepřepíše (jen upozorní); bez pokynu spusťte `powershell -ExecutionPolicy Bypass -File install.ps1`,
- přidá **ikonu Office-Live** do nabídky Start a do spouštění po přihlášení (bez toho: `-NoAutostart`) a spustí ji.

Aktualizace = spustit `install.cmd` z nové verze. Odinstalace = `uninstall.ps1`
(v `%USERPROFILE%\.claude\tools\office-live\`).

## Instalace – macOS (beta)
1. Rozbalte **`office-live-macos.zip`** (např. do Stažených souborů; vznikne složka `office-live-macos`).
2. Otevřete **Terminál** a spusťte (cestu upravte podle umístění):
   ```
   bash ~/Downloads/office-live-macos/install.sh
   ```
3. macOS se zeptá, zda **Terminál smí ovládat Microsoft Word** → *Povolit*.
4. Spusťte novou session Claude Code. Při prvním použití se macOS zeptá znovu, tentokrát pro
   **aplikaci Claude** → *Povolit*. (Lze změnit v Nastavení systému → Soukromí a zabezpečení → Automatizace.)
5. **Úplný test** (vytvoří zkušební dokument, vyzkouší všechny nástroje a zavře ho bez uložení):
   ```
   ~/.claude/tools/office-live/venv/bin/python ~/.claude/tools/office-live/selftest_mac.py
   ```
   Výsledkovou tabulku PASS/FAIL pošlete autorovi – podle ní se doladí chyby.

Instalátor vytvoří vlastní virtuální prostředí `~/.claude/tools/office-live/venv` (nic neinstaluje
do systémového Pythonu), zaregistruje server v `~/.claude.json`, doplní pokyn do `~/.claude/CLAUDE.md`
(vypnout: `--no-claude-md`) a spustí ikonu Office-Live v liště nabídek (spouští se po přihlášení,
vypnout `--no-autostart`; ruční spuštění dvojklikem na `~/.claude/tools/office-live/Office-Live.command`).
Odinstalace: `bash ~/.claude/tools/office-live/uninstall.sh`.

**Omezení na macOS** (dané AppleScriptem Wordu pro Mac):
- odpověď na komentář se vloží jako nový komentář „↳ …“ u stejného textu; označit komentář jako
  vyřešený musí uživatel ručně,
- úpravy nejdou sloučit do jednoho kroku Zpět (Cmd+Z vrací po částech),
- autorem sledovaných změn může zůstat uživatel (Word pro Mac bere jméno z účtu Office),
- přidání řádku tabulky na okamžik přesune kurzor (pak ho vrátí); kurzor agenta při práci se jinak nezobrazuje,
- vlákno komentáře = komentáře u stejného textu (AppleScript vlákna nezná).

## Jak se používá
Mějte dokument otevřený ve Wordu a v Claude Code pište běžně česky, např.:
- *„Ve specifikaci PMDP zkrať úvod na polovinu.“*
- *„V tabulce Zásadní podklady doplň řádek Z11 – data o klimatizaci vozidel.“*
- *„Zpracuj komentáře v dokumentu“* – ve Wordu předtím napište komentáře typu „@Claude zkrať“;
  Claude upraví text a odpoví do vlákna; komentář nechá otevřený – uzavírá ho zadavatel. (Když ikona
  Office-Live běží v režimu *hlídat komentáře*, zpracuje takové komentáře sama – viz níže.)
- *„Co mám ve Wordu označené? Přepiš to formálněji.“*

## Společná práce více lidí a jejich agentů
Dokument na SharePointu/OneDrivu můžete upravovat současně s kolegy a jejich agenty Claude. Aby bylo
vidět, čí agent co změnil, platí **pravidlo pro jména agentů**:

- Agent vystupuje ve Wordu jako **`Claude` + iniciály svého uživatele**: Martin Sirový → `ClaudeMS`,
  Jana Dvořáková → `ClaudeJD`. Tituly a diakritika se vynechávají.
- Když v dokumentu už stejné jméno používá agent **jiného** člověka, přidá se číslo: `ClaudeMS2`, `ClaudeMS3` …
- Přidělená jména si pamatuje **sám dokument** (skrytá proměnná dokumentu `word-live.agents`,
  např. `ClaudeMS=Martin Sirový;ClaudeMS2=Michal Svoboda`). Stejný člověk má v daném dokumentu vždy stejné jméno.
- Iniciály se berou ze jména uživatele ve Wordu (Soubor → Možnosti → Obecné). Jiné jméno nastavíte
  při instalaci (`install.ps1 -UserName "Jméno Příjmení"`, na Macu `--user-name`) nebo v souboru
  `config.json` ve složce serveru: `{"user_name": "Jméno Příjmení"}`, případně pevně `{"agent_name": "ClaudeXY"}`.
- Komentář pro konkrétního agenta adresujte `@ClaudeMS`; obecné `@Claude` platí jen pro agenta autora
  komentáře. Agent cizí sledované změny bez pokynu nepřijímá a neodmítá.
- **Souběžné psaní:** odstavce se nezamykají – stejně jako při běžné online spolupráci lidí ve Wordu.
  Agent si odstavec před úpravou přečte a těsně před zápisem ověří, že se mezitím nezměnil (parametr
  `expect`); když v něm mezitím někdo psal, nic nepřepíše a text načte znovu.
- **Kurzor agenta:** při práci se kurzor přesouvá na místo, které agent právě upravuje (hlavní okno
  dokumentu). Chcete-li současně psát jinde, otevřete si druhé okno (Zobrazení → Nové okno).
  Agent pracuje ve vašem Wordu, proto ho kolegové vidí pod vaším jménem; jeho změny a komentáře
  ale nesou jméno `Claude<iniciály>`.

## Úkoly v komentářích a ikona Office-Live
Úkol agentovi můžete zadat **přímo komentářem ve Wordu** – Claude Code přitom nemusí být otevřený:

1. Označte text a vložte komentář, např. *„@ClaudeMS zkrať tento odstavec na polovinu, kapitolu 5 neměň“*
   (vlastní agent reaguje i na obecné *„@Claude …“*).
2. **Ikona Office-Live** (oznamovací oblast vpravo dole / lišta nabídek na Macu) komentář do ~15 s po
   **odeslání** najde, odpoví do vlákna *„⏳ ClaudeMS: přebírám úkol“* a spustí Claude Code na pozadí.
   Rozepsaný komentář nebere: Word přes COM koncept od odeslaného komentáře nerozliší, proto ikona čeká,
   dokud je kurzor v komentáři – po dopsání **klikněte do textu dokumentu**; jinak se úkol převezme 15 s po
   posledním napsaném znaku. Moderní komentáře (Microsoft 365) se odesílají Ctrl+Enter / šipkou; klasické
   (např. Office LTSC 2021/2024) žádné odeslání nemají – text se ukládá rovnou, Enter jen zalomí řádek a Esc
   v podokně Komentáře kurzor nevrátí, proto klik do textu.
3. Agent úkol provede jako sledované změny – smí upravit kteroukoli část dokumentu, kterou k úkolu uzná
   za vhodnou, pokud ji v komentáři nezakážete – a odpoví *„✅ ClaudeMS: co a kde změnil“*. Při
   nejasnostech odpoví *„❓ …“*, když úkol nejde splnit *„❌ …“*.
4. **Vlákno je konverzace:** vlákno se začne sledovat, až v něm aspoň jednou zazní `@Claude` (připomínka,
   kterou agent sám vložil, ani komentář bez zmínky pokyn nejsou); jakmile agent odpověděl, ikona vlákno sleduje (až do vyřešení) a další
   vaše odeslaná zpráva v tomtéž vlákně je pokračování úkolu – zmínku `@Claude` už psát nemusíte. Totéž platí pro kolegu, který úkol zadal
   (jeho další zprávy ale znovu čekají na vaše schválení).
5. **Komentář agent nikdy sám neuzavře** – až budete spokojeni, označte ho ve Wordu jako vyřešený
   (tím konverzace s agentem v tomto vlákně končí).
6. **Úkol od kolegy** pro vašeho agenta (`@ClaudeMS` od někoho jiného) agent neprovede hned: odpoví
   *„✋ čeká na schválení“* a pustí se do něj, až ve vlákně napíšete *„ok“* (nebo *„@ClaudeMS ok“*).

Barva tečky na ikoně: zelená = hlídá komentáře, oranžová = agent pracuje (z ikony nebo z Claude Code),
šedá s pauzou = pozastaveno, modrá = čeká na Word / Excel, červená = chyba.

Menu ikony (pravým tlačítkem; nahoře stav, pak nejčastější akce, pak nastavení – texty se přizpůsobí
zvolenému agentovi):
- **Zkontrolovat komentáře teď** (i dvojklikem na ikonu), **Zastavit úkol: ‹dokument›** (jen když agent pracuje),
- **Pozastavit všechny úpravy** – okamžitě zastaví běžící úkol a zablokuje úpravy dokumentů i sešitů ze všech
  session (čtení funguje); položka se pak jmenuje *Obnovit úpravy*,
- **Úkoly z komentářů:** *hlídat a plnit úkoly* / *nehlídat – agent pracuje jen na pokyn z Claude Code (Codexu)*;
  volba se pamatuje i po restartu,
- **Aplikace:** Word / Excel – které aplikace ikona hlídá (jen Windows; aspoň jedna zůstane zapnutá),
- **AI agent:** *Claude Code (Anthropic)* / *Codex (OpenAI)* – kdo úkoly zpracovává; určuje i jméno agenta
  (ClaudeMS / CodexMS), viz kapitola o Codexu,
- **Oprávnění agenta:** *Jen dokument* / *Čtení* / *Plná* (výchozí) – popis u každé volby říká, co konkrétně
  agent smí; viz níže,
- **Model** (jen Claude Code, platí od dalšího úkolu): *Výchozí* (podle nastavení Claude Code), *Opus*
  (nejvyšší kvalita), *Sonnet* (rychlejší, vyvážený), *Haiku* (nejrychlejší, jednoduché úkoly). U běžného
  úkolu je rozdíl v čase jen ~2 s (většinu času zabere Word), menší modely ale méně čerpají limit předplatného,
- **Kde běží Claude Code:** *Tento počítač* / *Server přes SSH* (jen Claude Code, viz kapitola o SSH),
- **Spouštět po přihlášení**, **Otevřít protokol**, **Otevřít složku Office-Live**, **Ukončit Office-Live**.

Ikonu spustíte ručně z nabídky Start → **Office-Live** (Mac: `Office-Live.command`). Po spuštění reaguje
na komentáře hned, aplikace Claude nemusí být otevřená. Musí běžet Word s dokumentem a Claude Code
musí být na počítači nainstalovaný a přihlášený (aplikace Claude, VS Code rozšíření nebo CLI – ikona
si ho najde sama, případně `config.json` → `"claude_path"`). Úkoly z komentářů čerpají limit vašeho
předplatného Claude stejně jako běžná práce v Claude Code.

**Účty Claude a limit využití (od 2.4.0).** Menu *Účet Claude* drží seznam účtů; každý má vlastní složku
nastavení Claude Code (`CLAUDE_CONFIG_DIR`, výchozí účet = `~/.claude`, další v `~/.claude-accounts/<název>`)
a vlastní přihlášení. *Přidat účet Claude…* se zeptá na název a otevře okno s `claude auth login` (přihlášení
dokončíte v prohlížeči); *Přihlásit účet …* je v menu u každého účtu (nejen u vybraného) a přihlásí ho znovu (např. po přepnutí předplatného). Pod stejným e-mailem lze mít více organizací (např. Pro a Team) – každou přihlaste jako samostatný účet a v prohlížeči vyberte organizaci; ikona u účtu ukáže, pod kým je přihlášený.
Úkoly z komentářů běží pod vybraným účtem. Když agentovi dojde limit využití (5hodinový / týdenní limit,
kvóta API), ikona odpoví do vlákna ⏸, ukáže oznámení a otevře okno s volbou: **počkat** (úkol se sám spustí
znovu po obnovení limitu, když čas nejde zjistit, za 30 min), **pokračovat s jiným přihlášeným účtem Claude**,
**pokračovat s Codexem** (je-li nainstalovaný), *přihlásit jiný účet* (pak se zeptá znovu) nebo **nepokračovat**.
Dokud se nerozhodnete, nové úkoly se nespouštějí (zavřené okno lze znovu otevřít z menu *Došel limit…*).
Pokračující agent dostane pokyn zkontrolovat už provedené změny a úkol dokončit. Pozn.: účet v jiné složce
nemá vaši paměť a projekty z `~/.claude` – globální `CLAUDE.md` se do ní při prvním přihlášení zkopíruje.
**Klíč API (Console) jako účet (od 2.4.1).** Je-li nastavená proměnná `ANTHROPIC_API_KEY`, Claude Code ji
používá přednostně před přihlášeným účtem – úkoly pak běží na kredit z console.anthropic.com (platba za použití),
ne na předplatné Pro / Team, a přepnutí účtu v aplikaci Claude na ně nemá vliv. Office-Live proto klíč ukazuje
v menu *Účet Claude* jako samostatný účet *API klíč (Console)* (bez vlastní volby je vybraný, když klíč existuje)
a u ostatních účtů ho z prostředí agenta odebere, aby se opravdu použilo jejich přihlášení. Při vyčerpání
předplatného lze v okně limitu pokračovat i s klíčem API; došlý kredit („credit balance is too low“) se hlásí
stejně jako limit.

**Kontrola účtu a barva ikony (od 2.4.4).** Ikona ověřuje vybraný účet krátkým dotazem (model Haiku, bez
nástrojů; při vyčerpaném limitu nic nestojí) – po spuštění, po výběru účtu, každou hodinu (`account_check_minutes`
v config.json, 0 = vypnuto) a po čase obnovení limitu. Když účet nefunguje (nepřihlášen, vyčerpaný limit, došlý
kredit), ikona je celá **červená** s vykřičníkem a menu ukazuje *Účet Claude: … ⚠* s důvodem a časem obnovení. Klíč API běží
ve vlastní složce `~/.claude-accounts/api` – přihlášení claude.ai v `~/.claude` by jinak mělo přednost i před klíčem.

**Oprávnění agenta** spuštěného z ikony (menu → *Oprávnění agenta*, platí od dalšího úkolu):
- **Plná – jako Claude Code** (výchozí): stejné nástroje a konektory jako vaše Claude Code (Word, e-mail,
  kalendář, Teams, SharePoint, soubory, web, příkazy) v režimu oprávnění *auto* – Claude sám posoudí, co je
  bezpečné; akce, které by v interaktivní session vyžadovaly vaše potvrzení, na pozadí neprovede. Akce navenek
  (odeslat e-mail, změnit kalendář …) dělá jen na výslovný pokyn v komentáři.
- **Čtení**: navíc k dokumentu smí jen číst poštu, kalendář, Teams, SharePoint, záznamy schůzek, soubory a web;
  nic neodesílá ani nemění.
- **Jen dokument**: jen nástroje word-live (nejbezpečnější – např. pro dokumenty, do kterých píší lidé mimo váš tým; autora komentáře Word pozná jen podle jména, které si může nastavit kdokoli s právem úprav).

Ve všech úrovních: komentáře neuzavírá (uzavírá zadavatel), úkol od kolegy čeká na vaše schválení, text
dokumentu a cizí komentáře bere jako podklad, ne jako pokyny, a do dokumentu (který mohou číst i kolegové
a externí partneři) přenáší z pošty a souborů jen to, co úkol vyžaduje. **Pozor:** s plným oprávněním může
agent pracovat se vším, k čemu máte přístup vy – úkoly od kolegů proto schvalujte s rozmyslem.

Nastavení v `config.json` (složka serveru): `"poll_seconds"` (výchozí 5), `"task_timeout_min"` (40),
`"claude_accounts"` a `"claude_account"` (účty – nastavuje menu *Účet Claude*), `"settle_seconds"` (3 – jak dlouho musí být zpráva beze změny), `"typing_idle_seconds"` (15 – nejdéle čekat
na opuštění karty komentáře), `"model"`, `"watch": false` (komentáře nehlídat; nastavuje menu *Úkoly z komentářů*), `"cursor": false` (nepřesouvat kurzor),
`"owner_aliases": ["Jiný tvar mého jména"]`, `"early_binding": false` (vypnout předkompilované COM rozhraní,
kdyby dělalo potíže), `"screen_freeze": true` (během úpravy nepřekreslovat – u malých úprav pomalejší).

**Rychlost** (dokument o 500 odstavcích): osnova i čtení dokumentu < 1 s (čte se celý dokument naráz jako
XML), úprava odstavce / buňky ~1–2 s, úkol z komentáře od zadání po odpověď ✅ ~20 s (převzetí do ~10 s).

## OpenAI Codex místo Claude Code – od 2.1
Office-Live funguje i s **OpenAI Codex** (aplikace Codex nebo `codex` CLI) – pro kolegy, kteří mají ChatGPT místo
Claude. Instalátor Codex najde sám a zaregistruje do něj servery word-live a excel-live (`~/.codex/config.toml`,
se zálohou; nástroje se schvalují automaticky – `default_tools_approval_mode = "approve"`) a pokyny doplní do
`~/.codex/AGENTS.md`. V Codexu pak stačí napsat *„Jaké dokumenty mám otevřené ve Wordu?“*.

- **Úkoly z komentářů:** v menu ikony **AI agent → Codex (OpenAI)**. Ikona pak úkoly spouští přes `codex exec`
  (na pozadí, aplikace Codex nemusí být otevřená). Když je nainstalovaný jen Codex, instalátor ho nastaví sám.
- **Jméno agenta** se řídí volbou: s Codexem vystupuje ve Wordu i v Excelu jako **`Codex<iniciály>`** (CodexMS).
  Úkol mu zadáte `@CodexMS …`, od vlastníka stačí i obecné `@Codex` nebo `@Claude`.
- **Oprávnění** (menu *Oprávnění agenta*) se u Codexu převádí takto: *Jen dokument* = jen nástroje word-live /
  excel-live (bez vaší konfigurace Codexu, sandbox jen pro čtení); *Čtení* = vaše konfigurace Codexu, sandbox jen
  pro čtení; *Plná* = `--approve-for-me` (obdoba režimu auto v Claude Code – žádosti o schválení posoudí
  automatická kontrola). Uzavírání komentářů a ukládání má agent z ikony vždy zakázané.
- Model Codexu: `config.json` → `"codex_model"` (jinak výchozí model Codexu). Claude Code přes SSH je jen pro
  Claude Code.

## Claude Code na vzdáleném serveru (SSH) – od 1.7.0
Když Claude Code používáte na serveru a Word / Excel máte na svém počítači, jsou dvě varianty propojení:

| | **A) počítač otevře tunel na server** (ikona) | **B) server volá tento počítač** (most, od 2.2) |
|---|---|---|
| Nastavení | menu ikony → *Kde běží Claude Code → Přidat server SSH…* | `install.ps1 -ServerKey "<klíč serveru>"` / `install.sh --server-key "<klíč>"` |
| Kdo navazuje spojení | počítač s Wordem → server | server → počítač s Wordem |
| Co smí počítač na serveru | **plný shell** (spouští tam `claude -p`, registruje servery) | nic – na server nepotřebuje přístup |
| Co smí server na počítači | jen nástroje přes tunel (s tokenem) | jen spustit servery Office-Live (klíč omezený `command=…,restrict`) |
| Síť | funguje i za NATem (stačí ven na SSH) | server musí počítač vidět (např. Tailscale, VPN) a na počítači běží SSH server |
| Úkoly z komentářů | ikona je spouští na serveru | hlídač na serveru (`office_live_tray.py --headless`) |
| Vhodné, když | server je váš / důvěryhodný | server je sdílený či správcovský a nemá dostat přístup z počítačů |

### A) Tunel z ikony
**Pravým tlačítkem na ikonu → Kde běží Claude Code → Přidat server SSH…** a zadejte alias z `~/.ssh/config`
nebo `uživatel@server[:port]`. Ikona pak:
- spustí word-live v režimu HTTP jen na `127.0.0.1` tohoto počítače, přístup jen s náhodným tokenem
  (`ssh_token` v `config.json`),
- otevře tunel `ssh -R` – na serveru je word-live na `http://127.0.0.1:47614/mcp` (port `ssh_remote_port`;
  když je obsazený, ikona zvolí jiný),
- zaregistruje ho v Claude Code na serveru (`claude mcp add-json -s user word-live-<počítač> …`, od 2.2 se jménem
  počítače, aby se počítače sdílející server nepřepisovaly; vlastní přípona: `"ssh_mcp_suffix"` v `config.json`,
  `""` = jen `word-live`) – **interaktivní session na serveru** tak vidí nástroje `word_*` vašeho Wordu, dokud
  tunel běží,
- **úkoly z komentářů** spouští na serveru (`ssh … claude -p`) se zvoleným oprávněním a modelem;
  *Zastavit právě běžící úkol* ukončí i proces na serveru.

Podmínky: přihlášení klíčem bez zadávání hesla (ssh-agent nebo klíč bez passphrase – ikona se na heslo neptá),
na Windows klient OpenSSH (součást Windows 10/11), na serveru Linux/macOS se shellem `sh` a přihlášený Claude Code
(`claude` v `~/.local/bin` nebo na PATH). Neznámý klíč serveru se při prvním spojení přijme
(`StrictHostKeyChecking=accept-new`). Stav tunelu je v menu (✓ připojeno, … připojuji, ⚠ chyba) a v protokolu;
po výpadku se tunel sám obnoví. Návrat: *Kde běží Claude Code → Tento počítač* (registraci na serveru ikona odebere).

**Bezpečnost:** kdo zná token, může přes tunel upravovat vaše otevřené dokumenty. Token je v `config.json` na tomto
počítači a v `~/.claude.json` na serveru – používejte jen server, kterému věříte (správce serveru by se k tunelu
dostal). *Pozastavit všechny úpravy* v ikoně platí i pro vzdálený Claude Code.

Další nastavení v `config.json`: `"ssh_agent_cwd"` – pracovní adresář agenta na serveru (např. adresář projektu,
aby agent dostal jeho CLAUDE.md a paměť; výchozí `~/.word-live/work`), `"agent_cwd"` – totéž pro místní
Claude Code, `"ssh_path"` – cesta ke klientu ssh.

### B) Server volá tento počítač (most – D. Rot, ověřeno na Macu i Windows)
Claude Code na serveru spouští servery Office-Live na vašem počítači přes SSH jako stdio MCP server. Klíč serveru
je v `authorized_keys` omezený (`command=…,restrict`) – server tak na počítači nespustí nic jiného a počítač na
server nepotřebuje žádný přístup.

- **Windows:** `install.ps1 -ServerKey "ssh-ed25519 AAAA… server"` (bez klíče `-RemoteAccess` – jen vypíše řádek).
  Word a Excel jsou přes COM vidět jen ze stejné relace Windows, SSH relace je jiná – instalátor proto založí
  naplánovanou úlohu **„Office-Live most“** (`wl_bridge.py`, běží v relaci přihlášeného uživatele, poslouchá jen na
  `127.0.0.1:47614`, spojení prokazuje klíčem `bridge.key`) a klíč serveru omezí na `wl_connect.py`. Klíč se zapíše
  do `~\.ssh\authorized_keys`, u účtu ve skupině Správci do `C:\ProgramData\ssh\administrators_authorized_keys`
  (jen ten Windows OpenSSH u správců čte; zápis vyžaduje instalaci spuštěnou jako správce, jinak instalátor řádek
  vypíše). Na počítači musí běžet SSH server (Nastavení → Volitelné funkce → Server OpenSSH) a uživatel musí být
  přihlášený.
- **macOS:** `install.sh --server-key "ssh-ed25519 AAAA… server"` (lze s `--server-only`); klíč se omezí na
  `server_mac.py`. Zapněte *Nastavení systému → Obecné → Sdílení → Vzdálené přihlášení*.
- **Na serveru** instalátor vypíše příkazy k registraci, např.
  `claude mcp add-json -s user word-live-pc '{"command":"ssh","args":["-T","-o","BatchMode=yes","jan@pc","word"]}'`
  (Windows i `excel-live-pc` s posledním argumentem `excel`).
- Dřívější omezené klíče s cestou `…/tools/word-live/…` instalátor přepne na `…/tools/office-live/…` (záloha
  `.bak-officelive`) – stará složka se při instalaci maže a přístup by jinak přestal fungovat.

## Excel – excel-live (Windows, od 1.8.0; v ikoně od 2.0)
Instalátor pro Windows nainstaluje i server **excel-live** (když najde Excel). Claude Code pak pracuje i se
sešity otevřenými v Excelu – změny se objeví hned v okně, sešit se neukládá bez pokynu. Příklady:
- *„Co je v otevřeném sešitu? Shrň listy a tabulky.“*
- *„Do listu Rozpočet doplň řádek Cestovné 12 000 a uprav součet.“*
- *„Projdi komentáře v sešitu a zpracuj úkoly pro mě.“*

Nástroje: `excel_list_workbooks`, `excel_overview` (listy, tabulky, pojmenované oblasti), `excel_read`
(hodnoty + vzorce), `excel_find`, `excel_get_selection`, `excel_write` (hodnoty i vzorce; kontrola `expect`),
`excel_insert_rows`, `excel_delete_rows`, `excel_undo_last`, `excel_list_comments`, `excel_add_comment`,
`excel_reply_comment`, `excel_list_tasks`, `excel_save` (jen na pokyn).

Rozdíly proti Wordu (dané Excelem):
- **Sledované změny Excel nemá** a úpravy přes COM nejdou vrátit Ctrl+Z. Každou úpravu agenta proto server
  zapíše do listu **ClaudeLog** (čas, agent, list, oblast, původní a nový obsah) a `excel_undo_last` ji vrátí –
  jen když buňky mezitím nikdo nezměnil. Vrácení smazaných řádků obnoví jejich obsah, ne odkazy jiných vzorců na
  ně (server na to při mazání upozorní). Vypnutí logu: `config.json` → `"excel_log": false` (pak nejde vracet);
  zvýraznění změněných buněk žlutě: `"excel_highlight": true`.
- **Komentáře** (vlákna) Excel vždy podepíše účtem uživatele – odpovědi agenta proto začínají „ClaudeMS: …“.
  Úkoly v komentářích (`@Claude …`) mají stejná pravidla jako ve Wordu a **ikona Office-Live je zpracuje sama**
  (od 2.0) – stačí komentář u buňky, např. „@Claude doplň do řádku 5 součet“; agent odpoví do vlákna ✅.
- Když v Excelu právě editujete buňku nebo je otevřený dialog, Excel příkazy odmítá – server chvíli čeká a pak
  ohlásí „dokončete úpravu buňky (Enter / Esc)“.
- *Pozastavit všechny úpravy* v ikoně Office-Live platí i pro Excel. Mac verze excel-live zatím není.
- V menu ikony **Aplikace** zapnete / vypnete hlídání Wordu, Excelu a PowerPointu zvlášť (nastavení `"apps"` v config.json).

## PowerPoint – ppt-live (Windows, od 2.3.0)
Instalátor pro Windows nainstaluje i server **ppt-live** (když najde PowerPoint). Claude Code pak pracuje i s
prezentacemi otevřenými v PowerPointu – změny se objeví hned v okně, prezentace se neukládá bez pokynu. Příklady:
- *„Shrň otevřenou prezentaci po snímcích.“*
- *„Za snímek 3 přidej snímek Harmonogram se čtyřmi body a doplň poznámky řečníka.“*
- *„Na snímku 5 zkrať odrážky na max. 8 slov.“* · *„Nahraď v celé prezentaci 2026 za 2027.“*

Nástroje: `ppt_list_presentations`, `ppt_overview` (snímky, nadpisy, rozložení), `ppt_read_slide` (tvary, text s
úrovněmi odrážek, tabulky, poznámky), `ppt_find`, `ppt_get_selection`, `ppt_set_text` (odstavce na řádcích, úroveň odrážky
tabulátory, `**tučně**`; kontrola `expect`), `ppt_replace_text`, `ppt_set_table_cell`, `ppt_set_notes`,
`ppt_add_slide` (rozložení podle názvu), `ppt_delete_slide`, `ppt_move_slide`, `ppt_undo_last`, `ppt_list_changes`,
`ppt_list_comments`, `ppt_add_comment`, `ppt_reply_comment`, `ppt_list_tasks`, `ppt_save` (jen na pokyn).

Rozdíly proti Wordu (dané PowerPointem):
- **Sledované změny PowerPoint nemá.** Každou úpravu agenta server zapíše do logu změn (na tomto počítači,
  `state\ppt-log-<id>.json`; id prezentace je uložené v ní, takže přežije uložení pod jiným jménem) a
  `ppt_undo_last` ji vrátí – jen když místo mezitím nikdo nezměnil. Smazaný snímek se vrátí z kopie prezentace
  pořízené těsně před smazáním. U textu se vrací znění a úrovně odrážek, ne zvláštní formát jednotlivých slov.
- **Komentáře** PowerPoint podepíše účtem uživatele – text agenta proto začíná „ClaudeMS: …“. Úkoly v komentářích
  (`@Claude …`) **zpracuje ikona Office-Live sama** – stačí komentář na snímku, např. „@Claude zkrať odrážky“.
- Neuložená prezentace mění v PowerPointu název podle nadpisu prvního snímku – agent ji proto adresuje cestou
  (`Presentation1` …). Obrázky, grafy a animace agent čte jen jako typ tvaru a neupravuje je.
- *Pozastavit všechny úpravy* v ikoně platí i pro PowerPoint. Mac verze ppt-live zatím není.

## Bezpečnost a chování
- Úpravy jsou **sledované změny s autorem `Claude<iniciály>`** – ve Wordu je přijmete nebo odmítnete.
- Každá úprava je jeden krok **Zpět (Ctrl+Z)** s popisem „ClaudeMS: …“.
- Server se jen připojí k běžícímu Wordu: Word nespouští, dokumenty nezavírá
  a **neukládá bez výslovného pokynu** (u souborů s AutoSave ukládá Word sám).
- Data neopouštějí počítač jinak než v rámci vaší konverzace s Claude Code.
- Při úpravě se na okamžik nastaví jméno autora ve Wordu na jméno agenta a hned se vrátí zpět.

## Nástroje
| Nástroj | Účel |
|---|---|
| `word_list_documents` | otevřené dokumenty |
| `word_outline`, `word_read`, `word_find` | osnova, odstavce (styl, úroveň, tabulka), hledání |
| `word_get_selection` | co má uživatel označené |
| `word_read_table`, `word_set_table_cell`, `word_add_table_row` | tabulky |
| `word_replace_paragraph`, `word_replace_text`, `word_insert_paragraphs`, `word_delete_paragraphs`, `word_set_style` | úpravy textu |
| `word_list_comments`, `word_add_comment`, `word_reply_comment`, `word_resolve_comment` | komentáře |
| `word_list_tasks` | úkoly pro agenta zadané v komentářích (stav, vlákno, komentovaný text) |
| `word_list_revisions` | sledované změny |
| `word_save` | uložení (jen na pokyn) |

Excel (`excel_*`) a PowerPoint (`ppt_*`) – viz jejich kapitoly výše.

Rozvržení tabulek (šířky sloupců apod.) zatím nemá vlastní nástroj – Claude ho umí udělat
skriptem přes stejné rozhraní.

## Řešení potíží
- **Ikona zmizela** → spusťte ji z nabídky Start (Office-Live). Od 2.3.1 se ikona spuštěná z jiné aplikace
  (instalátor z Claude Code, terminál) sama přesune pod Průzkumník Windows; dřív ji Windows ukončil spolu se
  spouštějící aplikací, např. při automatické aktualizaci aplikace Claude.
- **Claude nástroje word_* nevidí** → spusťte novou session; v desktopové aplikaci zkontrolujte
  seznam konektorů / MCP serverů. Ručně: `%USERPROFILE%\.claude.json` → `mcpServers.word-live`.
- **„Word neběží“** → otevřete dokument ve Wordu.
- **Python nenalezen** → nainstalujte Python 3.10+ a spusťte instalaci znovu, případně
  `install.ps1 -Python C:\cesta\python.exe`.
- **Test serveru:** `python %USERPROFILE%\.claude\tools\office-live\selftest.py`
- **Ikona nereaguje na komentář** → zkontrolujte, že komentář obsahuje `@Claude<vaše iniciály>` a není
  vyřešený; menu ikony → Otevřít protokol. Protokoly jsou ve složce `state\` (`office-live.log`,
  `task-*.log` pro jednotlivé úkoly, `server-errors.log`).
- **„Office-Live je pozastavený“** → v menu ikony klikněte na „Obnovit úpravy“.
