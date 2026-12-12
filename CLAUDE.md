# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## O projektu

Pokladna pro kovárnu: tablet v lokální WiFi naklikává prodeje a Flask server na PC je zapisuje do měsíčního Excelu (list `Tržby`). Celý kód, UI, komentáře, chybové hlášky i commit zprávy jsou **česky** – drž se toho.

## Příkazy

```bash
pip install -r backend/requirements.txt   # Flask, flask-cors, openpyxl (pinned verze)
cd backend && python server.py            # server na 0.0.0.0:5000, servíruje i frontend
start_server.bat                          # totéž pro uživatele (zkontroluje Python, doinstaluje závislosti)
```

Build ani linter není. Testy:

```bash
pip install -r tests/requirements-dev.txt                    # + pytest
python -m pytest                                             # backend + API (pytest.ini -> tests/)
python -m pytest tests/test_excel_handler.py -k naramek      # jeden test
cd tests/e2e && npm install && npm test                      # frontend v Edge (Playwright, channel msedge)
```

- Testy pracují s **vygenerovaným** Excelem (`tests/fixture_excel.py`, stejná struktura jako skutečný soubor včetně zdvojených řádků v 8. dni). Skutečná data zákazníka (`*.xlsx`) do gitu nepatří.
- Fixture `handler` (`tests/conftest.py`) přesměruje `EXCEL_FILE`, `DATA_DIR`, `CONFIG_FILE` do `tmp_path` – testy nesmí sahat na `data/` ani `backend/config.json`.
- E2E (`tests/e2e/frontend.test.js`) spustí server přes `run_server.py` v dočasné složce na portu 5055 (`E2E_PORT`), Python bere z `PYTHON` (výchozí `python`), Excel upravuje přes `excel_tool.py`. Nainstalovat bez stahování prohlížeče: `PLAYWRIGHT_SKIP_BROWSER_DOWNLOAD=1 npm install`.

`backend/analyze_excel.py` a `analyze_structure.py` jsou jednorázové diagnostické skripty s natvrdo zadanou cestou k Excelu; aplikace je nepoužívá.

## Architektura

- `backend/server.py` – tenká Flask vrstva: REST endpointy (seznam v README) + catch-all route, která servíruje `frontend/` jako statické soubory. Veškerá logika je v `excel_handler.py`.
- `backend/excel_handler.py` – všechna práce s Excelem, konfigurací, archivem a zálohami.
- `frontend/` – vanilla HTML/CSS/JS bez build kroku. **Žádná potvrzovací okna (`confirm()`)** – obsluha je výslovně nechce (storno, Vymazat vše i přepnutí režimu proběhnou hned); e2e test hlídá, že se žádný dialog neobjeví. `app.js` drží stav (`products`, `cart`, `stornoMode`) v globálních proměnných, volá API na `window.location.origin`. Když API selže, zobrazí natvrdo zadané výchozí produkty.

### Struktura Excelu (konstanty v `excel_handler.py`)

- Bloky dnů se hledají dynamicky (`find_day_blocks`), žádná pevná výška: den N = N-tá hlavička `Produkt` ve sloupci B shora, blok končí prvním `Celkem` ve sloupci A před další hlavičkou. Produkty jsou řádky mezi nimi (`product_rows`), takže každý den může mít jiný počet produktů. Číslo ve sloupci A hlavičky (pokud je číselné) musí sedět s pořadím – jinak se do dne nezapisuje (chybějící/přebývající den). Blok bez `Celkem` je chyba.
- Upload (`check_month_blocks`) i každý zápis (`get_day_block`) používají stejnou detekci; chybová hláška říká, který den a řádek je špatně.
- Sloupce: A číslo (nebo text `Celkem`), B produkt, C cena, D kusy (sem se zapisuje), E vzorec `=D*C`.
- Seznam produktů pro UI se čte z **dnešního dne** (`load_products_from_excel`), záložně z 1. dne (chyba v bloku, Excel z jiného měsíce); `/api/products` vrací i `day`. Frontend ho obnovuje každých 5 minut (`refreshProducts`, při chybě nechá starý seznam), takže položky přidané do Excelu během měsíce se objeví samy. Položky v košíku mají vlastní `id` (`nextCartId`) a slučují se podle názvu + ceny, ne podle `id` produktu – to se po obnovení seznamu může změnit.
- Zakázky (položky bez řádku se shodným názvem + cenou) se zapisují do prvního prázdného řádku a dostanou `CUSTOM_MARK` („Zakázka“) ve sloupci A. `load_products_from_excel` takové řádky vynechá – zákazník nechce zakázky v seznamu pokladny. Storno a opakovaný prodej zakázky je normálně najdou (párování název + cena).
- Když se zakázka zapíše do řádku mimo rozsah `=SUM(E..:E..)` v řádku `Celkem` (řádek vložený přímo nad `Celkem` Excel do součtu nepřidá), `ensure_total_covers_row` rozsah rozšíří; jiný tvar vzorce jen zaloguje.
- Zápis i storno párují položky podle **názvu (trim + lowercase) a ceny** (`find_product_row_in_day`), ne podle `id` – stejný název je v Excelu víckrát s různou cenou (Náramek 500/600/750, G. Zvířátka…). Položka bez shodného názvu i ceny se při prodeji zapíše jako nový řádek (zakázka), storno ji odmítne. `id` je jen pro frontend; zakázky mají `id = Date.now()`.

### Klíčové chování, které je potřeba zachovat

- **Globální stav modulu:** `EXCEL_FILE` a `EXCEL_MONTH` se načtou z `backend/config.json` při importu a `set_excel_file` je mění přes `global`. Předpokládá se jeden proces serveru.
- **Měsíční hlídání:** `get_month_error()` blokuje objednávky i storno, pokud `excel_month` ≠ aktuální měsíc. Upload (`save_uploaded_excel`) ověří list a počet denních bloků pro aktuální měsíc a dosavadní soubor archivuje do `data/archiv/RRRR-MM_název.xlsx`. Nahraný soubor uloží do `data/`; při stejném názvu se starý zálohuje jako `data/backup/*_PREPSANO_*`.
- **Atomicita zápisu:** objednávka se uloží celá, nebo vůbec. Zakázka (produkt, který v daném dni není) se zapíše do prvního prázdného řádku **nad řádkem `Celkem`**. Když volný řádek není, workbook se zavře bez uložení. Storno nejdřív ověří všechny položky (musí v daném dni existovat a nesmí jít pod nulu) a teprve potom zapisuje.
- **Zálohy:** `auto_backup_if_needed()` se volá před každým zápisem a do `backup/` vedle `EXCEL_FILE` (tj. `data/backup/`) uloží zálohu, pokud tam ještě žádný soubor nemá v názvu dnešní datum.
- **Kódování konzole:** `server.py` přepíná stdout/stderr na UTF-8 s `errors='replace'`. Windows konzole (cp1250) jinak spadne na znacích jako `✓`/`→` v logu a shodí zápis do Excelu. Neodstraňovat.
- **Excel otevírat jen přes `open_workbook()`**, nikdy `openpyxl.load_workbook(cesta)`. To nechává soubor otevřený, dokud ho neuklidí garbage collector. Windows pak nedovolí soubor přepsat při uploadu (falešná hláška „není otevřený v Excelu?“) a Excel ho může otevřít jen pro čtení.
- `PermissionError` při zápisu obvykle znamená, že je Excel otevřený v aplikaci Excel.

## Data a git

`*.xlsx`, `data/`, `backup/` a `backend/config.json` jsou v `.gitignore` (citlivá data zákazníků a lokální nastavení). Nikdy je necommituj. `DEFAULT_EXCEL_FILE` je jen záložní cesta pro případ, že `config.json` chybí.
