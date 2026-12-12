import openpyxl
import calendar
from datetime import datetime
import io
import json
import os
import re
import shutil
from werkzeug.utils import secure_filename

# KONFIGURACE
# Excel soubor se nahrává z webového rozhraní (⚙️ Nastavení) do složky data/
# a cesta k němu se ukládá do config.json vedle tohoto souboru.
BACKEND_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_FILE = os.path.join(BACKEND_DIR, 'config.json')
DATA_DIR = os.path.join(os.path.dirname(BACKEND_DIR), 'data')
ARCHIVE_DIR = os.path.join(DATA_DIR, 'archiv')  # Excely z předchozích měsíců
DEFAULT_EXCEL_FILE = r"C:\Users\martin.korcak\Downloads\Tabulka tržeb.xlsx"
WORKSHEET_NAME = "Tržby"

# Struktura Excelu: dny jdou v listu za sebou. Každý den začíná hlavičkou
# 'Produkt' ve sloupci B a končí řádkem 'Celkem' ve sloupci A. Mezi nimi jsou
# produkty - každý den jich může mít jiný počet (viz find_day_blocks).

# Sloupce
COL_NUMBER = 1  # A
COL_PRODUCT = 2  # B
COL_PRICE = 3  # C
COL_QUANTITY = 4  # D
COL_TOTAL = 5  # E


def open_workbook(path, read_only=False):
    """
    Otevře Excel přes kopii v paměti. openpyxl.load_workbook(cesta) nechává soubor
    otevřený, dokud ho Python někdy později neuklidí - Windows pak soubor nedovolí
    přepsat při nahrání nového Excelu a Excel ho může otevřít jen pro čtení.
    Vždy používat místo openpyxl.load_workbook.
    """
    with open(path, 'rb') as f:
        data = io.BytesIO(f.read())
    return openpyxl.load_workbook(data, read_only=read_only)


def load_config():
    """Načte konfiguraci z config.json (pokud existuje)."""
    try:
        if os.path.exists(CONFIG_FILE):
            with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
                return json.load(f)
    except Exception as e:
        print(f"Chyba při načítání konfigurace: {str(e)}")
    return {}


EXCEL_FILE = load_config().get('excel_file') or DEFAULT_EXCEL_FILE
# Měsíc, pro který byl Excel nahrán, ve formátu "RRRR-MM" (None = neznámý)
EXCEL_MONTH = load_config().get('excel_month')

MONTH_NAMES = ['leden', 'únor', 'březen', 'duben', 'květen', 'červen',
               'červenec', 'srpen', 'září', 'říjen', 'listopad', 'prosinec']


def current_month():
    return datetime.now().strftime("%Y-%m")


def month_label(month):
    """'2026-10' -> 'říjen 2026'"""
    if not month:
        return None
    year, mon = month.split('-')
    return f"{MONTH_NAMES[int(mon) - 1]} {year}"


def days_in_month(month):
    year, mon = map(int, month.split('-'))
    return calendar.monthrange(year, mon)[1]


def get_month_error():
    """
    Vrátí text chyby, pokud je nahraný Excel pro jiný měsíc než aktuální,
    jinak None. Zápis do Excelu z jiného měsíce by smíchal data.
    """
    if EXCEL_MONTH and EXCEL_MONTH != current_month():
        return (f"Excel je nahraný pro {month_label(EXCEL_MONTH)}, ale teď je "
                f"{month_label(current_month())}. Nahrajte nový Excel v Nastavení "
                f"(předchozí se automaticky uloží do archivu).")
    return None


def get_config():
    """Vrátí aktuální konfiguraci pro webové rozhraní."""
    return {
        "excel_file": EXCEL_FILE,
        "excel_filename": os.path.basename(EXCEL_FILE),
        "exists": os.path.exists(EXCEL_FILE),
        "excel_month": EXCEL_MONTH,
        "excel_month_label": month_label(EXCEL_MONTH),
        "month_error": get_month_error()
    }


def is_header_value(value):
    """Hlavička denního bloku = text 'Produkt' ve sloupci B."""
    return isinstance(value, str) and value.strip().lower() == 'produkt'


def is_total_value(value):
    """Konec denního bloku = text 'Celkem' ve sloupci A."""
    return isinstance(value, str) and value.strip().lower() == 'celkem'


# Zakázky z pokladny se zapisují do volného řádku s tímto textem ve sloupci A.
# Podle něj se nezobrazují v seznamu produktů pokladny (jsou jednorázové).
CUSTOM_MARK = "Zakázka"


def is_custom_value(value):
    """Řádek se zakázkou = text 'Zakázka' ve sloupci A."""
    return isinstance(value, str) and value.strip().lower() == CUSTOM_MARK.lower()


def is_number(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool)


BLOCK_RULE = ("každý den začíná hlavičkou 'Produkt' ve sloupci B "
              "a končí řádkem 'Celkem' ve sloupci A")


def find_day_blocks(ws):
    """
    Najde denní bloky v listu. Den N je N-tá hlavička 'Produkt' (sloupec B) v pořadí
    shora, blok končí prvním řádkem 'Celkem' (sloupec A) před další hlavičkou.
    Dny tak můžou mít různý počet produktů (řádků).

    Returns:
        list: index 0 = den 1, každý prvek je dict
            {"day", "header_row", "total_row", "error"}
            error je None, nebo text, proč do bloku nelze zapisovat.
    """
    headers = []     # (číslo řádku, hodnota ve sloupci A)
    total_rows = []
    for row_num, (col_a, col_b) in enumerate(
            ws.iter_rows(min_col=COL_NUMBER, max_col=COL_PRODUCT, values_only=True), start=1):
        if is_header_value(col_b):
            headers.append((row_num, col_a))
        elif is_total_value(col_a):
            total_rows.append(row_num)

    blocks = []
    for i, (header_row, col_a) in enumerate(headers):
        day = i + 1
        next_header = headers[i + 1][0] if i + 1 < len(headers) else None
        total_row = next((r for r in total_rows
                          if r > header_row and (next_header is None or r < next_header)), None)

        error = None
        if is_number(col_a) and col_a != day:
            # Číslo dne ve sloupci A nesedí s pořadím - nějaký den chybí nebo přebývá
            error = (f"Hlavička na řádku {header_row} je {day}. den v pořadí, ale ve sloupci A "
                     f"má číslo {format_price(col_a)}. Nechybí, nebo nepřebývá před ní nějaký den?")
        elif total_row is None:
            where = f" před dalším dnem (řádek {next_header})" if next_header else ""
            error = (f"Den {day} (hlavička na řádku {header_row}) nemá řádek 'Celkem' "
                     f"ve sloupci A{where}. Podle něj aplikace pozná, kde den končí.")

        blocks.append({"day": day, "header_row": header_row,
                       "total_row": total_row, "error": error})
    return blocks


def get_day_block(ws, day):
    """
    Vrátí (blok, None) pro daný den, nebo (None, text chyby), když blok chybí
    nebo do něj nejde bezpečně zapisovat.
    """
    blocks = find_day_blocks(ws)
    if day > len(blocks):
        return None, (f"V Excelu chybí den {day}: list '{WORKSHEET_NAME}' má jen {len(blocks)} "
                      f"dní ({BLOCK_RULE}). Ujistěte se, že Excel odpovídá tomuto měsíci.")
    block = blocks[day - 1]
    if block['error']:
        return None, block['error']
    return block, None


def product_rows(block):
    """Čísla řádků s produkty daného dne (mezi hlavičkou a řádkem 'Celkem')."""
    return range(block['header_row'] + 1, block['total_row'])


def validate_excel_file(path):
    """
    Ověří, že soubor je Excel s listem WORKSHEET_NAME.
    Vrací text chyby, nebo None, pokud je soubor v pořádku.
    """
    if not os.path.isfile(path):
        return f"Soubor nenalezen: {path}"

    if not path.lower().endswith(('.xlsx', '.xlsm')):
        return "Soubor musí být ve formátu .xlsx nebo .xlsm"

    try:
        wb = open_workbook(path, read_only=True)
        sheet_names = wb.sheetnames
        wb.close()
    except Exception as e:
        return f"Soubor nelze otevřít jako Excel: {str(e)}"

    if WORKSHEET_NAME not in sheet_names:
        return f"Soubor neobsahuje list '{WORKSHEET_NAME}' (nalezené listy: {', '.join(sheet_names)})"

    return None


def check_month_blocks(path, month):
    """
    Ověří, že Excel má denní blok pro každý den daného měsíce.
    Vrací text chyby, nebo None, pokud je soubor v pořádku.
    """
    wb = open_workbook(path)
    try:
        blocks = find_day_blocks(wb[WORKSHEET_NAME])
    finally:
        wb.close()

    needed = days_in_month(month)
    # Nejdřív chyby v jednotlivých dnech - často vysvětlují i to, proč dny chybí
    for block in blocks[:needed]:
        if block['error']:
            return block['error']

    if len(blocks) < needed:
        return (f"{month_label(month).capitalize()} má {needed} dní, ale list '{WORKSHEET_NAME}' "
                f"jich obsahuje jen {len(blocks)} ({BLOCK_RULE}). Doplňte chybějící dny.")
    return None


def archive_current_excel():
    """
    Zkopíruje aktuální Excel do data/archiv/ jako 'RRRR-MM_název.xlsx' podle
    měsíce, pro který byl nahrán. Volá se před nahráním nového souboru.

    Returns:
        str: cesta k archivní kopii, nebo None, pokud nebylo co archivovat
    """
    if not os.path.exists(EXCEL_FILE):
        return None

    os.makedirs(ARCHIVE_DIR, exist_ok=True)
    month = EXCEL_MONTH or datetime.fromtimestamp(os.path.getmtime(EXCEL_FILE)).strftime("%Y-%m")
    name, ext = os.path.splitext(os.path.basename(EXCEL_FILE))
    archive_path = os.path.join(ARCHIVE_DIR, f"{month}_{name}{ext}")
    if os.path.exists(archive_path):
        # Stejný měsíc už v archivu je (soubor se nahrával víckrát) - nepřepisuj ho
        timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        archive_path = os.path.join(ARCHIVE_DIR, f"{month}_{name}_{timestamp}{ext}")

    shutil.copy2(EXCEL_FILE, archive_path)
    print(f"Předchozí Excel archivován: {archive_path}")
    return archive_path


def set_excel_file(path, month=None):
    """
    Ověří a nastaví novou cestu k Excel souboru a uloží ji do config.json.

    Args:
        path (str): cesta k Excel souboru
        month (str): měsíc "RRRR-MM", pro který soubor platí (None = beze změny)

    Returns:
        dict: {"success": bool, "message": str, "error": str (volitelné)}
    """
    global EXCEL_FILE, EXCEL_MONTH

    path = (path or '').strip().strip('"').strip()
    if not path:
        return {"success": False, "error": "Cesta k souboru nesmí být prázdná"}

    error = validate_excel_file(path)
    if error:
        return {"success": False, "error": error}

    config = load_config()
    config['excel_file'] = path
    if month:
        config['excel_month'] = month
    try:
        with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
            json.dump(config, f, ensure_ascii=False, indent=2)
    except Exception as e:
        return {"success": False, "error": f"Nepodařilo se uložit konfiguraci: {str(e)}"}

    EXCEL_FILE = path
    if month:
        EXCEL_MONTH = month
    print(f"Nastavena nová cesta k Excelu: {EXCEL_FILE}")
    return {"success": True, "message": "Cesta k Excel souboru byla uložena"}


def save_uploaded_excel(uploaded_file):
    """
    Uloží Excel nahraný z webového rozhraní do složky data/ a nastaví ho
    jako aktuální soubor pro tento měsíc. Dosavadní Excel nejdřív uloží
    do data/archiv/. Pokud v data/ soubor se stejným názvem už je,
    zazálohuje ho navíc do data/backup/.

    Args:
        uploaded_file: werkzeug FileStorage z request.files

    Returns:
        dict: {"success": bool, "message": str, "error": str (volitelné)}
    """
    filename = secure_filename(uploaded_file.filename or '')
    if not filename.lower().endswith(('.xlsx', '.xlsm')):
        return {"success": False, "error": "Soubor musí být ve formátu .xlsx nebo .xlsm"}

    os.makedirs(DATA_DIR, exist_ok=True)
    month = current_month()
    target = os.path.join(DATA_DIR, filename)
    tmp_path = os.path.join(DATA_DIR, '_nahravani' + os.path.splitext(filename)[1])

    try:
        uploaded_file.save(tmp_path)

        error = validate_excel_file(tmp_path) or check_month_blocks(tmp_path, month)
        if error:
            return {"success": False, "error": error}

        archive_path = archive_current_excel()

        # Nepřepisuj existující soubor bez zálohy
        if os.path.exists(target):
            backup_dir = os.path.join(DATA_DIR, 'backup')
            os.makedirs(backup_dir, exist_ok=True)
            name, ext = os.path.splitext(filename)
            timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
            backup_path = os.path.join(backup_dir, f"{name}_PREPSANO_{timestamp}{ext}")
            shutil.copy2(target, backup_path)
            print(f"Původní soubor zazálohován: {backup_path}")

        os.replace(tmp_path, target)

    except PermissionError:
        return {"success": False, "error": f"Soubor {filename} nelze přepsat - není otevřený v Excelu?"}
    except Exception as e:
        return {"success": False, "error": f"Chyba při ukládání souboru: {str(e)}"}
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)

    result = set_excel_file(target, month)
    if result['success']:
        result['message'] = f"Soubor {filename} byl nahrán pro {month_label(month)}"
        if archive_path:
            result['message'] += f", předchozí uložen do archivu jako {os.path.basename(archive_path)}"
    return result


def load_products_from_excel(day=None):
    """
    Načte seznam produktů pro pokladnu z dnešního dne v Excelu, aby se v ní
    objevily i položky přidané do Excelu v průběhu měsíce. Když dnešní den nejde
    použít (chyba v bloku, Excel z jiného měsíce), vezme produkty z 1. dne.

    Args:
        day (int): den v měsíci (None = dnes)

    Returns:
        dict: {"products": [{"id", "name", "price"}], "day": den, ze kterého jsou}
    """
    empty = {"products": [], "day": None}
    try:
        if not os.path.exists(EXCEL_FILE):
            print(f"VAROVÁNÍ: Excel soubor nenalezen: {EXCEL_FILE}")
            return empty

        if day is None:
            # Excel z jiného měsíce: dnešní číslo dne v něm nic neznamená
            day = 1 if get_month_error() else datetime.now().day

        wb = open_workbook(EXCEL_FILE)
        ws = wb[WORKSHEET_NAME]

        block, error = get_day_block(ws, day)
        if error and day != 1:
            print(f"VAROVÁNÍ: produkty nejde načíst ze dne {day} ({error}), beru 1. den")
            day = 1
            block, error = get_day_block(ws, day)
        if error:
            wb.close()
            print(f"CHYBA při načítání produktů: {error}")
            return empty

        products = []

        # Projdi všechny řádky dne (mezi hlavičkou a 'Celkem'), zakázky vynech
        for row_num in product_rows(block):
            if is_custom_value(ws.cell(row=row_num, column=COL_NUMBER).value):
                continue
            product_name = ws.cell(row=row_num, column=COL_PRODUCT).value
            price = ws.cell(row=row_num, column=COL_PRICE).value

            # Přidej pouze produkty s názvem a cenou
            if product_name and price:
                # Normalize název (odstranit bílé znaky)
                product_name = str(product_name).strip()
                if product_name:
                    products.append({
                        'id': len(products) + 1,
                        'name': product_name,
                        'price': float(price) if price else 0
                    })

        wb.close()
        print(f"Načteno {len(products)} produktů z Excelu (den {day})")
        return {"products": products, "day": day}

    except Exception as e:
        print(f"Chyba při načítání produktů: {str(e)}")
        import traceback
        traceback.print_exc()
        return empty


def same_price(a, b):
    """Porovná ceny bez ohledu na typ (int/float/text z Excelu)."""
    try:
        return abs(float(a) - float(b)) < 0.005
    except (TypeError, ValueError):
        return False


def format_price(price):
    """150.0 -> '150', 12.5 -> '12.5'"""
    try:
        return f"{float(price):g}"
    except (TypeError, ValueError):
        return str(price)


def find_product_row_in_day(ws, block, product_name, price):
    """
    Najde řádek pro daný produkt v konkrétním dni podle názvu A ceny.
    Stejný název může být v Excelu víckrát s různou cenou (např. Náramek 500/600/750),
    proto samotný název nestačí - kusy by se připsaly k prvnímu řádku s jinou cenou.
    Vrací číslo řádku nebo None, pokud produkt s touto cenou nebyl nalezen.
    """
    product_name_normalized = product_name.strip().lower()

    for row_num in product_rows(block):
        cell_product = ws.cell(row=row_num, column=COL_PRODUCT).value

        if cell_product and str(cell_product).strip().lower() == product_name_normalized:
            if same_price(ws.cell(row=row_num, column=COL_PRICE).value, price):
                return row_num

    return None


def find_empty_row_in_day(ws, block):
    """
    Najde první prázdný řádek v daném dni pro přidání vlastního produktu.
    Vrací číslo řádku nebo None, pokud není volný řádek.
    Hledá jen nad řádkem "Celkem", aby se nepřepsal součtový vzorec.
    """
    for row_num in product_rows(block):
        cell_product = ws.cell(row=row_num, column=COL_PRODUCT).value
        cell_price = ws.cell(row=row_num, column=COL_PRICE).value

        if not cell_product and not cell_price:
            return row_num

    return None


TOTAL_SUM_RE = re.compile(r'^=\s*SUM\(\s*\$?E\$?(\d+)\s*:\s*\$?E\$?(\d+)\s*\)\s*$', re.IGNORECASE)


def ensure_total_covers_row(ws, block, row_num):
    """
    Zajistí, aby součet v řádku 'Celkem' (sloupec E) zahrnoval daný řádek.
    Když se v Excelu vloží řádek přímo nad 'Celkem', Excel rozsah =SUM(E..:E..)
    nerozšíří a zakázka zapsaná do takového řádku by se do součtu dne nepočítala.
    Upravuje jen jednoduchý vzorec =SUM(Exx:Eyy), jiný jen zaloguje.
    """
    cell = ws.cell(row=block['total_row'], column=COL_TOTAL)
    formula = cell.value
    match = TOTAL_SUM_RE.match(formula) if isinstance(formula, str) else None
    if not match:
        print(f"  ! Součet v řádku 'Celkem' ({cell.coordinate}) není ve tvaru =SUM(E..:E..) "
              f"({formula!r}), zkontrolujte, že zahrnuje řádek {row_num}")
        return

    start, end = sorted((int(match.group(1)), int(match.group(2))))
    if start <= row_num <= end:
        return

    start, end = min(start, row_num), max(end, row_num)
    cell.value = f"=SUM(E{start}:E{end})"
    print(f"  ✓ Součet dne rozšířen: {formula} → {cell.value}")


def add_order_to_excel(order_data):
    """
    Přidá objednávku do Excelu pro aktuální den.

    Args:
        order_data (dict): {
            "timestamp": "2024-01-15 14:30:00",
            "items": [
                {"name": "Produkt 1", "price": 100, "quantity": 2},
                {"name": "Produkt 2", "price": 50, "quantity": 1}
            ],
            "total": 250
        }

    Returns:
        dict: {"success": bool, "message": str, "error": str (volitelné)}
    """
    try:
        if not os.path.exists(EXCEL_FILE):
            error_msg = f"Excel soubor nenalezen: {EXCEL_FILE}"
            print(f"CHYBA: {error_msg}")
            return {"success": False, "error": error_msg}

        # Nezapisuj do Excelu z jiného měsíce - data by se smíchala
        error_msg = get_month_error()
        if error_msg:
            print(f"CHYBA: {error_msg}")
            return {"success": False, "error": error_msg}

        # Automatická záloha (pokud dnes ještě nebyla)
        auto_backup_if_needed()

        # Otevři Excel
        wb = open_workbook(EXCEL_FILE)
        ws = wb[WORKSHEET_NAME]

        # Zjisti aktuální den v měsíci
        timestamp = datetime.strptime(order_data['timestamp'], "%Y-%m-%d %H:%M:%S")
        current_day = timestamp.day

        print(f"\n{'='*60}")
        print(f"Ukládám objednávku pro den {current_day}. {timestamp.month}. {timestamp.year}")
        print(f"{'='*60}")

        # Najdi blok pro tento den (hlavička 'Produkt' ... řádek 'Celkem')
        block, error_msg = get_day_block(ws, current_day)
        if error_msg:
            print(f"CHYBA: {error_msg}")
            wb.close()
            return {"success": False, "error": error_msg}
        print(f"Den {current_day}: řádky {block['header_row']}–{block['total_row']}")

        # Projdi všechny položky v objednávce
        for item in order_data['items']:
            product_name = item['name']
            quantity = item['quantity']
            price = item['price']

            print(f"\nZpracovávám: {product_name} za {format_price(price)} Kč (× {quantity})")

            # Najdi řádek s tímto produktem a cenou (jinak se přidá jako nový řádek)
            product_row = find_product_row_in_day(ws, block, product_name, price)

            if product_row:
                # Produkt nalezen - navýš množství
                current_quantity = ws.cell(row=product_row, column=COL_QUANTITY).value or 0
                new_quantity = current_quantity + quantity
                ws.cell(row=product_row, column=COL_QUANTITY, value=new_quantity)
                print(f"  ✓ Nalezen na řádku {product_row}, množství: {current_quantity} → {new_quantity}")

            else:
                # Produkt nenalezen - najdi prázdný řádek a přidej ho
                empty_row = find_empty_row_in_day(ws, block)

                if empty_row:
                    # Označ jako zakázku, ať se neukazuje v seznamu produktů pokladny
                    ws.cell(row=empty_row, column=COL_NUMBER, value=CUSTOM_MARK)
                    ws.cell(row=empty_row, column=COL_PRODUCT, value=product_name)
                    ws.cell(row=empty_row, column=COL_PRICE, value=price)
                    ws.cell(row=empty_row, column=COL_QUANTITY, value=quantity)
                    # Přidej vzorec pro celkovou cenu
                    ws.cell(row=empty_row, column=COL_TOTAL, value=f"=D{empty_row}*C{empty_row}")
                    print(f"  ✓ Nový produkt přidán na řádek {empty_row}")
                    ensure_total_covers_row(ws, block, empty_row)
                else:
                    # Neukládej nic, aby se objednávka nezapsala jen napůl
                    wb.close()
                    error_msg = (f"V Excelu pro den {current_day} už není volný řádek "
                                 f"pro zakázku '{product_name}' (přidejte prázdný řádek nad "
                                 f"'Celkem' na řádku {block['total_row']}). Objednávka nebyla uložena.")
                    print(f"  ✗ CHYBA: {error_msg}")
                    return {"success": False, "error": error_msg}

        # Ulož Excel
        wb.save(EXCEL_FILE)
        wb.close()

        print(f"\n{'='*60}")
        print(f"Objednávka úspěšně uložena!")
        print(f"{'='*60}\n")
        return {"success": True, "message": "Objednávka byla úspěšně uložena"}

    except Exception as e:
        error_msg = f"Chyba při ukládání do Excelu: {str(e)}"
        print(error_msg)
        import traceback
        traceback.print_exc()
        return {"success": False, "error": error_msg}


def storno_order_in_excel(order_data):
    """
    Stornuje položky v Excelu pro aktuální den (odečte množství).
    Funguje opačně než add_order_to_excel. Storno je atomické - pokud některou
    položku nelze stornovat (není v Excelu nebo by množství kleslo pod nulu),
    neuloží se nic.

    Args:
        order_data (dict): stejný formát jako u add_order_to_excel

    Returns:
        dict: {"success": bool, "message": str, "error": str (volitelné)}
    """
    try:
        if not os.path.exists(EXCEL_FILE):
            error_msg = f"Excel soubor nenalezen: {EXCEL_FILE}"
            print(f"CHYBA: {error_msg}")
            return {"success": False, "error": error_msg}

        # Nezapisuj do Excelu z jiného měsíce - data by se smíchala
        error_msg = get_month_error()
        if error_msg:
            print(f"CHYBA: {error_msg}")
            return {"success": False, "error": error_msg}

        # Automatická záloha (pokud dnes ještě nebyla)
        auto_backup_if_needed()

        wb = open_workbook(EXCEL_FILE)
        ws = wb[WORKSHEET_NAME]

        timestamp = datetime.strptime(order_data['timestamp'], "%Y-%m-%d %H:%M:%S")
        current_day = timestamp.day

        print(f"\n{'='*60}")
        print(f"STORNO pro den {current_day}. {timestamp.month}. {timestamp.year}")
        print(f"{'='*60}")

        block, error_msg = get_day_block(ws, current_day)
        if error_msg:
            print(f"CHYBA: {error_msg}")
            wb.close()
            return {"success": False, "error": error_msg}

        # Sečti množství podle názvu a ceny (stejný produkt může být v košíku víckrát,
        # stejný název s jinou cenou je jiný řádek v Excelu)
        totals = {}
        for item in order_data['items']:
            key = (item['name'].strip().lower(), format_price(item['price']))
            if key not in totals:
                totals[key] = {"name": item['name'].strip(), "price": item['price'], "quantity": 0}
            totals[key]["quantity"] += item['quantity']

        # 1. Ověř všechny položky dříve, než cokoliv změníš
        changes = []
        errors = []
        for entry in totals.values():
            product_name = entry["name"]
            price = entry["price"]
            quantity = entry["quantity"]
            label = f"'{product_name}' za {format_price(price)} Kč"

            product_row = find_product_row_in_day(ws, block, product_name, price)
            if not product_row:
                errors.append(f"{label} dnes v Excelu není")
                continue

            current_quantity = ws.cell(row=product_row, column=COL_QUANTITY).value or 0
            if current_quantity < quantity:
                errors.append(f"{label}: dnes prodáno jen {current_quantity} ks, nelze stornovat {quantity} ks")
                continue

            changes.append((product_row, product_name, current_quantity, current_quantity - quantity))

        if errors:
            wb.close()
            error_msg = "Storno nelze provést: " + "; ".join(errors)
            print(f"CHYBA: {error_msg}")
            return {"success": False, "error": error_msg}

        # 2. Proveď změny
        for product_row, product_name, current_quantity, new_quantity in changes:
            ws.cell(row=product_row, column=COL_QUANTITY, value=new_quantity)
            print(f"  ✓ {product_name} (řádek {product_row}), množství: {current_quantity} → {new_quantity}")

        wb.save(EXCEL_FILE)
        wb.close()

        print(f"\n{'='*60}")
        print(f"Storno úspěšně uloženo!")
        print(f"{'='*60}\n")
        return {"success": True, "message": "Položky byly stornovány"}

    except Exception as e:
        error_msg = f"Chyba při stornování v Excelu: {str(e)}"
        print(error_msg)
        import traceback
        traceback.print_exc()
        return {"success": False, "error": error_msg}


def get_order_summary_for_day(day):
    """
    Vrátí souhrn objednávek pro daný den (kolik kusů jednotlivých produktů bylo prodáno).
    """
    try:
        if not os.path.exists(EXCEL_FILE):
            return {}

        wb = open_workbook(EXCEL_FILE)
        ws = wb[WORKSHEET_NAME]

        block, error = get_day_block(ws, day)
        if error:
            wb.close()
            return {}
        summary = {}

        for row_num in product_rows(block):
            product_name = ws.cell(row=row_num, column=COL_PRODUCT).value
            quantity = ws.cell(row=row_num, column=COL_QUANTITY).value

            if product_name and quantity and quantity > 0:
                summary[product_name] = quantity

        wb.close()
        return summary

    except Exception as e:
        print(f"Chyba při čtení souhrnu: {str(e)}")
        return {}


def backup_excel():
    """
    Vytvoří zálohu Excel souboru s časovým razítkem.
    Zálohy se ukládají do složky 'backup' vedle původního souboru.

    Returns:
        dict: {"success": bool, "backup_path": str, "message": str}
    """
    try:
        if not os.path.exists(EXCEL_FILE):
            return {
                "success": False,
                "message": f"Excel soubor nenalezen: {EXCEL_FILE}"
            }

        # Vytvoř složku pro zálohy
        excel_dir = os.path.dirname(EXCEL_FILE)
        backup_dir = os.path.join(excel_dir, 'backup')

        if not os.path.exists(backup_dir):
            os.makedirs(backup_dir)
            print(f"Vytvořena složka pro zálohy: {backup_dir}")

        # Název souboru se zálohy s časovým razítkem
        timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        excel_basename = os.path.basename(EXCEL_FILE)
        excel_name, excel_ext = os.path.splitext(excel_basename)
        backup_filename = f"{excel_name}_ZALOHA_{timestamp}{excel_ext}"
        backup_path = os.path.join(backup_dir, backup_filename)

        # Zkopíruj soubor
        shutil.copy2(EXCEL_FILE, backup_path)

        # Zkontroluj, že záloha byla vytvořena
        if os.path.exists(backup_path):
            file_size = os.path.getsize(backup_path) / 1024  # KB
            print(f"✓ Záloha vytvořena: {backup_path} ({file_size:.1f} KB)")

            return {
                "success": True,
                "backup_path": backup_path,
                "backup_filename": backup_filename,
                "message": f"Záloha úspěšně vytvořena: {backup_filename}"
            }
        else:
            return {
                "success": False,
                "message": "Záloha nebyla vytvořena (neznámá chyba)"
            }

    except Exception as e:
        print(f"Chyba při vytváření zálohy: {str(e)}")
        import traceback
        traceback.print_exc()
        return {
            "success": False,
            "message": f"Chyba při zálohování: {str(e)}"
        }


def get_backup_list():
    """
    Vrátí seznam existujících záloh.

    Returns:
        list: Seznam slovníků s informacemi o zálohách
    """
    try:
        excel_dir = os.path.dirname(EXCEL_FILE)
        backup_dir = os.path.join(excel_dir, 'backup')

        if not os.path.exists(backup_dir):
            return []

        backups = []
        for filename in os.listdir(backup_dir):
            if filename.endswith('.xlsx') or filename.endswith('.xls'):
                filepath = os.path.join(backup_dir, filename)
                stat = os.stat(filepath)
                backups.append({
                    'filename': filename,
                    'path': filepath,
                    'size': stat.st_size,
                    'created': datetime.fromtimestamp(stat.st_ctime).strftime("%Y-%m-%d %H:%M:%S")
                })

        # Seřaď podle data vytvoření (nejnovější první)
        backups.sort(key=lambda x: x['created'], reverse=True)
        return backups

    except Exception as e:
        print(f"Chyba při načítání seznamu záloh: {str(e)}")
        return []


def auto_backup_if_needed():
    """
    Automatická záloha, pokud dnes ještě nebyla vytvořena.
    Volá se při prvním uložení objednávky v daný den.

    Returns:
        bool: True pokud byla záloha vytvořena nebo již existuje, False při chybě
    """
    try:
        today = datetime.now().strftime("%Y-%m-%d")
        excel_dir = os.path.dirname(EXCEL_FILE)
        backup_dir = os.path.join(excel_dir, 'backup')

        if not os.path.exists(backup_dir):
            # Pokud složka neexistuje, vytvoř zálohu
            result = backup_excel()
            return result['success']

        # Zkontroluj, zda dnes již byla záloha
        for filename in os.listdir(backup_dir):
            if today in filename:
                print(f"Záloha pro dnešní den již existuje: {filename}")
                return True

        # Dnes ještě nebyla záloha, vytvoř ji
        print(f"Vytvářím automatickou zálohu pro {today}...")
        result = backup_excel()
        return result['success']

    except Exception as e:
        print(f"Chyba při automatické záloze: {str(e)}")
        return False
