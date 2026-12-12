"""Testy práce s Excelem: hledání dnů, párování název + cena, zakázky, produkty, součty."""
import datetime as dt
import os
import shutil

import openpyxl
import pytest

import fixture_excel


# ---------- pomocné funkce ----------

@pytest.fixture
def make_copy(handler, source_xlsx, tmp_path):
    """make_copy(změna=None) -> cesta ke kopii testovacího Excelu, nastavená jako aktuální."""
    counter = [0]

    def make(change=None):
        counter[0] += 1
        path = str(tmp_path / f"kopie{counter[0]}.xlsx")
        shutil.copy2(source_xlsx, path)
        if change:
            wb = openpyxl.load_workbook(path)
            change(wb[handler.WORKSHEET_NAME])
            wb.save(path)
            wb.close()
        handler.EXCEL_FILE = path
        return path
    return make


def read_ws(eh, path):
    wb = openpyxl.load_workbook(path)
    return wb, wb[eh.WORKSHEET_NAME]


def rows_named(eh, ws, block, name):
    """{cena: řádek} pro produkt daného názvu v bloku dne."""
    return {ws.cell(r, eh.COL_PRICE).value: r for r in eh.product_rows(block)
            if ws.cell(r, eh.COL_PRODUCT).value == name}


def qty(eh, path, day, name, price):
    wb, ws = read_ws(eh, path)
    block = eh.find_day_blocks(ws)[day - 1]
    value = ws.cell(rows_named(eh, ws, block, name)[price], eh.COL_QUANTITY).value
    wb.close()
    return value


def order(day, *items):
    items = [{"name": n, "price": p, "quantity": q} for n, p, q in items]
    return {"timestamp": f"2026-12-{day:02d} 10:00:00", "items": items,
            "total": sum(i["price"] * i["quantity"] for i in items)}


def fill_free_rows(eh, ws, block):
    """Obsadí všechny volné řádky dne."""
    for r in eh.product_rows(block):
        if not ws.cell(r, eh.COL_PRODUCT).value and not ws.cell(r, eh.COL_PRICE).value:
            ws.cell(r, eh.COL_PRODUCT).value = "Obsazeno"
            ws.cell(r, eh.COL_PRICE).value = 1


def add_product_to_day(eh, day, name, price):
    """Změna jako by obsluha uprostřed měsíce vložila do dne nový produkt (mezi produkty)."""
    def change(ws):
        b = eh.find_day_blocks(ws)[day - 1]
        row = b["total_row"] - 1
        ws.insert_rows(row, 1)
        ws.cell(row, eh.COL_PRODUCT).value = name
        ws.cell(row, eh.COL_PRICE).value = price
        ws.cell(row, eh.COL_QUANTITY).value = 0
        ws.cell(row, eh.COL_TOTAL).value = f"=D{row}*C{row}"
    return change


# ---------- hledání dnů ----------

def test_31_dni_bez_chyb_i_se_zdvojenymi_radky(handler, source_xlsx):
    wb, ws = read_ws(handler, source_xlsx)
    blocks = handler.find_day_blocks(ws)
    wb.close()
    assert len(blocks) == 31
    assert [b["error"] for b in blocks if b["error"]] == []
    assert (blocks[7]["header_row"], blocks[7]["total_row"]) == (351, 401)  # den 8 má 52 řádků
    assert blocks[8]["header_row"] == 403


@pytest.mark.parametrize("month", ["2026-12", "2026-11", "2027-02"])
def test_upload_kontrola_projde(handler, source_xlsx, month):
    assert handler.check_month_blocks(source_xlsx, month) is None


def test_ruzny_pocet_produktu_ve_dnech(handler, make_copy):
    def change(ws):
        ws.delete_rows(105, 10)  # den 3: o 10 řádků méně
        ws.insert_rows(160, 5)   # den 4: o 5 řádků víc
    path = make_copy(change)
    assert handler.check_month_blocks(path, "2026-12") is None
    wb, ws = read_ws(handler, path)
    heights = [b["total_row"] - b["header_row"] for b in handler.find_day_blocks(ws)[:5]]
    wb.close()
    assert heights[2] == heights[0] - 10 and heights[3] == heights[0] + 5

    assert handler.add_order_to_excel(order(5, ("Prsten", 75, 2)))["success"]
    assert qty(handler, path, 5, "Prsten", 75) == 2
    wb, ws = read_ws(handler, path)
    assert ws.cell(handler.find_day_blocks(ws)[4]["header_row"], 1).value == 5
    wb.close()


def test_chybejici_celkem(handler, make_copy):
    def change(ws):
        ws.cell(handler.find_day_blocks(ws)[4]["total_row"], 1).value = None
    path = make_copy(change)
    err = handler.check_month_blocks(path, "2026-12")
    assert "Den 5" in err and "Celkem" in err
    r = handler.add_order_to_excel(order(5, ("Prsten", 75, 1)))
    assert not r["success"] and "Celkem" in r["error"]
    assert handler.add_order_to_excel(order(6, ("Prsten", 75, 1)))["success"]  # ostatní dny jdou


def test_chybejici_den_nezapise_do_vedlejsiho(handler, make_copy):
    def change(ws):
        b = handler.find_day_blocks(ws)[9]  # smaž den 10
        ws.delete_rows(b["header_row"], b["total_row"] - b["header_row"] + 2)
    path = make_copy(change)
    err = handler.check_month_blocks(path, "2026-12")
    assert "10. den" in err and "11" in err
    assert not handler.add_order_to_excel(order(12, ("Prsten", 75, 1)))["success"]


def test_malo_dni(handler, make_copy):
    def change(ws):
        ws.delete_rows(handler.find_day_blocks(ws)[29]["header_row"], ws.max_row)
    path = make_copy(change)
    err = handler.check_month_blocks(path, "2026-12")
    assert "31 dní" in err and "29" in err
    assert handler.check_month_blocks(path, "2027-02") is None


# ---------- párování název + cena, storno ----------

def test_naramek_750_jde_na_svuj_radek(handler, make_copy):
    path = make_copy()
    assert handler.add_order_to_excel(order(9, ("Náramek", 750, 2), ("Náramek", 500.0, 1)))["success"]
    assert qty(handler, path, 9, "Náramek", 750) == 2
    assert qty(handler, path, 9, "Náramek", 500) == 1
    assert qty(handler, path, 9, "Náramek", 600) == 0


def test_storno_podle_ceny_a_atomicke(handler, make_copy):
    path = make_copy()
    assert handler.add_order_to_excel(order(9, ("Náramek", 750, 2)))["success"]
    r = handler.storno_order_in_excel(order(9, ("Náramek", 750, 1), ("Náramek", 600, 1)))
    assert not r["success"] and "600" in r["error"]
    assert qty(handler, path, 9, "Náramek", 750) == 2  # nic se neodečetlo
    assert handler.storno_order_in_excel(order(9, ("Náramek", 750, 1)))["success"]
    assert qty(handler, path, 9, "Náramek", 750) == 1
    r = handler.storno_order_in_excel(order(9, ("Náramek", 999, 1)))
    assert not r["success"] and "999" in r["error"]


# ---------- zakázky ----------

def test_zakazky_nad_celkem_a_dalsi_dny_neposunute(handler, make_copy):
    def change(ws):
        b = handler.find_day_blocks(ws)[8]
        ws.insert_rows(b["total_row"] - 1, 2)  # dva volné řádky navíc mezi produkty
    path = make_copy(change)
    assert handler.check_month_blocks(path, "2026-12") is None
    assert handler.add_order_to_excel(order(9, ("Zakázková helma", 3000, 1), ("Prsten", 300, 1)))["success"]
    assert handler.add_order_to_excel(order(10, ("Prsten", 75, 1)))["success"]
    wb, ws = read_ws(handler, path)
    block = handler.find_day_blocks(ws)[8]
    for name, price in (("Zakázková helma", 3000), ("Prsten", 300)):
        assert rows_named(handler, ws, block, name)[price] < block["total_row"]
    wb.close()
    assert qty(handler, path, 9, "Prsten", 75) == 0
    assert qty(handler, path, 10, "Prsten", 75) == 1


def test_plny_den_zakazku_odmitne_a_nic_neulozi(handler, make_copy):
    path = make_copy(lambda ws: fill_free_rows(handler, ws, handler.find_day_blocks(ws)[8]))
    before = os.path.getmtime(path)
    r = handler.add_order_to_excel(order(9, ("Prsten", 75, 1), ("Helma", 3000, 1)))
    assert not r["success"] and "Celkem" in r["error"]
    assert os.path.getmtime(path) == before


def test_zakazka_oznacena_a_neni_v_seznamu(handler, make_copy):
    path = make_copy()
    before = handler.load_products_from_excel(9)["products"]
    assert handler.add_order_to_excel(order(9, ("Zakázková helma", 3000, 1)))["success"]
    wb, ws = read_ws(handler, path)
    row = rows_named(handler, ws, handler.find_day_blocks(ws)[8], "Zakázková helma")[3000]
    assert ws.cell(row, handler.COL_NUMBER).value == "Zakázka"
    wb.close()
    assert handler.load_products_from_excel(9)["products"] == before


def test_zakazka_prodat_znovu_a_stornovat(handler, make_copy):
    path = make_copy(lambda ws: ws.insert_rows(handler.find_day_blocks(ws)[8]["total_row"] - 1, 1))
    helma = ("Zakázková helma", 3000, 1)
    assert handler.add_order_to_excel(order(9, helma))["success"]
    assert handler.add_order_to_excel(order(9, helma))["success"]
    assert qty(handler, path, 9, "Zakázková helma", 3000) == 2  # stejný řádek, ne nový
    assert handler.storno_order_in_excel(order(9, helma))["success"]
    assert qty(handler, path, 9, "Zakázková helma", 3000) == 1


# ---------- seznam produktů ----------

def test_produkty_dne_1(handler, make_copy):
    make_copy()
    result = handler.load_products_from_excel(1)
    names = [p["name"] for p in result["products"]]
    assert result["day"] == 1
    assert len(names) == fixture_excel.PRODUCT_COUNT
    assert names.count("Náramek") == 3
    assert "Celkem" not in names and "Produkt" not in names


def test_novy_produkt_od_16_se_nacte_ten_den(handler, make_copy):
    path = make_copy(add_product_to_day(handler, 16, "Vánoční zvonek", 350))
    names16 = [p["name"] for p in handler.load_products_from_excel(16)["products"]]
    names15 = [p["name"] for p in handler.load_products_from_excel(15)["products"]]
    assert "Vánoční zvonek" in names16 and "Vánoční zvonek" not in names15
    assert handler.add_order_to_excel(order(16, ("Vánoční zvonek", 350, 2)))["success"]
    wb, ws = read_ws(handler, path)
    assert list(rows_named(handler, ws, handler.find_day_blocks(ws)[15], "Vánoční zvonek")) == [350]
    wb.close()
    assert qty(handler, path, 16, "Vánoční zvonek", 350) == 2


def test_chybny_den_produkty_ze_dne_1(handler, make_copy):
    make_copy(lambda ws: setattr(ws.cell(handler.find_day_blocks(ws)[15]["total_row"], 1), "value", None))
    result = handler.load_products_from_excel(16)
    assert result["day"] == 1 and len(result["products"]) == fixture_excel.PRODUCT_COUNT


def test_excel_z_jineho_mesice_produkty_ze_dne_1(handler, make_copy):
    make_copy()
    handler.EXCEL_MONTH = "2000-01"
    assert handler.load_products_from_excel()["day"] == 1


def test_bez_parametru_dnesni_den(handler, make_copy):
    make_copy()
    assert handler.load_products_from_excel()["day"] == dt.datetime.now().day


# ---------- součet Celkem ----------

def total_formula(eh, path, day):
    wb, ws = read_ws(eh, path)
    b = eh.find_day_blocks(ws)[day - 1]
    value = ws.cell(b["total_row"], eh.COL_TOTAL).value
    wb.close()
    return b, value


def test_soucet_se_rozsiri_pro_radek_nad_celkem(handler, make_copy):
    def change(ws):
        b = handler.find_day_blocks(ws)[8]
        fill_free_rows(handler, ws, b)
        ws.insert_rows(b["total_row"], 2)  # přímo nad Celkem - Excel by SUM nerozšířil
        ws.cell(b["total_row"] + 2, handler.COL_TOTAL).value = \
            f"=SUM(E{b['header_row'] + 1}:E{b['total_row'] - 1})"
    path = make_copy(change)
    assert handler.add_order_to_excel(order(9, ("Helma", 3000, 1)))["success"]
    b, formula = total_formula(handler, path, 9)
    wb, ws = read_ws(handler, path)
    row = rows_named(handler, ws, b, "Helma")[3000]
    wb.close()
    assert row == b["total_row"] - 2
    assert formula == f"=SUM(E{b['header_row'] + 1}:E{row})"


def test_soucet_se_nemeni_kdyz_zahrnuje(handler, make_copy):
    path = make_copy()
    _, before = total_formula(handler, path, 9)
    assert handler.add_order_to_excel(order(9, ("Helma", 3000, 1)))["success"]
    assert total_formula(handler, path, 9)[1] == before


def test_slozity_vzorec_se_nemeni(handler, make_copy):
    def change(ws):
        b = handler.find_day_blocks(ws)[8]
        fill_free_rows(handler, ws, b)
        ws.insert_rows(b["total_row"], 1)
        ws.cell(b["total_row"] + 1, handler.COL_TOTAL).value = "=SUM(E404:E440)+0"
    path = make_copy(change)
    assert handler.add_order_to_excel(order(9, ("Helma", 3000, 1)))["success"]
    assert total_formula(handler, path, 9)[1] == "=SUM(E404:E440)+0"


# ---------- soubory se nesmí nechávat otevřené ----------

def test_excel_po_operacich_neni_otevreny(handler, make_copy):
    """Na Windows by otevřený soubor nešel přepsat při nahrání nového Excelu."""
    path = make_copy()
    handler.load_products_from_excel()
    handler.add_order_to_excel(order(9, ("Prsten", 75, 1)))
    handler.storno_order_in_excel(order(9, ("Prsten", 75, 1)))
    handler.check_month_blocks(path, "2026-12")
    handler.validate_excel_file(path)
    os.replace(path, path + ".presunuto")  # selže, pokud soubor drží otevřený handle
