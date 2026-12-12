"""
Vygeneruje testovací Excel se stejnou strukturou jako skutečný měsíční soubor
(skutečná data zákazníka se do gitu nedávají).

Struktura listu 'Tržby': každý den = 50 řádků
  řádek 1  : A = číslo dne, B = 'Produkt', C = 'Cena', D = 'Kusy', E = 'Celk.'
  řádky 2-48: produkty (A = pořadí, D = kusy, E = =D*C), jeden řádek volný pro zakázku
  řádek 49 : A = 'Celkem', E = =SUM(E2:E48)
  řádek 50 : prázdný
Den 8 má navíc 2 zdvojené řádky (jako v prosinci 2026), takže od dne 9 je vše posunuté o 2.

Použití z příkazové řádky: python fixture_excel.py <cesta.xlsx> [počet_dní]
"""
import sys

import openpyxl

# Stejné názvy s různou cenou jsou záměrně (Náramek, G. Zvířátka, ZL.Zvířátka, Runa)
PRODUCTS = [
    ("Mince Groš V", 50), ("Kostka M", 75), ("Prsten", 75), ("Mince fantasy", 75),
    ("Klíč malý", 75), ("Klíč Velký", 100), ("Mince ČK", 100), ("Přívěšek ČK", 100),
    ("Otvírák ČK", 100), ("Lžička", 100), ("Podtácek", 125), ("Podkova M", 125),
    ("Podkova V", 150), ("Podkova Kytka", 175), ("Srdíčko", 150), ("Runa", 150),
    ("Přívěsek M", 150), ("Otvírák medved", 150), ("Magnetka", 150), ("Otvírák", 250),
    ("Přívěšek V", 250), ("Vojáček", 300), ("Růže V", 500), ("Svícen růže", 600),
    ("Zvonek", 650), ("Plecháč", 800), ("ZL.Zvířátka", 200), ("ZL.Zvířátka", 250),
    ("G. Zvířátka", 200), ("G. Zvířátka", 250), ("G. Zvířátka", 300), ("G. Zvířátka", 400),
    ("G. Zvířátka", 450), ("G. Zvířátka", 600), ("G. Zvířátka", 950),
    None,  # volný řádek pro zakázku
    ("Drak Malý", 450), ("Drak Střední", 800), ("Drak Velký", 1000), ("Náramek", 500),
    ("Náramek", 600), ("Náramek", 750), ("Olda prsten", 1), ("Mince", 100), ("Runa", 200),
    ("Háček", 200), ("St Kostka", 500),
]
PRODUCT_COUNT = sum(1 for p in PRODUCTS if p)
DUPLICATED_DAY = 8


def build(path, days=31):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tržby"
    wb.create_sheet("SKLAD")

    row = 1
    for day in range(1, days + 1):
        header = row
        ws.append([day, "Produkt", "Cena", "Kusy", "Celk."])
        row += 1
        lines = list(PRODUCTS)
        if day == DUPLICATED_DAY:
            lines += lines[-2:]  # zdvojené poslední dva řádky
        for i, product in enumerate(lines, start=1):
            name, price = product if product else (None, None)
            ws.append([i, name, price, 0, f"=D{row}*C{row}"])
            row += 1
        ws.append(["Celkem", None, None, None, f"=SUM(E{header + 1}:E{row - 1})"])
        ws.append([])
        row += 2

    wb.save(path)
    wb.close()
    return path


if __name__ == "__main__":
    build(sys.argv[1], int(sys.argv[2]) if len(sys.argv) > 2 else 31)
