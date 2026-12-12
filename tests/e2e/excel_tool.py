"""
Pomocník pro e2e test - čte/upravuje dnešní den v Excelu.

  python excel_tool.py <xlsx> qty                 -> JSON {"název|cena": kusy} pro dnešní den
  python excel_tool.py <xlsx> add <název> <cena>  -> vloží produkt mezi produkty dnešního dne
"""
import json
import os
import sys
from datetime import datetime

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "backend"))
import excel_handler as eh  # noqa: E402

path, cmd = sys.argv[1], sys.argv[2]
wb = eh.open_workbook(path)
ws = wb[eh.WORKSHEET_NAME]
block, error = eh.get_day_block(ws, datetime.now().day)
assert not error, error

if cmd == "qty":
    out = {}
    for r in eh.product_rows(block):
        name, price = ws.cell(r, eh.COL_PRODUCT).value, ws.cell(r, eh.COL_PRICE).value
        quantity = ws.cell(r, eh.COL_QUANTITY).value
        if name and quantity:
            out[f"{str(name).strip()}|{eh.format_price(price)}"] = quantity
    print(json.dumps(out, ensure_ascii=False))
elif cmd == "add":
    name, price = sys.argv[3], float(sys.argv[4])
    row = block["total_row"] - 1
    ws.insert_rows(row, 1)
    ws.cell(row, eh.COL_PRODUCT).value = name
    ws.cell(row, eh.COL_PRICE).value = price
    ws.cell(row, eh.COL_QUANTITY).value = 0
    ws.cell(row, eh.COL_TOTAL).value = f"=D{row}*C{row}"
    wb.save(path)
wb.close()
