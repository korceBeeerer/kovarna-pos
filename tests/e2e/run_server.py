"""
Spustí server aplikace nad vygenerovaným testovacím Excelem v pracovní složce
(nic nezapisuje do data/ ani backend/config.json v repozitáři).

  python run_server.py <pracovní_složka> <port>
"""
import os
import sys

E2E_DIR = os.path.dirname(os.path.abspath(__file__))
TESTS_DIR = os.path.dirname(E2E_DIR)
sys.path.insert(0, os.path.join(os.path.dirname(TESTS_DIR), "backend"))
sys.path.insert(0, TESTS_DIR)

import excel_handler as eh  # noqa: E402
import fixture_excel  # noqa: E402

work, port = sys.argv[1], int(sys.argv[2])
eh.CONFIG_FILE = os.path.join(work, "config.json")
eh.DATA_DIR = os.path.join(work, "data")
eh.ARCHIVE_DIR = os.path.join(eh.DATA_DIR, "archiv")
os.makedirs(eh.DATA_DIR, exist_ok=True)
eh.EXCEL_FILE = fixture_excel.build(os.path.join(eh.DATA_DIR, "trzby.xlsx"))
eh.EXCEL_MONTH = eh.current_month()

import server  # noqa: E402

server.app.run(host="127.0.0.1", port=port, debug=False)
