import os
import sys

import pytest

TESTS_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(TESTS_DIR), "backend"))
sys.path.insert(0, TESTS_DIR)

import excel_handler as eh  # noqa: E402
import fixture_excel  # noqa: E402


@pytest.fixture
def source_xlsx(tmp_path_factory):
    """Čerstvě vygenerovaný testovací Excel (31 dní)."""
    return fixture_excel.build(str(tmp_path_factory.mktemp("zdroj") / "trzby.xlsx"))


@pytest.fixture
def handler(tmp_path, monkeypatch):
    """excel_handler přesměrovaný do dočasné složky - nic nezapisuje do repozitáře."""
    data = tmp_path / "data"
    data.mkdir()
    monkeypatch.setattr(eh, "CONFIG_FILE", str(tmp_path / "config.json"))
    monkeypatch.setattr(eh, "DATA_DIR", str(data))
    monkeypatch.setattr(eh, "ARCHIVE_DIR", str(data / "archiv"))
    monkeypatch.setattr(eh, "EXCEL_FILE", str(tmp_path / "neexistuje.xlsx"))
    monkeypatch.setattr(eh, "EXCEL_MONTH", None)
    return eh
