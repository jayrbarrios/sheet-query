"""
Tests for sheetquery — proves the behaviors that make it trustworthy:
header detection, code-as-text, total-row flagging, the read-only guard,
float rounding, and the double-count fix.

    pip install pytest
    pytest -q
"""
import os
import sys
import tempfile

import duckdb
import openpyxl
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from sheetquery import SheetQueryEngine, guard_readonly, SqlGuardError  # noqa: E402


def _messy_workbook(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GL"
    for r in [
        ["Acme Corp — General Ledger", None, None, None],
        ["Period: Q2 2026", None, None, None],
        [None, None, None, None],
        ["Account Code", "Description", "Category", "Amount"],
        ["1000", "Cash in bank", "Assets", 50000.50],
        ["1010", "Petty cash", "Assets", 420.00],
        ["Subtotal Assets", None, None, 50420.50],
        ["4000", "Product sales", "Revenue", 88000.78],
        ["4010", "Service revenue", "Revenue", 12000.25],
        ["Grand Total", None, None, 150421.53],
        [None, None, None, None],
        ["Note: figures are unaudited.", None, None, None],
    ]:
        ws.append(r)
    wb.save(path)


@pytest.fixture()
def engine():
    d = tempfile.mkdtemp()
    path = os.path.join(d, "sample.xlsx")
    _messy_workbook(path)
    eng = SheetQueryEngine(con=duckdb.connect(":memory:"))
    eng.ingest([path])
    return eng


def test_header_detected_below_title_rows(engine):
    # The real header is on row 4; columns should be the header labels, not titles.
    cols = {c["name"] for p in engine.profiles for c in p.columns}
    assert {"account_code", "description", "category", "amount"} <= cols


def test_account_code_kept_as_text(engine):
    types = {c["name"]: c["type"] for p in engine.profiles for c in p.columns}
    assert types["account_code"] == "VARCHAR"   # not coerced to a number
    assert types["amount"] == "DOUBLE"


def test_total_rows_flagged(engine):
    res = engine.run_sql('SELECT COUNT(*) FROM "gl" WHERE "is_total_row" = TRUE')
    assert res.ok and res.rows[0][0] == 2       # Subtotal Assets + Grand Total


def test_double_count_trap(engine):
    naive = engine.run_sql('SELECT SUM("amount") FROM "gl"').rows[0][0]
    correct = engine.run_sql(
        'SELECT SUM("amount") FROM "gl" WHERE "is_total_row" = FALSE').rows[0][0]
    assert correct == pytest.approx(150421.53)  # 4 real line items
    assert naive > correct                       # naive is inflated by the total rows


def test_floats_rounded_2dp(engine):
    res = engine.run_sql('SELECT AVG("amount") FROM "gl" WHERE "is_total_row" = FALSE')
    val = res.rows[0][0]
    assert round(val, 2) == val                 # already rounded by the engine


def test_junk_rows_dropped(engine):
    # 4 real line items + 2 embedded total rows = 6; title/blank/note rows gone.
    res = engine.run_sql('SELECT COUNT(*) FROM "gl"')
    assert res.ok and res.rows[0][0] == 6


@pytest.mark.parametrize("sql", [
    'DROP TABLE "gl"',
    'DELETE FROM "gl"',
    'UPDATE "gl" SET "amount" = 0',
    'INSERT INTO "gl" VALUES (1)',
    'SELECT 1; SELECT 2',                        # multi-statement
])
def test_guard_blocks_writes(sql):
    with pytest.raises(SqlGuardError):
        guard_readonly(sql)


def test_guard_allows_select():
    assert guard_readonly('SELECT 1 AS x') == 'SELECT 1 AS x'
