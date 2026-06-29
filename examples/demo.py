"""
demo.py — end-to-end demonstration (no LLM required for the core).

    python make_sample.py        # once, to create sample_accounts.xlsx
    python demo.py

Shows: messy-sheet ingestion, the auto-detected schema, the double-count trap,
and (optionally) the natural-language path if you have Ollama running.
"""
import os
import sys

# allow running from the examples/ folder
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from sheetquery import SheetQueryEngine  # noqa: E402

XLSX = "sample_accounts.xlsx"
if not os.path.exists(XLSX):
    sys.exit("Run `python make_sample.py` first to create sample_accounts.xlsx")

eng = SheetQueryEngine()
profiles = eng.ingest([XLSX])

print("=" * 70)
print("AUTO-DETECTED SCHEMA")
print("=" * 70)
print(eng.schema_context)

print("=" * 70)
print("THE DOUBLE-COUNT TRAP")
print("=" * 70)
naive = eng.run_sql('SELECT SUM("amount") AS total FROM "gl"')
correct = eng.run_sql('SELECT SUM("amount") AS total FROM "gl" WHERE "is_total_row" = FALSE')
print(f"Naive  SUM(amount)                         -> {naive.rows}")
print(f"Correct SUM(amount) WHERE is_total_row=FALSE -> {correct.rows}")
print("The naive total is inflated because it adds the embedded subtotal/grand-total rows.")

print()
print("=" * 70)
print("READ-ONLY GUARD")
print("=" * 70)
bad = eng.run_sql('DROP TABLE "gl"')
print(f"Attempt to DROP -> ok={bad.ok}, error={bad.error!r}")

# Optional: natural-language path (requires a local Ollama model)
if os.environ.get("RUN_LLM"):
    print()
    print("=" * 70)
    print("NATURAL-LANGUAGE PATH (via Ollama)")
    print("=" * 70)
    res = eng.ask("What is the total amount, excluding any subtotal or total rows?")
    print("SQL :", res.sql)
    print("Rows:", res.rows)
