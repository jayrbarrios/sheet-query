# sheet-query

**Ask plain-English questions about messy spreadsheets — and trust the numbers.**

`sheet-query` is a small Python engine that answers natural-language questions over real-world Excel files. The trick is what it *doesn't* do: it never asks a language model to do arithmetic. The model only **translates** your question into SQL; **DuckDB does the actual computation** — deterministically, exactly, and with the generated SQL attached to every answer so the result is auditable.

It also handles the unglamorous part that makes spreadsheets hard: finding the real table inside a messy workbook, inferring safe column types, and flagging embedded subtotal/total rows so your sums don't silently double-count.

Everything runs locally. The deterministic core needs no model at all.

---

## Why this exists

Two common ways to "ask AI about a spreadsheet" both fail on real data:

1. **Paste the rows into the prompt and ask for a total.** Language models are unreliable calculators, context windows are finite, and you've just shipped your data into a prompt.
2. **Let the model "reason" over the numbers.** Same problem — the answer is a plausible guess, not a computed fact.

`sheet-query` takes the reliable path used by good analytics tools: **natural language → SQL → a real query engine.** The model is great at the translation; DuckDB is exact at the math. You get an answer *and* the SQL that produced it.

## Features

- **Messy-workbook ingestion** — automatically locates the real header row beneath title/metadata rows, and drops blank/junk rows (a real row needs ≥ 2 populated cells).
- **Type-safe inference** — numeric, date, and text columns are detected automatically, and code-like columns (account codes, IDs, reference numbers) are **kept as text** so `1000` never becomes `1000.0`.
- **Double-count protection** — embedded `Subtotal` / `Grand Total` rows are detected and flagged with a synthetic `is_total_row` column, so aggregations can exclude them.
- **Read-only SQL guard** — every query is parsed with [`sqlglot`](https://github.com/tobymao/sqlglot); only a single `SELECT` is allowed. `INSERT`/`UPDATE`/`DELETE`/`DROP`/multi-statement injection are rejected.
- **Deterministic results** — DuckDB computes; floats are rounded to 2 dp; the exact SQL is returned with every result.
- **Local & isolated** — runs fully on your machine; pass a scoped DuckDB connection per user/tenant for isolation.

## Install

```
pip install -r requirements.txt
```

The core (`duckdb`, `pandas`, `openpyxl`, `sqlglot`) is all you need. `requests` is only used by the optional natural-language `ask()` method.

## Quick start

```python
from sheetquery import SheetQueryEngine

eng = SheetQueryEngine()
eng.ingest(["sample_accounts.xlsx"])

# See what was detected (table + columns + types + notes):
print(eng.schema_context)

# Deterministic path — no model needed; you write the SQL:
res = eng.run_sql('SELECT SUM("amount") FROM "gl" WHERE "is_total_row" = FALSE')
print(res.sql)    # the exact query that ran
print(res.rows)   # [(150421.53,)]

# Natural-language path — needs a local model (Ollama):
res = eng.ask("What is the total amount, excluding subtotal rows?")
print(res.sql, res.rows)
```

## Where it runs / connecting an LLM

The **deterministic core** — ingest a workbook and run SQL (`ingest` + `run_sql`) — needs **no LLM and no GPU**. It's plain Python and runs anywhere, including a laptop or a small server.

Only the **natural-language step** (`ask()`) needs a model to translate your question into SQL. Point it at whatever you already have:

**1. Already running [ChatGB10](https://github.com/jayrbarrios/local-llm-router)?** You're set — you already have Ollama and a code model on the box. `sheet-query` is the standalone extraction of ChatGB10's `@sheet` engine, so it's a natural companion. Point it at the same Ollama:

```python
eng = SheetQueryEngine(model="qwen3-coder", host="http://localhost:11434")
res = eng.ask("Total revenue by region, excluding subtotal rows")
```

**2. Your own Ollama / local model.** Same thing — set `host` and a code-capable `model`:

```python
eng = SheetQueryEngine(model="qwen2.5-coder:14b", host="http://192.168.1.50:11434")
```

**3. An existing OpenAI-compatible endpoint** (vLLM, LM Studio, Ollama's `/v1`, etc.) — use `api="openai"`:

```python
eng = SheetQueryEngine(model="your-code-model", host="http://your-host:8000", api="openai")
```

Notes:
- Pick a **code/instruct** model — translating to SQL is a coding task, not chat. Temperature is forced to `0` for stable output.
- Keep the model **local** for data sovereignty; sending accounting data to a cloud LLM defeats the point. The SQL execution always stays on your machine regardless of where the model runs.

## Try the demo

```
cd examples
python make_sample.py     # writes a deliberately messy sample_accounts.xlsx
python demo.py            # ingest, show schema, and demonstrate the trap + guard
```

You'll see the auto-detected schema, the read-only guard rejecting a `DROP`, and the headline result below. To also exercise the natural-language path (requires Ollama running locally), run `RUN_LLM=1 python demo.py`.

## The double-count trap (why this matters)

The sample workbook has four real line items and three embedded total rows. Summing the amount column naively adds the totals back in:

```
Naive   SUM(amount)                          ->  451264.59     ← wrong (≈3× inflated)
Correct SUM(amount) WHERE is_total_row=FALSE ->  150421.53     ← right
```

Because ingestion flags those rows, the fix is one predicate — and the engine's schema notes tell you (or the model) to apply it.

## How it works

```
workbook ─▶ find real header ─▶ clean + type-safe columns ─▶ flag total rows
        ─▶ register table in DuckDB ─▶ build schema context
                                          │
   question ─▶ [model: NL→SQL] ─▶ read-only guard ─▶ DuckDB executes ─▶ result + SQL
```

1. **Header detection** scores each of the first rows on how "header-like" it is (mostly text, unique labels, data filled below, few currency-looking numbers) and picks the best.
2. **Type inference** coerces each column to numeric/date/text, but forces code/ID/account columns to text.
3. **Total-row flagging** scans text cells for `total` / `subtotal` / `grand total` and sets `is_total_row`.
4. **Schema context** is a compact description of every table, column, type, sample values, and a note when total rows are present — this is what the model (or you) writes SQL against.
5. **Guard + execute** parses the SQL, allows only a single read-only `SELECT`, runs it in DuckDB, rounds floats, and returns the rows plus the SQL.

## API reference

| Object | What it does |
|---|---|
| `SheetQueryEngine(con=None, model=…, host=…)` | Main entry point. Pass a scoped DuckDB connection for per-tenant isolation. |
| `.ingest(paths) -> list[TableProfile]` | Read and register one or more workbooks. |
| `.schema_context -> str` | Human/model-readable description of the registered tables. |
| `.run_sql(sql) -> QueryResult` | Guard + execute a `SELECT`. **No model involved.** |
| `.ask(question) -> QueryResult` | Full loop: NL → SQL (model) → guard → execute. |
| `guard_readonly(sql) -> str` | Standalone read-only validator; raises `SqlGuardError`. |
| `build_schema_context(profiles) -> str` | Build the schema description from profiles. |
| `QueryResult` | `ok, sql, columns, rows, error`. |

## Configuration

The natural-language path targets Ollama by default:

```python
eng = SheetQueryEngine(model="qwen3-coder", host="http://localhost:11434")   # Ollama native
eng = SheetQueryEngine(model="m", host="http://host:8000", api="openai")      # OpenAI-compatible
```

Any capable code model works. See [Where it runs](#where-it-runs--connecting-an-llm) for the ChatGB10 / existing-LLM setups. If you'd rather not run a model at all, skip `ask()` and use `run_sql()` with your own SQL — the engine is fully usable that way.

## Security & limitations

- The read-only guard is **defense in depth, not a sandbox.** Run against data you trust, ideally with a per-tenant DuckDB connection.
- `ask()` can still generate **wrong SQL** — the returned `sql` is always included so you can verify it. For anything that matters, read the SQL.
- Header detection and total-row flagging are heuristics tuned for typical accounting/finance layouts; very unusual sheets may need a hand-written query (which `run_sql()` fully supports).
- Date parsing uses pandas' mixed-format inference; locale-ambiguous dates can be misread.

## License

MIT © 2026 Jay-R Barrios. See [LICENSE](LICENSE).
