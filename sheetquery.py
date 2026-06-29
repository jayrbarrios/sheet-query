"""
sheetquery.py
=============
Natural-language querying of messy, real-world spreadsheets — accurately.

Design principle: the LLM only TRANSLATES (natural language -> SQL).
DuckDB COMPUTES (deterministic, exact). Every answer carries the exact SQL that
produced it, so results are auditable — not "the model said so".

The genuinely hard part is the front half: reading a messy workbook, finding the
real table inside it, inferring safe column types, and flagging embedded total
rows so aggregations don't double-count. That part needs no LLM at all.

Only the optional `ask()` method calls a model to turn a question into SQL; it
targets an Ollama-compatible endpoint by default, but you can supply SQL yourself
via `run_sql()` and skip the model entirely.

Quick start
-----------
    from sheetquery import SheetQueryEngine

    eng = SheetQueryEngine()
    eng.ingest(["accounts.xlsx"])
    print(eng.schema_context)                 # what the model (or you) can query

    # Deterministic path — no LLM needed:
    res = eng.run_sql('SELECT SUM("amount") FROM "sheet1" WHERE "is_total_row" = FALSE')

    # Natural-language path — needs a local model (Ollama):
    res = eng.ask("What is the total amount, excluding subtotal rows?")
    print(res.sql, res.rows)
"""
from __future__ import annotations

import re
import logging
from dataclasses import dataclass, field
from typing import Any

import duckdb
import pandas as pd
import openpyxl
import sqlglot
from sqlglot import exp

log = logging.getLogger("sheetquery")

# --- config (override per call / per deployment) ---------------------------
OLLAMA_HOST = "http://localhost:11434"
CODER_MODEL = "qwen3-coder"          # any capable code model served by Ollama

_TOTAL_PAT = re.compile(r"\b(grand\s+total|sub[\s-]?total|total)\b", re.I)
_CODE_HINT = re.compile(r"\b(code|no\.?|num(ber)?|id|ref(erence)?|account)\b", re.I)


# ===========================================================================
#  Ingestion + auto-profiling  (the genuinely hard bit)
# ===========================================================================
@dataclass
class TableProfile:
    name: str                       # clean table name registered in DuckDB
    source: str                     # "<file> :: <sheet>"
    columns: list[dict[str, str]]   # [{name, label, type, samples}]
    row_count: int
    has_total_flag: bool
    notes: list[str] = field(default_factory=list)


def _clean_name(raw: str, used: set[str]) -> str:
    s = re.sub(r"[^0-9a-zA-Z]+", "_", str(raw).strip().lower()).strip("_")
    if not s or s[0].isdigit():
        s = "col_" + s
    base, i = s, 1
    while s in used:
        i += 1
        s = f"{base}_{i}"
    used.add(s)
    return s


def _score_header_row(raw: list[list[Any]], i: int) -> float:
    """Heuristic: how header-like is row i? Higher = better."""
    row = raw[i]
    cells = [c for c in row if c is not None and str(c).strip() != ""]
    if len(cells) < 2:
        return -1.0
    nonnull = len(cells) / max(1, len(row))
    stringy = sum(1 for c in cells if isinstance(c, str)) / len(cells)
    unique = len(set(str(c).strip().lower() for c in cells)) / len(cells)
    # data should exist below the header
    below = raw[i + 1 : i + 6]
    below_filled = (
        sum(1 for r in below if sum(1 for c in r if c is not None) >= 2) / len(below)
        if below else 0.0
    )
    # headers rarely contain currency-looking numbers
    numbers = sum(1 for c in cells if isinstance(c, (int, float))) / len(cells)
    return (nonnull * 1.0) + (stringy * 1.5) + (unique * 1.0) + (below_filled * 1.5) - (numbers * 1.5)


def _detect_header(raw: list[list[Any]], scan: int = 20) -> int:
    best_i, best_s = 0, -2.0
    for i in range(min(scan, len(raw) - 1)):
        s = _score_header_row(raw, i)
        if s > best_s:
            best_i, best_s = i, s
    return best_i


def _coerce_types(df: pd.DataFrame, labels: dict[str, str]) -> tuple[pd.DataFrame, dict[str, str]]:
    """Infer numeric/date/text per column; keep code-like columns as text."""
    types: dict[str, str] = {}
    for col in df.columns:
        ser = df[col]
        label = labels[col]
        if _CODE_HINT.search(label):                       # don't numify codes/ids
            df[col] = ser.astype("string")
            types[col] = "VARCHAR"
            continue
        num = pd.to_numeric(ser, errors="coerce")
        if num.notna().mean() >= 0.8 and ser.notna().any():
            df[col] = num
            types[col] = "DOUBLE"
            continue
        dttm = pd.to_datetime(ser, errors="coerce", format="mixed")
        if dttm.notna().mean() >= 0.8 and ser.notna().any():
            df[col] = dttm
            types[col] = "TIMESTAMP"
            continue
        df[col] = ser.astype("string")
        types[col] = "VARCHAR"
    return df, types


def _flag_total_rows(df: pd.DataFrame) -> pd.Series:
    """Mark rows whose text cells say total/subtotal/grand total -> avoid double-count."""
    text_cols = [c for c in df.columns if df[c].dtype == "string"]
    if not text_cols:
        return pd.Series([False] * len(df), index=df.index)
    joined = df[text_cols].fillna("").agg(" ".join, axis=1)
    return joined.apply(lambda s: bool(_TOTAL_PAT.search(s)))


class SheetIngestor:
    """Reads a workbook, finds the real table(s), cleans + registers them in DuckDB."""

    def __init__(self, con: duckdb.DuckDBPyConnection):
        self.con = con

    def ingest_file(self, path: str) -> list[TableProfile]:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        profiles: list[TableProfile] = []
        used_tables: set[str] = set()
        for sheet in wb.sheetnames:
            raw = [list(r) for r in wb[sheet].iter_rows(values_only=True)]
            raw = [r for r in raw if any(c is not None for c in r)]  # drop blank rows
            if len(raw) < 2:
                continue
            hdr = _detect_header(raw)
            header = raw[hdr]
            body = raw[hdr + 1 :]
            ncol = len(header)
            body = [ (r + [None] * ncol)[:ncol] for r in body ]

            used_cols: set[str] = set()
            names, labels = [], {}
            for h in header:
                lbl = str(h).strip() if h is not None else ""
                nm = _clean_name(lbl or "col", used_cols)
                names.append(nm)
                labels[nm] = lbl or nm

            df = pd.DataFrame(body, columns=names)
            df = df.dropna(axis=1, how="all").dropna(axis=0, how="all")
            df = df.loc[:, [c for c in names if c in df.columns]]
            df, types = _coerce_types(df, labels)
            # drop junk rows (trailing notes / stray labels): a real row has >=2 populated cells
            if len(df):
                df = df[df.notna().sum(axis=1) >= 2]

            tot = _flag_total_rows(df)
            df["is_total_row"] = tot.values
            types["is_total_row"] = "BOOLEAN"
            labels["is_total_row"] = "synthetic flag: True for embedded total/subtotal rows"

            tbl = _clean_name(f"{sheet}", used_tables)
            self.con.register("_staging_df", df)
            self.con.execute(f'CREATE OR REPLACE TABLE "{tbl}" AS SELECT * FROM _staging_df')
            self.con.unregister("_staging_df")

            cols_meta = []
            for c in df.columns:
                samp = [str(v) for v in df[c].dropna().unique()[:3]]
                cols_meta.append({"name": c, "label": labels.get(c, c),
                                  "type": types.get(c, "VARCHAR"), "samples": ", ".join(samp)})
            notes = []
            if bool(tot.any()):
                notes.append("Contains embedded total rows. Filter `is_total_row = FALSE` "
                             "before aggregating to avoid double-counting.")
            profiles.append(TableProfile(
                name=tbl, source=f"{path.split('/')[-1]} :: {sheet}",
                columns=cols_meta, row_count=len(df),
                has_total_flag=bool(tot.any()), notes=notes,
            ))
        wb.close()
        return profiles


# ===========================================================================
#  Schema context for the model (or for a human writing SQL)
# ===========================================================================
def build_schema_context(profiles: list[TableProfile]) -> str:
    out = ["You can query these DuckDB tables:\n"]
    for p in profiles:
        out.append(f'Table "{p.name}"  (source: {p.source}, {p.row_count} rows)')
        for c in p.columns:
            out.append(f'  - "{c["name"]}" [{c["type"]}]  // {c["label"]}; e.g. {c["samples"]}')
        for n in p.notes:
            out.append(f"  NOTE: {n}")
        out.append("")
    return "\n".join(out)


# ===========================================================================
#  Read-only SQL guard  (defense in depth)
# ===========================================================================
_FORBIDDEN = (exp.Insert, exp.Update, exp.Delete, exp.Drop, exp.Create,
              exp.Alter, exp.Command, exp.Copy, exp.Merge)


class SqlGuardError(Exception):
    pass


def guard_readonly(sql: str) -> str:
    sql = sql.strip().rstrip(";").strip()
    try:
        stmts = sqlglot.parse(sql, read="duckdb")
    except Exception as e:
        raise SqlGuardError(f"unparseable SQL: {e}")
    stmts = [s for s in stmts if s is not None]
    if len(stmts) != 1:
        raise SqlGuardError("exactly one statement allowed")
    stmt = stmts[0]
    if not isinstance(stmt, (exp.Select, exp.Union, exp.Subquery, exp.With)):
        raise SqlGuardError(f"only read-only SELECT permitted, got {type(stmt).__name__}")
    for node in stmt.walk():
        if isinstance(node, _FORBIDDEN):
            raise SqlGuardError(f"forbidden operation: {type(node).__name__}")
    return sql


# ===========================================================================
#  Text-to-SQL via a local model (Ollama)
# ===========================================================================
_SYS = (
    "You translate natural-language questions into a SINGLE read-only DuckDB SQL SELECT.\n"
    "Rules: output ONLY the SQL, no markdown fences, no commentary. Use exact table and "
    "column names as given (quote identifiers with double quotes). Never write INSERT/"
    "UPDATE/DELETE/CREATE/DROP. When a table has an is_total_row column, add "
    "`WHERE is_total_row = FALSE` (or AND it) for any aggregation so embedded total rows "
    "are not double-counted."
)

_FENCE = re.compile(r"```(?:sql)?\s*(.*?)```", re.S | re.I)


def _extract_sql(text: str) -> str:
    m = _FENCE.search(text)
    if m:
        text = m.group(1)
    return text.strip().strip("`").strip()


def generate_sql(question: str, schema_context: str, *, model: str = CODER_MODEL,
                 host: str = OLLAMA_HOST, api: str = "ollama", timeout: int = 120) -> str:
    """Turn a question into SQL using a chat model. Requires `requests`.

    api="ollama"  -> Ollama native /api/chat (default)
    api="openai"  -> OpenAI-compatible /v1/chat/completions (Ollama's /v1,
                     vLLM, LM Studio, or any compatible server)
    """
    import requests
    messages = [
        {"role": "system", "content": _SYS},
        {"role": "user", "content": f"{schema_context}\n\nQuestion: {question}\n\nSQL:"},
    ]
    base = host.rstrip("/")
    if api == "openai":
        url = (base if base.endswith("/v1") else base + "/v1") + "/chat/completions"
        r = requests.post(url, json={"model": model, "temperature": 0,
                                     "stream": False, "messages": messages}, timeout=timeout)
        r.raise_for_status()
        return _extract_sql(r.json()["choices"][0]["message"]["content"])
    # default: Ollama native
    r = requests.post(f"{base}/api/chat", json={"model": model, "stream": False,
                      "options": {"temperature": 0}, "messages": messages}, timeout=timeout)
    r.raise_for_status()
    return _extract_sql(r.json()["message"]["content"])


# ===========================================================================
#  Orchestrator
# ===========================================================================
@dataclass
class QueryResult:
    ok: bool
    sql: str = ""
    columns: list[str] = field(default_factory=list)
    rows: list[tuple] = field(default_factory=list)
    error: str = ""


class SheetQueryEngine:
    """One engine per dataset (or per tenant). Pass a scoped `con` for isolation."""

    def __init__(self, con: duckdb.DuckDBPyConnection | None = None, *,
                 model: str = CODER_MODEL, host: str = OLLAMA_HOST, api: str = "ollama"):
        self.con = con or duckdb.connect(":memory:")
        self.model = model
        self.host = host
        self.api = api
        self.profiles: list[TableProfile] = []

    def ingest(self, paths: list[str]) -> list[TableProfile]:
        ing = SheetIngestor(self.con)
        self.profiles = []
        for p in paths:
            self.profiles.extend(ing.ingest_file(p))
        return self.profiles

    @property
    def schema_context(self) -> str:
        return build_schema_context(self.profiles)

    def run_sql(self, sql: str) -> QueryResult:
        """Guard + execute a SELECT. Floats are rounded to 2 dp. No LLM involved."""
        try:
            safe = guard_readonly(sql)
        except SqlGuardError as e:
            return QueryResult(ok=False, sql=sql, error=f"guard: {e}")
        try:
            cur = self.con.execute(safe)
            cols = [d[0] for d in cur.description]
            rows = [tuple(round(v, 2) if isinstance(v, float) else v for v in r)
                    for r in cur.fetchall()]
            return QueryResult(ok=True, sql=safe, columns=cols, rows=rows)
        except Exception as e:
            return QueryResult(ok=False, sql=safe, error=f"exec: {e}")

    def ask(self, question: str) -> QueryResult:
        """Full loop: NL -> SQL (model) -> guard -> execute. Numbers come from DuckDB."""
        sql = generate_sql(question, self.schema_context,
                           model=self.model, host=self.host, api=self.api)
        return self.run_sql(sql)
