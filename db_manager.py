"""Local SQLite structured database manager, schema registry, ingestion engine, and read-only SQL runner."""
from __future__ import annotations

from datetime import date, datetime
import hashlib
import json
from pathlib import Path
import re
import sqlite3
from typing import Any
import uuid

import pandas as pd

from excel_parser import (
    ParsedSheet,
    SUPPORTED_EXTENSIONS,
    dataframe_to_payload,
    format_cell_value,
    parse_any_file,
    parsed_sheet_summary,
)

FORBIDDEN_SQL_WORDS = re.compile(
    r"\b(INSERT|UPDATE|DELETE|DROP|ALTER|CREATE|REPLACE|ATTACH|DETACH|PRAGMA|VACUUM|REINDEX|BEGIN|COMMIT|ROLLBACK)\b",
    re.IGNORECASE,
)
SAFE_TABLE_RE = re.compile(r"^[a-zA-Z][a-zA-Z0-9_]{0,58}$")
LINEAGE_COLS = ("_batch_id", "_source_key", "_import_date")


def quote_ident(name: str) -> str:
    return '"' + str(name).replace('"', '""') + '"'


def sanitize_table_name(name: str, fallback_seed: str = "") -> str:
    raw = re.sub(r"[^a-zA-Z0-9_]+", "_", (name or "").strip()).strip("_").lower()
    if not raw or not raw[0].isalpha() or raw.startswith(("sys_", "sqlite_")):
        digest = hashlib.sha1((fallback_seed or name or uuid.uuid4().hex).encode("utf-8")).hexdigest()[:8]
        raw = f"tbl_{digest}"
    return raw[:58]


def _sql_type(kind: str) -> str:
    k = (kind or "").upper()
    if k in ("INTEGER", "INT"):
        return "INTEGER"
    if k in ("REAL", "FLOAT", "NUMBER", "NUMERIC"):
        return "REAL"
    return "TEXT"


def _infer_sql_type_from_series(series: pd.Series) -> str:
    if pd.api.types.is_integer_dtype(series):
        return "INTEGER"
    if pd.api.types.is_numeric_dtype(series):
        return "REAL"
    return "TEXT"


class StructuredDB:
    def __init__(self, db_path: Path):
        self.db_path = db_path.resolve()
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._init_schema()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path, timeout=30)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA journal_mode=WAL")
        conn.execute("PRAGMA foreign_keys=ON")
        return conn

    def _connect_readonly(self) -> sqlite3.Connection:
        uri = f"file:{self.db_path.as_posix()}?mode=ro"
        conn = sqlite3.connect(uri, uri=True, timeout=30)
        conn.row_factory = sqlite3.Row
        return conn

    def _init_schema(self) -> None:
        with self._connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS _sys_tables (
                    table_name TEXT PRIMARY KEY,
                    display_name TEXT NOT NULL,
                    description TEXT NOT NULL DEFAULT '',
                    table_type TEXT NOT NULL DEFAULT 'fact',
                    primary_key_col TEXT NOT NULL DEFAULT '',
                    columns_json TEXT NOT NULL DEFAULT '[]',
                    relations_json TEXT NOT NULL DEFAULT '[]',
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS _sys_batches (
                    batch_id TEXT PRIMARY KEY,
                    source_key TEXT NOT NULL,
                    source_file TEXT NOT NULL,
                    sheet_name TEXT NOT NULL DEFAULT '',
                    file_hash TEXT NOT NULL,
                    folder_date TEXT NOT NULL DEFAULT '',
                    target_table TEXT NOT NULL,
                    strategy TEXT NOT NULL DEFAULT 'replace_source',
                    rows_written INTEGER NOT NULL DEFAULT 0,
                    summary_rows_skipped INTEGER NOT NULL DEFAULT 0,
                    mapping_json TEXT NOT NULL DEFAULT '{}',
                    status TEXT NOT NULL DEFAULT 'active',
                    ingested_at TEXT NOT NULL
                );

                CREATE INDEX IF NOT EXISTS idx_batches_source ON _sys_batches(source_key, status);
                CREATE INDEX IF NOT EXISTS idx_batches_table ON _sys_batches(target_table, status);

                CREATE TABLE IF NOT EXISTS _sys_mapping_rules (
                    column_signature TEXT PRIMARY KEY,
                    target_table TEXT NOT NULL,
                    plan_json TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                );
                """
            )

    def get_active_batches_by_source(self) -> dict[str, dict[str, Any]]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT * FROM _sys_batches WHERE status = 'active' ORDER BY ingested_at DESC"
            ).fetchall()
        result: dict[str, dict[str, Any]] = {}
        for row in rows:
            item = dict(row)
            if item["source_key"] not in result:
                result[item["source_key"]] = item
        return result

    def get_saved_rule(self, column_signature: str) -> dict[str, Any] | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM _sys_mapping_rules WHERE column_signature = ?",
                (column_signature,),
            ).fetchone()
        if not row:
            return None
        try:
            plan = json.loads(row["plan_json"])
            # Ensure target_table still exists
            if not self.table_exists(row["target_table"]):
                return None
            return plan
        except Exception:
            return None

    def table_exists(self, table_name: str) -> bool:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name = ?",
                (table_name,),
            ).fetchone()
        return row is not None

    def scan_data_directory(self, data_dir: Path) -> dict[str, Any]:
        data_dir.mkdir(parents=True, exist_ok=True)
        active_by_source = self.get_active_batches_by_source()

        files = sorted(
            f
            for f in data_dir.rglob("*")
            if f.is_file()
            and not f.name.startswith(".")
            and not f.name.startswith("~$")
            and f.suffix.lower() in SUPPORTED_EXTENSIONS
        )

        pending: list[dict[str, Any]] = []
        ingested: list[dict[str, Any]] = []
        issues: list[str] = []
        parsed_map: dict[str, ParsedSheet] = {}

        for fpath in files:
            rel = fpath.relative_to(data_dir).as_posix()
            try:
                sheets = parse_any_file(data_dir, fpath)
                if not sheets:
                    issues.append(f"{rel}（未检测到有效数据表）")
                    continue
                for sheet in sheets:
                    s_key = f"{sheet.source_file}::{sheet.sheet_name}" if sheet.sheet_name else sheet.source_file
                    parsed_map[s_key] = sheet
                    prev = active_by_source.get(s_key)
                    if prev and prev["file_hash"] == sheet.file_hash and self.table_exists(prev["target_table"]):
                        info = parsed_sheet_summary(sheet, status="ingested")
                        info["target_table"] = prev["target_table"]
                        info["batch_id"] = prev["batch_id"]
                        info["ingested_at"] = prev["ingested_at"]
                        ingested.append(info)
                    else:
                        st = "modified" if prev else "new"
                        info = parsed_sheet_summary(sheet, status=st)
                        if prev:
                            info["previous_table"] = prev["target_table"]
                        pending.append(info)
            except Exception as exc:
                issues.append(f"{rel}（解析失败：{exc}）")

        return {
            "pending": pending,
            "ingested": ingested,
            "issues": issues,
            "parsed_map": parsed_map,
        }

    def list_tables(self, include_preview: bool = True) -> list[dict[str, Any]]:
        with self._connect() as conn:
            meta_rows = conn.execute(
                "SELECT * FROM _sys_tables ORDER BY updated_at DESC, table_name ASC"
            ).fetchall()
            out: list[dict[str, Any]] = []
            for row in meta_rows:
                tname = row["table_name"]
                if not self.table_exists(tname):
                    continue
                q_tbl = quote_ident(tname)
                row_count = conn.execute(f"SELECT COUNT(*) FROM {q_tbl}").fetchone()[0]
                date_span = conn.execute(
                    f"SELECT MIN(_import_date), MAX(_import_date) FROM {q_tbl}"
                ).fetchone()
                batch_count = conn.execute(
                    "SELECT COUNT(*) FROM _sys_batches WHERE target_table = ? AND status = 'active'",
                    (tname,),
                ).fetchone()[0]

                columns = json.loads(row["columns_json"] or "[]")
                relations = json.loads(row["relations_json"] or "[]")
                item: dict[str, Any] = {
                    "table_name": tname,
                    "display_name": row["display_name"],
                    "description": row["description"],
                    "table_type": row["table_type"],
                    "primary_key_col": row["primary_key_col"],
                    "columns": columns,
                    "relations": relations,
                    "row_count": int(row_count),
                    "batch_count": int(batch_count),
                    "date_min": date_span[0] or "",
                    "date_max": date_span[1] or "",
                    "updated_at": row["updated_at"],
                }

                # Attach compact samples per column for LLM schema & UI preview
                if include_preview:
                    biz_cols = [c["name"] for c in columns]
                    select_cols = [quote_ident(c) for c in biz_cols] + [quote_ident("_import_date"), quote_ident("_source_key")]
                    df_prev = pd.read_sql_query(
                        f"SELECT {', '.join(select_cols)} FROM {q_tbl} LIMIT 20",
                        conn,
                    )
                    item["preview"] = dataframe_to_payload(df_prev, max_rows=20)
                out.append(item)
        return out

    def build_schema_for_llm(self) -> list[dict[str, Any]]:
        """Build privacy-preserving schema dictionary of the entire SQLite database for LLM."""
        tables = self.list_tables(include_preview=False)
        schema = []
        with self._connect_readonly() as conn:
            for t in tables:
                q_tbl = quote_ident(t["table_name"])
                cols_out = []
                for col in t["columns"]:
                    cname = col["name"]
                    samples = []
                    non_null_cnt = 0
                    try:
                        non_null_cnt = conn.execute(
                            f"SELECT COUNT(*) FROM {q_tbl} "
                            f"WHERE {quote_ident(cname)} IS NOT NULL AND TRIM(CAST({quote_ident(cname)} AS TEXT)) != ''"
                        ).fetchone()[0]
                        if non_null_cnt > 0:
                            sample_rows = conn.execute(
                                f"SELECT DISTINCT {quote_ident(cname)} FROM {q_tbl} "
                                f"WHERE {quote_ident(cname)} IS NOT NULL AND TRIM(CAST({quote_ident(cname)} AS TEXT)) != '' LIMIT 2"
                            ).fetchall()
                            samples = [str(format_cell_value(r[0]))[:28] for r in sample_rows]
                    except Exception:
                        samples = []
                    # Skip completely empty unnamed padding columns (e.g., 列19, 列20) to keep LLM context focused
                    if re.match(r"^列\d+$", cname) and non_null_cnt == 0:
                        continue
                    col_entry: dict[str, Any] = {"name": cname, "type": col.get("type", "TEXT")}
                    if t["row_count"] > 0 and non_null_cnt < t["row_count"]:
                        pct = int(round(non_null_cnt * 100 / t["row_count"]))
                        col_entry["fill"] = f"{non_null_cnt}/{t['row_count']}({pct}%)"
                    if col.get("desc"):
                        col_entry["desc"] = col["desc"]
                    if samples:
                        col_entry["samples"] = samples
                    cols_out.append(col_entry)
                t_entry: dict[str, Any] = {
                    "table_name": t["table_name"],
                    "display_name": t["display_name"],
                    "row_count": t["row_count"],
                    "columns": cols_out,
                }
                if t["description"]:
                    t_entry["desc"] = t["description"]
                if t["primary_key_col"]:
                    t_entry["pk"] = t["primary_key_col"]
                if t["relations"]:
                    t_entry["relations"] = t["relations"]
                if t["date_min"]:
                    t_entry["dates"] = [t["date_min"], t["date_max"]]
                schema.append(t_entry)
        return schema

    def list_import_dates(self) -> list[str]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT DISTINCT folder_date FROM _sys_batches WHERE status = 'active' AND folder_date != '' ORDER BY folder_date DESC"
            ).fetchall()
        return [r[0] for r in rows]

    def list_batches(self, limit: int = 50) -> list[dict[str, Any]]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT * FROM _sys_batches ORDER BY ingested_at DESC LIMIT ?",
                (limit,),
            ).fetchall()
        return [dict(r) for r in rows]

    def _transform_dataframe(self, sheet: ParsedSheet, plan: dict[str, Any]) -> tuple[pd.DataFrame, list[dict[str, str]], int]:
        strip_summary = bool(plan.get("strip_summary_rows", True))
        df = (sheet.df_clean if strip_summary else sheet.df_raw).copy()
        skipped = sheet.summary_rows_found if strip_summary else 0

        # Optional unpivot (wide cross-tab -> normalized long table)
        unpivot = plan.get("unpivot")
        if isinstance(unpivot, dict) and unpivot.get("enabled"):
            id_vars = [c for c in (unpivot.get("id_vars") or []) if c in df.columns]
            value_vars = [c for c in (unpivot.get("value_vars") or []) if c in df.columns]
            if not value_vars:
                value_vars = [c for c in df.columns if c not in id_vars]
            var_name = str(unpivot.get("var_name") or "维度项").strip()
            value_name = str(unpivot.get("value_name") or "数值").strip()
            if id_vars and value_vars:
                df = df.melt(id_vars=id_vars, value_vars=value_vars, var_name=var_name, value_name=value_name)

        # Apply column mapping
        col_mapping = plan.get("column_mapping") or {}
        rename_map: dict[str, str] = {}
        keep_cols: list[str] = []
        col_meta: list[dict[str, str]] = []
        seen_targets: set[str] = set()

        for orig_col in df.columns:
            orig_str = str(orig_col)
            spec = col_mapping.get(orig_str)
            if spec is False or (isinstance(spec, dict) and spec.get("ignore")):
                continue
            if isinstance(spec, str):
                target = spec.strip() or orig_str
                ctype = _infer_sql_type_from_series(df[orig_col])
                desc = ""
            elif isinstance(spec, dict):
                target = str(spec.get("target") or orig_str).strip() or orig_str
                ctype = _sql_type(spec.get("type") or _infer_sql_type_from_series(df[orig_col]))
                desc = str(spec.get("desc") or "").strip()
            else:
                target = orig_str
                ctype = _infer_sql_type_from_series(df[orig_col])
                desc = ""

            # Prevent collision with lineage columns or duplicate targets
            if target in LINEAGE_COLS:
                target = f"业务_{target}"
            base_t = target
            seq = 2
            while target in seen_targets:
                target = f"{base_t}_{seq}"
                seq += 1
            seen_targets.add(target)

            rename_map[orig_col] = target
            keep_cols.append(orig_col)
            col_meta.append({"name": target, "type": ctype, "desc": desc})

        if not keep_cols:
            raise ValueError("映射后没有保留任何有效列。")

        out_df = df[keep_cols].rename(columns=rename_map).copy()

        # Coerce types cleanly according to target SQL types
        for meta in col_meta:
            cname = meta["name"]
            if meta["type"] in ("REAL", "INTEGER"):
                cleaned = (
                    out_df[cname]
                    .astype(str)
                    .str.replace(r"[\s¥￥$€£,]", "", regex=True)
                    .replace({"": None, "nan": None, "None": None, "<NA>": None})
                )
                num = pd.to_numeric(cleaned, errors="coerce")
                # Only overwrite if coercion didn't wipe valid text data
                non_empty_before = out_df[cname].notna().sum()
                if non_empty_before == 0 or num.notna().sum() >= non_empty_before * 0.5:
                    out_df[cname] = num
                else:
                    meta["type"] = "TEXT"
            else:
                out_df[cname] = out_df[cname].apply(lambda v: None if v is None or pd.isna(v) or str(v).strip() == "" else format_cell_value(v))

        return out_df, col_meta, skipped

    def commit_ingestion(self, sheet: ParsedSheet, plan: dict[str, Any]) -> dict[str, Any]:
        action = str(plan.get("action") or "create_table")
        if action == "skip":
            return {
                "source_key": f"{sheet.source_file}::{sheet.sheet_name}" if sheet.sheet_name else sheet.source_file,
                "status": "skipped",
                "rows_written": 0,
                "target_table": "",
            }

        source_key = f"{sheet.source_file}::{sheet.sheet_name}" if sheet.sheet_name else sheet.source_file
        target_table = sanitize_table_name(plan.get("target_table") or "", fallback_seed=source_key)
        display_name = str(plan.get("display_name") or target_table).strip()
        description = str(plan.get("description") or "").strip()
        table_type = str(plan.get("table_type") or "fact").strip()
        primary_key_col = str(plan.get("primary_key_col") or "").strip()
        strategy = str(plan.get("strategy") or "replace_source").strip()
        relations = [str(r).strip() for r in (plan.get("relations") or []) if str(r).strip()]

        out_df, col_meta, skipped_summary = self._transform_dataframe(sheet, plan)
        if primary_key_col and primary_key_col not in out_df.columns:
            primary_key_col = ""

        batch_id = uuid.uuid4().hex[:12]
        import_date = sheet.folder_date or date.today().isoformat()
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        out_df["_batch_id"] = batch_id
        out_df["_source_key"] = source_key
        out_df["_import_date"] = import_date

        q_tbl = quote_ident(target_table)

        with self._connect() as conn:
            exists = conn.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name = ?",
                (target_table,),
            ).fetchone() is not None

            if not exists:
                col_defs = [f"{quote_ident(c['name'])} {c['type']}" for c in col_meta]
                col_defs.extend(
                    [
                        f"{quote_ident('_batch_id')} TEXT NOT NULL",
                        f"{quote_ident('_source_key')} TEXT NOT NULL",
                        f"{quote_ident('_import_date')} TEXT NOT NULL",
                    ]
                )
                conn.execute(f"CREATE TABLE {q_tbl} ({', '.join(col_defs)})")
                conn.execute(f"CREATE INDEX IF NOT EXISTS {quote_ident('idx_' + target_table + '_src')} ON {q_tbl} (_source_key)")
                conn.execute(f"CREATE INDEX IF NOT EXISTS {quote_ident('idx_' + target_table + '_dt')} ON {q_tbl} (_import_date)")
                merged_cols_meta = col_meta
                merged_relations = relations
                created_at = now_str
            else:
                # Evolve existing table schema if incoming sheet introduces new columns
                existing_info = conn.execute(f"PRAGMA table_info({q_tbl})").fetchall()
                existing_col_names = {r["name"] for r in existing_info}
                for c in col_meta:
                    if c["name"] not in existing_col_names:
                        conn.execute(f"ALTER TABLE {q_tbl} ADD COLUMN {quote_ident(c['name'])} {c['type']}")

                prev_meta = conn.execute("SELECT * FROM _sys_tables WHERE table_name = ?", (target_table,)).fetchone()
                prev_cols = json.loads(prev_meta["columns_json"]) if prev_meta else []
                prev_map = {c["name"]: c for c in prev_cols}
                for c in col_meta:
                    if c["name"] not in prev_map:
                        prev_cols.append(c)
                    elif c["desc"] and not prev_map[c["name"]].get("desc"):
                        prev_map[c["name"]]["desc"] = c["desc"]
                merged_cols_meta = prev_cols
                prev_rels = json.loads(prev_meta["relations_json"]) if prev_meta else []
                merged_relations = list(dict.fromkeys(prev_rels + relations))
                if prev_meta:
                    if not display_name or display_name == target_table:
                        display_name = prev_meta["display_name"]
                    if not description:
                        description = prev_meta["description"]
                    if not primary_key_col:
                        primary_key_col = prev_meta["primary_key_col"]
                    created_at = prev_meta["created_at"]
                else:
                    created_at = now_str

            # Idempotent cleanup of previous rows from the same source_key
            conn.execute(f"DELETE FROM {q_tbl} WHERE _source_key = ?", (source_key,))
            conn.execute(
                "UPDATE _sys_batches SET status = 'superseded' WHERE source_key = ? AND status = 'active'",
                (source_key,),
            )

            # Optional business primary key deduplication (upsert, normalized case/whitespace)
            if strategy == "upsert_pk" and primary_key_col and primary_key_col in out_df.columns:
                norm_pk = out_df[primary_key_col].apply(
                    lambda v: re.sub(r"\s+", "", str(format_cell_value(v))).upper() if v is not None and not pd.isna(v) else ""
                )
                out_df = out_df.assign(__pk_norm__=norm_pk)
                non_empty_pk = out_df[out_df["__pk_norm__"] != ""].drop_duplicates(subset=["__pk_norm__"], keep="last")
                empty_pk = out_df[out_df["__pk_norm__"] == ""]
                out_df = pd.concat([non_empty_pk, empty_pk], ignore_index=True)
                pk_vals = non_empty_pk["__pk_norm__"].unique().tolist()
                out_df = out_df.drop(columns=["__pk_norm__"])
                q_pk = quote_ident(primary_key_col)
                for i in range(0, len(pk_vals), 400):
                    chunk = pk_vals[i : i + 400]
                    placeholders = ",".join("?" for _ in chunk)
                    conn.execute(
                        f"DELETE FROM {q_tbl} WHERE UPPER(REPLACE(TRIM(CAST({q_pk} AS TEXT)), ' ', '')) IN ({placeholders})",
                        chunk,
                    )

            # Bulk insert rows
            insert_cols = list(out_df.columns)
            col_sql = ", ".join(quote_ident(c) for c in insert_cols)
            val_sql = ", ".join("?" for _ in insert_cols)
            records = []
            for row in out_df.itertuples(index=False, name=None):
                records.append(
                    tuple(None if (v is None or (isinstance(v, float) and pd.isna(v)) or pd.isna(v)) else v for v in row)
                )
            if records:
                conn.executemany(f"INSERT INTO {q_tbl} ({col_sql}) VALUES ({val_sql})", records)

            # Upsert _sys_tables metadata
            conn.execute(
                """
                INSERT INTO _sys_tables
                    (table_name, display_name, description, table_type, primary_key_col, columns_json, relations_json, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(table_name) DO UPDATE SET
                    display_name = excluded.display_name,
                    description = excluded.description,
                    table_type = excluded.table_type,
                    primary_key_col = excluded.primary_key_col,
                    columns_json = excluded.columns_json,
                    relations_json = excluded.relations_json,
                    updated_at = excluded.updated_at
                """,
                (
                    target_table,
                    display_name,
                    description,
                    table_type,
                    primary_key_col,
                    json.dumps(merged_cols_meta, ensure_ascii=False),
                    json.dumps(merged_relations, ensure_ascii=False),
                    created_at,
                    now_str,
                ),
            )

            # Record batch
            conn.execute(
                """
                INSERT INTO _sys_batches
                    (batch_id, source_key, source_file, sheet_name, file_hash, folder_date, target_table,
                     strategy, rows_written, summary_rows_skipped, mapping_json, status, ingested_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'active', ?)
                """,
                (
                    batch_id,
                    source_key,
                    sheet.source_file,
                    sheet.sheet_name,
                    sheet.file_hash,
                    import_date,
                    target_table,
                    strategy,
                    len(records),
                    skipped_summary,
                    json.dumps(plan, ensure_ascii=False),
                    now_str,
                ),
            )

            # Save reusable column-signature mapping rule for future identical sheets
            reusable_plan = {
                "action": "append_existing",
                "target_table": target_table,
                "display_name": display_name,
                "description": description,
                "table_type": table_type,
                "primary_key_col": primary_key_col,
                "strategy": strategy,
                "strip_summary_rows": bool(plan.get("strip_summary_rows", True)),
                "unpivot": plan.get("unpivot"),
                "column_mapping": plan.get("column_mapping") or {},
                "relations": relations,
            }
            conn.execute(
                """
                INSERT INTO _sys_mapping_rules (column_signature, target_table, plan_json, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(column_signature) DO UPDATE SET
                    target_table = excluded.target_table,
                    plan_json = excluded.plan_json,
                    updated_at = excluded.updated_at
                """,
                (sheet.column_signature, target_table, json.dumps(reusable_plan, ensure_ascii=False), now_str),
            )

        return {
            "batch_id": batch_id,
            "source_key": source_key,
            "target_table": target_table,
            "display_name": display_name,
            "rows_written": len(records),
            "summary_rows_skipped": skipped_summary,
            "status": "ingested",
        }

    def rollback_batch(self, batch_id: str) -> dict[str, Any]:
        with self._connect() as conn:
            batch = conn.execute("SELECT * FROM _sys_batches WHERE batch_id = ?", (batch_id,)).fetchone()
            if not batch:
                raise ValueError("未找到该入库批次。")
            tname = batch["target_table"]
            deleted = 0
            if self.table_exists(tname):
                cur = conn.execute(f"DELETE FROM {quote_ident(tname)} WHERE _batch_id = ?", (batch_id,))
                deleted = cur.rowcount
            conn.execute("UPDATE _sys_batches SET status = 'reverted' WHERE batch_id = ?", (batch_id,))
        return {"batch_id": batch_id, "target_table": tname, "rows_deleted": deleted}

    def dedupe_table(self, table_name: str, key_col: str | None = None) -> dict[str, Any]:
        """Remove duplicate rows inside a SQLite business table by key_col (or exact business-row match)."""
        if not SAFE_TABLE_RE.match(table_name) or table_name.startswith(("_sys_", "sqlite_")):
            raise ValueError("非法表名。")
        if not self.table_exists(table_name):
            raise ValueError(f"表 {table_name} 不存在。")

        q_tbl = quote_ident(table_name)
        with self._connect() as conn:
            meta = conn.execute("SELECT * FROM _sys_tables WHERE table_name = ?", (table_name,)).fetchone()
            cols_info = conn.execute(f"PRAGMA table_info({q_tbl})").fetchall()
            biz_cols = [r["name"] for r in cols_info if r["name"] not in LINEAGE_COLS]
            if not biz_cols:
                return {"table_name": table_name, "before": 0, "after": 0, "removed": 0, "key_col": ""}

            before = conn.execute(f"SELECT COUNT(*) FROM {q_tbl}").fetchone()[0]
            if before <= 1:
                return {"table_name": table_name, "before": before, "after": before, "removed": 0, "key_col": key_col or ""}

            chosen_key = (key_col or "").strip()
            if chosen_key and chosen_key not in biz_cols:
                chosen_key = ""

            if chosen_key:
                q_k = quote_ident(chosen_key)
                # Keep the latest rowid per normalized non-empty key
                conn.execute(
                    f"""
                    DELETE FROM {q_tbl}
                    WHERE {q_k} IS NOT NULL AND TRIM(CAST({q_k} AS TEXT)) != ''
                      AND rowid NOT IN (
                        SELECT MAX(rowid)
                        FROM {q_tbl}
                        WHERE {q_k} IS NOT NULL AND TRIM(CAST({q_k} AS TEXT)) != ''
                        GROUP BY UPPER(REPLACE(TRIM(CAST({q_k} AS TEXT)), ' ', ''))
                      )
                    """
                )
                if meta and not meta["primary_key_col"]:
                    conn.execute(
                        "UPDATE _sys_tables SET primary_key_col = ?, updated_at = ? WHERE table_name = ?",
                        (chosen_key, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), table_name),
                    )
            else:
                # Exact duplicate removal across all business columns (ignoring lineage cols)
                group_expr = ", ".join(f"COALESCE(TRIM(CAST({quote_ident(c)} AS TEXT)), '')" for c in biz_cols)
                conn.execute(
                    f"""
                    DELETE FROM {q_tbl}
                    WHERE rowid NOT IN (
                        SELECT MAX(rowid) FROM {q_tbl} GROUP BY {group_expr}
                    )
                    """
                )

            after = conn.execute(f"SELECT COUNT(*) FROM {q_tbl}").fetchone()[0]
        return {
            "table_name": table_name,
            "display_name": meta["display_name"] if meta else table_name,
            "before": int(before),
            "after": int(after),
            "removed": int(before - after),
            "key_col": chosen_key,
        }

    def dedupe_all_tables(self) -> dict[str, Any]:
        """Smartly deduplicate all tables in SQLite:
        - Order/waybill tables by 订单编号/订单号/运单号
        - Vehicle master/summary tables (where table name hints 车辆信息/汇总 or unique plates >= 45%) by 车牌/车牌号
        - Other tables by exact business-column row equality
        """
        tables = self.list_tables(include_preview=False)
        details = []
        total_removed = 0
        for t in tables:
            tname = t["table_name"]
            dname = t["display_name"]
            cols = [c["name"] for c in t["columns"]]
            chosen_key = t.get("primary_key_col") or ""

            if not chosen_key:
                # 1. Transaction unique ID
                for candidate in ("订单编号", "订单号", "运单号", "退款单号"):
                    if candidate in cols:
                        chosen_key = candidate
                        break
            if not chosen_key and any(k in dname for k in ("车辆信息", "汇总", "奇瑞", "深向", "能耗&成本每周", "结果表-车辆")):
                for candidate in ("车牌号", "车牌", "VIN码", "VIN"):
                    if candidate in cols:
                        chosen_key = candidate
                        break

            res = self.dedupe_table(tname, key_col=chosen_key or None)
            if res["removed"] > 0:
                details.append(res)
                total_removed += res["removed"]
        return {"tables_cleaned": len(details), "total_removed": total_removed, "details": details}

    def drop_table(self, table_name: str) -> dict[str, Any]:
        if not SAFE_TABLE_RE.match(table_name) or table_name.startswith(("_sys_", "sqlite_")):
            raise ValueError("非法表名。")
        with self._connect() as conn:
            conn.execute(f"DROP TABLE IF EXISTS {quote_ident(table_name)}")
            conn.execute("DELETE FROM _sys_tables WHERE table_name = ?", (table_name,))
            conn.execute("DELETE FROM _sys_mapping_rules WHERE target_table = ?", (table_name,))
            conn.execute(
                "UPDATE _sys_batches SET status = 'table_dropped' WHERE target_table = ? AND status = 'active'",
                (table_name,),
            )
        return {"dropped": table_name}

    def execute_readonly_sql(self, sql: str) -> pd.DataFrame:
        cleaned = (sql or "").strip()
        # Strip leading SQL comments
        while cleaned.startswith("--") or cleaned.startswith("/*"):
            if cleaned.startswith("--"):
                cleaned = cleaned.split("\n", 1)[1].lstrip() if "\n" in cleaned else ""
            else:
                end = cleaned.find("*/")
                cleaned = cleaned[end + 2 :].lstrip() if end >= 0 else ""

        if not cleaned:
            raise ValueError("SQL 语句为空。")
        cleaned_no_trailing = cleaned.rstrip("; \t\r\n")
        # Reject multiple statements (crude check ignoring quoted literals)
        without_strings = re.sub(r"'[^']*'|\"[^\"]*\"", "", cleaned_no_trailing)
        if ";" in without_strings:
            raise ValueError("安全策略禁止执行多条 SQL 语句。")
        if not re.match(r"^(SELECT|WITH)\b", without_strings, re.IGNORECASE):
            raise ValueError("只允许执行 SELECT / WITH 只读查询。")
        if FORBIDDEN_SQL_WORDS.search(without_strings):
            raise ValueError("安全策略禁止在查询中使用写入或系统指令。")

        with self._connect_readonly() as conn:
            df = pd.read_sql_query(cleaned_no_trailing, conn)
        return df
