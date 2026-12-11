"""Local Excel/CSV data engine, AST-restricted pandas runner, offline analyzer, and XLSX/CSV exporter."""
from __future__ import annotations

import ast
import csv
from datetime import date, datetime
from io import BytesIO, StringIO
import math
import os
from pathlib import Path
import re
from types import SimpleNamespace
from typing import Any

import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

SUPPORTED_EXTENSIONS = {".xlsx", ".csv", ".tsv"}
DATE_FOLDER_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
NUMERIC_STR_RE = re.compile(r"^[\s¥$€£]*[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?\s*$")
LEADING_ZERO_INT_RE = re.compile(r"^0\d+$")

FORBIDDEN_AST_NODES = (
    ast.Import,
    ast.ImportFrom,
    ast.Global,
    ast.Nonlocal,
    ast.AsyncFunctionDef,
    ast.Await,
    ast.Yield,
    ast.YieldFrom,
    ast.ClassDef,
    ast.With,
    ast.AsyncWith,
)

FORBIDDEN_NAMES = {
    "open",
    "eval",
    "exec",
    "compile",
    "__import__",
    "getattr",
    "setattr",
    "delattr",
    "hasattr",
    "globals",
    "locals",
    "vars",
    "dir",
    "type",
    "object",
    "super",
    "input",
    "breakpoint",
    "help",
    "memoryview",
    "bytearray",
    "exit",
    "quit",
    "classmethod",
    "staticmethod",
    "property",
}

FORBIDDEN_ATTRS = {
    "read_csv",
    "read_excel",
    "read_json",
    "read_parquet",
    "read_pickle",
    "read_sql",
    "read_sql_query",
    "read_sql_table",
    "read_html",
    "read_xml",
    "read_clipboard",
    "read_feather",
    "read_orc",
    "read_fwf",
    "read_table",
    "to_csv",
    "to_excel",
    "to_json",
    "to_parquet",
    "to_pickle",
    "to_sql",
    "to_html",
    "to_xml",
    "to_clipboard",
    "to_feather",
    "to_latex",
    "to_markdown",
    "eval",
    "query",
    "system",
    "popen",
    "load",
    "save",
    "savez",
    "fromfile",
    "tofile",
    "loadtxt",
    "savetxt",
}

SAFE_BUILTINS = {
    "len": len,
    "sum": sum,
    "min": min,
    "max": max,
    "abs": abs,
    "round": round,
    "sorted": sorted,
    "reversed": reversed,
    "list": list,
    "dict": dict,
    "set": set,
    "tuple": tuple,
    "str": str,
    "int": int,
    "float": float,
    "bool": bool,
    "range": range,
    "enumerate": enumerate,
    "zip": zip,
    "any": any,
    "all": all,
    "isinstance": isinstance,
    "map": map,
    "filter": filter,
    "divmod": divmod,
    "pow": pow,
    "ValueError": ValueError,
    "KeyError": KeyError,
    "TypeError": TypeError,
    "ZeroDivisionError": ZeroDivisionError,
}

SAFE_PD = SimpleNamespace(
    DataFrame=pd.DataFrame,
    Series=pd.Series,
    Index=pd.Index,
    MultiIndex=pd.MultiIndex,
    concat=pd.concat,
    merge=pd.merge,
    pivot_table=pd.pivot_table,
    crosstab=pd.crosstab,
    melt=pd.melt,
    to_datetime=pd.to_datetime,
    to_numeric=pd.to_numeric,
    cut=pd.cut,
    qcut=pd.qcut,
    isna=pd.isna,
    notna=pd.notna,
    isnull=pd.isnull,
    notnull=pd.notnull,
    Grouper=pd.Grouper,
    NamedAgg=pd.NamedAgg,
    Timestamp=pd.Timestamp,
    Timedelta=pd.Timedelta,
    date_range=pd.date_range,
    NA=pd.NA,
    NaT=pd.NaT,
)

SAFE_NP = SimpleNamespace(
    where=np.where,
    select=np.select,
    nan=np.nan,
    inf=np.inf,
    isfinite=np.isfinite,
    isnan=np.isnan,
    round=np.round,
    floor=np.floor,
    ceil=np.ceil,
    abs=np.abs,
    sqrt=np.sqrt,
    log=np.log,
    log10=np.log10,
    mean=np.mean,
    median=np.median,
    sum=np.sum,
    std=np.std,
    var=np.var,
    min=np.min,
    max=np.max,
    percentile=np.percentile,
    quantile=np.quantile,
    arange=np.arange,
    linspace=np.linspace,
    array=np.array,
    int64=np.int64,
    float64=np.float64,
)


def validate_folder_name(name: str) -> str:
    cleaned = (name or "").strip()
    if not cleaned or cleaned in (".", "..") or cleaned.startswith("."):
        raise ValueError("文件夹名称无效。")
    if "/" in cleaned or "\\" in cleaned or "\x00" in cleaned:
        raise ValueError("文件夹名称不能包含路径分隔符。")
    if len(cleaned) > 80:
        raise ValueError("文件夹名称过长。")
    return cleaned


def resolve_folder_path(data_dir: Path, folder_name: str) -> Path:
    safe_name = validate_folder_name(folder_name)
    data_dir.mkdir(parents=True, exist_ok=True)
    base = data_dir.resolve()
    target = (base / safe_name).resolve()
    if os.path.normcase(str(target.parent)) != os.path.normcase(str(base)):
        raise ValueError("非法文件夹路径。")
    return target


def list_folders(data_dir: Path) -> list[dict[str, Any]]:
    data_dir.mkdir(parents=True, exist_ok=True)
    folders = []
    for entry in data_dir.iterdir():
        if not entry.is_dir() or entry.name.startswith("."):
            continue
        files = [
            f
            for f in entry.rglob("*")
            if f.is_file()
            and not f.name.startswith(".")
            and not f.name.startswith("~$")
            and f.suffix.lower() in SUPPORTED_EXTENSIONS
        ]
        folders.append(
            {
                "name": entry.name,
                "file_count": len(files),
                "is_date": bool(DATE_FOLDER_RE.match(entry.name)),
                "modified": datetime.fromtimestamp(entry.stat().st_mtime).strftime("%Y-%m-%d %H:%M"),
            }
        )
    # Date folders newest-first, followed by other folders alphabetically
    folders.sort(key=lambda item: (0 if item["is_date"] else 1, item["name"]), reverse=False)
    date_folders = [f for f in folders if f["is_date"]]
    other_folders = [f for f in folders if not f["is_date"]]
    date_folders.sort(key=lambda item: item["name"], reverse=True)
    other_folders.sort(key=lambda item: item["name"])
    return date_folders + other_folders


def ensure_folder(data_dir: Path, folder_name: str | None = None) -> dict[str, Any]:
    target_name = validate_folder_name(folder_name or date.today().isoformat())
    target = resolve_folder_path(data_dir, target_name)
    created = not target.exists()
    target.mkdir(parents=True, exist_ok=True)
    return {"name": target_name, "path": str(target), "created": created}


def save_uploaded_file(data_dir: Path, folder_name: str, filename: str, data: bytes) -> dict[str, Any]:
    target_dir = resolve_folder_path(data_dir, folder_name)
    target_dir.mkdir(parents=True, exist_ok=True)
    raw_name = (filename or "").replace("\\", "/").rsplit("/", 1)[-1].strip()
    safe_file = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", raw_name).strip(". ")
    if not safe_file or safe_file.startswith(".") or safe_file.startswith("~$"):
        raise ValueError("文件名无效。")
    suffix = Path(safe_file).suffix.lower()
    if suffix == ".xls":
        raise ValueError("暂不支持旧版 .xls 格式，请先在 Excel/WPS 中另存为 .xlsx 后上传。")
    if suffix not in SUPPORTED_EXTENSIONS:
        raise ValueError("仅支持上传 .xlsx、.csv 或 .tsv 文件。")
    if len(data) == 0:
        raise ValueError("文件内容为空。")
    if len(data) > 150 * 1024 * 1024:
        raise ValueError("单个文件不能超过 150MB。")
    dest = (target_dir / safe_file).resolve()
    if os.path.normcase(str(dest.parent)) != os.path.normcase(str(target_dir)):
        raise ValueError("非法文件路径。")
    dest.write_bytes(data)
    return {"file_name": safe_file, "size": len(data), "folder": folder_name}


def _dedupe_headers(raw_headers: list[Any]) -> list[str]:
    seen: dict[str, int] = {}
    result: list[str] = []
    for idx, val in enumerate(raw_headers):
        name = "" if val is None or (isinstance(val, float) and math.isnan(val)) else str(val).strip()
        if not name or name.lower().startswith("unnamed:"):
            name = f"列{idx + 1}"
        count = seen.get(name, 0) + 1
        seen[name] = count
        result.append(name if count == 1 else f"{name}_{count}")
    return result


def _clean_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame()
    df = df.dropna(how="all").dropna(axis=1, how="all")
    if df.empty:
        return pd.DataFrame()
    df.columns = _dedupe_headers(list(df.columns))
    df = df.reset_index(drop=True)

    for col in df.columns:
        series = df[col]
        if pd.api.types.is_numeric_dtype(series) or pd.api.types.is_datetime64_any_dtype(series):
            continue
        non_null = series.dropna()
        if non_null.empty:
            continue
        str_vals = non_null.astype(str).str.strip()
        # Preserve leading-zero identifiers like 00123
        if str_vals.apply(lambda s: bool(LEADING_ZERO_INT_RE.match(s))).any():
            continue
        matches = str_vals.apply(lambda s: bool(NUMERIC_STR_RE.match(s)))
        if matches.mean() >= 0.85:
            cleaned = (
                series.astype(str)
                .str.replace(r"[\s¥$€£,]", "", regex=True)
                .replace({"": np.nan, "nan": np.nan, "None": np.nan})
            )
            converted = pd.to_numeric(cleaned, errors="coerce")
            if converted.notna().sum() >= int(len(non_null) * 0.85):
                df[col] = converted
    return df


def _read_excel_sheets(path: Path) -> dict[str, pd.DataFrame]:
    raw_sheets = pd.read_excel(path, sheet_name=None, header=None, engine="openpyxl")
    parsed: dict[str, pd.DataFrame] = {}
    for sheet_name, raw_df in raw_sheets.items():
        raw_df = raw_df.dropna(how="all").dropna(axis=1, how="all").reset_index(drop=True)
        if raw_df.empty:
            continue
        # Detect optional merged title row above actual column headers
        header_idx = 0
        if len(raw_df) >= 2:
            row0_non_null = raw_df.iloc[0].notna().sum()
            row1_non_null = raw_df.iloc[1].notna().sum()
            if row0_non_null == 1 and row1_non_null >= 2:
                header_idx = 1
        headers = _dedupe_headers(raw_df.iloc[header_idx].tolist())
        body = raw_df.iloc[header_idx + 1 :].copy()
        body.columns = headers
        cleaned = _clean_dataframe(body)
        if not cleaned.empty or len(headers) > 0:
            parsed[str(sheet_name).strip() or "Sheet1"] = cleaned
    return parsed


def _read_delimited_file(path: Path) -> pd.DataFrame:
    raw_bytes = path.read_bytes()
    text = None
    for enc in ("utf-8-sig", "gb18030", "utf-16"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise ValueError("文件编码无法识别（请另存为 UTF-8 或 GBK）。")
    sep = "\t" if path.suffix.lower() == ".tsv" else ","
    df = pd.read_csv(StringIO(text), sep=sep)
    return _clean_dataframe(df)


def _format_cell(value: Any) -> Any:
    if value is None:
        return ""
    if isinstance(value, (np.bool_, bool)):
        return bool(value)
    if isinstance(value, (pd.Timestamp, datetime)):
        if pd.isna(value):
            return ""
        if value.hour == 0 and value.minute == 0 and value.second == 0:
            return value.strftime("%Y-%m-%d")
        return value.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, (int, np.integer)):
        return int(value)
    if isinstance(value, (float, np.floating)):
        if math.isnan(float(value)) or math.isinf(float(value)):
            return ""
        f = float(value)
        if f.is_integer() and abs(f) < 1e15:
            return int(f)
        return round(f, 4)
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    return str(value)


def _column_kind(series: pd.Series) -> str:
    if pd.api.types.is_bool_dtype(series):
        return "bool"
    if pd.api.types.is_numeric_dtype(series):
        return "number"
    if pd.api.types.is_datetime64_any_dtype(series):
        return "date"
    non_null = series.dropna().astype(str).str.strip()
    if not non_null.empty and non_null.head(20).str.match(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}").mean() >= 0.8:
        return "date"
    return "text"


def _dataframe_to_rows(df: pd.DataFrame, max_rows: int = 200) -> dict[str, Any]:
    cols = [str(c) for c in df.columns]
    sliced = df.head(max_rows)
    rows = [[_format_cell(v) for v in rec] for rec in sliced.itertuples(index=False, name=None)]
    return {
        "columns": cols,
        "rows": rows,
        "total_rows": int(len(df)),
        "truncated": len(df) > max_rows,
    }


def load_folder_tables(data_dir: Path, folder_name: str) -> tuple[dict[str, pd.DataFrame], list[dict[str, Any]], list[str]]:
    folder_path = resolve_folder_path(data_dir, folder_name)
    if not folder_path.exists() or not folder_path.is_dir():
        raise ValueError(f"文件夹 Data/{folder_name} 不存在。")

    files = sorted(
        f
        for f in folder_path.rglob("*")
        if f.is_file()
        and not f.name.startswith(".")
        and not f.name.startswith("~$")
        and f.suffix.lower() in SUPPORTED_EXTENSIONS
    )

    tables: dict[str, pd.DataFrame] = {}
    catalog: list[dict[str, Any]] = []
    issues: list[str] = []

    for file_path in files:
        rel_name = file_path.relative_to(folder_path).as_posix()
        stem = file_path.stem
        try:
            if file_path.suffix.lower() == ".xlsx":
                sheets = _read_excel_sheets(file_path)
                if not sheets:
                    issues.append(f"{rel_name}（工作簿为空）")
                    continue
                for sheet_name, df in sheets.items():
                    table_id = f"{stem}::{sheet_name}" if len(sheets) > 1 or sheet_name != stem else stem
                    base_id = table_id
                    seq = 2
                    while table_id in tables:
                        table_id = f"{base_id}_{seq}"
                        seq += 1
                    tables[table_id] = df
                    catalog.append(_build_table_meta(table_id, rel_name, sheet_name, df))
            else:
                df = _read_delimited_file(file_path)
                table_id = stem
                base_id = table_id
                seq = 2
                while table_id in tables:
                    table_id = f"{base_id}_{seq}"
                    seq += 1
                tables[table_id] = df
                catalog.append(_build_table_meta(table_id, rel_name, "", df))
        except Exception as exc:
            issues.append(f"{rel_name}（读取失败：{exc}）")

    return tables, catalog, issues


def _build_table_meta(table_id: str, file_name: str, sheet_name: str, df: pd.DataFrame) -> dict[str, Any]:
    columns_meta = []
    for col in df.columns:
        series = df[col]
        non_null = series.dropna()
        samples = [_format_cell(v) for v in non_null.unique()[:3]]
        columns_meta.append(
            {
                "name": str(col),
                "kind": _column_kind(series),
                "non_null": int(non_null.shape[0]),
                "unique_count": int(non_null.nunique()),
                "samples": [str(s)[:40] for s in samples if s != ""],
            }
        )
    return {
        "table_id": table_id,
        "file_name": file_name,
        "sheet_name": sheet_name,
        "row_count": int(len(df)),
        "col_count": int(len(df.columns)),
        "columns": columns_meta,
        "preview": _dataframe_to_rows(df, max_rows=20),
    }


def build_schema_for_llm(catalog: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Return privacy-preserving schema summary (no bulk raw rows)."""
    schema = []
    for item in catalog:
        schema.append(
            {
                "table_id": item["table_id"],
                "file_name": item["file_name"],
                "sheet_name": item["sheet_name"],
                "row_count": item["row_count"],
                "columns": [
                    {
                        "name": c["name"],
                        "type": c["kind"],
                        "unique_count": c["unique_count"],
                        "samples": c["samples"][:3],
                    }
                    for c in item["columns"]
                ],
            }
        )
    return schema


def suggest_prompts(catalog: list[dict[str, Any]]) -> list[str]:
    if not catalog:
        return []
    suggestions: list[str] = []
    primary = max(catalog, key=lambda item: item["row_count"])
    text_cols = [c["name"] for c in primary["columns"] if c["kind"] == "text" and 1 < c["unique_count"] <= max(30, primary["row_count"] // 2)]
    num_cols = [c["name"] for c in primary["columns"] if c["kind"] == "number"]

    if text_cols and num_cols:
        suggestions.append(f"按{text_cols[0]}汇总{num_cols[0]}并从高到低排序，给出占比与核心总结")
    if len(text_cols) >= 2 and num_cols:
        suggestions.append(f"按{text_cols[0]}和{text_cols[1]}交叉汇总{'、'.join(num_cols[:2])}并分析亮点与异常")
    if len(catalog) >= 2:
        suggestions.append("关联今天的所有表格，做综合对比分析并列出表现最好与最差的项")
    if num_cols:
        suggestions.append(f"找出{num_cols[0]}排名前 5 的记录并总结关键特征")
    suggestions.append("汇总今天文件夹内所有数据表的基本情况与核心指标")
    # Deduplicate preserving order
    return list(dict.fromkeys(suggestions))[:4]


def validate_ast_safety(code: str) -> ast.Module:
    try:
        tree = ast.parse(code, mode="exec")
    except SyntaxError as exc:
        raise ValueError(f"分析代码语法错误：{exc.msg}") from None

    for node in ast.walk(tree):
        if isinstance(node, FORBIDDEN_AST_NODES):
            raise ValueError(f"安全策略禁止在分析代码中使用 {type(node).__name__}。")
        if isinstance(node, ast.Name):
            if node.id.startswith("_") or node.id in FORBIDDEN_NAMES:
                raise ValueError(f"安全策略禁止访问标识符：{node.id}")
        elif isinstance(node, ast.Attribute):
            if node.attr.startswith("_") or node.attr in FORBIDDEN_ATTRS:
                raise ValueError(f"安全策略禁止调用或访问属性：{node.attr}")
    return tree


def execute_analysis_code(code: str, tables: dict[str, pd.DataFrame]) -> tuple[pd.DataFrame, dict[str, Any]]:
    tree = validate_ast_safety(code)
    compiled = compile(tree, "<report_analysis>", "exec")
    copied_tables = {key: df.copy(deep=True) for key, df in tables.items()}
    env: dict[str, Any] = {
        "__builtins__": SAFE_BUILTINS,
        "tables": copied_tables,
        "pd": SAFE_PD,
        "np": SAFE_NP,
        "result": None,
        "metrics": {},
    }
    exec(compiled, env, env)

    result = env.get("result")
    if result is None:
        raise ValueError("分析代码未生成 result 数据表。")
    if isinstance(result, pd.Series):
        result = result.reset_index()
    elif isinstance(result, dict):
        result = pd.DataFrame([result])
    elif not isinstance(result, pd.DataFrame):
        raise ValueError(f"分析结果必须是 DataFrame，实际得到 {type(result).__name__}。")

    if not isinstance(result.index, pd.RangeIndex) or result.index.name is not None:
        result = result.reset_index()
    if isinstance(result.columns, pd.MultiIndex):
        result.columns = ["_".join(str(part) for part in col if str(part) != "").strip() for col in result.columns]
    else:
        result.columns = _dedupe_headers(list(result.columns))

    raw_metrics = env.get("metrics")
    metrics = {}
    if isinstance(raw_metrics, dict):
        metrics = {str(k): _format_cell(v) for k, v in list(raw_metrics.items())[:12]}
    return result, metrics


def build_result_stats_for_summary(df: pd.DataFrame, metrics: dict[str, Any]) -> dict[str, Any]:
    preview = _dataframe_to_rows(df, max_rows=50)
    numeric_summary: dict[str, dict[str, Any]] = {}
    for col in df.columns:
        if pd.api.types.is_numeric_dtype(df[col]):
            valid = df[col].dropna()
            if not valid.empty:
                numeric_summary[str(col)] = {
                    "sum": _format_cell(valid.sum()),
                    "mean": _format_cell(valid.mean()),
                    "min": _format_cell(valid.min()),
                    "max": _format_cell(valid.max()),
                }
    return {
        "total_rows": int(len(df)),
        "columns": preview["columns"],
        "rows_sample": preview["rows"],
        "truncated_for_summary": preview["truncated"],
        "numeric_summary": numeric_summary,
        "metrics": metrics,
    }


def build_local_summary(title: str, df: pd.DataFrame, prompt: str, source_tables: list[str]) -> dict[str, Any]:
    row_count = len(df)
    col_count = len(df.columns)
    highlights: list[str] = []

    if row_count == 0:
        return {
            "headline": f"「{title}」已生成，但当前筛选条件下没有匹配数据（0 行）。",
            "highlights": ["请检查筛选条件、日期文件夹或源表格内容是否包含目标字段。"],
            "suggestions": ["尝试放宽筛选条件，或先查看原始 Sheet 预览确认字段名称。"],
        }

    num_cols = [c for c in df.columns if pd.api.types.is_numeric_dtype(df[c])]
    label_col = next((c for c in df.columns if not pd.api.types.is_numeric_dtype(df[c])), df.columns[0])

    for col in num_cols[:3]:
        series = df[col].dropna()
        if series.empty:
            continue
        total = series.sum()
        mean_val = series.mean()
        max_idx = series.idxmax()
        min_idx = series.idxmin()
        max_label = _format_cell(df.loc[max_idx, label_col]) if label_col != col else f"第 {max_idx + 1} 行"
        min_label = _format_cell(df.loc[min_idx, label_col]) if label_col != col else f"第 {min_idx + 1} 行"
        max_v = _format_cell(series.loc[max_idx])
        min_v = _format_cell(series.loc[min_idx])
        share = f"（占总计 {series.loc[max_idx] / total * 100:.1f}%）" if total and total > 0 else ""
        highlights.append(
            f"{col}：合计 {_format_cell(total)}，均值 {_format_cell(mean_val)}；最高为 {max_label}（{max_v}{share}），最低为 {min_label}（{min_v}）。"
        )

    if not highlights:
        highlights.append(f"共生成 {row_count} 行、{col_count} 列数据，来源包括：{'、'.join(source_tables[:4])}。")

    headline = f"已根据「{prompt}」生成「{title}」，共 {row_count} 行、{col_count} 列。"
    if num_cols:
        primary_col = num_cols[0]
        primary_sum = _format_cell(df[primary_col].dropna().sum())
        headline += f"其中「{primary_col}」总计 {primary_sum}。"

    suggestions = [
        "可点击表格表头按任意列重新排序，或导出为带总结页的 Excel（.xlsx）文件。",
        "如需跨表关联、复杂指标计算或更深入的业务解读，可在右上角配置 DeepSeek API 密钥。",
    ]
    return {"headline": headline, "highlights": highlights, "suggestions": suggestions}


def run_offline_analysis(
    prompt: str, tables: dict[str, pd.DataFrame], catalog: list[dict[str, Any]]
) -> dict[str, Any]:
    text = prompt.strip()
    if not tables:
        raise ValueError("当前文件夹下没有可分析的 Excel/CSV 文件。")

    # 1. Overview / file inventory
    if any(kw in text for kw in ("文件清单", "概览", "基本情况", "所有表", "有哪些表")):
        overview = pd.DataFrame(
            [
                {
                    "数据表标识": item["table_id"],
                    "来源文件": item["file_name"],
                    "Sheet": item["sheet_name"] or "-",
                    "行数": item["row_count"],
                    "列数": item["col_count"],
                    "主要字段": "、".join(c["name"] for c in item["columns"][:6]),
                }
                for item in catalog
            ]
        )
        return {
            "title": "当天数据表概览",
            "explanation": "离线模式：汇总当前日期文件夹中全部 Excel Sheet 与 CSV 文件的结构统计。",
            "code": "# 离线内置概览统计",
            "df": overview,
            "summary": build_local_summary("当天数据表概览", overview, text, list(tables.keys())),
        }

    # 2. Direct table preview: "查看 <table_id or file_name>"
    if text.startswith(("查看", "显示", "打开")):
        for item in catalog:
            if item["table_id"] in text or item["file_name"] in text or (item["sheet_name"] and item["sheet_name"] in text):
                df = tables[item["table_id"]].copy()
                title = f"{item['table_id']} 明细数据"
                return {
                    "title": title,
                    "explanation": f"离线模式：直接展示 {item['table_id']} 的数据内容。",
                    "code": f"result = tables[{item['table_id']!r}]",
                    "df": df,
                    "summary": build_local_summary(title, df, text, [item["table_id"]]),
                }

    # 3. Grouping / aggregation heuristic: "按 <dim> 汇总/统计 [<metric>]"
    # Find matching table and columns mentioned in prompt
    best_match = None
    for item in catalog:
        tid = item["table_id"]
        df = tables[tid]
        matched_cols = [str(c) for c in df.columns if str(c) in text]
        score = len(matched_cols)
        if tid in text or item["file_name"] in text or (item["sheet_name"] and item["sheet_name"] in text):
            score += 2
        if score > 0 and (best_match is None or score > best_match[0]):
            best_match = (score, tid, df, matched_cols)

    if best_match is None:
        all_cols = list(dict.fromkeys(c["name"] for item in catalog for c in item["columns"]))[:10]
        raise ValueError(
            "当前为离线模式，仅支持「概览」「查看 <表名>」或包含明确列名的「按 <列名> 汇总 <数值列>」。"
            f"当前可用列名示例：{'、'.join(all_cols)}。如需自由提问与智能总结，请在右上角配置 DeepSeek API 密钥。"
        )

    _, tid, df, matched_cols = best_match
    text_cols = [c for c in matched_cols if not pd.api.types.is_numeric_dtype(df[c])]
    num_cols = [c for c in matched_cols if pd.api.types.is_numeric_dtype(df[c])]

    if any(kw in text for kw in ("汇总", "统计", "分组", "按", "占比", "排名", "平均", "均值", "计数", "数量")):
        group_cols = text_cols[:2]
        if not group_cols:
            # Pick first text column in the table if user only mentioned numeric column
            fallback_text = [str(c) for c in df.columns if not pd.api.types.is_numeric_dtype(df[c])]
            if fallback_text:
                group_cols = [fallback_text[0]]
        if not num_cols:
            num_cols = [str(c) for c in df.columns if pd.api.types.is_numeric_dtype(df[c])][:3]

        if group_cols and num_cols:
            agg_df = df.groupby(group_cols, dropna=False, as_index=False)[num_cols].sum()
            counts = df.groupby(group_cols, dropna=False).size().reset_index(name="记录数")
            result = pd.merge(agg_df, counts, on=group_cols)
            primary_metric = num_cols[0]
            total = result[primary_metric].sum()
            if total and total > 0:
                result[f"{primary_metric}占比(%)"] = (result[primary_metric] / total * 100).round(2)
            result = result.sort_values(by=primary_metric, ascending=False).reset_index(drop=True)
            title = f"按{'、'.join(group_cols)}汇总{'、'.join(num_cols)}"
            return {
                "title": title,
                "explanation": f"离线模式：对「{tid}」按 {'、'.join(group_cols)} 分组求和，并补充记录数与占比。",
                "code": f"# 离线分组汇总：{tid}",
                "df": result,
                "summary": build_local_summary(title, result, text, [tid]),
            }
        if group_cols:
            result = df.groupby(group_cols, dropna=False).size().reset_index(name="记录数")
            result = result.sort_values(by="记录数", ascending=False).reset_index(drop=True)
            title = f"按{'、'.join(group_cols)}统计记录数"
            return {
                "title": title,
                "explanation": f"离线模式：对「{tid}」按 {'、'.join(group_cols)} 统计行数。",
                "code": f"# 离线分组计数：{tid}",
                "df": result,
                "summary": build_local_summary(title, result, text, [tid]),
            }

    # Top-N numeric sort fallback
    if num_cols:
        top_n_match = re.search(r"前\s*(\d+)", text)
        n = int(top_n_match.group(1)) if top_n_match else 20
        result = df.sort_values(by=num_cols[0], ascending=False).head(n).reset_index(drop=True)
        title = f"{tid} 按 {num_cols[0]} 排序（前 {len(result)} 条）"
        return {
            "title": title,
            "explanation": f"离线模式：按「{num_cols[0]}」降序排列「{tid}」。",
            "code": f"# 离线排序：{tid}",
            "df": result,
            "summary": build_local_summary(title, result, text, [tid]),
        }

    title = f"{tid} 数据预览"
    return {
        "title": title,
        "explanation": f"离线模式：展示匹配的数据表「{tid}」。",
        "code": f"result = tables[{tid!r}]",
        "df": df.copy(),
        "summary": build_local_summary(title, df, text, [tid]),
    }


def _display_width(value: Any) -> int:
    text = str(value or "")
    width = 0
    for ch in text:
        width += 2 if ord(ch) > 127 else 1
    return width


def export_report_xlsx(report: dict[str, Any]) -> bytes:
    wb = openpyxl.Workbook()

    # Sheet 1: 数据表
    ws_data = wb.active
    ws_data.title = "数据表"
    columns: list[str] = report["columns"]
    rows: list[list[Any]] = report["all_rows"]

    header_fill = PatternFill("solid", fgColor="14533C")
    header_font = Font(name="PingFang SC", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="PingFang SC", size=10, color="172B25")
    zebra_fill = PatternFill("solid", fgColor="F4F8F6")
    thin_border = Border(
        bottom=Side(style="thin", color="DCE6E0"),
        right=Side(style="thin", color="EDF2EF"),
    )

    ws_data.append(columns)
    for col_idx in range(1, len(columns) + 1):
        cell = ws_data.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_data.row_dimensions[1].height = 26

    for row_idx, row_vals in enumerate(rows, start=2):
        ws_data.append(row_vals)
        is_zebra = row_idx % 2 == 1
        for col_idx, val in enumerate(row_vals, start=1):
            cell = ws_data.cell(row=row_idx, column=col_idx)
            cell.font = body_font
            cell.border = thin_border
            if is_zebra:
                cell.fill = zebra_fill
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    ws_data.freeze_panes = "A2"
    if columns:
        ws_data.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{max(1, len(rows) + 1)}"

    for col_idx, col_name in enumerate(columns, start=1):
        max_w = max(
            [_display_width(col_name)] + [_display_width(r[col_idx - 1]) for r in rows[:200] if col_idx - 1 < len(r)]
        )
        ws_data.column_dimensions[get_column_letter(col_idx)].width = min(max(max_w + 4, 12), 42)

    # Sheet 2: 分析总结
    ws_sum = wb.create_sheet("分析总结")
    title_font = Font(name="PingFang SC", size=14, bold=True, color="14533C")
    section_font = Font(name="PingFang SC", size=11, bold=True, color="172B25")
    meta_fill = PatternFill("solid", fgColor="EEF5F0")

    ws_sum["A1"] = report["title"]
    ws_sum["A1"].font = title_font
    ws_sum.merge_cells("A1:B1")
    ws_sum.row_dimensions[1].height = 28

    meta_rows = [
        ("数据文件夹", f"Data/{report['folder']}"),
        ("报表需求", report["prompt"]),
        ("生成时间", report["created_at"]),
        ("数据口径说明", report["explanation"]),
        ("结果规模", f"{report['total_rows']} 行 × {len(columns)} 列"),
    ]
    current_row = 3
    for label, value in meta_rows:
        ws_sum.cell(row=current_row, column=1, value=label).font = section_font
        ws_sum.cell(row=current_row, column=1).fill = meta_fill
        c_val = ws_sum.cell(row=current_row, column=2, value=value)
        c_val.font = body_font
        c_val.alignment = Alignment(wrap_text=True, vertical="top")
        current_row += 1

    summary = report.get("summary") or {}
    current_row += 1
    ws_sum.cell(row=current_row, column=1, value="核心结论").font = section_font
    ws_sum.cell(row=current_row, column=1).fill = meta_fill
    c_head = ws_sum.cell(row=current_row, column=2, value=summary.get("headline", ""))
    c_head.font = Font(name="PingFang SC", size=11, bold=True, color="172B25")
    c_head.alignment = Alignment(wrap_text=True, vertical="top")
    current_row += 2

    ws_sum.cell(row=current_row, column=1, value="关键发现").font = section_font
    ws_sum.cell(row=current_row, column=1).fill = meta_fill
    for idx, item in enumerate(summary.get("highlights") or [], start=1):
        c = ws_sum.cell(row=current_row, column=2, value=f"{idx}. {item}")
        c.font = body_font
        c.alignment = Alignment(wrap_text=True, vertical="top")
        current_row += 1

    suggestions = summary.get("suggestions") or []
    if suggestions:
        current_row += 1
        ws_sum.cell(row=current_row, column=1, value="关注与建议").font = section_font
        ws_sum.cell(row=current_row, column=1).fill = meta_fill
        for idx, item in enumerate(suggestions, start=1):
            c = ws_sum.cell(row=current_row, column=2, value=f"{idx}. {item}")
            c.font = body_font
            c.alignment = Alignment(wrap_text=True, vertical="top")
            current_row += 1

    ws_sum.column_dimensions["A"].width = 18
    ws_sum.column_dimensions["B"].width = 88

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def export_report_csv(report: dict[str, Any]) -> bytes:
    buf = StringIO()
    writer = csv.writer(buf, lineterminator="\r\n")

    def sanitize(val: Any) -> str:
        s = "" if val is None else str(val)
        if re.match(r"^[\s\uFEFF]*[=+\-@]", s) and not re.match(r"^-?\d+(?:\.\d+)?$", s):
            return "'" + s
        return s

    writer.writerow([sanitize(c) for c in report["columns"]])
    for row in report["all_rows"]:
        writer.writerow([sanitize(v) for v in row])
    return ("\uFEFF" + buf.getvalue()).encode("utf-8")
