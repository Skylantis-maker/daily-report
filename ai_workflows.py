"""AI & Offline workflows for:
1. Reading diverse Excel/CSV forms and proposing structured SQLite ingestion & mapping plans
2. Answering user report demands against the structured SQLite database (Text-to-SQL + Summary)
"""
from __future__ import annotations

from datetime import date
import hashlib
import json
import os
import re
import ssl
import sys
from typing import Any
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

try:
    import certifi
except ImportError:
    certifi = None

import pandas as pd

from data_engine import build_local_summary, build_result_stats_for_summary
from db_manager import StructuredDB, quote_ident, sanitize_table_name
from excel_parser import ParsedSheet, parsed_sheet_summary

DEEPSEEK_API_URL = os.getenv("DEEPSEEK_API_URL", "https://api.deepseek.com/chat/completions")

# Common Chinese business synonyms for offline smart matching across heterogeneous forms
SYNONYM_GROUPS = [
    {"大区", "区域", "地区", "销售大区", "所属大区", "战区"},
    {"车牌号", "车牌", "车牌号码", "车辆牌照", "牌照号", "车牌号_1"},
    {"VIN码", "VIN", "车架号", "vin"},
    {"城市", "地市", "所属城市"},
    {"销售额", "成交额", "成交金额", "销售金额", "营收", "营业额", "金额", "含税金额"},
    {"毛利", "毛利额", "利润", "利润额"},
    {"数量", "销量", "件数", "销售数量", "购买数量"},
    {"订单号", "订单编号", "单号", "销售单号", "交易单号"},
    {"日期", "业务日期", "下单日期", "交易日期", "统计日期", "单据日期"},
    {"产品线", "产品", "产品名称", "品类", "商品名称", "sku"},
    {"客户名称", "客户", "客户名", "购买方", "公司名称"},
    {"负责人", "大区负责人", "经理", "销售经理", "责任人"},
    {"退款金额", "退货金额", "售后金额"},
]

INGEST_SYSTEM_PROMPT = """你是资深企业数据架构师与 ETL 专家。
用户把各种形态的 Excel/CSV 表单（标准明细表、多级合并表头报表、交叉透视宽表、键值登记表单等）投递进了 Data 文件夹。
你会收到：
1. `existing_tables`：当前本地 SQLite 数据库里已经沉淀的表结构（表名、中文业务名、字段、样例值）
2. `pending_sheets`：本次新发现或内容有变动的待入库 Sheet 摘要（包含来源路径、表单形态 layout_type、提取出的标题/单位备注 sheet_notes、检测到的合计/尾注行数、列名、类型和最多 3 个样例值；不包含全量原始明细）。

请为 `pending_sheets` 中的每一个 Sheet 规划结构化入库方案，严格输出一个 JSON 对象：
{
  "plans": [
    {
      "sheet_key": "与输入完全一致的 sheet_key",
      "action": "append_existing | create_table | skip",
      "target_table": "英文 snake_case 库表名（如 sales_orders、regional_targets、project_forms）",
      "display_name": "清晰中文业务表名（如 销售订单明细）",
      "description": "一句话说明这张表记录什么业务数据、金额单位（如从 sheet_notes 识别到单位请注明）",
      "table_type": "fact | dimension | summary | form",
      "primary_key_col": "可用于去重的目标列名（如 订单号、大区；无唯一主键则留空字符串）",
      "strategy": "upsert_pk | replace_source",
      "strip_summary_rows": true,
      "unpivot": {"enabled": false, "id_vars": [], "value_vars": [], "var_name": "", "value_name": ""},
      "column_mapping": {
        "原列名": {"target": "规范目标列名（保留易读中文）", "type": "TEXT | REAL | INTEGER", "desc": "字段业务口径说明", "ignore": false}
      },
      "relations": ["本表字段 -> 其他表名.字段（如有）"],
      "reason": "1-2句中文说明归表判断、字段映射和清洗考量"
    }
  ]
}

关键原则：
1. **优先智能归并**：如果某张新表（哪怕列名略有差异，如“成交金额” vs “销售额”、“区域” vs “大区”）与 `existing_tables` 或本批次另一张表属于同一业务实体的多天/多部门数据，必须将它们规划到同一个 `target_table`，并通过 `column_mapping` 统一目标列名！
2. **多形态适配**：
   - `multi_header` 多级表头已展平为 `一级_二级`，请在 `column_mapping` 中整理为易懂的目标列名；若发现类似「合计」列且不需要，可在 `column_mapping` 标记 `"ignore": true`。
   - `crosstab` 宽表（如多列是日期/月份且同类数值）：建议开启 `unpivot: {"enabled": true, ...}` 转为规范长表以便跨天查询（注意在 `column_mapping` 里映射 unpivot 之后的列名，或把未列出的保留）。
   - `key_value` 登记表单：设 `table_type: "form"`，通常按 `replace_source` 入库。
3. **防止重复统计**：只要 `summary_rows_found > 0`，默认设 `strip_summary_rows: true` 过滤合计/小计/制表人尾注行。
4. **去重策略（非常重要）**：
   - 车辆维表/汇总表（含 `车牌`/`车牌号` 且单表内基本唯一）务必设 `primary_key_col` 为车牌列、`strategy: "upsert_pk"`，避免多个台账里的「车辆信息」重复入库；
   - 订单/消费/运单明细表（含 `订单编号`/`订单号`/`运单号`）务必设 `primary_key_col` 为单号列、`strategy: "upsert_pk"`，防止同一批订单从不同 Sheet 重复入库；
   - 其他无唯一键的流水/表单用 `replace_source`。
5. **字段名友好**：SQLite 目标列名优先使用清晰、统一的中文业务名（如 `大区`、`销售额`、`订单号`），不要加空格或特殊符号。"""

SQL_SYSTEM_PROMPT = """你是资深中文数据分析师与 SQLite SQL 专家。
用户会提供本地结构化 SQLite 数据库的数据字典 `db_schema`（包含全部沉淀库表的 table_name、中文名、字段、类型、样例值、表关系与入库日期范围）以及用户的报表需求。
每张业务表都额外带有 3 个系统溯源列：`_import_date`（入库日期 YYYY-MM-DD）、`_source_key`（来源文件与Sheet）、`_batch_id`。

请严格输出一个 JSON 对象，包含 3 个字符串字段：
- "title": 简洁的中文报表标题（8-24字）
- "explanation": 1-2句通俗中文说明使用了哪些库表、如何关联/筛选/汇总以及口径说明
- "sql": 一条可直接执行的 **SQLite 只读 SELECT / WITH 查询语句**

严格约束：
1. 只能输出单条 SELECT 或 WITH ... SELECT 语句，严禁任何写入语句或分号分隔的多条语句。
2. 所有中文字段名和中文别名务必使用双引号包裹（例如 `SELECT "大区", ROUND(SUM("销售额"), 2) AS "总销售额" FROM sales_orders`）。
3. 只能使用 `db_schema` 中真实存在的表名和列名，绝不臆造字段。
4. 关联多张表（如明细表 + 退款表 + 目标表）时，**务必先在 CTE（`WITH ...`）里各自按关联键聚合，再 `LEFT JOIN`**，严禁未聚合直接多对多 JOIN 导致金额翻倍！
5. 除法计算比率/达成率/毛利率时务必用 `CASE WHEN denom > 0 THEN ROUND(num * 100.0 / denom, 2) ELSE 0 END` 避免除零错误，并用 `COALESCE(..., 0)` 处理空值。
6. 如果请求中指定了 `date_scope`（非空），请在相关表查询中加上 `_import_date = '<date_scope>'` 或业务日期匹配；如果 `date_scope` 为空，则面向整个沉淀数据库（可做跨天对比、趋势、累计分析）。
7. 给结果加上清晰的排序（如按主指标降序或日期升序），让产出的表格可以直接作为高质量日报表导出。
8. **参考格式模板（`reference_templates`，如有）**：
   - 当用户导入了参考照片（OCR 还原的表格排版）、历史 Excel/CSV 报表、Word/PDF/Markdown 模板时，**必须优先严格遵循参考模板的干净列名称（`columns`）、列顺序、指标口径和数值单位**。
   - **重点阅读 `column_rules`（列级取数/口径说明）**：很多业务模板的第一行写明了每一列的数据来源表与特殊口径（例如 `参考“总台账-车辆维度-改”`、`参考“深向系统数据1204-1206&奇瑞系统数据1204-1206”`、`参考“时效运行台账”`、`删除某车牌/排除某车队`）。务必按照 `column_rules` 从 `db_schema` 里找到对应的真实表，用 CTE 分别去重聚合后 `LEFT JOIN` 拼出每一列，输出列别名使用干净的 `columns` 名称（不要把“参考xxx”长说明拼进输出列名里）。
   - **重点检查 `target_plates`（目标车牌清单）**：如果模板本身列出了具体的一批目标车牌（例如 54 辆特定运营车辆），或在数据库里有一张对应的车辆清单表（如 `总台账2026` 54 辆车），请以这些目标车牌作为主表（用 `VALUES ('车牌1'), ('车牌2')...` 或对应清单表做 `LEFT JOIN` 锚点），确保只输出这批目标车辆且每辆车严格占 1 行！
   - 若模板中存在某列当前数据库无法直接映射也无法计算推导，保留该列位置输出 `NULL AS "列名"`，并在 `explanation` 中明确告知用户。
9. **唯一实体主键约束（`unique_key`，极其重要！）**：
   - 当请求中指定了 `unique_key`（例如 `"车牌号"`，涵盖 `车牌`、`车牌号`、`车牌号码` 等列名）且输出报表包含该实体维度时：**最终结果表的每一行必须对应唯一一个该主键值（例如每个车牌号只能出现 1 行，绝不允许重复！）**。
   - **关联前必须先去重/聚合**：数据库中同一个台账的不同 Sheet 可能导入了重复的车辆信息或订单记录。写 SQL 时：
     * 车辆维表关联前先用 CTE 按 `UPPER(TRIM("车牌"))` 去重（`GROUP BY UPPER(TRIM("车牌"))`，其余属性列用 `MAX(...)`）；
     * 订单/消费明细表统计前，如有 `订单编号` 等单号列，务必先在 CTE 中按 `订单编号` 去重，再按 `UPPER(TRIM("车牌"))` 聚合（`SUM`/`AVG`/`COUNT`）；
     * 过滤掉空车牌（`WHERE "车牌" IS NOT NULL AND TRIM("车牌") != ''`）以及“合计/总计”类杂行。
10. **稀疏字段的多表 `COALESCE` 补全（关键！）**：
   - `db_schema` 中每个有缺失值的字段都标注了 `fill`（例如 `44/284(15%)` 表示 85% 为空）。
   - 对于 `线路`、`车企`、`车队`、`城市` 等实体属性列，如果某张维表的 `fill` 比例很低，**绝不能只取这一张稀疏表**！必须用 `COALESCE(表A."线路", 表B."线路", 表C."线路")` 优先从填充率高的表（如 `运单明细-时效`、`结果表-车辆`、`订单明细`，再兜底 `车辆信息`）联合提取并补全（在 CTE 中取 `MAX(NULLIF(TRIM("线路"), ''))`）。"""

SUMMARY_SYSTEM_PROMPT = """你是专业中文商业数据分析师，正在帮业务负责人撰写基于结构化数据库查询结果的日报/专题总结。
你会收到用户需求、口径说明、本地 SQLite 查询出的结果表（最多 50 行采样与整体数值统计），以及可选的 `reference_style`（用户提供的参考模板/汇报样张文本）。

请严格输出一个 JSON 对象：
- "headline": 2-3句核心结论（直接给出核心数字与业务判断）
- "highlights": 字符串数组（3-5条关键发现/趋势/异常/排名对比，带具体数值或占比）
- "suggestions": 字符串数组（1-3条可落地的业务建议或下一步关注项）

严格约束：所有数字必须完全来自提供的数据，绝不虚构任何数值；如果提供了 `reference_style`（例如公司原有汇报模板的写法或关注维度），请尽量贴合其表达风格与汇报重点；语言凝练专业，可直接复制到飞书/钉钉/邮件。"""


def _build_ssl_context() -> ssl.SSLContext:
    if certifi is not None:
        return ssl.create_default_context(cafile=certifi.where())
    return ssl.create_default_context()


def call_deepseek_json(messages: list[dict[str, str]], api_key: str, model: str, max_tokens: int = 2400) -> dict:
    payload = {
        "model": model,
        "messages": messages,
        "response_format": {"type": "json_object"},
        "temperature": 0.1,
        "max_tokens": max_tokens,
        "stream": False,
    }
    req = Request(
        DEEPSEEK_API_URL,
        data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
        headers={
            "Content-Type": "application/json",
            "Authorization": f"Bearer {api_key}",
        },
    )
    try:
        with urlopen(req, timeout=90, context=_build_ssl_context()) as resp:
            reply = json.load(resp)
    except HTTPError as err:
        detail = ""
        try:
            body_text = err.read().decode("utf-8", errors="replace")[:400]
            print(f"[DeepSeek HTTP {err.code}] {body_text}", file=sys.stderr, flush=True)
            detail = json.loads(body_text).get("error", {}).get("message", "")
        except Exception:
            pass
        if err.code in (401, 403):
            raise ValueError("DeepSeek API 密钥无效或无权限，请在右上角重新配置。") from None
        if err.code == 402:
            raise ValueError("DeepSeek API 账户余额不足。") from None
        if err.code == 429:
            raise ValueError("DeepSeek 请求频率受限，请稍后重试。") from None
        raise ValueError(f"DeepSeek 调用失败（HTTP {err.code}）" + (f"：{detail}" if detail else "")) from None
    except (URLError, TimeoutError) as err:
        reason = getattr(err, "reason", err)
        print(f"[DeepSeek Network Error] {reason!r}", file=sys.stderr, flush=True)
        raise ValueError(f"暂时无法连接 DeepSeek（{reason}），请检查本机网络或代理设置后重试。") from None

    try:
        content = reply["choices"][0]["message"]["content"]
        if not isinstance(content, str) or not content.strip():
            raise ValueError("DeepSeek 返回了空内容。")
        return json.loads(content)
    except (KeyError, IndexError, TypeError, json.JSONDecodeError) as exc:
        print(f"[DeepSeek Parse Error] {exc}", file=sys.stderr, flush=True)
        raise ValueError("DeepSeek 返回的结果无法解析为 JSON，请重试。") from None


def _canonical_synonym(col_name: str) -> str:
    cleaned = col_name.strip().lower()
    for grp in SYNONYM_GROUPS:
        if cleaned in {g.lower() for g in grp}:
            return sorted(grp)[0]
    return cleaned


def _heuristic_plan_single(
    sheet: ParsedSheet,
    existing_tables: list[dict[str, Any]],
    db: StructuredDB,
) -> dict[str, Any]:
    s_key = f"{sheet.source_file}::{sheet.sheet_name}" if sheet.sheet_name else sheet.source_file
    cols = list(sheet.df_clean.columns)

    # 1. Exact saved column-signature rule
    saved = db.get_saved_rule(sheet.column_signature)
    if saved:
        plan = dict(saved)
        plan["sheet_key"] = s_key
        plan["reason"] = f"匹配到已记住的同类表结构规则，自动归入「{plan.get('display_name', plan['target_table'])}」。"
        return plan

    # 2. Match against existing tables by exact or synonym column overlap
    sheet_syns = {_canonical_synonym(c): c for c in cols}
    best_existing = None
    for tbl in existing_tables:
        t_cols = [c["name"] for c in tbl["columns"]]
        if not t_cols:
            continue
        t_syns = {_canonical_synonym(c): c for c in t_cols}
        overlap = set(sheet_syns) & set(t_syns)
        ratio = len(overlap) / max(1, min(len(sheet_syns), len(t_syns)))
        if len(overlap) >= 2 and ratio >= 0.6:
            if best_existing is None or ratio > best_existing[0]:
                best_existing = (ratio, tbl, t_syns)

    if best_existing:
        ratio, tbl, t_syns = best_existing
        col_mapping = {}
        mapped_diffs = []
        for c in cols:
            syn = _canonical_synonym(c)
            target_c = t_syns.get(syn, c)
            if target_c != c:
                mapped_diffs.append(f"{c}→{target_c}")
            sql_t = "REAL" if pd.api.types.is_numeric_dtype(sheet.df_clean[c]) else "TEXT"
            col_mapping[c] = {"target": target_c, "type": sql_t, "desc": "", "ignore": False}
        reason = f"离线规则匹配：与已有表「{tbl['display_name']}」字段重合度 {int(ratio * 100)}%，归并入同一张表。"
        if mapped_diffs:
            reason += f" 自动统一异构列名：{'、'.join(mapped_diffs)}。"
        return {
            "sheet_key": s_key,
            "action": "append_existing",
            "target_table": tbl["table_name"],
            "display_name": tbl["display_name"],
            "description": tbl["description"],
            "table_type": tbl["table_type"],
            "primary_key_col": tbl["primary_key_col"],
            "strategy": "upsert_pk" if tbl["primary_key_col"] else "replace_source",
            "strip_summary_rows": sheet.summary_rows_found > 0,
            "unpivot": {"enabled": False, "id_vars": [], "value_vars": [], "var_name": "", "value_name": ""},
            "column_mapping": col_mapping,
            "relations": tbl.get("relations") or [],
            "reason": reason,
        }

    # 3. Create new structured table
    stem = sheet.source_file.rsplit("/", 1)[-1].rsplit(".", 1)[0]
    display_name = f"{stem}·{sheet.sheet_name}" if sheet.sheet_name and sheet.sheet_name not in (stem, "Sheet1") else stem
    digest = hashlib.sha1(display_name.encode("utf-8")).hexdigest()[:6]
    ascii_part = re.sub(r"[^a-zA-Z0-9]+", "_", display_name).strip("_").lower()
    target_table = sanitize_table_name(f"tbl_{ascii_part}_{digest}" if ascii_part else f"tbl_{digest}")

    table_type = "form" if sheet.layout_type == "key_value" else ("summary" if sheet.layout_type == "multi_header" else "fact")
    pk_col = ""
    row_cnt = len(sheet.df_clean)
    if row_cnt > 0:
        for kw_group in (("订单编号", "订单号", "运单号", "单号"), ("车牌号", "车牌", "VIN码", "VIN"), ("编号", "ID", "id")):
            for c in cols:
                if any(k == c or k in c for k in kw_group):
                    non_null = sheet.df_clean[c].dropna().astype(str).str.strip()
                    non_null = non_null[non_null != ""]
                    if len(non_null) >= max(1, int(row_cnt * 0.8)) and non_null.str.upper().nunique() >= int(len(non_null) * 0.92):
                        pk_col = c
                        break
            if pk_col:
                break

    col_mapping = {}
    for c in cols:
        sql_t = "REAL" if pd.api.types.is_numeric_dtype(sheet.df_clean[c]) else "TEXT"
        col_mapping[c] = {"target": c, "type": sql_t, "desc": "", "ignore": False}

    notes_desc = f"（表头备注：{'；'.join(sheet.sheet_notes[:2])}）" if sheet.sheet_notes else ""
    return {
        "sheet_key": s_key,
        "action": "create_table",
        "target_table": target_table,
        "display_name": display_name,
        "description": f"由 {sheet.source_file} 沉淀的结构化{sheet.layout_label}{notes_desc}",
        "table_type": table_type,
        "primary_key_col": pk_col,
        "strategy": "upsert_pk" if pk_col else "replace_source",
        "strip_summary_rows": sheet.summary_rows_found > 0,
        "unpivot": {"enabled": False, "id_vars": [], "value_vars": [], "var_name": "", "value_name": ""},
        "column_mapping": col_mapping,
        "relations": [],
        "reason": f"离线规划：识别为「{sheet.layout_label}」，新建独立库表" + (f"并自动过滤 {sheet.summary_rows_found} 行合计/尾注。" if sheet.summary_rows_found else "。"),
    }


def plan_sheets_ingestion(
    sheets: list[ParsedSheet],
    db: StructuredDB,
    api_key: str,
    model: str,
    use_model: bool = True,
) -> tuple[list[dict[str, Any]], str]:
    existing_schema = db.build_schema_for_llm()
    existing_tables = db.list_tables(include_preview=False)

    if not use_model or not api_key:
        plans = []
        # Update a virtual existing_tables list sequentially so batch-internal similar sheets also merge!
        virtual_existing = list(existing_tables)
        for sh in sheets:
            plan = _heuristic_plan_single(sh, virtual_existing, db)
            plans.append(plan)
            if plan["action"] == "create_table":
                virtual_existing.append(
                    {
                        "table_name": plan["target_table"],
                        "display_name": plan["display_name"],
                        "description": plan["description"],
                        "table_type": plan["table_type"],
                        "primary_key_col": plan["primary_key_col"],
                        "columns": [{"name": v["target"]} for v in plan["column_mapping"].values() if not v.get("ignore")],
                        "relations": plan.get("relations") or [],
                    }
                )
        return plans, "offline"

    # Chunk pending sheets (max 6 per DeepSeek call) so multi-sheet workbooks never hit token limits
    chunk_size = 6
    final_plans: list[dict[str, Any]] = []
    running_schema = list(existing_schema)

    for start in range(0, len(sheets), chunk_size):
        chunk = sheets[start : start + chunk_size]
        pending_payload = []
        for sh in chunk:
            s = parsed_sheet_summary(sh, status="pending")
            s.pop("preview", None)
            pending_payload.append(s)

        user_payload = {
            "today": date.today().isoformat(),
            "existing_tables": running_schema,
            "pending_sheets": pending_payload,
        }
        messages = [
            {"role": "system", "content": INGEST_SYSTEM_PROMPT},
            {"role": "user", "content": json.dumps(user_payload, ensure_ascii=False)},
        ]
        raw = call_deepseek_json(messages, api_key=api_key, model=model, max_tokens=4000)
        raw_plans = raw.get("plans")
        if not isinstance(raw_plans, list):
            raise ValueError("DeepSeek 未返回有效的入库规划列表。")

        by_key = {str(p.get("sheet_key", "")): p for p in raw_plans if isinstance(p, dict)}
        for sh in chunk:
            s_key = f"{sh.source_file}::{sh.sheet_name}" if sh.sheet_name else sh.source_file
            p = by_key.get(s_key)
            if not p:
                p = _heuristic_plan_single(sh, existing_tables, db)
            else:
                p = dict(p)
                p["sheet_key"] = s_key
                p["target_table"] = sanitize_table_name(p.get("target_table") or "", fallback_seed=s_key)
                if not isinstance(p.get("column_mapping"), dict) or not p["column_mapping"]:
                    p["column_mapping"] = {
                        c: {"target": c, "type": "REAL" if pd.api.types.is_numeric_dtype(sh.df_clean[c]) else "TEXT", "desc": "", "ignore": False}
                        for c in sh.df_clean.columns
                    }
            final_plans.append(p)
            if p.get("action") == "create_table" and not any(t["table_name"] == p["target_table"] for t in running_schema):
                running_schema.append(
                    {
                        "table_name": p["target_table"],
                        "display_name": p.get("display_name") or p["target_table"],
                        "description": p.get("description") or "",
                        "table_type": p.get("table_type") or "fact",
                        "primary_key_col": p.get("primary_key_col") or "",
                        "row_count": len(sh.df_clean),
                        "columns": [
                            {"name": v.get("target", k), "sql_type": v.get("type", "TEXT"), "desc": v.get("desc", "")}
                            for k, v in (p.get("column_mapping") or {}).items()
                            if isinstance(v, dict) and not v.get("ignore")
                        ],
                    }
                )
    return final_plans, "deepseek"


def suggest_db_prompts(tables: list[dict[str, Any]], import_dates: list[str]) -> list[str]:
    if not tables:
        return []
    suggestions: list[str] = []
    primary = max(tables, key=lambda t: t["row_count"])
    text_cols = [c["name"] for c in primary["columns"] if c.get("type", "TEXT") == "TEXT"]
    num_cols = [c["name"] for c in primary["columns"] if c.get("type") in ("REAL", "INTEGER")]

    if text_cols and num_cols:
        suggestions.append(f"基于「{primary['display_name']}」，按{text_cols[0]}汇总{num_cols[0]}并降序排名，给出占比与核心总结")
    if len(tables) >= 2:
        t_names = "、".join(t["display_name"] for t in tables[:3])
        suggestions.append(f"综合关联数据库中的{t_names}，生成跨表核心指标对比表并总结亮点与异常")
    if len(import_dates) >= 2 and num_cols:
        suggestions.append(f"对比不同日期（{' vs '.join(import_dates[:2])}）的{num_cols[0]}变化趋势与环比增减，并输出复盘总结")
    suggestions.append("汇总当前数据库已沉淀的所有业务表规模、日期范围与关键统计")
    return list(dict.fromkeys(suggestions))[:4]


def _compact_templates_for_llm(reference_templates: list[dict[str, Any]] | None) -> list[dict[str, Any]]:
    if not reference_templates:
        return []
    out = []
    for tpl in reference_templates[:5]:
        out.append(
            {
                "file_name": tpl.get("file_name", ""),
                "kind": tpl.get("kind", ""),
                "summary": tpl.get("summary", ""),
                "inferred_columns": (tpl.get("inferred_columns") or [])[:40],
                "sheets": (tpl.get("sheets") or [])[:6],
                "raw_text": str(tpl.get("raw_text") or "")[:3000],
            }
        )
    return out


def _find_matching_unique_column(columns: list[str], unique_key: str) -> str | None:
    target = (unique_key or "").strip()
    if not target:
        return None
    # 1. Exact match
    for c in columns:
        if str(c).strip() == target:
            return str(c)
    # 2. Synonym match (e.g. 车牌号 <-> 车牌 <-> 车牌号码)
    target_syn = _canonical_synonym(target)
    for c in columns:
        if _canonical_synonym(str(c)) == target_syn:
            return str(c)
    # 3. Substring match (e.g. "车牌" inside "车辆车牌号", skipping secondary cols like 车牌_2 unless only match)
    primary_hits = [str(c) for c in columns if target[:2] in str(c) and not re.search(r"_\d+$", str(c))]
    if primary_hits:
        return primary_hits[0]
    any_hits = [str(c) for c in columns if target[:2] in str(c)]
    return any_hits[0] if any_hits else None


def enforce_unique_key_on_df(df: pd.DataFrame, unique_key: str) -> tuple[pd.DataFrame, dict[str, Any]]:
    """Hard guarantee: deduplicate result DataFrame strictly by normalized unique_key (e.g. 车牌号).
    Coalesces non-empty values across duplicate rows so the richest record is preserved and no duplicate key remains.
    """
    if not unique_key or df.empty:
        return df, {"applied": False}

    key_col = _find_matching_unique_column([str(c) for c in df.columns], unique_key)
    if not key_col:
        return df, {"applied": False, "reason": "no_matching_column"}

    before_rows = len(df)
    work = df.copy()

    def _norm_key(v: Any) -> str:
        if v is None or (isinstance(v, float) and pd.isna(v)):
            return ""
        try:
            if pd.isna(v):
                return ""
        except (TypeError, ValueError):
            pass
        s = re.sub(r"\s+", "", str(v)).upper()
        if s in ("", "NAN", "NONE", "NULL", "合计", "总计", "小计", "汇总", "平均", "均值", "TOTAL"):
            return ""
        return s

    work["__norm_key__"] = work[key_col].apply(_norm_key)
    valid_mask = work["__norm_key__"] != ""
    removed_blank = int((~valid_mask).sum())
    work = work[valid_mask].copy()

    if work.empty:
        return df.iloc[0:0].copy(), {
            "applied": True,
            "key_col": key_col,
            "before_rows": before_rows,
            "after_rows": 0,
            "removed_duplicates": 0,
            "removed_blank": removed_blank,
        }

    # Normalize key display value (strip spaces & uppercase license plates cleanly)
    work[key_col] = work["__norm_key__"]

    # Fast path when already unique
    if work["__norm_key__"].nunique() == len(work):
        cleaned = work.drop(columns=["__norm_key__"]).reset_index(drop=True)
        return cleaned, {
            "applied": True,
            "key_col": key_col,
            "before_rows": before_rows,
            "after_rows": len(cleaned),
            "removed_duplicates": 0,
            "removed_blank": removed_blank,
        }

    # Rank rows with more populated cells first so coalescing keeps the richest record
    biz_cols = [c for c in df.columns]
    work["__filled__"] = work[biz_cols].apply(
        lambda r: sum(1 for v in r if v is not None and not (isinstance(v, float) and pd.isna(v)) and str(v).strip() != ""),
        axis=1,
    )
    work["__orig_order__"] = range(len(work))
    work = work.sort_values(by=["__filled__", "__orig_order__"], ascending=[False, True])

    def _first_non_empty(series: pd.Series) -> Any:
        for v in series:
            if v is None:
                continue
            try:
                if pd.isna(v):
                    continue
            except (TypeError, ValueError):
                pass
            if isinstance(v, str) and not v.strip():
                continue
            return v
        return None

    # Preserve original order of first appearance of each unique key
    order_df = work.groupby("__norm_key__", sort=False)["__orig_order__"].min().sort_values()
    agg_df = work.groupby("__norm_key__", sort=False)[biz_cols].agg(_first_non_empty)
    deduped = agg_df.loc[order_df.index].reset_index(drop=True)

    removed_dups = len(work) - len(deduped)
    return deduped, {
        "applied": True,
        "key_col": key_col,
        "before_rows": before_rows,
        "after_rows": len(deduped),
        "removed_duplicates": int(removed_dups),
        "removed_blank": removed_blank,
    }


def _generate_sql_plan(
    prompt: str,
    date_scope: str,
    db_schema: list[dict[str, Any]],
    api_key: str,
    model: str,
    reference_templates: list[dict[str, Any]] | None = None,
    unique_key: str = "车牌号",
    repair_context: dict[str, Any] | None = None,
) -> dict[str, str]:
    user_payload: dict[str, Any] = {
        "today": date.today().isoformat(),
        "date_scope": date_scope,
        "request": prompt,
        "unique_key": unique_key,
        "db_schema": db_schema,
    }
    compact_tpls = _compact_templates_for_llm(reference_templates)
    if compact_tpls:
        user_payload["reference_templates"] = compact_tpls
    messages = [
        {"role": "system", "content": SQL_SYSTEM_PROMPT},
        {"role": "user", "content": json.dumps(user_payload, ensure_ascii=False)},
    ]
    if repair_context:
        messages.append({"role": "assistant", "content": json.dumps(repair_context["prev_plan"], ensure_ascii=False)})
        messages.append(
            {
                "role": "user",
                "content": (
                    f"上一条 SQLite 查询执行报错：{repair_context['error']}\n"
                    "请检查表名、双引号包裹的中文字段名或 SQLite 语法问题，并重新返回完整的 JSON（title、explanation、sql）。"
                ),
            }
        )

    raw = call_deepseek_json(messages, api_key=api_key, model=model, max_tokens=3500)
    title = str(raw.get("title") or "").strip() or "数据库自定义分析表"
    explanation = str(raw.get("explanation") or "").strip() or "基于本地结构化数据库查询生成。"
    sql = str(raw.get("sql") or "").strip()
    if not sql:
        raise ValueError("DeepSeek 未生成有效 SQL 查询，请尝试把需求描述得更具体。")
    return {"title": title, "explanation": explanation, "sql": sql}


def _generate_ai_summary(
    prompt: str,
    title: str,
    explanation: str,
    result_stats: dict[str, Any],
    api_key: str,
    model: str,
    reference_templates: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    user_payload: dict[str, Any] = {
        "request": prompt,
        "report_title": title,
        "explanation": explanation,
        "result_data": result_stats,
    }
    ref_notes = [
        f"[{t.get('file_name', '')}] {t.get('raw_text', '')[:1200]}"
        for t in (reference_templates or [])
        if t.get("raw_text")
    ]
    if ref_notes:
        user_payload["reference_style"] = "\n---\n".join(ref_notes)[:2500]
    messages = [
        {"role": "system", "content": SUMMARY_SYSTEM_PROMPT},
        {"role": "user", "content": json.dumps(user_payload, ensure_ascii=False)},
    ]
    raw = call_deepseek_json(messages, api_key=api_key, model=model, max_tokens=1200)
    headline = str(raw.get("headline") or "").strip()
    if not headline:
        raise ValueError("empty headline")
    return {
        "headline": headline,
        "highlights": [str(x).strip() for x in (raw.get("highlights") or []) if str(x).strip()][:6],
        "suggestions": [str(x).strip() for x in (raw.get("suggestions") or []) if str(x).strip()][:4],
    }


def _run_offline_db_analysis(
    prompt: str,
    date_scope: str,
    db: StructuredDB,
    reference_templates: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    tables = db.list_tables(include_preview=False)
    if not tables:
        raise ValueError("结构化数据库目前为空，请先在左侧「文件投递区」把表单识别并入库。")

    text = prompt.strip()
    where_clause = f' WHERE "_import_date" = \'{date_scope}\'' if date_scope else ""

    # 0. Template-guided offline projection if reference_templates has columns
    if reference_templates:
        tpl = reference_templates[0]
        tpl_cols = [str(c).strip() for c in (tpl.get("inferred_columns") or []) if str(c).strip()]
        if tpl_cols:
            tpl_syns = {c: _canonical_synonym(c) for c in tpl_cols}
            best_tbl = None
            for t in tables:
                db_col_by_syn = {_canonical_synonym(c["name"]): c["name"] for c in t["columns"]}
                db_col_exact = {c["name"]: c["name"] for c in t["columns"]}
                mapping = {}
                for tc in tpl_cols:
                    if tc in db_col_exact:
                        mapping[tc] = db_col_exact[tc]
                    elif tpl_syns[tc] in db_col_by_syn:
                        mapping[tc] = db_col_by_syn[tpl_syns[tc]]
                if mapping and (best_tbl is None or len(mapping) > best_tbl[0]):
                    best_tbl = (len(mapping), t, mapping)
            if best_tbl:
                _, tbl, mapping = best_tbl
                t_ident = quote_ident(tbl["table_name"])
                select_exprs = []
                unmatched = []
                for tc in tpl_cols:
                    if tc in mapping:
                        select_exprs.append(f"{quote_ident(mapping[tc])} AS {quote_ident(tc)}")
                    else:
                        select_exprs.append(f"NULL AS {quote_ident(tc)}")
                        unmatched.append(tc)
                sql = f"SELECT {', '.join(select_exprs)} FROM {t_ident}{where_clause} LIMIT 500"
                df = db.execute_readonly_sql(sql)
                title = f"按「{tpl.get('file_name', '参考模板')}」格式输出"
                note = f"离线模式：按参考模板列顺序从「{tbl['display_name']}」映射输出（命中 {len(mapping)}/{len(tpl_cols)} 列）"
                if unmatched:
                    note += f"；暂缺源字段列：{'、'.join(unmatched[:6])}（已留空占位，开启 DeepSeek 可跨表关联计算派生指标）。"
                return {
                    "title": title,
                    "explanation": note,
                    "sql": sql,
                    "df": df,
                    "summary": build_local_summary(title, df, text or title, [tbl["display_name"]]),
                }

    # 1. Database overview
    if any(k in text for k in ("概览", "有哪些表", "所有业务表", "所有表", "表清单", "数据库情况")):
        overview = pd.DataFrame(
            [
                {
                    "库表名": t["table_name"],
                    "中文业务名": t["display_name"],
                    "类型": t["table_type"],
                    "总行数": t["row_count"],
                    "入库批次": t["batch_count"],
                    "日期范围": f"{t['date_min']} ~ {t['date_max']}" if t["date_min"] else "-",
                    "核心字段": "、".join(c["name"] for c in t["columns"][:6]),
                }
                for t in tables
            ]
        )
        return {
            "title": "结构化数据库资产概览",
            "explanation": "离线模式：汇总本地 SQLite 数据库中全部已沉淀业务表的规模与日期覆盖情况。",
            "sql": "-- 离线内置系统元数据统计",
            "df": overview,
            "summary": build_local_summary("结构化数据库资产概览", overview, text, [t["display_name"] for t in tables]),
        }

    # Find best matching table by name or columns
    best = None
    for t in tables:
        c_names = [c["name"] for c in t["columns"]]
        matched_cols = [c for c in c_names if c in text]
        score = len(matched_cols)
        if t["display_name"] in text or t["table_name"] in text:
            score += 3
        if score > 0 and (best is None or score > best[0]):
            best = (score, t, matched_cols)

    # Also support cross-day trend query if user asks about 日期/趋势/对比
    if best is None and any(k in text for k in ("趋势", "对比", "环比", "每天", "各天", "按日期")):
        primary = max(tables, key=lambda t: t["row_count"])
        best = (1, primary, [])

    if best is None:
        sample_cols = list(dict.fromkeys(c["name"] for t in tables for c in t["columns"]))[:10]
        raise ValueError(
            "当前为离线模式，支持「数据库概览」「查看 <表名>」或包含明确列名的「按 <列名> 汇总 <数值列>」。"
            f"当前库内可用列名示例：{'、'.join(sample_cols)}。配置 DeepSeek API 密钥后可支持任意多表关联与复杂提问。"
        )

    _, tbl, matched_cols = best
    t_ident = quote_ident(tbl["table_name"])
    text_cols = [c["name"] for c in tbl["columns"] if c.get("type", "TEXT") == "TEXT"]
    num_cols = [c["name"] for c in tbl["columns"] if c.get("type") in ("REAL", "INTEGER")]

    matched_text = [c for c in matched_cols if c in text_cols]
    matched_num = [c for c in matched_cols if c in num_cols]

    # Direct view
    if text.startswith(("查看", "显示", "明细")):
        biz_cols = ", ".join(quote_ident(c["name"]) for c in tbl["columns"])
        sql = f'SELECT {biz_cols}, "_import_date" AS "入库日期" FROM {t_ident}{where_clause} LIMIT 500'
        df = db.execute_readonly_sql(sql)
        title = f"{tbl['display_name']} 明细"
        return {
            "title": title,
            "explanation": f"离线模式：查询库表「{tbl['display_name']}」的数据明细。",
            "sql": sql,
            "df": df,
            "summary": build_local_summary(title, df, text, [tbl["display_name"]]),
        }

    # Trend by _import_date
    if any(k in text for k in ("趋势", "对比", "环比", "每天", "各天", "不同日期")) and num_cols:
        metrics = matched_num[:3] or num_cols[:2]
        agg_parts = [f'ROUND(SUM({quote_ident(m)}), 2) AS {quote_ident("总" + m)}' for m in metrics]
        sql = (
            f'SELECT "_import_date" AS "日期", COUNT(*) AS "记录数", {", ".join(agg_parts)} '
            f'FROM {t_ident}{where_clause} GROUP BY "_import_date" ORDER BY "_import_date" ASC'
        )
        df = db.execute_readonly_sql(sql)
        title = f"{tbl['display_name']} 跨日期趋势对比"
        return {
            "title": title,
            "explanation": f"离线模式：按入库日期统计「{tbl['display_name']}」的记录数与{'、'.join(metrics)}变化。",
            "sql": sql,
            "df": df,
            "summary": build_local_summary(title, df, text, [tbl["display_name"]]),
        }

    # Group-by aggregation
    group_cols = matched_text[:2] or (text_cols[:1] if text_cols else [])
    metrics = matched_num[:3] or num_cols[:2]
    if group_cols and metrics:
        g_sql = ", ".join(quote_ident(g) for g in group_cols)
        m_sql = ", ".join(f'ROUND(SUM({quote_ident(m)}), 2) AS {quote_ident(m)}' for m in metrics)
        order_col = quote_ident(metrics[0])
        sql = (
            f'SELECT {g_sql}, COUNT(*) AS "记录数", {m_sql} '
            f'FROM {t_ident}{where_clause} GROUP BY {g_sql} ORDER BY {order_col} DESC'
        )
        df = db.execute_readonly_sql(sql)
        primary_m = metrics[0]
        if primary_m in df.columns and df[primary_m].notna().any():
            total = df[primary_m].sum()
            if total and total > 0:
                df[f"{primary_m}占比(%)"] = (df[primary_m] / total * 100).round(2)
        title = f"{tbl['display_name']} · 按{'、'.join(group_cols)}汇总"
        return {
            "title": title,
            "explanation": f"离线模式：在库表「{tbl['display_name']}」上按 {'、'.join(group_cols)} 分组汇总 {'、'.join(metrics)}。",
            "sql": sql,
            "df": df,
            "summary": build_local_summary(title, df, text, [tbl["display_name"]]),
        }

    biz_cols = ", ".join(quote_ident(c["name"]) for c in tbl["columns"])
    sql = f'SELECT {biz_cols}, "_import_date" AS "入库日期" FROM {t_ident}{where_clause} LIMIT 200'
    df = db.execute_readonly_sql(sql)
    title = f"{tbl['display_name']} 查询结果"
    return {
        "title": title,
        "explanation": f"离线模式：返回库表「{tbl['display_name']}」的记录。",
        "sql": sql,
        "df": df,
        "summary": build_local_summary(title, df, text, [tbl["display_name"]]),
    }


def enrich_sparse_attributes_from_db(df: pd.DataFrame, db: StructuredDB) -> tuple[pd.DataFrame, list[str]]:
    """Deterministically backfill blank 线路 / 车企 cells in a license-plate report from ALL tables in SQLite.
    Guarantees 100% route/OEM coverage whenever the plate has a route anywhere in the database.
    """
    if df.empty:
        return df, []
    cols = [str(c) for c in df.columns]
    plate_col = _find_matching_unique_column(cols, "车牌号")
    if not plate_col:
        return df, []

    target_attrs = []
    for attr_name in ("线路", "车企"):
        matched_col = next((c for c in cols if c == attr_name or c.endswith("_" + attr_name)), None)
        if matched_col:
            # Check if there are any blank/null values to backfill
            has_blank = df[matched_col].apply(
                lambda v: v is None or (isinstance(v, float) and pd.isna(v)) or not str(v).strip()
            ).any()
            if has_blank:
                target_attrs.append((attr_name, matched_col))

    if not target_attrs:
        return df, []

    all_tables = db.list_tables(include_preview=False)
    # Priority: operational waybill / vehicle-result tables first, then order details, then vehicle master
    def _table_priority(t: dict[str, Any]) -> int:
        dn = t.get("display_name", "")
        if "运单明细" in dn:
            return 0
        if "结果表-车辆" in dn and "202609" not in dn:
            return 1
        if "订单明细" in dn:
            return 2
        if "结果表-车辆" in dn:
            return 3
        if "车辆信息" in dn:
            return 4
        return 5

    all_tables.sort(key=_table_priority)
    work = df.copy()
    norm_plates = work[plate_col].apply(
        lambda v: re.sub(r"\s+", "", str(v)).upper() if v is not None and not (isinstance(v, float) and pd.isna(v)) else ""
    )
    notes: list[str] = []

    with db._connect_readonly() as conn:
        for attr_name, out_col in target_attrs:
            lookup: dict[str, str] = {}
            for t in all_tables:
                t_cols = [c["name"] for c in t["columns"]]
                t_plate = _find_matching_unique_column(t_cols, "车牌号")
                t_attr = next((c for c in t_cols if c == attr_name), None)
                if not t_plate or not t_attr:
                    continue
                q_tbl = quote_ident(t["table_name"])
                q_p = quote_ident(t_plate)
                q_a = quote_ident(t_attr)
                try:
                    # Pick most frequent non-empty value per normalized plate inside this table
                    rows = conn.execute(
                        f"""
                        SELECT p, a FROM (
                            SELECT
                                UPPER(REPLACE(TRIM(CAST({q_p} AS TEXT)), ' ', '')) AS p,
                                TRIM(CAST({q_a} AS TEXT)) AS a,
                                COUNT(*) AS cnt
                            FROM {q_tbl}
                            WHERE {q_p} IS NOT NULL AND TRIM(CAST({q_p} AS TEXT)) != ''
                              AND {q_a} IS NOT NULL AND TRIM(CAST({q_a} AS TEXT)) != ''
                            GROUP BY p, a
                            ORDER BY p, cnt DESC
                        )
                        """
                    ).fetchall()
                    for r in rows:
                        p_key, a_val = r[0], r[1]
                        if p_key and a_val and a_val not in ("合计", "总计", "小计", attr_name) and p_key not in lookup:
                            lookup[p_key] = a_val
                except Exception:
                    continue

            if not lookup:
                continue

            filled = 0
            new_vals = []
            for cur_v, np_key in zip(work[out_col].tolist(), norm_plates.tolist()):
                is_empty = cur_v is None or (isinstance(cur_v, float) and pd.isna(cur_v)) or not str(cur_v).strip()
                if is_empty and np_key in lookup:
                    new_vals.append(lookup[np_key])
                    filled += 1
                else:
                    new_vals.append(cur_v)
            if filled > 0:
                work[out_col] = new_vals
                notes.append(f"已自动跨表补全缺失「{out_col}」{filled} 条")

    return work, notes


def analyze_from_database(
    prompt: str,
    date_scope: str,
    db: StructuredDB,
    api_key: str,
    model: str,
    use_model: bool = True,
    reference_templates: list[dict[str, Any]] | None = None,
    unique_key: str = "车牌号",
) -> dict[str, Any]:
    db_schema = db.build_schema_for_llm()
    if not db_schema:
        raise ValueError("数据库里还没有沉淀任何表，请先在左侧「文件投递区」扫描并入库 Excel/CSV 表单。")

    effective_prompt = prompt.strip()
    if not effective_prompt and reference_templates:
        names = "、".join(t.get("file_name", "参考模板") for t in reference_templates)
        effective_prompt = f"请严格按照参考模板（{names}）的表格列顺序、格式与口径，从沉淀数据库中汇总生成对应数据表与分析总结。"

    if not use_model or not api_key:
        res = _run_offline_db_analysis(effective_prompt, date_scope, db, reference_templates=reference_templates)
        df, dedupe_meta = enforce_unique_key_on_df(res["df"], unique_key)
        df, enrich_notes = enrich_sparse_attributes_from_db(df, db)
        res["df"] = df
        res["dedupe"] = dedupe_meta
        if dedupe_meta.get("applied") and (dedupe_meta.get("removed_duplicates") or dedupe_meta.get("removed_blank")):
            res["explanation"] += (
                f"（已按「{dedupe_meta['key_col']}」唯一去重：{dedupe_meta['before_rows']} 行 → {dedupe_meta['after_rows']} 行）"
            )
        if enrich_notes:
            res["explanation"] += "；" + "，".join(enrich_notes) + "。"
        if enrich_notes or (dedupe_meta.get("applied") and (dedupe_meta.get("removed_duplicates") or dedupe_meta.get("removed_blank"))):
            res["summary"] = build_local_summary(res["title"], df, effective_prompt, [t["display_name"] for t in db_schema])
        res["mode"] = "offline"
        return res

    plan = _generate_sql_plan(
        effective_prompt,
        date_scope,
        db_schema,
        api_key,
        model,
        reference_templates=reference_templates,
        unique_key=unique_key,
    )
    try:
        df = db.execute_readonly_sql(plan["sql"])
    except Exception as first_err:
        print(f"[SQL Auto-repair triggered] {first_err}", file=sys.stderr, flush=True)
        plan = _generate_sql_plan(
            effective_prompt,
            date_scope,
            db_schema,
            api_key,
            model,
            reference_templates=reference_templates,
            unique_key=unique_key,
            repair_context={"prev_plan": plan, "error": str(first_err)},
        )
        try:
            df = db.execute_readonly_sql(plan["sql"])
        except Exception as second_err:
            raise ValueError(f"SQLite 查询执行失败：{second_err}") from None

    df, dedupe_meta = enforce_unique_key_on_df(df, unique_key)
    df, enrich_notes = enrich_sparse_attributes_from_db(df, db)
    explanation = plan["explanation"]
    if dedupe_meta.get("applied"):
        if dedupe_meta.get("removed_duplicates") or dedupe_meta.get("removed_blank"):
            explanation += (
                f"；系统已按「{dedupe_meta['key_col']}」执行最终唯一去重（原始 {dedupe_meta['before_rows']} 行 → 唯一 {dedupe_meta['after_rows']} 行，移除重复 {dedupe_meta['removed_duplicates']} 行）。"
            )
        else:
            explanation += f"；已校验「{dedupe_meta['key_col']}」全局唯一（共 {dedupe_meta['after_rows']} 条无重复）。"
    if enrich_notes:
        explanation += "；" + "，".join(enrich_notes) + "。"

    stats = build_result_stats_for_summary(df, {})
    try:
        summary = _generate_ai_summary(
            effective_prompt,
            plan["title"],
            explanation,
            stats,
            api_key,
            model,
            reference_templates=reference_templates,
        )
    except Exception as sum_err:
        print(f"[Summary fallback] {sum_err}", file=sys.stderr, flush=True)
        summary = build_local_summary(plan["title"], df, effective_prompt, [t["display_name"] for t in db_schema])

    return {
        "mode": "deepseek",
        "title": plan["title"],
        "explanation": explanation,
        "sql": plan["sql"],
        "df": df,
        "dedupe": dedupe_meta,
        "summary": summary,
    }
