"""Local-only Daily Report Workbench Server (v2):
- Recursive Data/ folder scanner with SHA-256 change tracking
- AI / Offline ingestion planning (handling standard, multi-header, crosstab, key-value forms)
- Local SQLite structured database with Schema Registry, batch rollback & read-only Text-to-SQL
- Executive summary generation & double-sheet Excel/CSV export
"""
from __future__ import annotations

import argparse
import base64
from collections import OrderedDict
from datetime import date, datetime
from getpass import getpass
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import threading
from urllib.parse import parse_qs, quote, urlparse
import uuid
import webbrowser

from ai_workflows import analyze_from_database, plan_sheets_ingestion, suggest_db_prompts
from data_engine import ensure_folder, export_report_csv, export_report_xlsx, list_folders, resolve_folder_path, save_uploaded_file
from db_manager import StructuredDB
from excel_parser import dataframe_to_payload
from template_parser import ALL_TEMPLATE_EXTS, UNNAMED_COL_RE, _split_annotated_header, extract_template_from_file

HOST = "127.0.0.1"
DEFAULT_PORT = 8765


def get_resource_dir() -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS)
    return Path(__file__).resolve().parent


def _is_dir_writable(path: Path) -> bool:
    try:
        path.mkdir(parents=True, exist_ok=True)
        probe = path / f".write_probe_{os.getpid()}"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink(missing_ok=True)
        return True
    except Exception:
        return False


def get_app_data_dir() -> Path:
    env_home = os.getenv("WORKBENCH_HOME", "").strip()
    if env_home:
        p = Path(env_home).expanduser().resolve()
        p.mkdir(parents=True, exist_ok=True)
        return p
    if getattr(sys, "frozen", False):
        # Prefer Documents\日报工作台; automatically fall back to %LOCALAPPDATA%\日报工作台\UserData
        # if Windows Defender Controlled Folder Access or OneDrive blocks writing to Documents.
        candidates = [Path.home() / "Documents" / "日报工作台"]
        local_app = os.getenv("LOCALAPPDATA", "").strip()
        if local_app:
            candidates.append(Path(local_app) / "日报工作台" / "UserData")
        candidates.append(Path.home() / "日报工作台_数据")
        for cand in candidates:
            if _is_dir_writable(cand):
                return cand.resolve()
        fallback = candidates[-1]
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback.resolve()
    return Path(__file__).resolve().parent


RESOURCE_DIR = get_resource_dir()
BASE_DIR = get_app_data_dir()
DATA_DIR = BASE_DIR / "Data"
DB_PATH = BASE_DIR / "daily_report.db"
PAGE_PATH = RESOURCE_DIR / "report.html"
PRESETS_PATH = BASE_DIR / ".workbench_presets.json"
SAVED_TEMPLATES_PATH = BASE_DIR / ".workbench_templates.json"
SECRET_CONFIG_PATH = BASE_DIR / ".workbench_secret.json"


def load_saved_secret() -> dict[str, str]:
    if not SECRET_CONFIG_PATH.exists():
        return {}
    try:
        data = json.loads(SECRET_CONFIG_PATH.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            return {
                "api_key": str(data.get("api_key") or "").strip(),
                "model": str(data.get("model") or "").strip(),
            }
    except Exception:
        pass
    return {}


def write_saved_secret(api_key: str, model: str) -> None:
    if not api_key:
        SECRET_CONFIG_PATH.unlink(missing_ok=True)
        return
    SECRET_CONFIG_PATH.write_text(
        json.dumps({"api_key": api_key, "model": model}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    try:
        os.chmod(SECRET_CONFIG_PATH, 0o600)
    except OSError:
        pass


def _upgrade_legacy_template_spec(spec: dict) -> dict:
    """Upgrade saved templates created before column_rules splitting & blank-column stripping."""
    if spec.get("kind") != "spreadsheet" or not isinstance(spec.get("sheets"), list):
        return spec
    upgraded = False
    for sh in spec["sheets"]:
        cols = sh.get("columns") or []
        if not cols or sh.get("column_rules"):
            continue
        sample_rows = sh.get("sample_rows") or []
        keep_indices = []
        for idx, c in enumerate(cols):
            if UNNAMED_COL_RE.match(str(c).strip()):
                if all(idx >= len(r) or str(r[idx] or "").strip() == "" for r in sample_rows):
                    upgraded = True
                    continue
            keep_indices.append(idx)
        new_cols = []
        rules = {}
        seen: dict[str, int] = {}
        for idx in keep_indices:
            clean_c, rule = _split_annotated_header(str(cols[idx]))
            if rule:
                upgraded = True
            cnt = seen.get(clean_c, 0) + 1
            seen[clean_c] = cnt
            final_c = clean_c if cnt == 1 else f"{clean_c}_{cnt}"
            new_cols.append(final_c)
            if rule:
                rules[final_c] = rule
        if upgraded:
            sh["columns"] = new_cols
            sh["column_rules"] = rules
            sh["sample_rows"] = [[r[idx] if idx < len(r) else "" for idx in keep_indices] for r in sample_rows]
    if upgraded and spec["sheets"]:
        first = spec["sheets"][0]
        spec["inferred_columns"] = first["columns"]
        rule_cnt = len(first.get("column_rules") or {})
        spec["summary"] = (
            f"包含 {len(spec['sheets'])} 个工作表，首选表「{first['sheet_name']}」共 {len(first['columns'])} 列"
            + (f"（含 {rule_cnt} 条列级取数/口径说明）" if rule_cnt else "")
            + "："
            + "、".join(first["columns"][:8])
            + ("…" if len(first["columns"]) > 8 else "")
        )
    return spec


def load_saved_templates() -> dict[str, dict]:
    if not SAVED_TEMPLATES_PATH.exists():
        return {}
    try:
        data = json.loads(SAVED_TEMPLATES_PATH.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            return {k: _upgrade_legacy_template_spec(v) for k, v in data.items() if isinstance(v, dict)}
    except Exception:
        pass
    return {}


def write_saved_templates(templates: dict[str, dict]) -> None:
    SAVED_TEMPLATES_PATH.write_text(json.dumps(templates, ensure_ascii=False, indent=2), encoding="utf-8")


def load_presets() -> list[dict[str, str]]:
    if not PRESETS_PATH.exists():
        return []
    try:
        data = json.loads(PRESETS_PATH.read_text(encoding="utf-8"))
        if isinstance(data, list):
            return [
                {"name": str(item["name"]).strip(), "prompt": str(item["prompt"]).strip()}
                for item in data
                if isinstance(item, dict) and str(item.get("name", "")).strip() and str(item.get("prompt", "")).strip()
            ]
    except Exception:
        pass
    return []


def save_presets(presets: list[dict[str, str]]) -> None:
    PRESETS_PATH.write_text(json.dumps(presets, ensure_ascii=False, indent=2), encoding="utf-8")


class WorkbenchServer(ThreadingHTTPServer):
    allow_reuse_address = True

    def __init__(self, server_address, handler_cls, api_key: str, model: str, db_path: Path = DB_PATH, data_dir: Path = DATA_DIR):
        super().__init__(server_address, handler_cls)
        self.api_key = api_key
        self.model = model
        self.data_dir = data_dir
        self.db = StructuredDB(db_path)
        self.origin = f"http://{server_address[0]}:{self.server_port}"
        self.host_header = f"{server_address[0]}:{self.server_port}"
        self.allowed_hosts = {f"127.0.0.1:{self.server_port}", f"localhost:{self.server_port}"}
        self.allowed_origins = {f"http://127.0.0.1:{self.server_port}", f"http://localhost:{self.server_port}"}
        self.lock = threading.Lock()
        self.reports: OrderedDict[str, dict] = OrderedDict()
        self.templates: dict[str, dict] = load_saved_templates()

    def store_template(self, spec: dict, persist: bool = False) -> dict:
        tid = spec.get("template_id") or ("tpl_" + uuid.uuid4().hex[:10])
        record = dict(spec)
        record["template_id"] = tid
        record["saved"] = bool(persist)
        record["created_at"] = record.get("created_at") or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self.lock:
            self.templates[tid] = record
            if persist:
                saved_only = {k: v for k, v in self.templates.items() if v.get("saved")}
                write_saved_templates(saved_only)
        return record

    def list_templates(self) -> list[dict]:
        with self.lock:
            items = list(self.templates.values())
        items.sort(key=lambda x: (0 if x.get("saved") else 1, x.get("created_at", "")), reverse=False)
        return items

    def get_templates_by_ids(self, ids: list[str]) -> list[dict]:
        with self.lock:
            return [self.templates[i] for i in ids if i in self.templates]

    def delete_template(self, tid: str) -> None:
        with self.lock:
            existed = self.templates.pop(tid, None)
            if existed and existed.get("saved"):
                saved_only = {k: v for k, v in self.templates.items() if v.get("saved")}
                write_saved_templates(saved_only)

    def store_report(self, report: dict) -> str:
        report_id = uuid.uuid4().hex[:12]
        with self.lock:
            self.reports[report_id] = report
            while len(self.reports) > 30:
                self.reports.popitem(last=False)
        return report_id

    def get_report(self, report_id: str) -> dict | None:
        with self.lock:
            return self.reports.get(report_id)


class Handler(BaseHTTPRequestHandler):
    server: WorkbenchServer

    def log_message(self, format: str, *args) -> None:
        pass

    def respond(
        self,
        status: int,
        data: bytes | dict | list,
        content_type: str = "application/json; charset=utf-8",
        extra_headers: dict[str, str] | None = None,
    ) -> None:
        body = data if isinstance(data, bytes) else json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Content-Security-Policy", "frame-ancestors 'none'")
        if extra_headers:
            for k, v in extra_headers.items():
                self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _check_host(self) -> bool:
        return (self.headers.get("Host") or "").strip().lower() in self.server.allowed_hosts

    def _check_origin(self) -> bool:
        if not self._check_host():
            return False
        origin = (self.headers.get("Origin") or "").strip().lower()
        return origin in self.server.allowed_origins

    def _read_body_bytes(self, max_bytes: int) -> bytes:
        te = (self.headers.get("Transfer-Encoding") or "").lower()
        if "chunked" in te:
            chunks = []
            total = 0
            while True:
                line = self.rfile.readline(64)
                if not line:
                    break
                size_str = line.split(b";", 1)[0].strip()
                if not size_str:
                    continue
                size = int(size_str, 16)
                if size == 0:
                    self.rfile.readline()
                    break
                total += size
                if total > max_bytes:
                    raise ValueError("上传文件超出最大大小限制。")
                remaining = size
                while remaining > 0:
                    part = self.rfile.read(remaining)
                    if not part:
                        raise ValueError("上传连接中断，请重试。")
                    chunks.append(part)
                    remaining -= len(part)
                self.rfile.readline()
            data = b"".join(chunks)
            if not data:
                raise ValueError("上传内容为空。")
            return data

        length = int(self.headers.get("Content-Length", "0"))
        if not 0 < length <= max_bytes:
            raise ValueError("文件或请求大小超出允许范围。")
        chunks = []
        remaining = length
        while remaining > 0:
            part = self.rfile.read(min(remaining, 1024 * 1024))
            if not part:
                raise ValueError("上传连接中断，请重试。")
            chunks.append(part)
            remaining -= len(part)
        return b"".join(chunks)

    def _read_json(self, max_bytes: int = 512 * 1024) -> dict:
        if self.headers.get_content_type() != "application/json":
            raise ValueError("请求格式必须为 application/json。")
        raw = self._read_body_bytes(max_bytes)
        payload = json.loads(raw.decode("utf-8"))
        if not isinstance(payload, dict):
            raise ValueError("JSON 请求体必须是对象。")
        return payload

    def do_GET(self) -> None:
        if not self._check_host():
            return self.respond(403, {"error": "请通过本机地址打开工作台。"})

        parsed = urlparse(self.path)
        path = parsed.path
        query = parse_qs(parsed.query)

        if path in ("/", "/report.html"):
            return self.respond(200, PAGE_PATH.read_bytes(), "text/html; charset=utf-8")

        if path == "/api/status":
            with self.server.lock:
                configured = bool(self.server.api_key)
                model = self.server.model
            tables = self.server.db.list_tables(include_preview=False)
            return self.respond(
                200,
                {
                    "configured": configured,
                    "model": model,
                    "data_dir": str(self.server.data_dir),
                    "db_path": str(self.server.db.db_path),
                    "today": date.today().isoformat(),
                    "table_count": len(tables),
                    "total_db_rows": sum(t["row_count"] for t in tables),
                    "presets": load_presets(),
                },
            )

        if path == "/api/folders":
            return self.respond(
                200,
                {
                    "folders": list_folders(self.server.data_dir),
                    "today": date.today().isoformat(),
                    "data_dir": str(self.server.data_dir),
                },
            )

        if path == "/api/scan":
            scan = self.server.db.scan_data_directory(self.server.data_dir)
            return self.respond(
                200,
                {
                    "pending": scan["pending"],
                    "ingested": scan["ingested"],
                    "issues": scan["issues"],
                },
            )

        if path == "/api/db/tables":
            tables = self.server.db.list_tables(include_preview=True)
            import_dates = self.server.db.list_import_dates()
            return self.respond(
                200,
                {
                    "tables": tables,
                    "import_dates": import_dates,
                    "suggestions": suggest_db_prompts(tables, import_dates),
                },
            )

        if path == "/api/db/batches":
            return self.respond(200, {"batches": self.server.db.list_batches(limit=60)})

        if path == "/api/templates":
            return self.respond(200, {"templates": self.server.list_templates()})

        if path == "/api/export":
            report_id = (query.get("id") or [""])[0]
            fmt = (query.get("format") or ["xlsx"])[0].lower()
            report = self.server.get_report(report_id)
            if not report:
                return self.respond(404, {"error": "报表缓存已过期，请重新生成后再导出。"})
            safe_title = "".join(ch for ch in report["title"] if ch not in '\\/:*?"<>|').strip() or "日报分析"
            scope_tag = report.get("folder") or "全库"
            file_base = f"{scope_tag}_{safe_title}"
            if fmt == "csv":
                content = export_report_csv(report)
                filename = f"{file_base}.csv"
                ctype = "text/csv; charset=utf-8"
            else:
                content = export_report_xlsx(report)
                filename = f"{file_base}.xlsx"
                ctype = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            disposition = f"attachment; filename=\"report.{fmt}\"; filename*=UTF-8''{quote(filename)}"
            return self.respond(200, content, ctype, {"Content-Disposition": disposition})

        self.respond(404, {"error": "接口不存在。"})

    def do_POST(self) -> None:
        if not self._check_origin():
            return self.respond(403, {"error": "请求来源无效。"})

        path = urlparse(self.path).path

        if path == "/api/folders":
            try:
                payload = self._read_json()
                folder_name = payload.get("name") or date.today().isoformat()
                info = ensure_folder(self.server.data_dir, str(folder_name))
                return self.respond(200, info)
            except ValueError as err:
                return self.respond(400, {"error": str(err)})

        if path == "/api/open-folder":
            try:
                payload = self._read_json()
                folder_name = str(payload.get("folder") or "").strip()
                target = resolve_folder_path(self.server.data_dir, folder_name) if folder_name else self.server.data_dir.resolve()
                target.mkdir(parents=True, exist_ok=True)
                if sys.platform == "win32":
                    os.startfile(str(target))
                elif sys.platform == "darwin":
                    subprocess.Popen(["open", str(target)])
                else:
                    subprocess.Popen(["xdg-open", str(target)])
                return self.respond(200, {"opened": str(target)})
            except ValueError as err:
                return self.respond(400, {"error": str(err)})

        if path == "/api/upload":
            try:
                ctype = (self.headers.get_content_type() or "").lower()
                if ctype == "application/json":
                    payload = self._read_json(max_bytes=160 * 1024 * 1024)
                    folder = str(payload.get("folder") or date.today().isoformat()).strip()
                    filename = str(payload.get("filename") or "")
                    b64 = str(payload.get("content_base64") or "")
                    data = base64.b64decode(b64, validate=True)
                else:
                    query = parse_qs(urlparse(self.path).query)
                    folder = (query.get("folder") or [date.today().isoformat()])[0].strip() or date.today().isoformat()
                    filename = (query.get("filename") or [""])[0]
                    data = self._read_body_bytes(150 * 1024 * 1024)
                ensure_folder(self.server.data_dir, folder)
                info = save_uploaded_file(self.server.data_dir, folder, filename, data)
                return self.respond(200, info)
            except Exception as err:
                return self.respond(400, {"error": f"上传失败：{err}"})

        if path == "/api/config":
            try:
                payload = self._read_json()
                model = str(payload.get("model") or "").strip() or "deepseek-chat"
                remember = bool(payload.get("remember", True))
                with self.server.lock:
                    if "api_key" in payload:
                        self.server.api_key = str(payload["api_key"] or "").strip()
                    self.server.model = model
                    configured = bool(self.server.api_key)
                    current_key = self.server.api_key
                if remember and current_key:
                    write_saved_secret(current_key, model)
                else:
                    SECRET_CONFIG_PATH.unlink(missing_ok=True)
                return self.respond(200, {"configured": configured, "model": model, "remembered": remember and configured})
            except ValueError as err:
                return self.respond(400, {"error": str(err)})

        if path == "/api/presets":
            try:
                payload = self._read_json()
                action = str(payload.get("action") or "save")
                name = str(payload.get("name") or "").strip()
                if not name:
                    raise ValueError("模板名称不能为空。")
                presets = load_presets()
                if action == "delete":
                    presets = [p for p in presets if p["name"] != name]
                else:
                    prompt_val = str(payload.get("prompt") or "").strip()
                    if not prompt_val:
                        raise ValueError("模板需求内容不能为空。")
                    presets = [p for p in presets if p["name"] != name]
                    presets.insert(0, {"name": name, "prompt": prompt_val})
                save_presets(presets)
                return self.respond(200, {"presets": presets})
            except ValueError as err:
                return self.respond(400, {"error": str(err)})

        if path == "/api/ingest/plan":
            try:
                payload = self._read_json()
                selected_keys = payload.get("sheet_keys")
                use_model = bool(payload.get("use_model", True))

                scan = self.server.db.scan_data_directory(self.server.data_dir)
                parsed_map = scan["parsed_map"]

                if isinstance(selected_keys, list) and selected_keys:
                    target_sheets = [parsed_map[k] for k in selected_keys if k in parsed_map]
                else:
                    target_sheets = [parsed_map[item["sheet_key"]] for item in scan["pending"] if item["sheet_key"] in parsed_map]

                if not target_sheets:
                    raise ValueError("当前没有需要入库的新文件或变更文件。")

                with self.server.lock:
                    api_key = self.server.api_key
                    model = self.server.model

                plans, mode = plan_sheets_ingestion(
                    target_sheets,
                    self.server.db,
                    api_key=api_key,
                    model=model,
                    use_model=use_model,
                )
                # Attach UI helper metadata for review modal
                pending_meta = {item["sheet_key"]: item for item in (scan["pending"] + scan["ingested"])}
                for p in plans:
                    meta = pending_meta.get(p["sheet_key"], {})
                    p["layout_label"] = meta.get("layout_label", "")
                    p["sheet_notes"] = meta.get("sheet_notes", [])
                    p["row_count"] = meta.get("row_count", 0)
                    p["summary_rows_found"] = meta.get("summary_rows_found", 0)

                return self.respond(200, {"mode": mode, "plans": plans})
            except ValueError as err:
                return self.respond(422, {"error": str(err)})
            except Exception as err:
                print(f"[Ingest Plan Error] {err}", file=sys.stderr, flush=True)
                return self.respond(500, {"error": f"入库规划失败：{err}"})

        if path == "/api/ingest/commit":
            try:
                payload = self._read_json(max_bytes=2 * 1024 * 1024)
                plans = payload.get("plans")
                if not isinstance(plans, list) or not plans:
                    raise ValueError("请提供要执行的入库方案。")

                scan = self.server.db.scan_data_directory(self.server.data_dir)
                parsed_map = scan["parsed_map"]
                results = []
                errors = []

                for plan in plans:
                    s_key = str(plan.get("sheet_key") or "")
                    sheet = parsed_map.get(s_key)
                    if not sheet:
                        errors.append(f"{s_key}：源文件未找到")
                        continue
                    try:
                        res = self.server.db.commit_ingestion(sheet, plan)
                        results.append(res)
                    except Exception as exc:
                        errors.append(f"{s_key}：{exc}")

                return self.respond(
                    200,
                    {
                        "results": results,
                        "errors": errors,
                        "ingested_count": sum(1 for r in results if r["status"] == "ingested"),
                        "total_rows_written": sum(r.get("rows_written", 0) for r in results),
                    },
                )
            except ValueError as err:
                return self.respond(400, {"error": str(err)})
            except Exception as err:
                print(f"[Ingest Commit Error] {err}", file=sys.stderr, flush=True)
                return self.respond(500, {"error": f"入库执行失败：{err}"})

        if path == "/api/db/rollback":
            try:
                payload = self._read_json()
                batch_id = str(payload.get("batch_id") or "").strip()
                res = self.server.db.rollback_batch(batch_id)
                return self.respond(200, res)
            except ValueError as err:
                return self.respond(400, {"error": str(err)})

        if path == "/api/db/drop-table":
            try:
                payload = self._read_json()
                table_name = str(payload.get("table_name") or "").strip()
                res = self.server.db.drop_table(table_name)
                return self.respond(200, res)
            except ValueError as err:
                return self.respond(400, {"error": str(err)})

        if path == "/api/db/dedupe":
            try:
                payload = self._read_json()
                table_name = str(payload.get("table_name") or "").strip()
                key_col = str(payload.get("key_col") or "").strip()
                if table_name:
                    res = self.server.db.dedupe_table(table_name, key_col=key_col or None)
                    return self.respond(200, {"tables_cleaned": 1 if res["removed"] else 0, "total_removed": res["removed"], "details": [res]})
                res = self.server.db.dedupe_all_tables()
                return self.respond(200, res)
            except ValueError as err:
                return self.respond(400, {"error": str(err)})

        if path == "/api/templates/upload":
            try:
                query = parse_qs(urlparse(self.path).query)
                filename = Path((query.get("filename") or ["template.png"])[0]).name.strip() or "template.png"
                persist = (query.get("save") or ["0"])[0] in ("1", "true", "True")
                ext = Path(filename).suffix.lower()
                if ext not in ALL_TEMPLATE_EXTS:
                    raise ValueError("仅支持上传 Excel(.xlsx)、CSV/TSV、Word(.docx)、PDF(.pdf)、TXT/MD 或照片/截图(.png/.jpg/.webp/.heic)。")
                raw = self._read_body_bytes(40 * 1024 * 1024)
                tmp_path = Path(tempfile.mktemp(suffix=ext))
                try:
                    tmp_path.write_bytes(raw)
                    spec = extract_template_from_file(tmp_path, display_name=filename)
                finally:
                    tmp_path.unlink(missing_ok=True)
                record = self.server.store_template(spec, persist=persist)
                return self.respond(200, {"template": record, "templates": self.server.list_templates()})
            except ValueError as err:
                return self.respond(422, {"error": str(err)})
            except Exception as err:
                print(f"[Template Upload Error] {err}", file=sys.stderr, flush=True)
                return self.respond(500, {"error": f"参考模板解析失败：{err}"})

        if path == "/api/templates/save":
            try:
                payload = self._read_json()
                tid = str(payload.get("template_id") or "").strip()
                matched = self.server.get_templates_by_ids([tid])
                if not matched:
                    raise ValueError("未找到该参考模板。")
                record = self.server.store_template(matched[0], persist=True)
                return self.respond(200, {"template": record, "templates": self.server.list_templates()})
            except ValueError as err:
                return self.respond(400, {"error": str(err)})

        if path == "/api/templates/delete":
            try:
                payload = self._read_json()
                tid = str(payload.get("template_id") or "").strip()
                self.server.delete_template(tid)
                return self.respond(200, {"templates": self.server.list_templates()})
            except ValueError as err:
                return self.respond(400, {"error": str(err)})

        if path == "/api/analyze":
            try:
                payload = self._read_json()
                prompt = str(payload.get("prompt") or "").strip()
                date_scope = str(payload.get("date_scope") or "").strip()
                unique_key = str(payload.get("unique_key", "车牌号") or "").strip()
                use_model = bool(payload.get("use_model", True))
                template_ids = [str(x) for x in (payload.get("template_ids") or []) if str(x).strip()]
                ref_templates = self.server.get_templates_by_ids(template_ids)

                if not prompt and not ref_templates:
                    raise ValueError("请输入报表需求，或导入至少一份参考格式模板/照片。")
                if len(prompt) > 2000:
                    raise ValueError("报表需求不能超过 2000 个字符。")

                with self.server.lock:
                    api_key = self.server.api_key
                    model = self.server.model

                out = analyze_from_database(
                    prompt=prompt,
                    date_scope=date_scope,
                    db=self.server.db,
                    api_key=api_key,
                    model=model,
                    use_model=use_model,
                    reference_templates=ref_templates,
                    unique_key=unique_key,
                )
                df = out["df"]
                dedupe_meta = out.get("dedupe") or {}
                full_data = dataframe_to_payload(df, max_rows=50000)
                preview_data = dataframe_to_payload(df, max_rows=500)
                created_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                scope_label = date_scope or "全部沉淀数据库"
                template_names = [t.get("file_name", "") for t in ref_templates]
                shown_prompt = prompt or f"按参考模板（{'、'.join(template_names)}）格式生成报表"

                report_record = {
                    "folder": date_scope or "全库",
                    "scope_label": scope_label,
                    "template_names": template_names,
                    "dedupe": dedupe_meta,
                    "prompt": shown_prompt,
                    "mode": out["mode"],
                    "title": out["title"],
                    "explanation": out["explanation"],
                    "sql": out["sql"],
                    "created_at": created_at,
                    "columns": full_data["columns"],
                    "all_rows": full_data["rows"],
                    "total_rows": full_data["total_rows"],
                    "summary": out["summary"],
                }
                report_id = self.server.store_report(report_record)

                return self.respond(
                    200,
                    {
                        "report_id": report_id,
                        "mode": out["mode"],
                        "scope_label": scope_label,
                        "template_names": template_names,
                        "dedupe": dedupe_meta,
                        "prompt": shown_prompt,
                        "title": out["title"],
                        "explanation": out["explanation"],
                        "sql": out["sql"],
                        "created_at": created_at,
                        "columns": preview_data["columns"],
                        "rows": preview_data["rows"],
                        "total_rows": preview_data["total_rows"],
                        "truncated": preview_data["truncated"],
                        "summary": out["summary"],
                    },
                )
            except ValueError as err:
                return self.respond(422, {"error": str(err)})
            except Exception as err:
                print(f"[Analyze Error] {err}", file=sys.stderr, flush=True)
                return self.respond(500, {"error": f"分析失败：{err}"})

        self.respond(404, {"error": "接口不存在。"})


def bind_server(preferred_port: int, api_key: str, model: str) -> WorkbenchServer:
    for port in range(preferred_port, preferred_port + 10):
        try:
            return WorkbenchServer((HOST, port), Handler, api_key=api_key, model=model)
        except OSError:
            continue
    raise RuntimeError(f"端口 {preferred_port}-{preferred_port + 9} 均被占用，请关闭已有服务后重试。")


def main() -> None:
    parser = argparse.ArgumentParser(description="Daily Report Workbench Local Server (SQLite + DeepSeek)")
    parser.add_argument("--ask-key", action="store_true", help="Prompt for DeepSeek API key on startup")
    parser.add_argument("--open", action="store_true", help="Open browser automatically")
    parser.add_argument("--port", type=int, default=int(os.getenv("PORT", str(DEFAULT_PORT))))
    args = parser.parse_args()

    DATA_DIR.mkdir(parents=True, exist_ok=True)
    saved_secret = load_saved_secret()
    key = os.getenv("DEEPSEEK_API_KEY", "").strip() or saved_secret.get("api_key", "")
    model = os.getenv("DEEPSEEK_MODEL", "").strip() or saved_secret.get("model", "") or "deepseek-chat"
    if args.ask_key and not key:
        try:
            key = getpass("DeepSeek API 密钥（隐藏输入，直接回车可先用离线模式，稍后也可在网页右上角配置）：").strip()
            if key:
                write_saved_secret(key, model)
        except (EOFError, KeyboardInterrupt):
            key = ""

    with bind_server(args.port, api_key=key, model=model) as server:
        print(f"日报工作台已启动：{server.origin}", flush=True)
        print(f"文件投递目录：{DATA_DIR}", flush=True)
        print(f"结构化数据库：{DB_PATH}", flush=True)
        print("（关闭此终端窗口即停止服务）", flush=True)
        if args.open:
            webbrowser.open(server.origin)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            print("\n已停止日报工作台服务。")


if __name__ == "__main__":
    main()
