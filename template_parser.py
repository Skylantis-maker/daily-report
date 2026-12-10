"""Universal reference template extractor for guiding report output format.
Supports:
- Excel (.xlsx) & CSV/TSV: exact column order, multi-sheet headers, sample values, total-row hints
- Word (.docx): embedded tables + document paragraphs / summary outlines
- PDF (.pdf): page text extraction
- Text / Markdown (.txt, .md): plain text & markdown tables
- Photos / Screenshots (.png, .jpg, .jpeg, .webp, .heic, .tiff, .bmp):
  macOS Apple Vision OCR (Chinese + English) with spatial 2D row/column layout reconstruction
"""
from __future__ import annotations

import json
from pathlib import Path
import re
import subprocess
import sys
import tempfile
from typing import Any

from excel_parser import dataframe_to_payload, parse_any_file

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".heic", ".bmp", ".tiff", ".tif"}
DOC_EXTS = {".docx", ".pdf", ".txt", ".md"}
SPREADSHEET_EXTS = {".xlsx", ".csv", ".tsv"}
ALL_TEMPLATE_EXTS = IMAGE_EXTS | DOC_EXTS | SPREADSHEET_EXTS

BASE_DIR = Path(sys._MEIPASS) if (getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS")) else Path(__file__).resolve().parent
MAC_OCR_BIN = BASE_DIR / "mac_ocr"
MAC_OCR_SWIFT = BASE_DIR / "mac_ocr.swift"

WINDOWS_OCR_PS = r"""
param([string]$ImgPath)
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime]
$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
function Await($op, $resType) {
    $t = $asTaskGeneric.MakeGenericMethod($resType).Invoke($null, @($op))
    $t.Wait()
    return $t.Result
}
$file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($ImgPath)) ([Windows.Storage.StorageFile])
$stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
$decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
$bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
$lang = [Windows.Globalization.Language]::new('zh-Hans-CN')
if ([Windows.Media.Ocr.OcrEngine]::IsLanguageSupported($lang)) {
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
} else {
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
}
if ($null -eq $engine) { throw 'Windows OCR engine unavailable' }
$res = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
$pw = [double]$bitmap.PixelWidth
$ph = [double]$bitmap.PixelHeight
$items = @()
foreach ($line in $res.Lines) {
    foreach ($w in $line.Words) {
        $r = $w.BoundingRect
        $items += @{
            text = $w.Text
            x = $r.X / $pw
            y = 1.0 - (($r.Y + $r.Height) / $ph)
            w = $r.Width / $pw
            h = $r.Height / $ph
        }
    }
}
ConvertTo-Json -InputObject $items -Compress
"""


def _reconstruct_spatial_lines(ocr_items: list[dict[str, Any]]) -> tuple[list[list[str]], str]:
    """Group Apple Vision OCR boxes into spatially aligned table rows (top-to-bottom, left-to-right)."""
    if not ocr_items:
        return [], ""

    enriched = []
    for item in ocr_items:
        text = str(item.get("text") or "").strip()
        if not text:
            continue
        x = float(item.get("x", 0.0))
        y = float(item.get("y", 0.0))
        w = float(item.get("w", 0.0))
        h = float(item.get("h", 0.02))
        cy = y + h / 2.0
        enriched.append({"text": text, "x": x, "y": y, "w": w, "h": h, "cy": cy})

    # Vision coordinates: y=1 is top, y=0 is bottom
    enriched.sort(key=lambda o: (-o["cy"], o["x"]))

    rows: list[list[dict[str, Any]]] = []
    for obs in enriched:
        placed = False
        for row in rows:
            avg_cy = sum(r["cy"] for r in row) / len(row)
            avg_h = sum(r["h"] for r in row) / len(row)
            tol = max(avg_h * 0.65, 0.014)
            if abs(obs["cy"] - avg_cy) <= tol:
                row.append(obs)
                placed = True
                break
        if not placed:
            rows.append([obs])

    # Sort rows top-to-bottom and cells left-to-right
    rows.sort(key=lambda r: -(sum(x["cy"] for x in r) / len(r)))
    text_rows: list[list[str]] = []
    for row in rows:
        row.sort(key=lambda o: o["x"])
        cells = [o["text"] for o in row]
        text_rows.append(cells)

    lines = [" | ".join(cells) for cells in text_rows]
    return text_rows, "\n".join(lines)


def _run_windows_ocr(image_path: Path) -> list[dict[str, Any]]:
    target_path = image_path.resolve()
    tmp_png: Path | None = None
    if target_path.suffix.lower() in (".webp", ".heic"):
        try:
            from PIL import Image
            tmp_png = Path(tempfile.mktemp(suffix=".png"))
            with Image.open(target_path) as im:
                im.convert("RGB").save(tmp_png, format="PNG")
            target_path = tmp_png
        except Exception as exc:
            raise ValueError(f"图片格式转换失败：{exc}") from None

    tmp_ps = Path(tempfile.mktemp(suffix=".ps1"))
    try:
        tmp_ps.write_text(WINDOWS_OCR_PS, encoding="utf-8-sig")
        creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(tmp_ps), str(target_path)],
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=60,
            creationflags=creation_flags,
        )
        if proc.returncode != 0:
            err = (proc.stderr or proc.stdout or "").strip()
            raise ValueError(f"Windows OCR 识别失败（请确认系统已启用中文 OCR 语言包，或直接导入 Excel/Word 模板）：{err[:200]}")
        raw = (proc.stdout or "").strip()
        if not raw:
            return []
        parsed = json.loads(raw)
        return parsed if isinstance(parsed, list) else [parsed]
    finally:
        tmp_ps.unlink(missing_ok=True)
        if tmp_png and tmp_png.exists():
            tmp_png.unlink(missing_ok=True)


def _run_platform_ocr(image_path: Path) -> list[dict[str, Any]]:
    if sys.platform == "win32":
        return _run_windows_ocr(image_path)
    if sys.platform != "darwin":
        raise ValueError("当前系统暂不支持本地照片 OCR，请直接导入 Excel/Word/PDF 模板。")

    target_path = image_path
    tmp_png: Path | None = None
    if image_path.suffix.lower() in (".webp", ".bmp"):
        try:
            from PIL import Image
            tmp_png = Path(tempfile.mktemp(suffix=".png"))
            with Image.open(image_path) as im:
                im.convert("RGB").save(tmp_png, format="PNG")
            target_path = tmp_png
        except Exception as exc:
            raise ValueError(f"图片格式转换失败：{exc}") from None

    try:
        if MAC_OCR_BIN.exists():
            cmd = [str(MAC_OCR_BIN), str(target_path)]
        elif MAC_OCR_SWIFT.exists():
            cmd = ["swift", str(MAC_OCR_SWIFT), str(target_path)]
        else:
            raise ValueError("缺少本地 OCR 组件（mac_ocr）。")

        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        if proc.returncode != 0:
            err = (proc.stderr or "").strip() or "Apple Vision OCR 执行失败"
            raise ValueError(f"照片文字识别失败：{err}")
        raw = proc.stdout.strip()
        if not raw:
            return []
        return json.loads(raw)
    finally:
        if tmp_png and tmp_png.exists():
            tmp_png.unlink(missing_ok=True)


def extract_image_template(path: Path, display_name: str) -> dict[str, Any]:
    ocr_items = _run_platform_ocr(path)
    text_rows, formatted_text = _reconstruct_spatial_lines(ocr_items)
    if not text_rows:
        raise ValueError("未从照片中识别出清晰文字，请上传更清晰的表格截图或文档。")

    # Heuristic: first row with >= 2 columns is likely the table header
    inferred_cols: list[str] = []
    for row in text_rows[:5]:
        if len(row) >= 2:
            inferred_cols = row
            break
    if not inferred_cols and text_rows:
        # Sometimes Vision merges spaced header tokens on one line; split by 2+ spaces or tabs
        parts = [p.strip() for p in re.split(r"[\t|]| {2,}", text_rows[0][0]) if p.strip()]
        inferred_cols = parts if len(parts) >= 2 else text_rows[0]

    return {
        "file_name": display_name,
        "kind": "image",
        "kind_label": "照片/截图模板（OCR 识别）",
        "summary": f"识别出 {len(text_rows)} 行排版内容" + (f" · 疑似表头：{' | '.join(inferred_cols[:8])}" if inferred_cols else ""),
        "inferred_columns": inferred_cols[:30],
        "sheets": [
            {
                "sheet_name": "截图识别表",
                "columns": inferred_cols[:30],
                "notes": [],
                "has_total_row": any("合计" in line or "总计" in line for line in formatted_text.splitlines()[-3:]),
                "sample_rows": text_rows[:6],
            }
        ],
        "raw_text": formatted_text[:5000],
    }


INSTRUCTION_HINT_RE = re.compile(r"(参考|来源|口径|计算|说明|取自|删除|不考虑|注意|公式|来自|按)")
UNNAMED_COL_RE = re.compile(r"^列\d+$")


def _split_annotated_header(raw_col: str) -> tuple[str, str]:
    """Split instruction-annotated 2-level header like '参考“总台账-车辆维度-改“_累计里程'
    or '参考"深向..."_平均车速km_h' into (clean_col, rule_hint).
    """
    text = str(raw_col or "").strip()
    if "_" not in text:
        return text, ""
    parts = text.split("_", 1)
    prefix, suffix = parts[0].strip(), parts[1].strip()
    if suffix and (INSTRUCTION_HINT_RE.search(prefix) or len(prefix) >= 14):
        return suffix, prefix
    return text, ""


def extract_spreadsheet_template(path: Path, display_name: str) -> dict[str, Any]:
    sheets = parse_any_file(path.parent, path)
    if not sheets:
        raise ValueError("参考表格为空，未提取到有效表头。")

    sheet_specs = []
    for sh in sheets[:12]:
        df = sh.df_clean
        # Drop completely empty unnamed trailing/padding columns (e.g., 列19, 列20, 列21)
        valid_cols = []
        for c in df.columns:
            c_str = str(c).strip()
            if UNNAMED_COL_RE.match(c_str):
                non_empty = df[c].dropna().astype(str).str.strip()
                non_empty = non_empty[non_empty != ""]
                if non_empty.empty:
                    continue
            valid_cols.append(c)
        if valid_cols:
            df = df[valid_cols]

        clean_cols: list[str] = []
        column_rules: dict[str, str] = {}
        seen: dict[str, int] = {}
        for c in df.columns:
            clean_c, rule = _split_annotated_header(str(c))
            cnt = seen.get(clean_c, 0) + 1
            seen[clean_c] = cnt
            final_c = clean_c if cnt == 1 else f"{clean_c}_{cnt}"
            clean_cols.append(final_c)
            if rule:
                column_rules[final_c] = rule

        df_renamed = df.copy()
        df_renamed.columns = clean_cols
        prev = dataframe_to_payload(df_renamed, max_rows=5)

        # Extract target license plate list if template itself enumerates target vehicles (2..200 rows)
        target_plates: list[str] = []
        plate_col = next((c for c in clean_cols if "车牌" in c), None)
        if plate_col and 2 <= len(df_renamed) <= 200:
            raw_plates = df_renamed[plate_col].dropna().astype(str).str.strip().str.upper().tolist()
            target_plates = list(dict.fromkeys(p for p in raw_plates if p and p not in ("合计", "总计", "小计", "NAN", "NONE")))

        sheet_specs.append(
            {
                "sheet_name": sh.sheet_name or Path(display_name).stem,
                "layout_label": sh.layout_label,
                "columns": prev["columns"],
                "column_rules": column_rules,
                "target_plates": target_plates,
                "notes": sh.sheet_notes[:4],
                "has_total_row": sh.summary_rows_found > 0,
                "sample_rows": prev["rows"][:4],
            }
        )

    first = sheet_specs[0]
    first_cols = first["columns"]
    rule_cnt = len(first.get("column_rules") or {})
    plate_cnt = len(first.get("target_plates") or [])
    extra = []
    if rule_cnt:
        extra.append(f"含 {rule_cnt} 条列级取数/口径说明")
    if plate_cnt:
        extra.append(f"含 {plate_cnt} 个目标车牌")
    extra_str = f"（{'，'.join(extra)}）" if extra else ""
    summary = (
        f"包含 {len(sheet_specs)} 个工作表，首选表「{first['sheet_name']}」共 {len(first_cols)} 列{extra_str}："
        + "、".join(first_cols[:8])
        + ("…" if len(first_cols) > 8 else "")
    )
    return {
        "file_name": display_name,
        "kind": "spreadsheet",
        "kind_label": "Excel/CSV 格式模板",
        "summary": summary,
        "inferred_columns": first_cols,
        "sheets": sheet_specs,
        "raw_text": "",
    }


def extract_docx_template(path: Path, display_name: str) -> dict[str, Any]:
    import docx

    doc = docx.Document(str(path))
    paragraphs = [p.text.strip() for p in doc.paragraphs if p.text and p.text.strip()]
    tables_out = []
    for idx, tbl in enumerate(doc.tables[:6], start=1):
        rows = [[cell.text.strip().replace("\n", " ") for cell in row.cells] for row in tbl.rows[:6]]
        rows = [r for r in rows if any(r)]
        if not rows:
            continue
        cols = rows[0]
        tables_out.append(
            {
                "sheet_name": f"Word表格{idx}",
                "columns": cols,
                "notes": [],
                "has_total_row": any(r and ("合计" in r[0] or "总计" in r[0]) for r in rows[-2:]),
                "sample_rows": rows[1:4],
            }
        )

    raw_text = "\n".join(paragraphs)[:4000]
    inferred_cols = tables_out[0]["columns"] if tables_out else []
    summary = f"提取 {len(tables_out)} 个 Word 表格、{len(paragraphs)} 段文本" + (
        f" · 表头：{'、'.join(inferred_cols[:8])}" if inferred_cols else ""
    )
    return {
        "file_name": display_name,
        "kind": "docx",
        "kind_label": "Word 模板文档",
        "summary": summary,
        "inferred_columns": inferred_cols,
        "sheets": tables_out,
        "raw_text": raw_text,
    }


def extract_pdf_template(path: Path, display_name: str) -> dict[str, Any]:
    from pypdf import PdfReader

    reader = PdfReader(str(path))
    chunks = []
    for page in reader.pages[:6]:
        txt = (page.extract_text() or "").strip()
        if txt:
            chunks.append(txt)
    raw_text = "\n\n".join(chunks)[:5000]
    if not raw_text:
        raise ValueError("PDF 中未提取到可选中文本（若为扫描件，请直接截图上传图片）。")

    lines = [ln.strip() for ln in raw_text.splitlines() if ln.strip()]
    return {
        "file_name": display_name,
        "kind": "pdf",
        "kind_label": "PDF 模板文档",
        "summary": f"共 {len(reader.pages)} 页，已提取前 {min(len(reader.pages), 6)} 页共 {len(lines)} 行参考格式文本",
        "inferred_columns": [],
        "sheets": [],
        "raw_text": raw_text,
    }


def extract_text_template(path: Path, display_name: str) -> dict[str, Any]:
    raw_bytes = path.read_bytes()
    text = None
    for enc in ("utf-8-sig", "gb18030", "utf-16"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise ValueError("文本文档编码无法识别。")
    text = text.strip()[:5000]
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    return {
        "file_name": display_name,
        "kind": "text",
        "kind_label": "文本/Markdown 模板",
        "summary": f"已读取 {len(lines)} 行参考模板与口径说明",
        "inferred_columns": [],
        "sheets": [],
        "raw_text": text,
    }


def extract_template_from_file(path: Path, display_name: str | None = None) -> dict[str, Any]:
    name = display_name or path.name
    ext = path.suffix.lower()
    if ext not in ALL_TEMPLATE_EXTS:
        raise ValueError("支持导入的参考格式：Excel(.xlsx)、CSV/TSV、Word(.docx)、PDF(.pdf)、TXT/MD 以及图片/截图(.png/.jpg/.webp/.heic)。")
    if ext in SPREADSHEET_EXTS:
        return extract_spreadsheet_template(path, name)
    if ext in IMAGE_EXTS:
        return extract_image_template(path, name)
    if ext == ".docx":
        return extract_docx_template(path, name)
    if ext == ".pdf":
        return extract_pdf_template(path, name)
    return extract_text_template(path, name)
