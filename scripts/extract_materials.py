#!/usr/bin/env python
"""Extract editable content and source traces from tender material packages."""

from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import re
import shutil
import subprocess
import time
import uuid
from dataclasses import asdict, dataclass
from pathlib import Path

from check_materials import BUNDLED_MATERIAL_RULES, evaluate, trace_rows, uploaded_material_rows


DOCUMENT_SUFFIXES = {".docx", ".doc", ".pdf"}
IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff"}
SUPPORTED_SUFFIXES = DOCUMENT_SUFFIXES | IMAGE_SUFFIXES
TEXT_MIN_FOR_EDITABLE_PDF = 120
WORKSPACE_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_SOFFICE = WORKSPACE_ROOT / "tools" / "LibreOfficePortable" / "App" / "libreoffice" / "program" / "soffice.exe"
DEFAULT_WRITER = WORKSPACE_ROOT / "tools" / "LibreOfficePortable" / "LibreOfficeWriterPortable.exe"
DEFAULT_CONVERT_ROOT = WORKSPACE_ROOT / "tools" / "doc_convert_work"


@dataclass
class ExtractedTable:
    source: str
    table_index: int
    page: int | None
    rows: list[list[str]]
    title: str = ""
    confidence: str = "需人工复核"


@dataclass
class ExtractedRecord:
    source: str
    suffix: str
    file_type: str
    section: str
    role: str
    editable: bool
    scanned_or_image: bool
    page_count: int | None
    image_size: str
    paragraph_count: int
    table_count: int
    source_use: str
    extraction_quality: str
    processing_method: str
    is_body_source: bool
    is_proof_attachment: bool
    converted_from: str
    conversion_work_dir: str
    text_preview: str
    paragraphs: list[str]
    tables: list[ExtractedTable]


def rel(path: Path, root: Path) -> str:
    try:
        return str(path.relative_to(root)).replace("\\", "/")
    except ValueError:
        return str(path).replace("\\", "/")


def normalize_text(text: str) -> str:
    text = (text or "").replace("\u3000", " ")
    text = re.sub(r"\s+", " ", text).strip()
    return text


def useful_text_len(text: str) -> int:
    compact = re.sub(r"\s+", "", text or "")
    compact = re.sub(r"^\d+$", "", compact)
    return len(compact)


def clean_pdf_lines(text: str) -> list[str]:
    lines = []
    for raw in (text or "").splitlines():
        line = normalize_text(raw)
        if not line:
            continue
        if re.fullmatch(r"\d{1,4}", line):
            continue
        lines.append(line)
    return lines


def classify_source(path: Path, materials_dir: Path) -> tuple[str, str]:
    relative = rel(path, materials_dir)
    folder = path.parent.name
    name = path.stem
    for folder_hint, file_hint, section, role in BUNDLED_MATERIAL_RULES:
        if folder_hint and folder_hint not in relative:
            continue
        if file_hint and file_hint not in name:
            continue
        return section, role
    if folder:
        return folder, "未匹配到固定规则，按资料包目录归类"
    return "待人工归类", "未匹配到固定规则"


def file_type_for_suffix(suffix: str) -> str:
    if suffix == ".pdf":
        return "PDF"
    if suffix == ".docx":
        return "Word DOCX"
    if suffix == ".doc":
        return "Word DOC"
    if suffix in IMAGE_SUFFIXES:
        return "图片"
    return suffix.upper().lstrip(".") or "未知"


def read_docx(path: Path) -> tuple[list[str], list[ExtractedTable]]:
    from docx import Document

    doc = Document(path)
    paragraphs = [normalize_text(p.text) for p in doc.paragraphs if normalize_text(p.text)]
    tables: list[ExtractedTable] = []
    for idx, table in enumerate(doc.tables, 1):
        rows = []
        for row in table.rows:
            cells = [normalize_text(cell.text) for cell in row.cells]
            if any(cells):
                rows.append(cells)
        if rows:
            tables.append(ExtractedTable(source="", table_index=idx, page=None, rows=rows))
    return paragraphs, tables


def convert_doc_to_docx(path: Path, work_root: Path = DEFAULT_CONVERT_ROOT) -> tuple[Path | None, Path, str]:
    """Convert old .doc to .docx with portable LibreOffice, retaining the work dir."""
    work_dir = work_root / ("convert_" + uuid.uuid4().hex[:10])
    in_dir = work_dir / "input"
    out_dir = work_dir / "output"
    in_dir.mkdir(parents=True, exist_ok=True)
    out_dir.mkdir(parents=True, exist_ok=True)
    local_doc = in_dir / ("input" + path.suffix.lower())
    shutil.copy2(path, local_doc)

    convert_tools = [tool for tool in [DEFAULT_WRITER, DEFAULT_SOFFICE] if tool.exists()]
    if not convert_tools:
        return None, work_dir, f"未找到便携 LibreOffice：{DEFAULT_WRITER} / {DEFAULT_SOFFICE}"

    env = os.environ.copy()
    if DEFAULT_SOFFICE.exists():
        env["PATH"] = str(DEFAULT_SOFFICE.parent) + os.pathsep + env.get("PATH", "")

    last_message = ""
    for tool in convert_tools:
        cmd = [
            str(tool),
            "--headless",
            "--norestore",
            "--convert-to",
            "docx",
            "--outdir",
            str(out_dir),
            str(local_doc),
        ]
        proc = subprocess.run(cmd, env=env, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        last_message = (proc.stdout + "\n" + proc.stderr).strip() or f"{tool.name} 未返回转换信息"
        for _ in range(75):
            docx_files = sorted(out_dir.glob("*.docx"))
            if docx_files and docx_files[0].stat().st_size > 0:
                return docx_files[0], work_dir, f"由 DOC 转换抽取（{tool.name}）"
            time.sleep(1)

    return None, work_dir, "LibreOffice 未生成 DOCX：" + last_message


def read_image(path: Path) -> tuple[list[str], str]:
    try:
        from PIL import Image

        with Image.open(path) as image:
            width, height = image.size
            mode = image.mode
        return [f"图片附件：{path.name}，尺寸 {width}x{height}，模式 {mode}。未进行 OCR，需人工复核图片文字。"], f"{width}x{height}"
    except Exception as exc:
        return [f"图片附件：{path.name}。图片信息读取失败：{exc}"], ""


def split_table_like_lines(text: str) -> list[list[str]]:
    rows = []
    for line in clean_pdf_lines(text):
        if not line or len(line) < 6:
            continue
        cells = [c.strip() for c in re.split(r"\s{2,}|\t|\|", line) if c.strip()]
        if len(cells) >= 2:
            rows.append(cells)
    if len(rows) >= 2:
        return rows[:30]
    return []


def parse_quotation_tables(text: str, source: str) -> list[ExtractedTable]:
    lines = clean_pdf_lines(text)
    tables: list[ExtractedTable] = []
    overview = []
    full = "\n".join(lines)
    price = re.search(r"响应报价\s*([0-9.]+\s*万元)", full)
    service = re.search(r"服务期限\s*(自合同签订之日起至\s*[0-9]{4}年\s*[0-9]{1,2}月\s*[0-9]{1,2}日)", full)
    if price:
        overview.append(["响应报价", price.group(1).replace(" ", "")])
    if service:
        overview.append(["服务期限", service.group(1).replace(" ", "")])
    if overview:
        tables.append(ExtractedTable(source=source, table_index=1, page=1, title="开标一览表", rows=[["开标要求", "开标内容"], *overview], confidence="高"))

    item_rows = [["序号", "项目内容", "数量", "单价/元", "总价/万元"]]
    for line in lines:
        match = re.match(r"^(\d{1,2})\s+(.+?)\s+(\d+)\s+([0-9.]+)\s+([0-9.]+)\s*$", line)
        if match:
            item_rows.append([match.group(1), match.group(2), match.group(3), match.group(4), match.group(5)])
    if len(item_rows) > 1:
        tables.append(ExtractedTable(source=source, table_index=len(tables) + 1, page=1, title="分项报价表", rows=item_rows, confidence="高"))
    return tables


def parse_fixed_format_tables(text: str, source: str) -> list[ExtractedTable]:
    lines = clean_pdf_lines(text)
    tables: list[ExtractedTable] = []
    full = "\n".join(lines)
    if "响应函" in full:
        rows = [["字段", "抽取内容"]]
        buyer = re.search(r"致[:：]\s*([^\n]+)", full)
        validity = re.search(r"有效期为[^0-9]*(\d+\s*日历日)", full)
        supplier = re.search(r"供应商[:：]\s*([^\n（]+)", full)
        date = re.search(r"日期[:：]\s*([0-9]{4}年\s*[0-9]{1,2}月\s*[0-9]{1,2}日)", full)
        for label, match in [("采购人", buyer), ("响应文件有效期", validity), ("供应商", supplier), ("日期", date)]:
            if match:
                rows.append([label, normalize_text(match.group(1))])
        tables.append(ExtractedTable(source=source, table_index=1, page=1, title="响应函字段", rows=rows, confidence="高" if len(rows) > 2 else "需人工复核"))
    return tables


def parse_performance_tables(text: str, source: str) -> list[ExtractedTable]:
    lines = clean_pdf_lines(text)
    rows = [["序号", "项目名称", "合同金额/万元", "结算金额/万元", "发票号码", "发票金额/万元", "备注"]]
    current: list[str] = []
    expected_no = 1
    for line in lines:
        row_start = re.match(r"^(\d{1,2})\s+", line)
        if row_start and int(row_start.group(1)) == expected_no:
            if current:
                rows.append(parse_performance_row(" ".join(current)))
            current = [line]
            expected_no += 1
        elif current:
            current.append(line)
    if current:
        rows.append(parse_performance_row(" ".join(current)))
    rows = [row for row in rows if row and row[0]]
    if len(rows) > 1:
        return [ExtractedTable(source=source, table_index=1, page=1, title="企业业绩汇总表候选", rows=rows[:12], confidence="需人工复核")]
    return []


def parse_performance_row(text: str) -> list[str]:
    text = normalize_text(text)
    num_match = re.match(r"^(\d+)\s+(.+)$", text)
    if not num_match:
        return ["", text, "", "", "", "", ""]
    num = num_match.group(1)
    rest = num_match.group(2)
    invoices = re.findall(r"\b\d{18,22}\b", rest)
    number_matches = []
    for m in re.finditer(r"(?<!\d)(\d+(?:\.\d+)?)(?!\d)", rest):
        value = float(m.group(1))
        before = rest[m.start() - 1] if m.start() > 0 else ""
        if 1900 <= value <= 2099:
            continue
        if before and re.match(r"[A-Za-z]", before):
            continue
        number_matches.append(m)
    money_values = [m.group(1) for m in number_matches if len(m.group(1)) < 10]
    first_money = number_matches[0].start() if number_matches else len(rest)
    project = normalize_text(rest[:first_money])
    contract = money_values[0] if len(money_values) > 0 else ""
    settlement = money_values[1] if len(money_values) > 1 else ""
    invoice_amount = money_values[-1] if len(money_values) > 2 else ""
    note = "需确认合同、发票、查验截图齐全"
    return [num, project, contract, settlement, "、".join(invoices[:3]), invoice_amount, note]


def parse_personnel_tables(text: str, source: str) -> list[ExtractedTable]:
    compact = re.sub(r"\s+", "", text or "")
    rows = [["职务", "姓名", "职称", "证书名称", "级别", "证号", "专业/养老保险", "备注"]]
    pattern = re.compile(
        r"(项目负责人|团队成员)([\u4e00-\u9fa5]{2,4}?)(副教授|副研究员|高级工程师|教授|研究员|工程师)"
        r"(资格证)(副高级|高级|中级)?([0-9]{6,9})?(.{0,22}?已缴纳)"
    )
    seen = set()
    for match in pattern.finditer(compact):
        role, name, title, cert, level, cert_no, tail = match.groups()
        key = (role, name, title)
        if key in seen:
            continue
        seen.add(key)
        rows.append([role, name, title, cert, level or "", cert_no or "", tail, "需核对职称/学历/在职或在读证明"])
        if len(rows) >= 12:
            break
    if len(rows) > 1:
        return [ExtractedTable(source=source, table_index=1, page=1, title="项目组成员表候选", rows=rows, confidence="需人工复核")]
    return []


def parse_resume_tables(text: str, source: str) -> list[ExtractedTable]:
    compact = normalize_text(text)
    fields = ["姓名", "年龄", "学历", "职称", "职务", "拟在本项目任职", "毕业学校"]
    rows = [["字段", "抽取内容"]]
    for idx, field in enumerate(fields):
        next_fields = fields[idx + 1 :]
        end = "|".join(re.escape(x) for x in next_fields)
        pattern = rf"{re.escape(field)}\s*(.+?)(?={end}|$)" if end else rf"{re.escape(field)}\s*(.+)$"
        match = re.search(pattern, compact)
        if match:
            value = normalize_text(match.group(1))[:120]
            rows.append([field, value])
    if len(rows) > 2:
        return [ExtractedTable(source=source, table_index=1, page=1, title="主要人员简历字段候选", rows=rows, confidence="需人工复核")]
    return []


def parse_known_tables(path: Path, text: str, source: str) -> list[ExtractedTable]:
    relative = source
    if "报价" in relative:
        return parse_quotation_tables(text, source)
    if "投标函" in relative:
        return parse_fixed_format_tables(text, source)
    if "业绩" in relative:
        return parse_performance_tables(text, source)
    if "项目组成员" in relative or "人员要求" in relative:
        return parse_personnel_tables(text, source)
    if "主要人员简历" in relative or "简历" in relative:
        return parse_resume_tables(text, source)
    return []


def read_pdf(path: Path, source: str) -> tuple[list[str], list[ExtractedTable], int | None, bool, int]:
    from pypdf import PdfReader

    reader = PdfReader(str(path))
    paragraphs: list[str] = []
    tables: list[ExtractedTable] = []
    text_lengths: list[int] = []
    all_text: list[str] = []
    for page_index, page in enumerate(reader.pages, 1):
        try:
            text = page.extract_text() or ""
        except Exception:
            text = ""
        text_lengths.append(useful_text_len(text))
        all_text.append(text)
        lines = clean_pdf_lines(text)
        chunks = []
        if lines:
            chunks = [normalize_text(" ".join(lines))]
        paragraphs.extend(chunks[:40])
        rows = split_table_like_lines(text)
        if rows:
            tables.append(ExtractedTable(source=source, table_index=len(tables) + 1, page=page_index, rows=rows, title="类表格行", confidence="需人工复核"))
    full_text = "\n".join(all_text)
    known_tables = parse_known_tables(path, full_text, source)
    if known_tables:
        tables = known_tables + tables
    total_len = sum(text_lengths)
    scanned = total_len < TEXT_MIN_FOR_EDITABLE_PDF
    return paragraphs, tables, len(reader.pages), scanned, total_len


def extract_one(path: Path, materials_dir: Path) -> ExtractedRecord:
    section, role = classify_source(path, materials_dir)
    suffix = path.suffix.lower()
    source = rel(path, materials_dir)
    paragraphs: list[str] = []
    tables: list[ExtractedTable] = []
    page_count: int | None = None
    image_size = ""
    scanned = False
    total_text_len = 0
    processing_method = ""
    converted_from = ""
    conversion_work_dir = ""

    try:
        if suffix == ".docx":
            paragraphs, tables = read_docx(path)
            total_text_len = sum(useful_text_len(p) for p in paragraphs)
            processing_method = "直接抽取 DOCX 段落和 Word 表格"
        elif suffix == ".doc":
            converted, work_dir, message = convert_doc_to_docx(path)
            converted_from = source
            conversion_work_dir = str(work_dir)
            processing_method = message
            if converted:
                paragraphs, tables = read_docx(converted)
                total_text_len = sum(useful_text_len(p) for p in paragraphs)
            else:
                paragraphs = [f"DOC 转换失败：{message}"]
                scanned = True
        elif suffix == ".pdf":
            paragraphs, tables, page_count, scanned, total_text_len = read_pdf(path, source)
            processing_method = "抽取 PDF 文本和候选表" if total_text_len >= TEXT_MIN_FOR_EDITABLE_PDF else "PDF 文本不足，作为证明附件/版式参考"
        elif suffix in IMAGE_SUFFIXES:
            paragraphs, image_size = read_image(path)
            scanned = True
            processing_method = "识别图片文件和尺寸；不 OCR，作为证明附件/版式参考"
        else:
            scanned = True
            processing_method = "不支持的文件类型"
    except Exception as exc:
        paragraphs = [f"抽取失败：{exc}"]
        scanned = True
        processing_method = f"抽取失败：{exc}"

    for table in tables:
        table.source = source
    preview = normalize_text(" ".join(paragraphs[:3]))
    if len(preview) > 220:
        preview = preview[:217] + "..."
    editable = suffix in {".docx", ".doc"} and total_text_len > 0 or (suffix == ".pdf" and total_text_len >= TEXT_MIN_FOR_EDITABLE_PDF)
    if editable and any(table.confidence == "高" for table in tables):
        source_use = "正文来源/表格重建"
        extraction_quality = "较高"
    elif editable:
        source_use = "正文来源/需人工复核"
        extraction_quality = "中等"
    elif suffix in IMAGE_SUFFIXES:
        source_use = "证明附件来源/图片参考"
        extraction_quality = "低"
    else:
        source_use = "证明附件来源/版式参考"
        extraction_quality = "低"
    is_body_source = source_use.startswith("正文来源")
    is_proof_attachment = "证明附件" in source_use or scanned
    return ExtractedRecord(
        source=source,
        suffix=suffix,
        file_type=file_type_for_suffix(suffix),
        section=section,
        role=role,
        editable=editable,
        scanned_or_image=scanned,
        page_count=page_count,
        image_size=image_size,
        paragraph_count=len(paragraphs),
        table_count=len(tables),
        source_use=source_use,
        extraction_quality=extraction_quality,
        processing_method=processing_method,
        is_body_source=is_body_source,
        is_proof_attachment=is_proof_attachment,
        converted_from=converted_from,
        conversion_work_dir=conversion_work_dir.replace("\\", "/"),
        text_preview=preview,
        paragraphs=paragraphs[:80],
        tables=tables[:12],
    )


def extract_materials(materials_dir: Path) -> list[ExtractedRecord]:
    if not materials_dir.exists():
        return []
    files = [p for p in materials_dir.rglob("*") if p.is_file() and p.suffix.lower() in SUPPORTED_SUFFIXES]
    return [extract_one(path, materials_dir) for path in sorted(files, key=lambda p: str(p))]


def write_json(records: list[ExtractedRecord], out: Path) -> None:
    out.write_text(
        json.dumps([asdict(record) for record in records], ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def write_extraction_report(records: list[ExtractedRecord], out: Path) -> None:
    lines = [
        "# 资料抽取清单",
        "",
        f"生成时间：{dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        "",
        "说明：以非扫描资料为正文来源；旧扫描件只作证明附件、盖章页或版式参考，不强制 OCR。表格候选仍需人工复核。",
        "",
        "| 文件 | 文件类型 | 拟进入章节 | 处理方式 | 是否正文来源 | 是否证明附件 | 质量 | 页数/尺寸 | 段落 | 表格 | 摘要 |",
        "|---|---|---|---|---|---|---|---|---:|---:|---|",
    ]
    for record in records:
        lines.append(
            "| {source} | {file_type} | {section} | {method} | {body} | {proof} | {quality} | {pages} | {paras} | {tables} | {preview} |".format(
                source=record.source,
                file_type=record.file_type,
                section=record.section,
                method=record.processing_method.replace("|", "｜"),
                body="是" if record.is_body_source else "否",
                proof="是" if record.is_proof_attachment else "否",
                quality=record.extraction_quality,
                pages=record.page_count or record.image_size or "",
                paras=record.paragraph_count,
                tables=record.table_count,
                preview=record.text_preview.replace("|", "｜"),
            )
        )
    lines.extend(["", "## 可重建表格预览", ""])
    for record in records:
        for table in record.tables[:3]:
            title = f" / {table.title}" if table.title else ""
            lines.append(f"### {record.source} / 表格 {table.table_index}{title}" + (f" / 第 {table.page} 页" if table.page else "") + f" / {table.confidence}")
            for row in table.rows[:8]:
                lines.append("- " + " | ".join(cell.replace("\n", " ") for cell in row[:8]))
            lines.append("")
    out.write_text("\n".join(lines), encoding="utf-8")


def write_trace_report(project_root: Path, materials_dir: Path, records: list[ExtractedRecord], out: Path) -> None:
    items = evaluate(project_root, materials_dir)
    material_rows = uploaded_material_rows(materials_dir)
    by_section: dict[str, list[str]] = {}
    for row in material_rows:
        by_section.setdefault(row[2], []).append(row[0])
    for record in records:
        by_section.setdefault(record.section, []).append(record.source)

    lines = [
        "# 成稿追溯表",
        "",
        f"生成时间：{dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        "",
        "| 采购文件条款/评分点 | 所需资料 | 响应章节 | 来源文件 | 当前状态 |",
        "|---|---|---|---|---|",
    ]
    for clause, material, section, risk in trace_rows():
        sources = []
        for key, files in by_section.items():
            if section in key or key in section or material in key:
                sources.extend(files)
        if not sources:
            sources = [item.note for item in items if item.category in material and item.status != "已具备"][:2]
        clean_sources = []
        for source in sources:
            text = str(source)
            text = text.replace(str(materials_dir) + "\\", "")
            text = text.replace(str(materials_dir) + "/", "")
            text = text.replace(str(project_root) + "\\", "")
            text = text.replace(str(project_root) + "/", "")
            text = text.replace("\\", "/")
            if text not in clean_sources:
                clean_sources.append(text)
        status = "已映射" if sources else risk
        lines.append(
            f"| {clause} | {material} | {section} | {'；'.join(clean_sources[:4]) or '未发现'} | {status} |"
        )
    lines.extend(["", "## 缺失与复核项", "", "| 等级 | 类别 | 要求 | 状态 | 说明 |", "|---|---|---|---|---|"])
    for item in items:
        if item.status != "已具备":
            note = item.note.replace(str(project_root), "").replace("\\", "/")
            lines.append(f"| {item.severity} | {item.category} | {item.requirement} | {item.status} | {note} |")
    out.write_text("\n".join(lines), encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--project-root", default=".", help="Project folder containing tender files.")
    parser.add_argument("--materials-dir", default="投标资料非扫描版本", help="Primary editable material package folder.")
    parser.add_argument("--reference-materials-dir", default="投标资料", help="Scanned/stamped reference material folder. Reserved for manual review.")
    parser.add_argument("--json-out", default="资料抽取结果.json", help="JSON extraction output.")
    parser.add_argument("--report-out", default="资料抽取清单.md", help="Markdown extraction report.")
    parser.add_argument("--trace-out", default="成稿追溯表.md", help="Markdown trace report.")
    args = parser.parse_args()

    project_root = Path(args.project_root).resolve()
    materials_dir = (project_root / args.materials_dir).resolve()
    records = extract_materials(materials_dir)
    write_json(records, project_root / args.json_out)
    write_extraction_report(records, project_root / args.report_out)
    write_trace_report(project_root, materials_dir, records, project_root / args.trace_out)
    print(f"Extracted {len(records)} files")
    print(f"Wrote {project_root / args.json_out}")
    print(f"Wrote {project_root / args.report_out}")
    print(f"Wrote {project_root / args.trace_out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
