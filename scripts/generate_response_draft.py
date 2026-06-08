#!/usr/bin/env python
"""Generate a DOCX response-document draft from bundled tender materials."""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from check_materials import (
    evaluate,
    likely_root_files,
    trace_rows,
    uploaded_material_rows,
)

from extract_materials import (
    extract_materials,
    write_extraction_report,
    write_json,
    write_trace_report,
)


IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff"}
EMBEDDABLE_IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png", ".bmp"}


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_text(cell, text: str, bold: bool = False) -> None:
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if len(text) < 14 else WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(text)
    run.bold = bold
    run.font.name = "宋体"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    run.font.size = Pt(9)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def set_table_borders(table) -> None:
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        tag = "w:" + edge
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), "6")
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), "666666")


def add_table(document: Document, headers: list[str], rows: list[list[str]], widths_cm: list[float] | None = None) -> None:
    table = document.add_table(rows=1, cols=len(headers))
    table.autofit = False
    set_table_borders(table)
    for idx, header in enumerate(headers):
        cell = table.rows[0].cells[idx]
        set_cell_text(cell, header, bold=True)
        set_cell_shading(cell, "D9EAF7")
        if widths_cm:
            cell.width = Cm(widths_cm[idx])
    for row in rows:
        cells = table.add_row().cells
        for idx, value in enumerate(row):
            set_cell_text(cells[idx], value)
            if widths_cm:
                cells[idx].width = Cm(widths_cm[idx])
    document.add_paragraph()


def add_heading(document: Document, text: str, level: int = 1) -> None:
    paragraph = document.add_heading(text, level=level)
    for run in paragraph.runs:
        run.font.name = "黑体"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
        run.font.color.rgb = RGBColor(31, 78, 121)


def add_body_paragraph(document: Document, text: str) -> None:
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.first_line_indent = Cm(0.74)
    paragraph.paragraph_format.line_spacing = 1.25
    run = paragraph.add_run(text)
    run.font.name = "宋体"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    run.font.size = Pt(10.5)


def add_note(document: Document, text: str) -> None:
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.left_indent = Cm(0.4)
    run = paragraph.add_run(text)
    run.font.name = "宋体"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    run.font.size = Pt(9.5)
    run.font.color.rgb = RGBColor(89, 89, 89)


def setup_styles(document: Document) -> None:
    section = document.sections[0]
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.3)
    section.left_margin = Cm(2.6)
    section.right_margin = Cm(2.4)

    normal = document.styles["Normal"]
    normal.font.name = "宋体"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.font.size = Pt(10.5)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.25


def extract_project_info(project_root: Path) -> dict[str, str]:
    info = {
        "项目名称": "",
        "采购编号": "",
        "采购人": "",
        "供应商": "中国石油大学（北京）",
        "日期": dt.date.today().strftime("%Y年%m月%d日"),
    }
    texts = []
    for path in likely_root_files(project_root, "采购文件"):
        if path.suffix.lower() == ".pdf":
            texts.append(extract_pdf_text(path, max_pages=4))
    text = "\n".join(texts)

    name_match = re.search(r"(长庆油田分公司油气工艺研究院[^\n（]*?性能评价)", text)
    if name_match:
        info["项目名称"] = re.sub(r"\s+", "", name_match.group(1))
    code_match = re.search(r"采购编号[:：]\s*([A-Za-z0-9\-]+)", text)
    if code_match:
        info["采购编号"] = code_match.group(1)
    buyer_match = re.search(r"采\s*购\s*人[:：]\s*([^\n]+)", text)
    if buyer_match:
        info["采购人"] = buyer_match.group(1).strip()
    return info


def extract_pdf_text(path: Path, max_pages: int = 4) -> str:
    try:
        from pypdf import PdfReader

        reader = PdfReader(str(path))
        return "\n".join((page.extract_text() or "") for page in reader.pages[:max_pages])
    except Exception:
        return ""


def add_cover(document: Document, info: dict[str, str]) -> None:
    for _ in range(4):
        document.add_paragraph()
    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(f"项目名称：{info['项目名称'] or '（待从采购文件确认）'}")
    run.font.name = "黑体"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
    run.font.size = Pt(16)
    run.bold = True

    subtitle = document.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run("响应文件")
    run.font.name = "黑体"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
    run.font.size = Pt(24)
    run.bold = True

    code = document.add_paragraph()
    code.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = code.add_run(f"（采购编号：{info['采购编号'] or '待确认'}）")
    run.font.name = "宋体"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    run.font.size = Pt(12)

    for _ in range(8):
        document.add_paragraph()
    for label, value in [("供应商", info["供应商"]), ("法定代表人或其授权代表", "（签字）"), ("日期", info["日期"])]:
        p = document.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(f"{label}：   {value}   ")
        run.font.name = "宋体"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
        run.font.size = Pt(12)
    document.add_section(WD_SECTION.NEW_PAGE)


def material_lookup(material_rows: list[tuple[str, str, str, str, str]]) -> dict[str, list[str]]:
    lookup: dict[str, list[str]] = {}
    for file_name, pages, section, _status, note in material_rows:
        lookup.setdefault(section, []).append(f"{file_name}（{pages}页，{note}）")
    return lookup


def section_sources(material_rows: list[tuple[str, str, str, str, str]], keyword: str) -> list[str]:
    return [f"{row[0]}（{row[1]}页）" for row in material_rows if keyword in row[2]]


def records_for_keyword(records: list[dict], keyword: str) -> list[dict]:
    matched = []
    for record in records:
        section = record.get("section", "")
        source = record.get("source", "")
        if keyword in section or keyword in source:
            matched.append(record)
    return matched


def first_record(records: list[dict], keyword: str) -> dict | None:
    matched = records_for_keyword(records, keyword)
    return matched[0] if matched else None


def record_paragraphs(record: dict | None, limit: int = 6) -> list[str]:
    if not record:
        return []
    paragraphs = []
    for paragraph in record.get("paragraphs", []):
        clean = re.sub(r"\s+", " ", paragraph or "").strip()
        if not clean:
            continue
        if len(clean) > 850:
            clean = clean[:847] + "..."
        paragraphs.append(clean)
        if len(paragraphs) >= limit:
            break
    return paragraphs


def table_candidates(records: list[dict], keyword: str, min_confidence: str | None = None) -> list[dict]:
    tables = []
    matched = records_for_keyword(records, keyword)
    matched.sort(key=lambda record: 0 if record.get("suffix") in [".docx", ".doc"] else 1)
    for record in matched:
        for table in record.get("tables", []):
            if min_confidence and table.get("confidence") != min_confidence:
                continue
            table["_source_suffix"] = record.get("suffix", "")
            tables.append(table)
    return tables


def image_attachment_records(records: list[dict], keyword: str) -> list[dict]:
    return [
        record
        for record in records_for_keyword(records, keyword)
        if record.get("suffix", "").lower() in IMAGE_SUFFIXES
    ]


def add_image_attachments(document: Document, records: list[dict], keyword: str, materials_dir: Path, limit: int = 4) -> None:
    images = image_attachment_records(records, keyword)
    if not images:
        return

    rows = []
    for record in images:
        rows.append(
            [
                record.get("source", ""),
                record.get("section", ""),
                record.get("image_size") or "待确认",
                "按目录/文件名推断为本章节证明附件；未 OCR，图片文字需人工复核。",
            ]
        )
    add_note(document, "图片证明附件：以下图片已按目录和文件名归入本章节；仅作证明页/版式附件，不从图片文字自动生成正文。")
    add_table(document, ["图片文件", "拟进入章节", "尺寸", "插入说明"], rows[:limit], [4.0, 4.0, 2.0, 6.0])

    for record in images[:limit]:
        suffix = record.get("suffix", "").lower()
        image_path = materials_dir / record.get("source", "")
        add_note(document, f"图片附件预览：{record.get('source', '')}")
        if suffix not in EMBEDDABLE_IMAGE_SUFFIXES:
            add_note(document, "该图片格式暂不直接嵌入 DOCX；建议转为 JPG/PNG 后作为证明页插入。")
            continue
        if not image_path.exists():
            add_note(document, f"图片文件未找到，需人工复核路径：{image_path}")
            continue
        try:
            paragraph = document.add_paragraph()
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = paragraph.add_run()
            run.add_picture(str(image_path), width=Cm(14.0))
        except Exception as exc:
            add_note(document, f"图片插入失败，需人工复核或转为 PNG/JPG：{exc}")
    if len(images) > limit:
        add_note(document, f"本章节还有 {len(images) - limit} 张图片未在草稿中展开，完整列表见《资料抽取清单.md》。")


def add_extracted_sources(document: Document, records: list[dict], keyword: str) -> None:
    matched = records_for_keyword(records, keyword)
    if not matched:
        add_note(document, "可编辑正文/表格抽取：未发现无盖章非扫描来源；当前仅按资料包引用。")
        return

    rows = []
    table_records = []
    for record in matched:
        editable = record.get("source_use") or ("可编辑" if record.get("editable") else "附件/扫描参考")
        preview = record.get("text_preview", "") or "无可抽取正文"
        if record.get("table_count", 0):
            preview = "已抽取候选表，见下方表格；需人工复核。"
        elif record.get("suffix") in [".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff"]:
            preview = f"图片附件参考；尺寸 {record.get('image_size') or '待确认'}；不 OCR。"
        else:
            preview = short_text(preview, 55)
        rows.append(
            [
                record.get("source", ""),
                editable,
                str(record.get("paragraph_count", 0)),
                str(record.get("table_count", 0)),
                preview,
            ]
        )
        table_records.extend(record.get("tables", [])[:2])
    add_table(document, ["来源文件", "用途", "段落", "表格", "摘要"], rows[:8], [4.0, 2.0, 1.3, 1.3, 7.4])

    for table in table_records[:3]:
        raw_rows = table.get("rows", [])[:8]
        if not raw_rows:
            continue
        max_cols = min(max(len(row) for row in raw_rows), 5)
        normalized = [(row + [""] * max_cols)[:max_cols] for row in raw_rows]
        headers = normalized[0]
        body = normalized[1:] or normalized[:1]
        if len(headers) != max_cols or len(body) == 0:
            continue
        add_note(
            document,
            f"可重建表格预览：{table.get('source', '')} / {table.get('title') or '表格'} / {table.get('confidence', '需人工复核')}"
            + (f" / 第{table.get('page')}页" if table.get("page") else ""),
        )
        add_table(document, headers, body, [16 / max_cols] * max_cols)


def add_table_from_candidate(document: Document, table: dict, max_rows: int = 18) -> None:
    raw_rows = table.get("rows", [])[:max_rows]
    if not raw_rows:
        return
    max_cols = min(max(len(row) for row in raw_rows), 6)
    normalized = [(row + [""] * max_cols)[:max_cols] for row in raw_rows]
    headers = normalized[0]
    body = normalized[1:] or normalized[:1]
    widths = [16 / max_cols] * max_cols
    add_note(
        document,
        f"表格来源：{table.get('source', '')} / {table.get('title') or '候选表'} / {table.get('confidence', '需人工复核')}"
        + (" / Word表格优先" if table.get("_source_suffix") in [".docx", ".doc"] else ""),
    )
    add_table(document, headers, body, widths)


def add_fixed_paragraphs(document: Document, record: dict | None, heading: str, start: str, end_markers: list[str]) -> None:
    add_heading(document, heading)
    add_note(document, "固定格式页：以下内容引用非扫描模板/投标函抽取结果，保留招标方固定格式语义；签字、盖章和关键字段需最终复核。")
    if not record:
        add_note(document, "未发现非扫描固定格式来源，需使用招标方模板或上传对应文件。")
        return
    full = "\n".join(record.get("paragraphs", []))
    if start in full:
        full = full[full.find(start) :]
    end_positions = [full.find(marker) for marker in end_markers if marker in full]
    if end_positions:
        full = full[: min(pos for pos in end_positions if pos > 0)]
    chunks = [x.strip() for x in re.split(r"(?<=。)\s+|(?=\d+\.)", full) if x.strip()]
    for chunk in chunks[:12]:
        add_body_paragraph(document, chunk[:900])


def add_fixed_format(document: Document, info: dict[str, str], material_rows: list[tuple[str, str, str, str, str]], records: list[dict]) -> None:
    fixed_sources = section_sources(material_rows, "响应函") or ["资质/投标函.pdf（待复核）"]
    fixed_record = first_record(records, "投标函")
    add_fixed_paragraphs(document, fixed_record, "一、响应函", "一、响应函", ["二、法定代表人身份证明", "法定代表人身份证明"])
    add_table(
        document,
        ["待复核字段", "抽取/建议来源"],
        [
            ["采购人", info["采购人"] or "采购文件"],
            ["项目名称", info["项目名称"] or "采购文件"],
            ["响应文件有效期", "采购文件/响应模板"],
            ["供应商名称、盖章、签字、日期", "供应商基础信息/签章页"],
        ],
        [5, 10],
    )
    add_note(document, "资料来源：" + "；".join(fixed_sources))

    add_fixed_paragraphs(document, fixed_record, "二、法定代表人身份证明", "二、法定代表人身份证明", ["三、授权委托书", "授权委托书"])
    add_table(
        document,
        ["待复核字段", "抽取/建议来源"],
        [
            ["供应商、单位性质、地址、成立时间、经营期限", "营业执照/事业单位法人证书"],
            ["法定代表人姓名、性别、年龄、职务", "法人身份证明/单位资料"],
            ["身份证正反面", "法人及授权资料"],
            ["盖章、签字、日期", "签章页/响应模板"],
        ],
        [5, 10],
    )
    add_note(document, "资料来源：" + "；".join(section_sources(material_rows, "法定代表人") or fixed_sources))

    add_fixed_paragraphs(document, fixed_record, "三、授权委托书", "三、授权委托书", ["四、联合体协议书", "四、联合体"])
    add_table(
        document,
        ["待复核字段", "抽取/建议来源"],
        [
            ["法定代表人信息", "法人身份证明/单位资料"],
            ["委托代理人姓名、身份证号、电话、邮箱", "授权代表资料"],
            ["授权期限", "采购文件/响应模板"],
            ["双方身份证正反面、签字盖章日期", "法人及授权资料"],
        ],
        [5, 10],
    )
    add_note(document, "资料来源：" + "；".join(section_sources(material_rows, "授权委托书") or fixed_sources))

    add_heading(document, "四、联合体协议书（若不适用可忽略）")
    add_body_paragraph(document, "我单位对本项目作出承诺，本项目无联合体投标。")


def add_deviation_table(document: Document) -> None:
    add_heading(document, "五、商务和技术偏差表")
    rows = [[clause, material, section, "无偏差/待最终核对"] for clause, material, section, _risk in trace_rows()]
    add_table(document, ["采购文件章节及条款", "所需资料", "响应文件章节", "偏差说明"], rows, [5.0, 4.0, 4.2, 3.0])


def add_material_section(
    document: Document,
    title: str,
    intro: str,
    sources: list[str],
    records: list[dict] | None = None,
    keyword: str | None = None,
    materials_dir: Path | None = None,
) -> None:
    add_heading(document, title)
    add_body_paragraph(document, intro)
    if sources:
        add_table(document, ["资料包", "处理方式"], [[src, "作为本章节表格/证明附件来源，需最终人工复核关键页。"] for src in sources], [9, 7])
    else:
        add_note(document, "资料来源：未发现明确资料包，需补充或人工确认。")
    if records is not None:
        add_extracted_sources(document, records, keyword or title)
        if materials_dir is not None:
            add_image_attachments(document, records, keyword or title, materials_dir)
        if keyword in ["企业业绩", "项目组成员", "主要人员简历", "报价"]:
            candidates = table_candidates(records, keyword)
            for table in candidates[:3]:
                add_table_from_candidate(document, table)
        if keyword in ["方案内容", "进度安排"]:
            record = first_record(records, "技术方案")
            for paragraph in record_paragraphs(record, limit=10):
                if keyword == "进度安排" and not any(k in paragraph for k in ["进度", "阶段", "计划", "安排", "2026"]):
                    continue
                add_body_paragraph(document, paragraph)


def add_response_body(
    document: Document,
    material_rows: list[tuple[str, str, str, str, str]],
    records: list[dict],
    materials_dir: Path,
) -> None:
    add_material_section(
        document,
        "六、企业业绩",
        "本章节根据采购文件资格要求和商务评分项编制企业业绩汇总表、近年完成的类似项目情况表，并附合同、发票、发票查验截图等证明材料。",
        section_sources(material_rows, "六、企业业绩"),
        records,
        "企业业绩",
        materials_dir,
    )
    add_material_section(
        document,
        "七、项目组成员",
        "本章节列明项目负责人及团队成员、职务/职称、证书、专业、社保或在职/在读证明，证明人员满足采购文件要求。",
        section_sources(material_rows, "七、项目组成员"),
        records,
        "项目组成员",
        materials_dir,
    )
    add_material_section(
        document,
        "八、主要人员简历表",
        "本章节放置项目负责人和主要研究人员简历，突出相关项目经历、研究基础、论文、奖励及本项目职责。",
        section_sources(material_rows, "八、主要人员简历"),
        records,
        "主要人员简历",
        materials_dir,
    )
    add_heading(document, "九、其它响应文件格式")
    add_material_section(document, "1. 基本情况表及资格审查资料", "放置供应商证照、基本情况、财务资料等。", section_sources(material_rows, "基本情况") + section_sources(material_rows, "财务"), records, "基本情况", materials_dir)
    add_material_section(document, "2. 信誉要求", "放置全国企业信用信息公示系统、信用中国、中国执行信息公开网等查询结果或无失信证明。", section_sources(material_rows, "信誉要求"), records, "信誉要求", materials_dir)
    add_material_section(document, "3. 报价", "放置开标一览表、分项报价表、服务期限和报价口径。", section_sources(material_rows, "报价"), records, "报价", materials_dir)
    add_material_section(document, "4. 响应文件有效期", "根据采购文件和响应函填写响应文件有效期。", [], records, "响应文件有效期", materials_dir)
    add_material_section(document, "5. 国家重点实验室", "放置国家级或省部级重点实验室审批、认证或证明材料。", section_sources(material_rows, "国家重点实验室"), records, "实验室", materials_dir)

    add_heading(document, "7 技术部分")
    add_material_section(document, "7.1 科研奖励", "列明与采购主题相关的省部级及以上或厅局级科技奖励，并附证明。", section_sources(material_rows, "科研奖励"), records, "科研奖励", materials_dir)
    add_material_section(document, "7.2 发表论文", "列明与采购主题相关的SCI、SPE或中文核心论文，并附全文、检索证明、封面目录等。", section_sources(material_rows, "发表论文"), records, "发表论文", materials_dir)
    add_material_section(document, "7.3 实验设备", "列明X射线衍射仪、扫描电子显微镜、高温高压流变仪、岩心驱替、核磁共振等设备能力，并附照片、铭牌、资产证明。", section_sources(material_rows, "实验设备"), records, "实验设备", materials_dir)
    add_material_section(document, "7.4 方案内容", "围绕采购范围逐条展开研究目标、研究内容、技术路线、实验设计、考核指标与成果交付。", section_sources(material_rows, "方案内容"), records, "方案内容", materials_dir)
    add_material_section(document, "7.5 进度安排", "按照服务期限设置分阶段研究内容、目标和负责人。", section_sources(material_rows, "进度安排"), records, "进度安排", materials_dir)


def display_note(note: str, project_root: Path, materials_dir: Path) -> str:
    text = note
    for root in (materials_dir, project_root):
        root_text = str(root)
        text = text.replace(root_text + "\\", "")
        text = text.replace(root_text + "/", "")
        text = text.replace(root_text, "")
    text = text.replace("\\", "/")
    return text if len(text) <= 90 else text[:87] + "..."


def short_text(text: str, limit: int = 34) -> str:
    clean = re.sub(r"\s+", "", text or "")
    return clean if len(clean) <= limit else clean[: limit - 1] + "…"


def add_mapping_appendix(
    document: Document,
    material_rows: list[tuple[str, str, str, str, str]],
    items,
    project_root: Path,
    materials_dir: Path,
) -> None:
    add_heading(document, "附：资料包映射与待复核清单")
    add_table(document, ["文件", "页数", "拟进入章节", "状态", "说明"], [list(row) for row in material_rows], [4.2, 1.2, 5.0, 2.0, 6.0])
    unresolved = [
        [
            i.severity,
            i.category,
            short_text(i.requirement, 30),
            i.status,
            short_text(display_note(i.note, project_root, materials_dir), 38),
        ]
        for i in items
        if i.status != "已具备"
    ]
    if unresolved:
        add_heading(document, "待复核清单（紧凑预览）", level=2)
        add_note(document, "完整缺失原因和来源追溯见《成稿追溯表.md》；本处仅保留成稿复核要点。")
    for severity, category, requirement, status, note in unresolved:
        add_note(document, f"{severity}｜{category}｜{status}｜{requirement}｜{note}")


def build_docx(project_root: Path, materials_dir: Path, out: Path, json_out: Path, report_out: Path, trace_out: Path) -> None:
    info = extract_project_info(project_root)
    items = evaluate(project_root, materials_dir)
    material_rows = uploaded_material_rows(materials_dir)
    extracted = extract_materials(materials_dir)
    write_json(extracted, json_out)
    write_extraction_report(extracted, report_out)
    write_trace_report(project_root, materials_dir, extracted, trace_out)
    records = json.loads(json_out.read_text(encoding="utf-8"))

    document = Document()
    setup_styles(document)
    add_cover(document, info)
    add_fixed_format(document, info, material_rows, records)
    add_deviation_table(document)
    add_response_body(document, material_rows, records, materials_dir)
    add_mapping_appendix(document, material_rows, items, project_root, materials_dir)
    document.save(out)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--project-root", default=".", help="Project folder containing tender files.")
    parser.add_argument("--materials-dir", default="投标资料非扫描版本", help="Primary editable material package folder.")
    parser.add_argument("--reference-materials-dir", default="投标资料", help="Scanned/stamped reference material folder. Reserved for reports and manual review.")
    parser.add_argument("--out", default="响应文件草稿骨架.docx", help="Output DOCX path.")
    parser.add_argument("--json-out", default="资料抽取结果.json", help="Extraction JSON output.")
    parser.add_argument("--extract-report", default="资料抽取清单.md", help="Extraction Markdown report.")
    parser.add_argument("--trace-report", default="成稿追溯表.md", help="Trace Markdown report.")
    args = parser.parse_args()

    project_root = Path(args.project_root).resolve()
    materials_dir = (project_root / args.materials_dir).resolve()
    out = Path(args.out)
    if not out.is_absolute():
        out = project_root / out
    json_out = Path(args.json_out)
    if not json_out.is_absolute():
        json_out = project_root / json_out
    extract_report = Path(args.extract_report)
    if not extract_report.is_absolute():
        extract_report = project_root / extract_report
    trace_report = Path(args.trace_report)
    if not trace_report.is_absolute():
        trace_report = project_root / trace_report
    build_docx(project_root, materials_dir, out, json_out, extract_report, trace_report)
    print(f"Wrote {out}")
    print(f"Wrote {json_out}")
    print(f"Wrote {extract_report}")
    print(f"Wrote {trace_report}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
