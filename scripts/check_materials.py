#!/usr/bin/env python
"""Audit and map a Chinese tender material package for response drafting."""

from __future__ import annotations

import argparse
import datetime as dt
import re
from dataclasses import dataclass
from pathlib import Path


SEVERITY_FATAL = "会导致废标"
SEVERITY_SCORE = "影响得分"
SEVERITY_DRAFT = "用于完善正文"


@dataclass
class CheckItem:
    severity: str
    category: str
    requirement: str
    evidence: str
    status: str
    note: str


CATEGORY_ALIASES = {
    "采购文件": ["采购文件", "谈判文件", "招标文件", "询比文件"],
    "响应模板": ["响应模板", "响应文件格式", "投标文件格式", "附件模板"],
    "供应商基础信息": ["供应商基础信息", "基础信息", "基本情况"],
    "法人及授权": ["法人及授权", "法定代表人", "授权委托"],
    "资质信誉": ["资质信誉", "资质", "信誉", "信用"],
    "企业业绩": ["企业业绩", "业绩要求", "业绩", "类似项目"],
    "项目组成员": ["项目组成员", "项目组成员信息", "项目团队", "成员信息", "人员"],
    "主要人员简历": ["主要人员简历", "简历"],
    "科研奖励": ["科研奖励", "奖励", "获奖"],
    "发表论文": ["发表论文", "论文", "文章"],
    "实验设备": ["实验设备", "设备", "仪器"],
    "报价": ["报价", "开标一览表", "分项报价"],
    "技术方案素材": ["技术方案素材", "技术方案", "方案", "方案素材", "研究基础"],
    "实验室综合实力": ["实验室综合实力", "重点实验室", "实验室"],
}


FILE_HINTS = {
    "采购文件": ["采购", "谈判", "招标", "询比"],
    "响应模板": ["响应文件格式", "投标文件格式", "附件", "模板"],
    "供应商基础信息": ["营业执照", "事业单位法人证书", "法人证书", "基本情况"],
    "法人及授权": ["身份证", "授权", "法定代表人", "委托"],
    "资质信誉": ["信用中国", "信用", "执行信息", "失信", "公示系统", "资质"],
    "企业业绩": ["合同", "任务书", "发票", "查验", "业绩", "项目团队研究业绩"],
    "项目组成员": ["在职", "在读", "社保", "劳动合同", "身份证", "成员"],
    "主要人员简历": ["简历", "职称", "学历", "学信网", "验证报告"],
    "科研奖励": ["奖励", "获奖", "科技进步", "证书"],
    "发表论文": ["论文", "SCI", "SPE", "核心", "检索", "目录", "封面"],
    "实验设备": ["设备", "仪器", "铭牌", "资产", "发票", "照片"],
    "报价": ["报价", "开标一览表", "分项报价", "税率"],
    "技术方案素材": ["方案", "技术路线", "研究基础", "实验", "进度", "质量控制"],
    "实验室综合实力": ["实验室", "重点实验室", "国家重点实验室"],
}


REQUIREMENTS = [
    (SEVERITY_FATAL, "采购文件", "采购文件/谈判文件，用于提取资格、评分、报价和技术标准", "采购文件或项目根目录中的采购文件PDF"),
    (SEVERITY_FATAL, "响应模板", "招标方响应文件格式模板", "响应文件格式、投标文件格式或附件模板"),
    (SEVERITY_FATAL, "供应商基础信息", "营业执照或事业单位法人证书", "证书影印件"),
    (SEVERITY_FATAL, "法人及授权", "法定代表人身份证明；如委托投标，还需授权委托信息和身份证", "法人/授权代表身份证正反面及授权信息"),
    (SEVERITY_FATAL, "资质信誉", "全国企业信用信息公示系统、信用中国、中国执行信息公开网截图", "三网查询截图或事业单位无查询结果截图"),
    (SEVERITY_FATAL, "企业业绩", "满足资格要求的至少一项类似业绩", "合同/任务书、金额页、签字页、发票、发票查验截图"),
    (SEVERITY_FATAL, "项目组成员", "不少于采购文件要求数量的项目人员及本单位在岗/在读证明", "身份证、在职证明/劳动合同社保/在读证明"),
    (SEVERITY_FATAL, "报价", "总报价、服务期限、分项报价及含税/不含税口径", "开标一览表、分项报价表"),
    (SEVERITY_SCORE, "企业业绩", "资格以外的额外类似业绩，且能体现项目负责人或团队成员姓名", "额外业绩证明材料"),
    (SEVERITY_SCORE, "实验室综合实力", "国家级或省部级重点实验室证明", "审批文件、认证证书或其他证明材料"),
    (SEVERITY_SCORE, "主要人员简历", "项目负责人职称证明", "职称证书、人事部门证明或红头文件"),
    (SEVERITY_SCORE, "项目组成员", "团队成员职称、学历、学信网或学历验证材料", "职称/学历/学信网截图"),
    (SEVERITY_SCORE, "科研奖励", "与采购主题相关的省部级/厅局级科研奖励", "获奖证书或证明文件"),
    (SEVERITY_SCORE, "发表论文", "与采购主题相关的SCI/SPE/中文核心论文", "论文全文、检索证明、封面、目录"),
    (SEVERITY_SCORE, "实验设备", "评分要求的测试分析类设备证明", "设备照片、铭牌、购置发票或资产证明"),
    (SEVERITY_SCORE, "技术方案素材", "技术方案和进度安排需逐条响应采购范围、工作量和考核指标", "研究基础、技术路线、实验设计、进度与人员分工"),
    (SEVERITY_DRAFT, "技术方案素材", "项目背景、技术难点、质量控制、风险控制、验收成果素材", "可用于完善正文的研究资料"),
]


ASSEMBLY_SECTIONS = [
    ("1", "封面", "项目名称、采购编号、供应商、签字盖章栏、日期", "采购文件；响应模板；供应商基础信息"),
    ("2", "一、响应函", "响应承诺、有效期、合同接受、真实性承诺", "响应模板；资质/投标函"),
    ("3", "二、法定代表人身份证明", "单位性质、地址、成立时间、法人信息", "响应模板；法人及授权"),
    ("4", "三、授权委托书", "授权代表、授权期限、身份证明", "响应模板；法人及授权"),
    ("5", "四、联合体协议书/声明", "无联合体承诺或联合体协议", "采购文件；响应模板"),
    ("6", "五、商务和技术偏差表", "采购条款、响应章节、偏差说明", "采购文件第三章/第五章；成稿章节索引"),
    ("7", "六、企业业绩", "业绩汇总表、类似项目情况表、合同/发票/查验截图", "业绩要求/；企业业绩/"),
    ("8", "七、项目组成员", "成员表、职称学历、在职/在读证明", "项目组成员信息/；项目组成员/"),
    ("9", "八、主要人员简历表", "项目负责人和主要人员简历", "主要人员简历/"),
    ("10", "九、其它响应文件格式", "基本情况、证照、信誉、财务、报价、有效期、重点实验室", "资质/；报价/；实验室综合实力/"),
    ("11", "7 技术部分", "科研奖励、论文、实验设备、技术方案、进度安排", "科研奖励/；发表论文/；实验设备/；技术方案/"),
]


BUNDLED_MATERIAL_RULES = [
    ("资质", "投标函", "一、响应函；二、法定代表人身份证明；三、授权委托书；四、联合体声明", "固定格式区来源，可整包嵌入或按页拆入"),
    ("资质", "营业执照", "九、其它响应文件格式/基本情况或资格审查资料", "证照证明"),
    ("资质", "事业单位", "九、其它响应文件格式/基本情况或资格审查资料", "事业单位法人证书或相关证照证明"),
    ("资质", "法人证书", "九、其它响应文件格式/基本情况或资格审查资料", "事业单位法人证书或相关证照证明"),
    ("资质", "身份证", "二、法定代表人身份证明；三、授权委托书", "法人或授权代表身份证明图片"),
    ("资质", "信誉", "九、其它响应文件格式/信誉要求", "三网查询、信用截图或无失信证明图片"),
    ("资质", "信用", "九、其它响应文件格式/信誉要求", "三网查询、信用截图或无失信证明图片"),
    ("资质", "失信", "九、其它响应文件格式/信誉要求", "三网查询、信用截图或无失信证明图片"),
    ("资质", "执行", "九、其它响应文件格式/信誉要求", "三网查询、信用截图或无失信证明图片"),
    ("资质", "信誉要求", "九、其它响应文件格式/信誉要求", "三网查询或无失信证明"),
    ("资质", "资产负债", "九、其它响应文件格式/财务资料", "财务资料；若采购文件不要求，仅标记可选/不采用"),
    ("业绩要求", "项目团队研究业绩", "六、企业业绩", "业绩汇总、类似项目情况、合同/发票/查验截图整包来源"),
    ("业绩要求", "合同", "六、企业业绩", "业绩合同证明图片或附件"),
    ("业绩要求", "发票", "六、企业业绩", "业绩发票或发票查验图片"),
    ("业绩要求", "查验", "六、企业业绩", "发票查验或业绩核验图片"),
    ("企业业绩", "", "六、企业业绩", "业绩整包来源"),
    ("项目组成员信息", "身份证", "七、项目组成员", "项目组成员身份证明图片"),
    ("项目组成员信息", "在职", "七、项目组成员", "在职、在读或社保证明图片"),
    ("项目组成员信息", "在读", "七、项目组成员", "在职、在读或社保证明图片"),
    ("项目组成员信息", "社保", "七、项目组成员", "在职、在读或社保证明图片"),
    ("项目组成员信息", "职称", "七、项目组成员", "职称或资格证明图片"),
    ("项目组成员信息", "学历", "七、项目组成员", "学历或学位证明图片"),
    ("项目组成员信息", "人员要求", "七、项目组成员", "人员表、身份证、职称、在职/在读/社保证明整包来源"),
    ("项目组成员", "", "七、项目组成员", "人员证明整包来源"),
    ("主要人员简历", "", "八、主要人员简历表", "简历表来源"),
    ("实验室综合实力", "", "九、其它响应文件格式/国家重点实验室", "重点实验室证明"),
    ("报价", "", "九、其它响应文件格式/报价", "开标一览表、分项报价表、服务期限"),
    ("科研奖励", "", "7 技术部分/7.1 科研奖励", "科研奖励证明"),
    ("发表论文", "", "7 技术部分/7.2 发表论文", "论文全文、检索证明、封面目录"),
    ("实验设备", "照片", "7 技术部分/7.3 实验设备", "设备照片、铭牌、资产/发票证明图片"),
    ("实验设备", "铭牌", "7 技术部分/7.3 实验设备", "设备照片、铭牌、资产/发票证明图片"),
    ("实验设备", "资产", "7 技术部分/7.3 实验设备", "设备照片、铭牌、资产/发票证明图片"),
    ("实验设备", "", "7 技术部分/7.3 实验设备", "设备照片、铭牌、资产/发票证明"),
    ("技术方案", "", "7 技术部分/7.4 方案内容；7.5 进度安排", "技术方案正文和进度安排"),
]


def safe_text(path: Path) -> str:
    try:
        return path.read_text(encoding="utf-8", errors="ignore")
    except Exception:
        return ""


def extract_pdf_text(path: Path, max_pages: int = 12) -> str:
    try:
        from pypdf import PdfReader
    except Exception:
        return ""

    try:
        reader = PdfReader(str(path))
    except Exception:
        return ""

    chunks = []
    for page in reader.pages[:max_pages]:
        try:
            chunks.append(page.extract_text() or "")
        except Exception:
            continue
    return "\n".join(chunks)


def all_files(root: Path) -> list[Path]:
    if not root.exists():
        return []
    return [p for p in root.rglob("*") if p.is_file()]


def pdf_page_count(path: Path) -> str:
    if path.suffix.lower() != ".pdf":
        return ""
    try:
        from pypdf import PdfReader

        return str(len(PdfReader(str(path)).pages))
    except Exception:
        return ""


def find_category_dir(materials_dir: Path, category: str) -> Path | None:
    children = [p for p in materials_dir.iterdir() if p.is_dir()] if materials_dir.exists() else []

    for child in children:
        if child.name == category:
            return child

    aliases = CATEGORY_ALIASES[category]
    for alias in aliases:
        for child in children:
            if child.name == alias:
                return child

    for alias in aliases:
        for child in children:
            if alias in child.name:
                return child
    return None


def likely_root_files(project_root: Path, category: str) -> list[Path]:
    hints = FILE_HINTS[category]
    files = [p for p in project_root.iterdir() if p.is_file()]
    if category == "响应模板":
        matches = [
            p
            for p in files
            if any(hint in p.name for hint in ["响应文件格式", "投标文件格式", "附件模板", "格式模板"])
        ]
    else:
        matches = [p for p in files if any(hint.lower() in p.name.lower() for hint in hints)]

    if category == "采购文件":
        for p in files:
            if p.suffix.lower() != ".pdf" or p in matches:
                continue
            if "响应文件" in p.name and not any(k in p.name for k in ["采购", "谈判", "招标", "询比"]):
                continue
            text = extract_pdf_text(p, max_pages=2)
            if any(k in text for k in ["谈判采购文件", "采购文件", "招标文件", "询比文件"]):
                matches.append(p)

    if category == "响应模板":
        for p in files:
            if p in matches:
                continue
            if p.suffix.lower() in [".doc", ".docx", ".wps"] and any(k in p.name for k in ["响应文件格式", "投标文件格式", "格式", "模板"]):
                matches.append(p)

    return matches


def category_files(project_root: Path, materials_dir: Path, category: str) -> tuple[list[Path], str]:
    files: list[Path] = []
    location_notes: list[str] = []

    category_dir = find_category_dir(materials_dir, category)
    if category_dir:
        dir_files = all_files(category_dir)
        files.extend(dir_files)
        location_notes.append(f"{category_dir}（{len(dir_files)}个文件）")

    root_files = likely_root_files(project_root, category)
    files.extend(root_files)
    if root_files:
        location_notes.append("项目根目录：" + "、".join(p.name for p in root_files[:5]))

    if category in ["供应商基础信息", "法人及授权"]:
        fallback_hints = {
            "供应商基础信息": ["营业执照", "事业单位法人证书", "法人证书"],
            "法人及授权": ["投标函", "授权", "法定代表人", "身份证"],
        }[category]
        fallback_files = [
            p
            for p in all_files(materials_dir)
            if any(hint in p.name or hint in str(p.parent) for hint in fallback_hints)
        ]
        files.extend(fallback_files)
        if fallback_files:
            location_notes.append("资料包内关联文件：" + "、".join(p.name for p in fallback_files[:5]))

    unique = []
    seen = set()
    for p in files:
        key = str(p.resolve())
        if key not in seen:
            seen.add(key)
            unique.append(p)

    return unique, "；".join(location_notes) if location_notes else "未发现"


def procurement_signals(project_root: Path) -> dict[str, bool]:
    texts = []
    for p in likely_root_files(project_root, "采购文件"):
        if p.suffix.lower() == ".pdf":
            texts.append(extract_pdf_text(p, max_pages=60))
    text = "\n".join(texts)
    return {
        "mentions_credit": any(k in text for k in ["信用中国", "执行信息公开网", "严重违法失信"]),
        "mentions_invoice": any(k in text for k in ["发票查验", "增值税发票", "发票"]),
        "mentions_personnel": any(k in text for k in ["项目研究人员", "项目团队", "人员要求", "在职证明", "在读证明"]),
        "mentions_equipment": any(k in text for k in ["X射线", "扫描电子显微镜", "流变仪", "岩心驱替", "核磁共振", "实验设备"]),
        "mentions_paper": any(k in text for k in ["SCI", "SPE", "中文核心", "发表论文"]),
        "mentions_award": any(k in text for k in ["科技奖励", "科研奖励", "获奖"]),
        "mentions_lab": any(k in text for k in ["重点实验室", "实验室综合实力"]),
        "mentions_quotation": any(k in text for k in ["开标一览表", "分项报价", "响应报价", "最高限价"]),
    }


def evaluate(project_root: Path, materials_dir: Path) -> list[CheckItem]:
    signals = procurement_signals(project_root)
    items: list[CheckItem] = []

    for severity, category, requirement, evidence in REQUIREMENTS:
        files, location = category_files(project_root, materials_dir, category)
        status = "已具备" if files else "缺失"
        note = location

        if category == "采购文件" and files:
            status = "已具备"
        elif category == "响应模板" and files:
            status = "已具备"
        elif files:
            status = "需人工复核"

        if category == "资质信誉" and severity == SEVERITY_FATAL and not signals["mentions_credit"]:
            note += "；采购文件中未自动识别到三网截图要求，仍建议按通用规则提供"
        if category == "企业业绩" and signals["mentions_invoice"] and files:
            note += "；采购文件提到发票/查验，需确认合同、发票、查验截图齐全"
        if category == "实验设备" and severity == SEVERITY_SCORE and not signals["mentions_equipment"]:
            note += "；采购文件中未自动识别到设备评分项，需人工复核"
        if category == "发表论文" and severity == SEVERITY_SCORE and not signals["mentions_paper"]:
            note += "；采购文件中未自动识别到论文评分项，需人工复核"
        if category == "科研奖励" and severity == SEVERITY_SCORE and not signals["mentions_award"]:
            note += "；采购文件中未自动识别到奖励评分项，需人工复核"

        items.append(CheckItem(severity, category, requirement, evidence, status, note))

    return items


def trace_rows() -> list[tuple[str, str, str, str]]:
    return [
        ("初评-营业执照/事业单位法人证书", "供应商基础信息", "基本情况/资质信誉", SEVERITY_FATAL),
        ("初评-信誉要求", "资质信誉", "信誉要求", SEVERITY_FATAL),
        ("初评-业绩要求", "企业业绩", "企业业绩", SEVERITY_FATAL),
        ("初评-人员要求", "项目组成员", "项目组成员/主要人员简历", SEVERITY_FATAL),
        ("初评-报价/服务期限/有效期", "报价", "开标一览表/响应函", SEVERITY_FATAL),
        ("商务评分-项目团队研究业绩", "企业业绩", "企业业绩", SEVERITY_SCORE),
        ("商务评分-实验室综合实力", "实验室综合实力", "国家重点实验室/其它响应文件", SEVERITY_SCORE),
        ("技术评分-负责人和团队水平", "项目组成员/主要人员简历", "项目组成员/主要人员简历", SEVERITY_SCORE),
        ("技术评分-科研奖励/论文/设备", "科研奖励/发表论文/实验设备", "技术部分", SEVERITY_SCORE),
        ("技术评分-技术方案/进度安排", "技术方案素材", "技术部分", SEVERITY_SCORE),
    ]


def match_bundled_material(path: Path) -> tuple[str, str]:
    parent = path.parent.name
    stem = path.stem
    for parent_hint, name_hint, section, note in BUNDLED_MATERIAL_RULES:
        parent_match = parent_hint in parent or parent_hint in str(path.parent)
        name_match = not name_hint or name_hint in stem
        if parent_match and name_match:
            return section, note
    return "需人工复核", "未匹配到固定成稿章节；按文件名和采购条款人工判断"


def uploaded_material_rows(materials_dir: Path) -> list[tuple[str, str, str, str, str]]:
    rows = []
    for p in sorted(all_files(materials_dir), key=lambda x: (str(x.parent), x.name)):
        section, note = match_bundled_material(p)
        pages = pdf_page_count(p)
        rows.append((str(p.relative_to(materials_dir)), pages or "-", section, "需人工复核", note))
    return rows


def render_report(project_root: Path, materials_dir: Path, items: list[CheckItem]) -> str:
    now = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    material_rows = uploaded_material_rows(materials_dir)
    lines = [
        "# 投标资料检查与成稿映射报告",
        "",
        f"- 项目目录：`{project_root}`",
        f"- 资料目录：`{materials_dir}`",
        f"- 生成时间：{now}",
        "- 删除规则：本报告不会删除任何文件；不适用或重复文件只标记为建议，不执行删除。",
        "",
        "## 摘要",
        "",
    ]

    for severity in [SEVERITY_FATAL, SEVERITY_SCORE, SEVERITY_DRAFT]:
        subset = [i for i in items if i.severity == severity and i.status != "已具备"]
        lines.append(f"- {severity}：{len(subset)} 项需处理")
    lines.append(f"- 已上传资料包文件：{len(material_rows)} 个")

    lines.extend([
        "",
        "## 成稿目录（按样本响应文件版式）",
        "",
        "| 顺序 | 响应文件章节 | 主要内容 | 资料来源 |",
        "|---:|---|---|---|",
    ])
    for row in ASSEMBLY_SECTIONS:
        lines.append("| " + " | ".join(row) + " |")

    lines.extend([
        "",
        "## 已上传资料包映射表",
        "",
        "| 文件 | 页数 | 拟进入响应文件章节 | 当前状态 | 说明 |",
        "|---|---:|---|---|---|",
    ])
    if material_rows:
        for row in material_rows:
            lines.append("| " + " | ".join(row) + " |")
    else:
        lines.append("| 未发现文件 | - | - | 缺失 | 请上传投标资料包 |")

    lines.extend(["", "## 缺失与复核清单", ""])
    for severity in [SEVERITY_FATAL, SEVERITY_SCORE, SEVERITY_DRAFT]:
        lines.append(f"### {severity}")
        lines.append("")
        lines.append("| 类别 | 要求 | 所需证明 | 当前状态 | 说明 |")
        lines.append("|---|---|---|---|---|")
        for item in [i for i in items if i.severity == severity]:
            lines.append(
                f"| {item.category} | {item.requirement} | {item.evidence} | {item.status} | {item.note} |"
            )
        lines.append("")

    lines.extend([
        "## 条款追溯表",
        "",
        "| 采购文件条款 | 所需资料 | 响应文件章节 | 风险等级 |",
        "|---|---|---|---|",
    ])
    for row in trace_rows():
        lines.append("| " + " | ".join(row) + " |")

    lines.extend([
        "",
        "## 下一步建议",
        "",
        "1. 先补齐所有 `会导致废标` 项，尤其是资格证明、信誉截图、业绩证明、人员证明和报价表。",
        "2. 再补齐 `影响得分` 项，确保每份证明能体现人员姓名、日期、级别、金额、设备权属等关键字段。",
        "3. 正式撰写时优先使用无盖章、非扫描版本做文字提取和表格重建；扫描件作为证明附件和版式参考。",
        "4. 若发现重复、过期或不适用文件，只列入 `建议删除/不采用`，必须经用户确认后才处理。",
    ])
    return "\n".join(lines) + "\n"


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--project-root", default=".", help="Project folder containing tender files.")
    parser.add_argument("--materials-dir", default="投标资料", help="Material package folder.")
    parser.add_argument("--out", default="投标资料缺失检查报告.md", help="Markdown report path.")
    args = parser.parse_args()

    project_root = Path(args.project_root).resolve()
    materials_dir = (project_root / args.materials_dir).resolve()
    out = Path(args.out)
    if not out.is_absolute():
        out = project_root / out

    items = evaluate(project_root, materials_dir)
    out.write_text(render_report(project_root, materials_dir, items), encoding="utf-8")
    print(f"Wrote {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
