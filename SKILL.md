---
name: bid-tender-materials
description: Build and audit Chinese service/research tender response material packages. Use when drafting bid/response documents, checking uploaded tender materials for missing qualification, scoring, quotation, personnel, performance, equipment, paper, award, and technical-plan evidence, or mapping procurement-file requirements to response-document sections.
---

# Bid Tender Materials

Use this skill for Chinese service类、科研技术服务类投标/谈判响应文件. Its first job is to prevent废标, then preserve scoring evidence, then support automatic drafting in the layout style of the user's known response-document sample.

## Core workflow

1. Identify the three anchors:
   - procurement/tender file: 采购文件、谈判文件、招标文件、询比文件.
   - response template: 响应文件格式、投标文件格式、附件模板.
   - uploaded material package: prefer `投标资料非扫描版本/` for drafting; use `投标资料/` as scanned/stamped reference.
2. Read only enough of the procurement file to extract:
   - initial review/资格评审 items.
   - detailed review/商务技术评分 items.
   - quotation, service period, validity, technical standards, and response format requirements.
3. Check the material package against the standard categories in `references/material-package.md`.
   - Uploaded materials may be bundled by proof type, such as one PDF for all业绩 or one PDF for all人员证明.
   - Do not require the user to split files by every response-document subsection.
4. Build a response assembly map using `references/response-assembly.md`.
5. Extract editable source content before drafting:
   - `.docx`: extract paragraphs and real Word tables.
   - `.doc`: convert with portable LibreOffice to a retained temporary `.docx`, then extract.
   - non-scanned `.pdf`: extract text, page traces, and table-like rows.
   - scanned `.pdf`: mark as proof attachment/layout reference; do not force OCR.
   - images (`.jpg/.jpeg/.png/.bmp/.tif/.tiff`): identify file, image size, category, and proof role from folder/name keywords; do not OCR by default.
   - For image proof files, place them in the inferred response section as attachment previews when the section is clear. If the section is uncertain, keep them in the extraction/trace report as `待人工归类`.
6. Build a requirement trace:
   `采购文件条款 -> 所需资料 -> 响应文件章节 -> 当前状态`.
7. Output missing items in three levels:
   - `会导致废标`: qualification, substantive response, required format, or quotation items.
   - `影响得分`: scoring evidence such as extra业绩、重点实验室、奖励、论文、设备、职称学历.
   - `用于完善正文`: materials that improve technical方案、进度、风险控制、研究基础, but are not hard evidence.

Never invent proof attachments. If an attachment is absent, say exactly what is missing and where it should be uploaded. Draft narrative text only from procurement requirements and available user-provided materials. Files may be cleaned only after asking the user first: list what would be deleted, why, the impact, and wait for confirmation.

## Standard package

For the complete folder structure, required fields, proof types, and naming conventions, read:

- `references/material-package.md`

For the audit logic and severity rules, read:

- `references/check-rules.md`

For response-document assembly order, bundled-material mapping, and formatting posture, read:

- `references/response-assembly.md`

For DOCX visual rendering with portable LibreOffice, read:

- `references/rendering.md`

## Scripted audit

Use `scripts/check_materials.py` for a quick first pass. It scans a project folder, detects procurement/template/sample response files, checks the standard material categories, maps bundled proof files to response sections, and writes a Markdown report.

Example:

```powershell
python bid-tender-materials/scripts/check_materials.py --project-root . --materials-dir 投标资料 --out 样例缺失资料清单.md
```

After running the script, review the report manually against the procurement-file clauses. The script is conservative: it can detect likely missing materials and bundled proof locations, but final bid compliance still depends on reading the actual clauses and template.

## Editable source extraction

Use `scripts/extract_materials.py` before final drafting. It writes:

- `资料抽取结果.json`: machine-readable extracted paragraphs, tables, source pages, section mapping.
- `资料抽取清单.md`: human-readable source list and table previews.
- `成稿追溯表.md`: procurement clauses and scoring points traced to response sections and evidence.

Example:

```powershell
python bid-tender-materials/scripts/extract_materials.py --project-root . --materials-dir 投标资料非扫描版本 --reference-materials-dir 投标资料
```

Treat scanned PDFs and images as proof attachments and visual references. Images may be inserted into the matching response section based on folder/name classification, but image text must not be used as drafted body text unless OCR is explicitly requested and reviewed. Prefer unsealed, non-scanned DOCX/DOC/PDF uploads for table reconstruction and final text drafting. Word tables are more reliable than PDF table candidates and should be used first.

## Draft generator

Use `scripts/generate_response_draft.py` to create the editable DOCX draft. It extracts basic project metadata, follows the sample response order, creates fixed-format source/field sections, adds a deviation-table scaffold, maps uploaded proof bundles into response chapters, writes extraction/trace reports, and inserts editable content/table previews when available.

Example:

```powershell
python bid-tender-materials/scripts/generate_response_draft.py --project-root . --materials-dir 投标资料非扫描版本 --reference-materials-dir 投标资料 --out 响应文件草稿骨架.docx
```

This generator is intentionally conservative. For scanned proof bundles, it references the bundle and leaves key fields for复核. For unsealed non-scanned source files, it extracts paragraphs and tables, rebuilds table previews, and keeps source traces for later manual review.

Fixed-format pages such as响应函、法定代表人身份证明、授权委托书 must use the purchaser's provided template. The generator may quote/fill content extracted from the user's non-scanned template/source file, but must not invent wording or layout.

## Drafting posture

- Start with compliance: response函、法定代表人身份证明/授权委托书、营业执照/事业单位法人证书、信誉截图、业绩、人员、报价、服务期限、有效期.
- Then cover scoring: extra业绩、重点实验室、项目负责人水平、团队人员水平、科研奖励、论文、实验设备、技术方案、进度安排.
- Then write technical sections by mirroring采购范围、技术标准、工作量、考核指标 and service deadline.
- Maintain a visible trace table so each response section points back to a procurement clause and evidence source.
- For final drafting, prefer unsealed, non-scanned user uploads for text extraction and rewriting. Treat scanned files as proof attachments, stamped-layout references, and section-placement examples.
