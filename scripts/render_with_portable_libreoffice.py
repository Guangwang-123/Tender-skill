#!/usr/bin/env python
"""Render a DOCX to PDF/PNG using portable LibreOffice and Poppler."""

from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import time
import uuid
import datetime as dt
from pathlib import Path

from pdf2image import convert_from_path


WORKSPACE_ROOT = Path(__file__).resolve().parents[2]
WORKSPACE_LO = WORKSPACE_ROOT / "tools" / "LibreOfficePortable"
WORKSPACE_POPPLER = WORKSPACE_ROOT / "tools" / "poppler"
FALLBACK_LO = Path(r"C:\Users\13707\CodexTools\LibreOfficePortableLibreOfficePortable")
FALLBACK_POPPLER = Path(r"C:\Users\13707\CodexTools\poppler")


def first_existing(paths: list[Path]) -> Path:
    for path in paths:
        if path.exists():
            return path
    return paths[0]


DEFAULT_SOFFICE = first_existing(
    [
        WORKSPACE_LO / "App" / "libreoffice" / "program" / "soffice.exe",
        FALLBACK_LO / "App" / "libreoffice" / "program" / "soffice.exe",
    ]
)
DEFAULT_WRITER = first_existing(
    [
        WORKSPACE_LO / "LibreOfficeWriterPortable.exe",
        FALLBACK_LO / "LibreOfficeWriterPortable.exe",
    ]
)
DEFAULT_POPPLER_BIN = first_existing(
    [
        WORKSPACE_POPPLER / "poppler-26.02.0" / "Library" / "bin",
        FALLBACK_POPPLER / "poppler-26.02.0" / "Library" / "bin",
    ]
)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input_path", help="DOCX file to render.")
    parser.add_argument("--output_dir", default="docx_render_preview", help="Output folder for rendered PNG pages.")
    parser.add_argument("--soffice", default=str(DEFAULT_SOFFICE), help="Path to portable soffice.exe.")
    parser.add_argument("--writer", default=str(DEFAULT_WRITER), help="Path to LibreOfficeWriterPortable.exe.")
    parser.add_argument("--poppler-bin", default=str(DEFAULT_POPPLER_BIN), help="Path containing pdfinfo.exe and pdftoppm.exe.")
    parser.add_argument(
        "--work-root",
        default=str(WORKSPACE_ROOT / "tools" / "render_work"),
        help="Temporary render workspace. Retained unless the user confirms cleanup.",
    )
    parser.add_argument("--dpi", type=int, default=140, help="PNG rasterization DPI.")
    parser.add_argument("--emit_pdf", action="store_true", help="Also keep an intermediate PDF.")
    parser.add_argument(
        "--flat-output",
        action="store_true",
        help="Write directly into output_dir. By default each render uses a new child folder to avoid stale pages.",
    )
    args = parser.parse_args()

    soffice = Path(args.soffice)
    writer = Path(args.writer)
    poppler_bin = Path(args.poppler_bin)
    input_path = Path(args.input_path).resolve()
    output_dir = Path(args.output_dir).resolve()
    if not soffice.exists():
        raise SystemExit(f"soffice.exe not found: {soffice}")
    if not writer.exists():
        raise SystemExit(f"LibreOfficeWriterPortable.exe not found: {writer}")
    if not (poppler_bin / "pdfinfo.exe").exists() or not (poppler_bin / "pdftoppm.exe").exists():
        raise SystemExit(f"Poppler tools not found in: {poppler_bin}")
    if not input_path.exists():
        raise SystemExit(f"Input DOCX not found: {input_path}")

    work_dir = Path(args.work_root) / ("render_" + uuid.uuid4().hex[:10])
    work_dir.mkdir(parents=True, exist_ok=True)
    out_pdf_dir = work_dir / "pdf"
    out_pdf_dir.mkdir(parents=True, exist_ok=True)
    local_docx = work_dir / "input.docx"
    shutil.copy2(input_path, local_docx)

    # Keep portable LibreOffice and Poppler discoverable only for this process tree.
    env = os.environ.copy()
    env["PATH"] = str(soffice.parent) + os.pathsep + env.get("PATH", "")
    convert_attempts = [
        [
            str(writer),
            "--headless",
            "--norestore",
            "--convert-to",
            "pdf",
            "--outdir",
            str(out_pdf_dir),
            str(local_docx),
        ],
        [
            str(soffice),
            "--headless",
            "--norestore",
            "--convert-to",
            "pdf",
            "--outdir",
            str(out_pdf_dir),
            str(local_docx),
        ],
    ]
    last_output = ""
    pdfs = []
    for convert_cmd in convert_attempts:
        proc = subprocess.run(convert_cmd, env=env, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        last_output = (proc.stdout or "") + (proc.stderr or "")
        if proc.returncode != 0:
            continue
        for _ in range(60):
            pdfs = sorted(out_pdf_dir.glob("*.pdf"))
            if pdfs and pdfs[0].stat().st_size > 0:
                break
            time.sleep(1)
        if pdfs:
            break
    if not pdfs:
        sys.stderr.write(last_output)
        raise SystemExit("LibreOffice did not produce a PDF.")
    pdf_path = pdfs[0]

    output_root = output_dir
    if not args.flat_output:
        stamp = dt.datetime.now().strftime("render_%Y%m%d_%H%M%S")
        output_dir = output_root / stamp
    output_dir.mkdir(parents=True, exist_ok=True)
    pages = convert_from_path(str(pdf_path), dpi=args.dpi, poppler_path=str(poppler_bin))
    for idx, page in enumerate(pages, 1):
        page.save(output_dir / f"page-{idx}.png")
    if args.emit_pdf:
        shutil.copy2(pdf_path, output_dir / (input_path.stem + ".pdf"))
    manifest = output_dir / "render_manifest.txt"
    manifest.write_text(
        "\n".join(
            [
                f"input={input_path}",
                f"pages={len(pages)}",
                f"pdf={output_dir / (input_path.stem + '.pdf') if args.emit_pdf else ''}",
                f"work_dir={work_dir}",
                "cleanup=not performed; delete only after user confirmation",
            ]
        ),
        encoding="utf-8",
    )

    print(f"Rendered {len(pages)} pages to {output_dir}")
    print(f"Work directory retained: {work_dir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
