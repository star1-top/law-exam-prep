#!/usr/bin/env python3
"""
export_recitation_doc.py
零第三方 pip 依赖的法学期末背诵讲义导出脚本。
将 Markdown 背诵讲义（如 01-recitation-guide.md）一键导出为走廊打印版 Word (.docx) 与 A4 PDF (.pdf)。

用法：
  python3 export_recitation_doc.py --input 01-recitation-guide.md --outdir ./output
"""

from __future__ import annotations

import argparse
import html
import json
import re
from pathlib import Path
from typing import List, Optional

from export_exam_paper import (
    NativeDocxBuilder,
    inline_bold_to_html,
    render_html_to_pdf,
)


def clean_inline_code(text: str) -> str:
    return re.sub(r"`([^`]+)`", r"\1", text)


def inline_md_to_html(text: str) -> str:
    escaped = html.escape(text)
    escaped = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", escaped)
    escaped = re.sub(r"`([^`]+)`", r'<code class="badge">\1</code>', escaped)
    return escaped


def parse_table_row(line: str) -> List[str]:
    stripped = line.strip().strip("|")
    return [c.strip() for c in stripped.split("|")]


def is_table_separator(line: str) -> bool:
    cells = parse_table_row(line)
    return bool(cells) and all(re.match(r"^:?-{2,}:?$", c) for c in cells)


def convert_markdown_to_docx_and_html(md_text: str, docx_out: Path, title_fallback: str) -> str:
    doc = NativeDocxBuilder()
    html_parts: List[str] = []
    lines = md_text.splitlines()
    i = 0
    n = len(lines)
    doc_title = title_fallback

    while i < n:
        raw = lines[i]
        stripped = raw.strip()

        if not stripped:
            i += 1
            continue

        # 分隔线
        if re.match(r"^-{3,}$", stripped):
            doc.add_paragraph(
                " ",
                size_half_pt=12,
                space_before=40,
                space_after=80,
                border_bottom=True,
                parse_markdown_bold=False,
            )
            html_parts.append('<hr class="divider"/>')
            i += 1
            continue

        # Markdown 表格
        if stripped.startswith("|") and i + 1 < n and is_table_separator(lines[i + 1].strip()):
            tbl_rows: List[List[str]] = [parse_table_row(stripped)]
            i += 2
            while i < n and lines[i].strip().startswith("|"):
                tbl_rows.append(parse_table_row(lines[i].strip()))
                i += 1
            col_cnt = max(len(r) for r in tbl_rows)
            norm_rows = [
                [clean_inline_code(re.sub(r"\*\*(.+?)\*\*", r"\1", (r[c] if c < len(r) else ""))) for c in range(col_cnt)]
                for r in tbl_rows
            ]
            col_w = max(1200, 9160 // max(1, col_cnt))
            doc.add_table(norm_rows, [col_w] * col_cnt, header_bold=True, font_size_half_pt=19)

            # HTML table
            ths = "".join(f"<th>{inline_md_to_html(c)}</th>" for c in tbl_rows[0])
            trs: List[str] = [f"<tr>{ths}</tr>"]
            for r in tbl_rows[1:]:
                tds = "".join(f"<td>{inline_md_to_html(r[c] if c < len(r) else '')}</td>" for c in range(col_cnt))
                trs.append(f"<tr>{tds}</tr>")
            html_parts.append(f'<table class="cmp-table">{"".join(trs)}</table>')
            continue

        # 标题 # ~ ####
        m_hdr = re.match(r"^(#{1,4})\s+(.+)$", stripped)
        if m_hdr:
            lvl = len(m_hdr.group(1))
            htext = clean_inline_code(m_hdr.group(2).strip())
            raw_htext = m_hdr.group(2).strip()
            if lvl == 1:
                doc_title = re.sub(r"\*\*(.+?)\*\*", r"\1", htext)
                doc.add_paragraph(
                    htext,
                    font_cn="黑体",
                    size_half_pt=32,
                    bold=True,
                    align="center",
                    space_before=80,
                    space_after=160,
                )
                html_parts.append(f'<h1 class="doc-h1">{inline_md_to_html(raw_htext)}</h1>')
            elif lvl == 2:
                doc.add_paragraph(
                    htext,
                    font_cn="黑体",
                    size_half_pt=26,
                    bold=True,
                    align="left",
                    space_before=220,
                    space_after=100,
                    keep_next=True,
                    border_bottom=True,
                )
                html_parts.append(f'<h2 class="doc-h2">{inline_md_to_html(raw_htext)}</h2>')
            elif lvl == 3:
                doc.add_paragraph(
                    htext,
                    font_cn="黑体",
                    size_half_pt=23,
                    bold=True,
                    align="left",
                    space_before=160,
                    space_after=80,
                    keep_next=True,
                )
                html_parts.append(f'<h3 class="doc-h3">{inline_md_to_html(raw_htext)}</h3>')
            else:
                doc.add_paragraph(
                    htext,
                    font_cn="黑体",
                    size_half_pt=21,
                    bold=True,
                    align="left",
                    space_before=110,
                    space_after=50,
                    keep_next=True,
                    color="1F4E79",
                )
                html_parts.append(f'<h4 class="doc-h4">{inline_md_to_html(raw_htext)}</h4>')
            i += 1
            continue

        # 引用块 >
        if stripped.startswith(">"):
            q_lines: List[str] = []
            while i < n and lines[i].strip().startswith(">"):
                q_lines.append(re.sub(r"^>\s?", "", lines[i].strip()))
                i += 1
            joined = "\n".join(c for c in q_lines if c)
            doc.add_paragraph(
                clean_inline_code(joined),
                font_cn="楷体",
                size_half_pt=20,
                align="both",
                space_before=60,
                space_after=80,
                first_line_indent=240,
                color="333333",
            )
            html_q = "<br/>".join(inline_md_to_html(c) for c in q_lines if c)
            html_parts.append(f'<blockquote class="callout">{html_q}</blockquote>')
            continue

        # 列表项 (- / * / 1.)
        m_list = re.match(r"^(\d+\.|[-*])\s+(.+)$", stripped)
        if m_list:
            bullet = m_list.group(1)
            body = m_list.group(2)
            prefix = f"{bullet} " if bullet[0].isdigit() else "• "
            doc.add_paragraph(
                prefix + clean_inline_code(body),
                font_cn="宋体",
                size_half_pt=21,
                align="both",
                space_before=20,
                space_after=60,
                first_line_indent=220,
            )
            html_parts.append(f'<div class="list-item"><span class="bullet">{html.escape(prefix)}</span><span>{inline_md_to_html(body)}</span></div>')
            i += 1
            continue

        # 普通正文段落
        doc.add_paragraph(
            clean_inline_code(stripped),
            font_cn="宋体",
            size_half_pt=21,
            align="both",
            space_before=30,
            space_after=80,
            first_line_indent=420,
        )
        html_parts.append(f'<p class="para">{inline_md_to_html(stripped)}</p>')
        i += 1

    doc.save(docx_out, footer_label=doc_title)

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8"/>
<title>{html.escape(doc_title)}</title>
<style>
  @page {{
    size: A4 portrait;
    margin: 18mm 18mm 18mm 18mm;
  }}
  body {{
    font-family: "Songti SC", "STSong", "SimSun", serif;
    font-size: 10.8pt;
    line-height: 1.65;
    color: #111;
    margin: 0;
  }}
  .doc-h1 {{
    font-family: "Heiti SC", "STHeiti", "SimHei", sans-serif;
    font-size: 16.5pt;
    text-align: center;
    margin: 4px 0 14px 0;
  }}
  .doc-h2 {{
    font-family: "Heiti SC", "STHeiti", "SimHei", sans-serif;
    font-size: 13.5pt;
    border-bottom: 1.5px solid #222;
    padding-bottom: 4px;
    margin-top: 18px;
    margin-bottom: 8px;
    page-break-after: avoid;
  }}
  .doc-h3 {{
    font-family: "Heiti SC", "STHeiti", "SimHei", sans-serif;
    font-size: 11.8pt;
    margin-top: 14px;
    margin-bottom: 6px;
    page-break-after: avoid;
  }}
  .doc-h4 {{
    font-family: "Heiti SC", "STHeiti", "SimHei", sans-serif;
    font-size: 10.8pt;
    color: #1f4e79;
    margin-top: 10px;
    margin-bottom: 4px;
    page-break-after: avoid;
  }}
  .para {{
    text-align: justify;
    text-indent: 2em;
    margin: 4px 0 8px 0;
  }}
  .list-item {{
    display: flex;
    gap: 6px;
    margin: 3px 0 6px 1em;
    text-align: justify;
  }}
  .bullet {{
    font-weight: bold;
    flex-shrink: 0;
  }}
  .callout {{
    font-family: "Kaiti SC", "STKaiti", "KaiTi", serif;
    background: #f6f8fa;
    border-left: 3.5px solid #1f4e79;
    margin: 8px 0;
    padding: 8px 12px;
    font-size: 10.2pt;
  }}
  .cmp-table {{
    width: 100%;
    border-collapse: collapse;
    margin: 10px 0 12px 0;
    font-size: 9.8pt;
  }}
  .cmp-table th, .cmp-table td {{
    border: 1px solid #333;
    padding: 5px 7px;
    text-align: left;
    vertical-align: top;
  }}
  .cmp-table th {{
    font-family: "Heiti SC", "STHeiti", "SimHei", sans-serif;
    background: #efefef;
  }}
  .badge {{
    font-family: "Heiti SC", "STHeiti", sans-serif;
    font-size: 9pt;
    background: #eef2f7;
    padding: 1px 5px;
    border-radius: 3px;
  }}
  .divider {{
    border: none;
    border-top: 1px dashed #999;
    margin: 12px 0;
  }}
</style>
</head>
<body>
{"".join(html_parts)}
</body>
</html>"""


def main() -> None:
    parser = argparse.ArgumentParser(description="将法学背诵讲义 Markdown 导出为可打印 .docx 与 A4 .pdf")
    parser.add_argument("--input", "-i", required=True, help="输入 Markdown 背诵讲义路径")
    parser.add_argument("--outdir", "-o", default=".", help="输出目录")
    parser.add_argument("--name", "-n", help="输出文件名（不含扩展名，默认取输入文件名）")
    args = parser.parse_args()

    in_path = Path(args.input)
    md_text = in_path.read_text(encoding="utf-8")
    out_dir = Path(args.outdir)
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = args.name or in_path.stem

    docx_path = out_dir / f"{stem}.docx"
    pdf_path = out_dir / f"{stem}.pdf"

    html_str = convert_markdown_to_docx_and_html(md_text, docx_path, title_fallback=stem)
    pdf_ok = render_html_to_pdf(html_str, pdf_path)

    print(
        json.dumps(
            {
                "recitation_docx": str(docx_path.resolve()),
                "recitation_pdf": str(pdf_path.resolve()) if pdf_ok else None,
            },
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
