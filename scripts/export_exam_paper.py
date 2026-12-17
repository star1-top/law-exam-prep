#!/usr/bin/env python3
"""
export_exam_paper.py
零第三方 pip 依赖的中国高校法学院标准期末模拟试卷导出工具。
一次输入结构化试卷 JSON，自动生成 AB 双册共 4 份交付文件：
  1. <前缀>_试题卷.docx
  2. <前缀>_试题卷.pdf
  3. <前缀>_参考答案及评分细则.docx
  4. <前缀>_参考答案及评分细则.pdf

用法：
  python3 export_exam_paper.py --input exam.json --outdir ./output
  python3 export_exam_paper.py --input exam.json --outdir ./output --compact
  python3 export_exam_paper.py --print-schema

JSON 格式示例（支持任意题型组合）：
{
  "school_header": "法学院 2026—2027 学年第一学期期末模拟考试",
  "course_name": "民法总则",
  "paper_label": "模拟卷（一）",
  "exam_mode": "闭卷",
  "duration_minutes": 120,
  "total_score": 100,
  "notes": [
    "本试卷仅供期末复习自测使用，严格依据课程大纲编制，不做任何押题预测。",
    "请将答案书写在规定区域内；案例分析题须写明法律依据并结合案情事实逐一涵摄。"
  ],
  "sections": [
    {
      "number_cn": "一",
      "title": "名词解释题",
      "instruction": "本大题共 4 小题，每小题 5 分，共 20 分",
      "type": "term",
      "answer_lines": 4,
      "questions": [
        {
          "no": 1,
          "stem": "表见代理",
          "score": 5,
          "answer": "**表见代理**，是指行为人虽**无代理权**，但由于本人的行为或客观表象造成了足以使善意相对人相信其有代理权的**权利外观**，且相对人在缔约时系**善意且无过失**，法律规定该代理行为**有效**，其法律后果直接归属于**被代理人（本人）**的一项民事代理制度。",
          "rubric": "（1）点明“无权代理”前提与“权利外观”得2分；（2）答出相对人“善意且无过失”得2分；（3）答出法律效果“代理行为有效/归属于被代理人”得1分。",
          "statute": "【精确法条】《民法典》第172条。\\n【闭卷安全表述】依据我国《民法典》总则编关于表见代理制度之规定。",
          "pitfall": "易漏写相对人主观上除“善意（不知情）”外还须“无过失”。"
        }
      ]
    }
  ]
}
"""

from __future__ import annotations

import argparse
import html
import json
import os
import re
import shutil
import subprocess
import tempfile
import time
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional

CN_NUMS = ["一", "二", "三", "四", "五", "六", "七", "八", "九", "十"]

CHROME_CANDIDATES = [
    "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
    "/Applications/Chromium.app/Contents/MacOS/Chromium",
    "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
    "google-chrome",
    "chromium",
    "chromium-browser",
    "msedge",
]


def xml_escape(text: str) -> str:
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def parse_inline_bold(text: str) -> List[tuple[str, bool]]:
    """将含 **加粗** 标记的文本切分为 [(片段, 是否加粗), ...]。"""
    parts: List[tuple[str, bool]] = []
    pos = 0
    for m in re.finditer(r"\*\*(.+?)\*\*", text):
        if m.start() > pos:
            parts.append((text[pos : m.start()], False))
        parts.append((m.group(1), True))
        pos = m.end()
    if pos < len(text):
        parts.append((text[pos:], False))
    return parts or [("", False)]


def inline_bold_to_html(text: str) -> str:
    escaped = html.escape(text)
    escaped = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", escaped)
    return escaped.replace("\n", "<br/>")


# ---------------------------------------------------------------------------
# 原生 OpenXML (.docx) 构建器（零第三方依赖）
# ---------------------------------------------------------------------------


class NativeDocxBuilder:
    def __init__(self) -> None:
        self.body_elements: List[str] = []

    def _rpr(
        self,
        font_cn: str = "宋体",
        font_en: str = "Times New Roman",
        size_half_pt: int = 21,  # 21 = 五号(10.5pt), 24 = 小四(12pt), 32 = 三号(16pt)
        bold: bool = False,
        italic: bool = False,
        underline: bool = False,
        color: Optional[str] = None,
    ) -> str:
        b_xml = "<w:b/><w:bCs/>" if bold else ""
        i_xml = "<w:i/>" if italic else ""
        u_xml = '<w:u w:val="single"/>' if underline else ""
        c_xml = f'<w:color w:val="{color}"/>' if color else ""
        fn = xml_escape(font_cn)
        fe = xml_escape(font_en)
        return (
            f"<w:rPr>"
            f'<w:rFonts w:ascii="{fe}" w:hAnsi="{fe}" w:eastAsia="{fn}" w:cs="{fe}"/>'
            f"{b_xml}{i_xml}{u_xml}{c_xml}"
            f'<w:sz w:val="{size_half_pt}"/><w:szCs w:val="{size_half_pt}"/>'
            f"</w:rPr>"
        )

    def _make_p(
        self,
        runs_xml: str,
        align: str = "both",
        space_before: int = 0,
        space_after: int = 80,
        line_twips: int = 360,
        first_line_indent: int = 0,
        keep_next: bool = False,
        border_bottom: bool = False,
        page_break_before: bool = False,
    ) -> str:
        kn = "<w:keepNext/>" if keep_next else ""
        pb = "<w:pageBreakBefore/>" if page_break_before else ""
        ind = f'<w:ind w:firstLine="{first_line_indent}"/>' if first_line_indent else ""
        p_bdr = (
            '<w:pBdr><w:bottom w:val="dashed" w:sz="6" w:space="4" w:color="666666"/></w:pBdr>'
            if border_bottom
            else ""
        )
        return (
            f"<w:p>"
            f"<w:pPr>"
            f"{kn}{pb}{p_bdr}"
            f'<w:spacing w:before="{space_before}" w:after="{space_after}" w:line="{line_twips}" w:lineRule="auto"/>'
            f"{ind}"
            f'<w:jc w:val="{align}"/>'
            f"</w:pPr>"
            f"{runs_xml}"
            f"</w:p>"
        )

    def add_paragraph(
        self,
        text: str,
        font_cn: str = "宋体",
        size_half_pt: int = 21,
        bold: bool = False,
        align: str = "both",
        space_before: int = 0,
        space_after: int = 80,
        line_twips: int = 360,
        first_line_indent: int = 0,
        keep_next: bool = False,
        border_bottom: bool = False,
        parse_markdown_bold: bool = True,
        color: Optional[str] = None,
    ) -> None:
        segments = parse_inline_bold(text) if parse_markdown_bold else [(text, False)]
        runs: List[str] = []
        for seg_text, seg_bold in segments:
            lines = seg_text.split("\n")
            for idx, ln in enumerate(lines):
                rpr = self._rpr(
                    font_cn=font_cn,
                    size_half_pt=size_half_pt,
                    bold=(bold or seg_bold),
                    color=color,
                )
                br = "<w:br/>" if idx > 0 else ""
                runs.append(
                    f'<w:r>{rpr}{br}<w:t xml:space="preserve">{xml_escape(ln)}</w:t></w:r>'
                )
        self.body_elements.append(
            self._make_p(
                "".join(runs),
                align=align,
                space_before=space_before,
                space_after=space_after,
                line_twips=line_twips,
                first_line_indent=first_line_indent,
                keep_next=keep_next,
                border_bottom=border_bottom,
            )
        )

    def add_blank_lines(self, count: int) -> None:
        for _ in range(max(0, count)):
            rpr = self._rpr(font_cn="宋体", size_half_pt=21)
            self.body_elements.append(
                self._make_p(
                    f'<w:r>{rpr}<w:t xml:space="preserve"> </w:t></w:r>',
                    align="left",
                    space_before=0,
                    space_after=40,
                    line_twips=360,
                )
            )

    def add_table(
        self,
        rows: List[List[str]],
        col_widths_dxa: List[int],
        header_bold: bool = True,
        align_table: str = "center",
        font_size_half_pt: int = 20,
    ) -> None:
        grid_cols = "".join(f'<w:gridCol w:w="{w}"/>' for w in col_widths_dxa)
        total_w = sum(col_widths_dxa)
        tr_xml_list: List[str] = []
        for r_idx, row in enumerate(rows):
            tc_list: List[str] = []
            for c_idx, cell_text in enumerate(row):
                w = col_widths_dxa[c_idx] if c_idx < len(col_widths_dxa) else 1200
                is_b = header_bold and r_idx == 0
                rpr = self._rpr(
                    font_cn="黑体" if is_b else "宋体",
                    size_half_pt=font_size_half_pt,
                    bold=is_b,
                )
                p_xml = self._make_p(
                    f'<w:r>{rpr}<w:t xml:space="preserve">{xml_escape(cell_text)}</w:t></w:r>',
                    align="center",
                    space_before=40,
                    space_after=40,
                    line_twips=280,
                )
                tc_list.append(
                    f"<w:tc>"
                    f'<w:tcPr><w:tcW w:w="{w}" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>'
                    f"{p_xml}"
                    f"</w:tc>"
                )
            tr_xml_list.append(
                f'<w:tr><w:trPr><w:trHeight w:val="420" w:hRule="atLeast"/></w:trPr>{"".join(tc_list)}</w:tr>'
            )

        tbl_xml = (
            f"<w:tbl>"
            f"<w:tblPr>"
            f'<w:tblW w:w="{total_w}" w:type="dxa"/>'
            f'<w:jc w:val="{align_table}"/>'
            f"<w:tblBorders>"
            f'<w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            f'<w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            f'<w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            f"</w:tblBorders>"
            f"</w:tblPr>"
            f"<w:tblGrid>{grid_cols}</w:tblGrid>"
            f'{"".join(tr_xml_list)}'
            f"</w:tbl>"
        )
        self.body_elements.append(tbl_xml)

    def add_section_header_with_score_box(
        self, sec_num_cn: str, sec_title: str, sec_instruction: str, is_answer_key: bool
    ) -> None:
        full_heading = f"{sec_num_cn}、{sec_title}（{sec_instruction}）"
        if is_answer_key:
            self.add_paragraph(
                full_heading,
                font_cn="黑体",
                size_half_pt=24,
                bold=True,
                align="left",
                space_before=200,
                space_after=100,
                keep_next=True,
            )
            return

        # 试题卷：左侧标准【得分 | 评卷人】二格小表 + 右侧大题黑体标题（无边框外层布局表）
        rpr_box_hdr = self._rpr(font_cn="宋体", size_half_pt=18, bold=True)
        rpr_box_empty = self._rpr(font_cn="宋体", size_half_pt=18)
        rpr_title = self._rpr(font_cn="黑体", size_half_pt=23, bold=True)

        def box_cell(txt: str, rpr: str) -> str:
            p = self._make_p(
                f'<w:r>{rpr}<w:t xml:space="preserve">{xml_escape(txt)}</w:t></w:r>',
                align="center",
                space_before=20,
                space_after=20,
                line_twips=240,
                keep_next=True,
            )
            return (
                f"<w:tc>"
                f"<w:tcPr>"
                f'<w:tcW w:w="780" w:type="dxa"/>'
                f"<w:tcBorders>"
                f'<w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
                f'<w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
                f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
                f'<w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
                f"</w:tcBorders>"
                f'<w:vAlign w:val="center"/>'
                f"</w:tcPr>{p}</w:tc>"
            )

        title_p = self._make_p(
            f'<w:r>{rpr_title}<w:t xml:space="preserve">  {xml_escape(full_heading)}</w:t></w:r>',
            align="left",
            space_before=40,
            space_after=40,
            line_twips=300,
            keep_next=True,
        )
        title_cell_row1 = (
            f"<w:tc>"
            f"<w:tcPr>"
            f'<w:tcW w:w="7600" w:type="dxa"/>'
            f'<w:vMerge w:val="restart"/>'
            f"<w:tcBorders>"
            f'<w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/>'
            f"</w:tcBorders>"
            f'<w:vAlign w:val="center"/>'
            f"</w:tcPr>{title_p}</w:tc>"
        )
        title_cell_row2 = (
            f"<w:tc>"
            f"<w:tcPr>"
            f'<w:tcW w:w="7600" w:type="dxa"/>'
            f"<w:vMerge/>"
            f"<w:tcBorders>"
            f'<w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/>'
            f"</w:tcBorders>"
            f"</w:tcPr>"
            f'<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>'
            f"</w:tc>"
        )

        tr1 = f'<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="320" w:hRule="atLeast"/></w:trPr>{box_cell("得 分", rpr_box_hdr)}{box_cell("评卷人", rpr_box_hdr)}{title_cell_row1}</w:tr>'
        tr2 = f'<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="360" w:hRule="atLeast"/></w:trPr>{box_cell(" ", rpr_box_empty)}{box_cell(" ", rpr_box_empty)}{title_cell_row2}</w:tr>'

        tbl = (
            f'<w:p><w:pPr><w:spacing w:before="140" w:after="0"/></w:pPr></w:p>'
            f"<w:tbl>"
            f"<w:tblPr><w:tblW w:w=\"9160\" w:type=\"dxa\"/><w:jc w:val=\"left\"/></w:tblPr>"
            f'<w:tblGrid><w:gridCol w:w="780"/><w:gridCol w:w="780"/><w:gridCol w:w="7600"/></w:tblGrid>'
            f"{tr1}{tr2}"
            f"</w:tbl>"
        )
        self.body_elements.append(tbl)

    def save(self, out_path: Path, footer_label: str) -> None:
        out_path.parent.mkdir(parents=True, exist_ok=True)
        content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
</Types>"""

        rels_root = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""

        doc_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
</Relationships>"""

        styles_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体" w:cs="Times New Roman"/>
        <w:sz w:val="21"/>
        <w:szCs w:val="21"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
</w:styles>"""

        footer_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:jc w:val="center"/></w:pPr>
    <w:r><w:rPr><w:rFonts w:eastAsia="宋体" w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve">{xml_escape(footer_label)}  ·  第 </w:t></w:r>
    <w:fldSimple w:instr="PAGE"/>
    <w:r><w:rPr><w:rFonts w:eastAsia="宋体" w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve"> 页（共 </w:t></w:r>
    <w:fldSimple w:instr="NUMPAGES"/>
    <w:r><w:rPr><w:rFonts w:eastAsia="宋体" w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve"> 页）</w:t></w:r>
  </w:p>
</w:ftr>"""

        # A4 页面: w=11906, h=16838 (twips); 标准高校试卷页边距
        sect_pr = (
            '<w:sectPr>'
            '<w:footerReference w:type="default" r:id="rId2"/>'
            '<w:pgSz w:w="11906" w:h="16838"/>'
            '<w:pgMar w:top="1300" w:right="1360" w:bottom="1300" w:left="1380" w:header="720" w:footer="720" w:gutter="0"/>'
            '</w:sectPr>'
        )

        document_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'<w:body>{"".join(self.body_elements)}{sect_pr}</w:body>'
            '</w:document>'
        )

        with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", content_types)
            zf.writestr("_rels/.rels", rels_root)
            zf.writestr("word/_rels/document.xml.rels", doc_rels)
            zf.writestr("word/styles.xml", styles_xml)
            zf.writestr("word/footer1.xml", footer_xml)
            zf.writestr("word/document.xml", document_xml)


# ---------------------------------------------------------------------------
# 组装《试题卷》与《参考答案及评分细则》
# ---------------------------------------------------------------------------


def default_blank_lines(sec_type: str, compact: bool) -> int:
    if compact:
        return 0
    mapping = {
        "single_choice": 0,
        "multi_choice": 0,
        "true_false": 0,
        "term": 4,
        "short_answer": 7,
        "statute_analysis": 8,
        "辨析": 7,
        "essay": 12,
        "case": 14,
    }
    return mapping.get(sec_type, 6)


def build_exam_docx(data: Dict[str, Any], out_path: Path, is_answer_key: bool, compact: bool) -> None:
    doc = NativeDocxBuilder()
    school_header = data.get("school_header", "法学院期末模拟考试")
    course_name = data.get("course_name", "法学专业课")
    paper_label = data.get("paper_label", "模拟试卷")
    exam_mode = data.get("exam_mode", "闭卷")
    duration = data.get("duration_minutes", 120)
    total_score = data.get("total_score", 100)
    sections: List[Dict[str, Any]] = data.get("sections", [])

    if not is_answer_key:
        # 装订密封线考生信息栏
        doc.add_paragraph(
            "学院：______________  专业年级：______________  学号：______________  姓名：______________",
            font_cn="楷体",
            size_half_pt=20,
            align="center",
            space_after=40,
            parse_markdown_bold=False,
        )
        doc.add_paragraph(
            "………………………密………………………封………………………线………………………（答题不得超过此线）",
            font_cn="楷体",
            size_half_pt=18,
            align="center",
            space_after=160,
            border_bottom=True,
            color="555555",
            parse_markdown_bold=False,
        )

    # 高校标准卷头
    doc.add_paragraph(
        school_header,
        font_cn="宋体",
        size_half_pt=26,
        bold=True,
        align="center",
        space_before=40,
        space_after=60,
        parse_markdown_bold=False,
    )
    main_title = (
        f"《{course_name}》{paper_label} · 参考答案及评分细则"
        if is_answer_key
        else f"《{course_name}》{paper_label}（试题卷）"
    )
    doc.add_paragraph(
        main_title,
        font_cn="黑体",
        size_half_pt=32,
        bold=True,
        align="center",
        space_before=0,
        space_after=100,
        parse_markdown_bold=False,
    )
    doc.add_paragraph(
        f"考试方式：{exam_mode}      考试时间：{duration} 分钟      卷面总分：{total_score} 分",
        font_cn="楷体",
        size_half_pt=21,
        bold=True,
        align="center",
        space_after=140,
        parse_markdown_bold=False,
    )

    if not is_answer_key and sections:
        # 总登分表
        sec_nums = [
            sec.get("number_cn") or CN_NUMS[i % len(CN_NUMS)]
            for i, sec in enumerate(sections)
        ]
        header_row = ["题 号"] + sec_nums + ["总 分", "核分人"]
        score_row = ["得 分"] + [" " for _ in sec_nums] + [" ", " "]
        col_count = len(header_row)
        usable_width = 9160
        first_w = 1000
        last_two_w = 1000
        rem_cols = max(1, col_count - 3)
        each_sec_w = max(700, (usable_width - first_w - 2 * last_two_w) // rem_cols)
        widths = [first_w] + [each_sec_w] * len(sec_nums) + [last_two_w, last_two_w]
        doc.add_table([header_row, score_row], widths, header_bold=True)

        notes = data.get("notes") or [
            "考生作答前请核对试卷页数，字迹工整，使用规范法言法语作答。",
            "主观论述与案例分析题须遵循“法律规范—案情事实涵摄—结论”逻辑展开，仅写结论不给满分。",
        ]
        note_str = "注意事项：" + " ".join(f"{idx+1}.{n}" for idx, n in enumerate(notes))
        doc.add_paragraph(
            note_str,
            font_cn="楷体",
            size_half_pt=19,
            align="both",
            space_before=120,
            space_after=120,
            parse_markdown_bold=False,
        )
    elif is_answer_key:
        doc.add_paragraph(
            "阅卷评分通用说明：主观题按采分关键词与三段论事实涵摄完整度给分；考生表述与参考答案不完全一致，但法理准确、法言法语规范、涵摄严密的，可酌情给满分；闭卷考试未写具体条文号但准确表述法律规范内容的，不扣法条分；盲目编造错误条文序号的，酌情扣 1 分。",
            font_cn="楷体",
            size_half_pt=19,
            align="both",
            space_before=40,
            space_after=160,
            border_bottom=True,
        )

    # 各大题渲染
    for s_idx, sec in enumerate(sections):
        sec_num = sec.get("number_cn") or CN_NUMS[s_idx % len(CN_NUMS)]
        sec_title = sec.get("title", "试题")
        sec_inst = sec.get("instruction", "")
        sec_type = sec.get("type", "short_answer")
        blank_lines = sec.get("answer_lines", default_blank_lines(sec_type, compact))
        if compact:
            blank_lines = 0

        doc.add_section_header_with_score_box(sec_num, sec_title, sec_inst, is_answer_key)

        for q_idx, q in enumerate(sec.get("questions", [])):
            q_no = q.get("no", q_idx + 1)
            q_score = q.get("score")
            score_tag = f"（{q_score} 分）" if q_score and sec_type not in ("single_choice", "multi_choice", "true_false", "term") else ""
            stem = q.get("stem", "")
            is_obj = sec_type in ("single_choice", "multi_choice", "true_false")
            bracket = "  （      ）" if (is_obj and not is_answer_key and "（" not in stem[-8:]) else ""

            doc.add_paragraph(
                f"{q_no}. {stem}{score_tag}{bracket}",
                font_cn="宋体",
                size_half_pt=22,
                bold=is_answer_key,
                align="both",
                space_before=100,
                space_after=60,
                keep_next=True,
            )

            # 选项（客观题）
            for opt in q.get("options", []):
                doc.add_paragraph(
                    f"    {opt}",
                    font_cn="宋体",
                    size_half_pt=21,
                    align="left",
                    space_before=0,
                    space_after=40,
                )

            # 案例子问题（案例分析题）
            for sub in q.get("sub_questions", []):
                doc.add_paragraph(
                    f"    {sub}",
                    font_cn="宋体",
                    size_half_pt=21,
                    bold=not is_answer_key,
                    align="both",
                    space_before=20,
                    space_after=50,
                )

            if not is_answer_key:
                doc.add_blank_lines(blank_lines)
            else:
                ans = q.get("answer", "")
                if ans:
                    doc.add_paragraph(
                        f"**【参考答案】**\n{ans}",
                        font_cn="宋体",
                        size_half_pt=21,
                        align="both",
                        space_before=40,
                        space_after=60,
                    )
                statute = q.get("statute", "")
                if statute:
                    doc.add_paragraph(
                        f"**【法条与规范依据】**\n{statute}",
                        font_cn="宋体",
                        size_half_pt=20,
                        align="both",
                        space_before=20,
                        space_after=60,
                    )
                rubric = q.get("rubric", "")
                if rubric:
                    doc.add_paragraph(
                        f"**【踩分点评分细则】**\n{rubric}",
                        font_cn="楷体",
                        size_half_pt=20,
                        align="both",
                        space_before=20,
                        space_after=60,
                    )
                pitfall = q.get("pitfall", "")
                if pitfall:
                    doc.add_paragraph(
                        f"**【阅卷常见失分警示】** {pitfall}",
                        font_cn="楷体",
                        size_half_pt=20,
                        align="both",
                        space_before=20,
                        space_after=100,
                        color="8B0000",
                    )

    footer_label = f"《{course_name}》{paper_label}（{'参考答案及评分细则' if is_answer_key else '试题卷'}）"
    doc.save(out_path, footer_label)


# ---------------------------------------------------------------------------
# 高校标准试卷 HTML -> A4 PDF 渲染引擎
# ---------------------------------------------------------------------------


def build_exam_html(data: Dict[str, Any], is_answer_key: bool, compact: bool) -> str:
    school_header = html.escape(data.get("school_header", "法学院期末模拟考试"))
    course_name = html.escape(data.get("course_name", "法学专业课"))
    paper_label = html.escape(data.get("paper_label", "模拟试卷"))
    exam_mode = html.escape(str(data.get("exam_mode", "闭卷")))
    duration = html.escape(str(data.get("duration_minutes", 120)))
    total_score = html.escape(str(data.get("total_score", 100)))
    sections: List[Dict[str, Any]] = data.get("sections", [])

    main_title = (
        f"《{course_name}》{paper_label} · 参考答案及评分细则"
        if is_answer_key
        else f"《{course_name}》{paper_label}（试题卷）"
    )

    parts: List[str] = []
    if not is_answer_key:
        parts.append(
            '<div class="seal-box">'
            "<div>学院：______________ &nbsp; 专业年级：______________ &nbsp; 学号：______________ &nbsp; 姓名：______________</div>"
            '<div class="seal-line">…………………………密…………………………封…………………………线…………………………（答题不得超过此线）</div>'
            "</div>"
        )

    parts.append(f'<div class="school-hdr">{school_header}</div>')
    parts.append(f'<h1 class="main-title">{main_title}</h1>')
    parts.append(
        f'<div class="meta-bar">考试方式：{exam_mode} &nbsp;&nbsp;&nbsp;&nbsp; 考试时间：{duration} 分钟 &nbsp;&nbsp;&nbsp;&nbsp; 卷面总分：{total_score} 分</div>'
    )

    if not is_answer_key and sections:
        sec_nums = [
            html.escape(sec.get("number_cn") or CN_NUMS[i % len(CN_NUMS)])
            for i, sec in enumerate(sections)
        ]
        ths = "".join(f"<th>{n}</th>" for n in sec_nums)
        tds = "".join("<td>&nbsp;</td>" for _ in sec_nums)
        parts.append(
            f'<table class="score-table">'
            f"<tr><th>题 号</th>{ths}<th>总 分</th><th>核分人</th></tr>"
            f"<tr><td><strong>得 分</strong></td>{tds}<td>&nbsp;</td><td>&nbsp;</td></tr>"
            f"</table>"
        )
        notes = data.get("notes") or [
            "考生作答前请核对试卷页数，字迹工整，使用规范法言法语作答。",
            "主观论述与案例分析题须遵循“法律规范—案情事实涵摄—结论”逻辑展开，仅写结论不给满分。",
        ]
        note_html = " ".join(f"{i+1}. {html.escape(n)}" for i, n in enumerate(notes))
        parts.append(f'<div class="notes-box"><strong>注意事项：</strong>{note_html}</div>')
    elif is_answer_key:
        parts.append(
            '<div class="notes-box rubric-banner"><strong>阅卷评分通用说明：</strong>主观题按采分关键词与三段论事实涵摄完整度给分；考生表述与参考答案不完全一致，但法理准确、法言法语规范、涵摄严密的，可给满分；闭卷考试未写具体条文号但准确表述法律规范内容的，不扣法条分；盲目编造错误条文序号的，酌情扣 1 分。</div>'
        )

    for s_idx, sec in enumerate(sections):
        sec_num = html.escape(sec.get("number_cn") or CN_NUMS[s_idx % len(CN_NUMS)])
        sec_title = html.escape(sec.get("title", "试题"))
        sec_inst = html.escape(sec.get("instruction", ""))
        sec_type = sec.get("type", "short_answer")
        blank_lines = 0 if compact else sec.get("answer_lines", default_blank_lines(sec_type, compact))

        if is_answer_key:
            parts.append(
                f'<div class="sec-hdr-ans">{sec_num}、{sec_title}（{sec_inst}）</div>'
            )
        else:
            parts.append(
                '<div class="sec-hdr-wrap">'
                '<table class="mini-score"><tr><th>得 分</th><th>评卷人</th></tr><tr><td>&nbsp;</td><td>&nbsp;</td></tr></table>'
                f'<div class="sec-title">{sec_num}、{sec_title}（{sec_inst}）</div>'
                "</div>"
            )

        for q_idx, q in enumerate(sec.get("questions", [])):
            q_no = html.escape(str(q.get("no", q_idx + 1)))
            q_score = q.get("score")
            score_tag = (
                f"（{q_score} 分）"
                if q_score and sec_type not in ("single_choice", "multi_choice", "true_false", "term")
                else ""
            )
            raw_stem = q.get("stem", "")
            is_obj = sec_type in ("single_choice", "multi_choice", "true_false")
            bracket = ' &nbsp;<span class="choice-bracket">（&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;）</span>' if (is_obj and not is_answer_key and "（" not in raw_stem[-8:]) else ""

            stem_cls = "q-stem ans-stem" if is_answer_key else "q-stem"
            parts.append(
                f'<div class="question-block">'
                f'<div class="{stem_cls}">{q_no}. {inline_bold_to_html(raw_stem)}{html.escape(score_tag)}{bracket}</div>'
            )

            opts = q.get("options", [])
            if opts:
                parts.append('<div class="q-options">')
                for opt in opts:
                    parts.append(f'<div class="q-opt">{inline_bold_to_html(opt)}</div>')
                parts.append("</div>")

            subs = q.get("sub_questions", [])
            if subs:
                parts.append('<div class="q-subs">')
                for sub in subs:
                    parts.append(f'<div class="q-sub">{inline_bold_to_html(sub)}</div>')
                parts.append("</div>")

            if not is_answer_key and blank_lines > 0:
                height_px = blank_lines * 28
                parts.append(f'<div class="answer-space" style="height:{height_px}px;"></div>')
            elif is_answer_key:
                parts.append('<div class="ans-card">')
                if q.get("answer"):
                    parts.append(
                        f'<div class="ans-row"><span class="tag tag-ans">【参考答案】</span><div>{inline_bold_to_html(q["answer"])}</div></div>'
                    )
                if q.get("statute"):
                    parts.append(
                        f'<div class="ans-row"><span class="tag tag-law">【法条与规范依据】</span><div>{inline_bold_to_html(q["statute"])}</div></div>'
                    )
                if q.get("rubric"):
                    parts.append(
                        f'<div class="ans-row rubric-text"><span class="tag tag-rubric">【踩分点评分细则】</span><div>{inline_bold_to_html(q["rubric"])}</div></div>'
                    )
                if q.get("pitfall"):
                    parts.append(
                        f'<div class="ans-row pitfall-text"><span class="tag tag-warn">【阅卷常见失分警示】</span> {inline_bold_to_html(q["pitfall"])}</div>'
                    )
                parts.append("</div>")

            parts.append("</div>")

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8"/>
<title>{main_title}</title>
<style>
  @page {{
    size: A4 portrait;
    margin: 20mm 19mm 20mm 21mm;
  }}
  body {{
    font-family: "Songti SC", "STSong", "SimSun", "Noto Serif CJK SC", serif;
    font-size: 11pt;
    line-height: 1.65;
    color: #111;
    margin: 0;
    padding: 0;
  }}
  .seal-box {{
    font-family: "Kaiti SC", "STKaiti", "KaiTi", serif;
    font-size: 10pt;
    text-align: center;
    margin-bottom: 12px;
    color: #333;
  }}
  .seal-line {{
    font-size: 9pt;
    color: #666;
    border-bottom: 1px dashed #666;
    padding-bottom: 4px;
    margin-top: 4px;
  }}
  .school-hdr {{
    text-align: center;
    font-size: 13.5pt;
    font-weight: bold;
    letter-spacing: 1px;
    margin-top: 4px;
  }}
  .main-title {{
    font-family: "Heiti SC", "STHeiti", "SimHei", "PingFang SC", sans-serif;
    text-align: center;
    font-size: 16.5pt;
    margin: 6px 0 8px 0;
    letter-spacing: 1px;
  }}
  .meta-bar {{
    font-family: "Kaiti SC", "STKaiti", "KaiTi", serif;
    text-align: center;
    font-size: 10.5pt;
    font-weight: bold;
    margin-bottom: 12px;
  }}
  .score-table {{
    width: 100%;
    border-collapse: collapse;
    margin: 8px auto 10px auto;
    font-size: 10pt;
  }}
  .score-table th, .score-table td {{
    border: 1px solid #000;
    text-align: center;
    padding: 5px 4px;
    height: 22px;
  }}
  .score-table th {{
    font-family: "Heiti SC", "STHeiti", "SimHei", sans-serif;
    font-weight: bold;
  }}
  .notes-box {{
    font-family: "Kaiti SC", "STKaiti", "KaiTi", serif;
    font-size: 9.8pt;
    line-height: 1.5;
    margin-bottom: 14px;
    padding-bottom: 6px;
    border-bottom: 1px solid #ccc;
  }}
  .sec-hdr-wrap {{
    display: flex;
    align-items: center;
    gap: 12px;
    margin-top: 16px;
    margin-bottom: 8px;
    break-inside: avoid;
    page-break-inside: avoid;
    break-after: avoid;
    page-break-after: avoid;
  }}
  .mini-score {{
    border-collapse: collapse;
    flex-shrink: 0;
    font-size: 9pt;
    break-inside: avoid;
    page-break-inside: avoid;
  }}
  .choice-bracket {{
    white-space: nowrap;
  }}
  .mini-score th, .mini-score td {{
    border: 1px solid #000;
    width: 44px;
    text-align: center;
    padding: 2px 3px;
  }}
  .mini-score td {{
    height: 20px;
  }}
  .sec-title, .sec-hdr-ans {{
    font-family: "Heiti SC", "STHeiti", "SimHei", sans-serif;
    font-size: 12pt;
    font-weight: bold;
  }}
  .sec-hdr-ans {{
    margin-top: 18px;
    margin-bottom: 8px;
    padding-bottom: 3px;
    border-bottom: 1.5px solid #222;
    page-break-after: avoid;
  }}
  .question-block {{
    margin-top: 8px;
    margin-bottom: 8px;
  }}
  .q-stem {{
    text-align: justify;
    page-break-after: avoid;
  }}
  .ans-stem {{
    font-weight: bold;
    margin-top: 10px;
  }}
  .q-options, .q-subs {{
    margin-left: 18px;
    margin-top: 4px;
  }}
  .q-sub {{
    font-weight: bold;
    margin-top: 3px;
  }}
  .answer-space {{
    width: 100%;
  }}
  .ans-card {{
    background: #fafafa;
    border-left: 3px solid #333;
    padding: 8px 12px;
    margin: 6px 0 14px 0;
  }}
  .ans-row {{
    margin-bottom: 6px;
    text-align: justify;
  }}
  .tag {{
    font-family: "Heiti SC", "STHeiti", "SimHei", sans-serif;
    font-weight: bold;
    font-size: 10pt;
  }}
  .rubric-text {{
    font-family: "Kaiti SC", "STKaiti", "KaiTi", serif;
  }}
  .pitfall-text {{
    font-family: "Kaiti SC", "STKaiti", "KaiTi", serif;
    color: #8b0000;
  }}
</style>
</head>
<body>
{"".join(parts)}
</body>
</html>"""


def find_chromium_binary() -> Optional[str]:
    for cand in CHROME_CANDIDATES:
        if os.path.isabs(cand) and os.path.isfile(cand) and os.access(cand, os.X_OK):
            return cand
        resolved = shutil.which(cand)
        if resolved:
            return resolved
    return None


def render_html_to_pdf(html_str: str, pdf_path: Path) -> bool:
    chrome_bin = find_chromium_binary()
    if not chrome_bin:
        return False

    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    if pdf_path.exists():
        pdf_path.unlink()

    with tempfile.TemporaryDirectory() as tmpdir:
        html_file = Path(tmpdir) / "paper.html"
        html_file.write_text(html_str, encoding="utf-8")
        profile_dir = Path(tmpdir) / "chrome_profile"
        cmd = [
            chrome_bin,
            "--headless",
            "--disable-gpu",
            "--no-sandbox",
            "--no-first-run",
            "--no-default-browser-check",
            "--disable-extensions",
            "--disable-background-networking",
            "--disable-sync",
            f"--user-data-dir={profile_dir}",
            "--no-pdf-header-footer",
            f"--print-to-pdf={pdf_path.resolve()}",
            html_file.resolve().as_uri(),
        ]
        proc = subprocess.Popen(
            cmd,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        deadline = time.monotonic() + 30.0
        last_size = -1
        stable_ticks = 0
        while time.monotonic() < deadline:
            ret = proc.poll()
            if pdf_path.exists():
                cur_size = pdf_path.stat().st_size
                if cur_size > 0 and cur_size == last_size:
                    stable_ticks += 1
                    if ret is not None or stable_ticks >= 3:
                        break
                else:
                    last_size = cur_size
                    stable_ticks = 0
            elif ret is not None:
                break
            time.sleep(0.2)

        if proc.poll() is None:
            proc.terminate()
            try:
                proc.wait(timeout=2)
            except subprocess.TimeoutExpired:
                proc.kill()

        return pdf_path.exists() and pdf_path.stat().st_size > 0


def main() -> None:
    parser = argparse.ArgumentParser(description="导出中国高校法学院标准期末模拟试卷（AB双册 .docx + .pdf）")
    parser.add_argument("--input", "-i", help="输入试卷 JSON 文件路径")
    parser.add_argument("--outdir", "-o", default=".", help="输出文件夹路径")
    parser.add_argument("--prefix", "-p", help="输出文件名前缀（默认使用《课程名》_试卷标签）")
    parser.add_argument("--compact", action="store_true", help="省纸紧凑版（试题卷不留大段作答空白）")
    parser.add_argument("--print-schema", action="store_true", help="打印 JSON 格式说明并退出")
    args = parser.parse_args()

    if args.print_schema:
        print(__doc__)
        return

    if not args.input:
        parser.error("必须通过 --input 指定试卷 JSON 文件（或使用 --print-schema 查看格式）")

    in_path = Path(args.input)
    data = json.loads(in_path.read_text(encoding="utf-8"))
    out_dir = Path(args.outdir)
    out_dir.mkdir(parents=True, exist_ok=True)

    course = re.sub(r'[\\/:*?"<>|]+', "_", data.get("course_name", "法学专业课"))
    label = re.sub(r'[\\/:*?"<>|]+', "_", data.get("paper_label", "期末模拟试卷"))
    prefix = args.prefix or f"{course}_{label}"

    paper_docx = out_dir / f"{prefix}_试题卷.docx"
    paper_pdf = out_dir / f"{prefix}_试题卷.pdf"
    ans_docx = out_dir / f"{prefix}_参考答案及评分细则.docx"
    ans_pdf = out_dir / f"{prefix}_参考答案及评分细则.pdf"

    build_exam_docx(data, paper_docx, is_answer_key=False, compact=args.compact)
    build_exam_docx(data, ans_docx, is_answer_key=True, compact=False)

    pdf_ok_1 = render_html_to_pdf(build_exam_html(data, is_answer_key=False, compact=args.compact), paper_pdf)
    pdf_ok_2 = render_html_to_pdf(build_exam_html(data, is_answer_key=True, compact=False), ans_pdf)

    result = {
        "question_paper_docx": str(paper_docx.resolve()),
        "question_paper_pdf": str(paper_pdf.resolve()) if pdf_ok_1 else None,
        "answer_key_docx": str(ans_docx.resolve()),
        "answer_key_pdf": str(ans_pdf.resolve()) if pdf_ok_2 else None,
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
