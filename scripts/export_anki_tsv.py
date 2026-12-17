#!/usr/bin/env python3
"""
export_anki_tsv.py
将 01-recitation-guide.md（兼容「体系内嵌题型版」与「48小时纯题型分册版」）
中的名词解释与简答题自动提取为可直接导入 Anki 的 UTF-8 .tsv 记忆卡包。

用法：
  python3 export_anki_tsv.py --input 01-recitation-guide.md --output cards.tsv --course 民法总则
"""

from __future__ import annotations

import argparse
import html
import json
import re
from pathlib import Path
from typing import List, Tuple


def md_to_anki_html(text: str) -> str:
    escaped = html.escape(text.strip())
    escaped = re.sub(r"\*\*(.+?)\*\*", r'<b style="color:#b22222;">\1</b>', escaped)
    escaped = escaped.replace("\t", " ").replace("\n", "<br>")
    return escaped


def extract_cards(md_text: str, course: str) -> List[Tuple[str, str, str]]:
    """返回 [(Front, Back, Tags), ...]。"""
    cards: List[Tuple[str, str, str]] = []
    lines = md_text.splitlines()
    cur_chapter = "通用章节"
    cur_topic = ""
    mode = ""  # "term", "short", "book_term", "book_short"
    cur_question = ""
    buf: List[str] = []

    def flush() -> None:
        nonlocal buf, cur_question, mode
        content = "\n".join(x for x in buf if x.strip()).strip()
        if not content:
            buf = []
            return
        safe_ch = re.sub(r"\s+", "_", cur_chapter)
        if mode in ("term", "book_term"):
            # 优先从非引用正文首行 **概念名** 提取词条名，避免误取 > 引用块中的助记提示标题
            non_quote_lines = [ln.strip() for ln in buf if ln.strip() and not ln.strip().startswith(">")]
            first_body = non_quote_lines[0] if non_quote_lines else content
            m = re.match(r"^\*\*(.+?)\*\*", first_body)
            term_name = m.group(1) if m else (cur_question or cur_topic or "名词解释")
            front = f"【{course} · 名词解释】{html.escape(term_name)}"
            back = md_to_anki_html(content)
            cards.append((front, back, f"{course} {safe_ch} 名词解释"))
        elif mode in ("short", "book_short"):
            q_title = cur_question or (f"简述：{cur_topic}" if cur_topic else "简答题")
            front = f"【{course} · 简答】{html.escape(q_title)}"
            back = md_to_anki_html(content)
            cards.append((front, back, f"{course} {safe_ch} 简答题"))
        buf = []

    for line in lines:
        s = line.strip()
        if s.startswith("## "):
            flush()
            hdr = re.sub(r"`.*`", "", s[3:]).strip()
            cur_chapter = hdr
            if "名词解释" in hdr:
                mode = "book_term"
            elif "简答" in hdr or "法条分析" in hdr:
                mode = "book_short"
            else:
                mode = ""
            continue

        if s.startswith("### "):
            flush()
            sub = re.sub(r"`.*`", "", s[4:]).strip()
            sub = re.sub(r"^\d+[\.、]\s*", "", sub)
            if mode in ("book_term", "book_short"):
                cur_question = sub
            else:
                cur_topic = re.sub(r"^考点\s*[\d\.]+\s*", "", sub)
                mode = ""
            continue

        if s.startswith("#### "):
            flush()
            h4 = s[5:].strip()
            if "名词解释" in h4:
                mode = "term"
                cur_question = cur_topic
            elif "简答" in h4 or "采分框" in h4:
                mode = "short"
                m_q = re.search(r"[：:](.+?)】", h4)
                cur_question = m_q.group(1).strip() if m_q else f"简述{cur_topic}"
            else:
                mode = ""
            continue

        if s.startswith("---"):
            flush()
            continue

        if mode:
            buf.append(line)

    flush()
    return cards


def main() -> None:
    parser = argparse.ArgumentParser(description="从法学背诵讲义提取 Anki 记忆卡 (.tsv)")
    parser.add_argument("--input", "-i", required=True, help="输入 Markdown 讲义路径")
    parser.add_argument("--output", "-o", required=True, help="输出 .tsv 文件路径")
    parser.add_argument("--course", "-c", default="法学期末", help="课程名称标签")
    args = parser.parse_args()

    in_path = Path(args.input)
    out_path = Path(args.output)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    cards = extract_cards(in_path.read_text(encoding="utf-8"), args.course)
    out_lines = [
        "#separator:tab",
        "#html:true",
        "#tags column:3",
    ]
    for front, back, tags in cards:
        out_lines.append(f"{front}\t{back}\t{tags}")

    out_path.write_text("\n".join(out_lines) + "\n", encoding="utf-8")
    print(
        json.dumps(
            {
                "anki_tsv": str(out_path.resolve()),
                "card_count": len(cards),
            },
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
