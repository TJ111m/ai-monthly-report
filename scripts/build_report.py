#!/usr/bin/env python3
"""Build a Chinese weekly/monthly work report DOCX from report_outline.json."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
except ImportError:
    print("Missing python-docx. Install with: pip install python-docx", file=sys.stderr)
    sys.exit(1)


def set_run_font(run, *, east_asia="宋体", ascii_font="Calibri", size=11, bold=False, code=False):
    run.bold = bold
    run.font.size = Pt(size)
    if code:
        run.font.name = "Consolas"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Consolas")
        run.font.color.rgb = RGBColor(0x1F, 0x29, 0x37)
    else:
        run.font.name = ascii_font
        run._element.rPr.rFonts.set(qn("w:eastAsia"), east_asia)


def add_para(doc, text, *, bold=False, size=11, space_after=6, first_line_indent=False, center=False):
    p = doc.add_paragraph()
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_after = Pt(space_after)
    pf.space_before = Pt(0)
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    if first_line_indent:
        pf.first_line_indent = Cm(0.74)
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold)
    return p


def add_code_block(doc, text: str):
    if not text or not str(text).strip():
        return
    for line in str(text).replace("\r\n", "\n").split("\n"):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing = 1.0
        run = p.add_run(line if line else " ")
        set_run_font(run, size=9, code=True)


def strip_prefix(text: str, prefixes: tuple[str, ...]) -> str:
    t = (text or "").strip()
    for p in prefixes:
        if t.startswith(p):
            return t[len(p) :].lstrip(" ：:")
    return t


def add_section_body(doc, sec: dict):
    goal = sec.get("goal") or ""
    approach = sec.get("approach") or ""
    hardships = sec.get("hardships") or ""
    result = sec.get("result") or ""

    if goal:
        g = strip_prefix(goal, ("要实现的功能",))
        add_para(doc, f"要实现的功能：{g}", first_line_indent=True)
    if approach:
        a = strip_prefix(approach, ("思路与实现",))
        add_para(doc, f"思路与实现：{a}", first_line_indent=True)

    commands = sec.get("commands") or []
    code = sec.get("code") or ""
    if commands or code:
        if code and not commands:
            add_para(doc, "关键代码如下。")
            add_code_block(doc, code)
        elif commands and not code:
            add_para(doc, "关键命令采用以下形式执行，确保执行环境一致。")
            add_code_block(doc, "\n".join(commands))
        else:
            add_para(doc, "关键命令与代码如下。")
            add_code_block(doc, "\n".join(commands) + ("\n\n" + code if code else ""))

    if hardships:
        h = strip_prefix(hardships, ("遇到的困难与解决",))
        add_para(doc, f"遇到的困难与解决：{h}", first_line_indent=True)
    if result:
        r = strip_prefix(result, ("成果",))
        add_para(doc, f"成果：{r}", first_line_indent=True)

    for img in sec.get("images") or []:
        path = Path(img.get("path") or "")
        caption = img.get("caption") or "效果如图所示。"
        if caption:
            add_para(doc, caption)
        if path.is_file():
            try:
                doc.add_picture(str(path), width=Cm(14.5))
                doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
            except Exception as exc:  # noqa: BLE001
                add_para(doc, f"[图片插入失败: {path.name} ({exc})]")
        else:
            add_para(doc, f"[缺图: {path}]")


def build_toc_lines(data: dict) -> list[str]:
    lines = ["1 工作概述"]
    themes = data.get("themes") or []
    for i, th in enumerate(themes, start=1):
        lines.append(f"1.{i} {th.get('title', '')}")
    for i, th in enumerate(themes):
        chap_no = i + 2
        lines.append(f"{chap_no}{th.get('detail_chapter_title') or (th.get('title', '') + '详细内容')}")
        for sec in th.get("sections") or []:
            lines.append(f"{sec.get('id', '')} {sec.get('title', '')}")
        if th.get("command_appendix"):
            lines.append(f"{chap_no}.{len(th.get('sections') or []) + 1} 关键配置与命令节选")
        if th.get("summary"):
            offset = 1 + (1 if th.get("command_appendix") else 0)
            lines.append(f"{chap_no}.{len(th.get('sections') or []) + offset} 总结")
    return lines


def build(outline_path: Path, out_path: Path) -> None:
    data = json.loads(outline_path.read_text(encoding="utf-8"))
    doc = Document()

    for section in doc.sections:
        section.top_margin = Cm(2.2)
        section.bottom_margin = Cm(2.2)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)

    title = data.get("title") or "工作月报"
    author = data.get("author") or "张三"
    date = data.get("date") or ""

    add_para(doc, title, bold=True, size=22, center=True, space_after=18)
    add_para(doc, f"姓名：{author}", size=12, center=True, space_after=4)
    add_para(doc, f"日期：{date}", size=12, center=True, space_after=18)

    add_para(doc, "目  录", bold=True, size=14, center=True, space_after=10)
    for line in build_toc_lines(data):
        add_para(doc, line, size=10.5, space_after=2)

    doc.add_page_break()
    add_para(doc, title, bold=True, size=16, space_after=12)
    add_para(doc, "1 工作概述", bold=True, size=14, space_after=8)

    themes = data.get("themes") or []
    for i, th in enumerate(themes, start=1):
        add_para(doc, f"1.{i} {th.get('title', '')}", bold=True, size=12, space_after=6)
        if th.get("overview"):
            add_para(doc, th["overview"], first_line_indent=True)
        bullets = th.get("bullets") or []
        if bullets:
            if i > 0:
                # keep sample flavor for second+ themes
                pass
            for b in bullets:
                add_para(doc, b, space_after=3)

    for i, th in enumerate(themes):
        chap_no = i + 2
        chap_title = th.get("detail_chapter_title") or f"{th.get('title', '')}详细内容"
        add_para(doc, f"{chap_no}{chap_title}", bold=True, size=14, space_after=8)

        for sec in th.get("sections") or []:
            add_para(
                doc,
                f"{sec.get('id', '')}  {sec.get('title', '')}",
                bold=True,
                size=12,
                space_after=6,
            )
            add_section_body(doc, sec)

        appendix = th.get("command_appendix") or []
        n = len(th.get("sections") or [])
        if appendix:
            add_para(doc, f"{chap_no}.{n + 1} 关键配置与命令节选", bold=True, size=12)
            for item in appendix:
                name = item.get("name") or ""
                cmd = item.get("command") or ""
                if name:
                    add_para(doc, name, bold=True, size=10.5, space_after=2)
                if cmd:
                    add_code_block(doc, cmd)

        if th.get("summary"):
            offset = 1 + (1 if appendix else 0)
            add_para(doc, f"{chap_no}.{n + offset} 总结", bold=True, size=12)
            add_para(doc, th["summary"], first_line_indent=True)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    print(f"Wrote {out_path}")


def main() -> None:
    ap = argparse.ArgumentParser(description="Build AI monthly/weekly report DOCX")
    ap.add_argument("--outline", required=True, help="Path to report_outline.json")
    ap.add_argument("--out", required=True, help="Output .docx path")
    ap.add_argument("--sample", default="", help="Optional sample docx (reserved)")
    args = ap.parse_args()
    build(Path(args.outline), Path(args.out))


if __name__ == "__main__":
    main()
