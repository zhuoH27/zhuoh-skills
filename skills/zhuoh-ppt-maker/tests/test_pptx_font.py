# -*- coding: utf-8 -*-
"""set_fonts.set_run_fonts() 行为实测：a:latin/a:ea/a:cs 三属性写入（文本框与表格单元格）、latin→ea→cs schema 顺序、保存重开持久。

用法（相对本 skill 目录）：python -m pytest tests/test_pptx_font.py
"""
from __future__ import annotations

import io
import sys
from pathlib import Path

from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Pt

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
from set_fonts import set_run_fonts  # noqa: E402


def _make_run(text: str = "测试"):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Pt(0), Pt(0), Pt(120), Pt(30))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = text
    return prs, run


def _font_attrs(prs, run):
    set_run_fonts(run)
    bio = io.BytesIO()
    prs.save(bio)
    bio.seek(0)
    prs2 = Presentation(bio)
    run2 = prs2.slides[0].shapes[0].text_frame.paragraphs[0].runs[0]
    rPr = run2._r.get_or_add_rPr()
    return {
        "latin": rPr.find(qn("a:latin")),
        "ea": rPr.find(qn("a:ea")),
        "cs": rPr.find(qn("a:cs")),
        "rPr": rPr,
    }


def test_three_attrs_written():
    prs, run = _make_run()
    a = _font_attrs(prs, run)
    assert a["latin"] is not None and a["latin"].get("typeface") == "Times New Roman"
    assert a["ea"] is not None and a["ea"].get("typeface") == "Microsoft YaHei"
    assert a["cs"] is not None and a["cs"].get("typeface") == "Times New Roman"


def test_schema_order_latin_ea_cs():
    prs, run = _make_run()
    a = _font_attrs(prs, run)
    tags = [child.tag for child in a["rPr"]]
    idx = [tags.index(qn(t)) for t in ("a:latin", "a:ea", "a:cs")]
    assert idx == sorted(idx), f"schema 顺序错误: {tags}"


def test_table_cell_run_fonts():
    """表格单元格 run 同样写入三属性并经保存重开持久（SKILL.md 要求表格一并检查）。"""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    table = slide.shapes.add_table(1, 1, Pt(0), Pt(0), Pt(120), Pt(30)).table
    run = table.cell(0, 0).text_frame.paragraphs[0].add_run()
    run.text = "表内文字"
    set_run_fonts(run)
    bio = io.BytesIO()
    prs.save(bio)
    bio.seek(0)
    prs2 = Presentation(bio)
    run2 = prs2.slides[0].shapes[0].table.cell(0, 0).text_frame.paragraphs[0].runs[0]
    rPr = run2._r.get_or_add_rPr()
    for tag, expect in (("a:latin", "Times New Roman"), ("a:ea", "Microsoft YaHei"), ("a:cs", "Times New Roman")):
        el = rPr.find(qn(tag))
        assert el is not None and el.get("typeface") == expect, tag


if __name__ == "__main__":
    for fn in (test_three_attrs_written, test_schema_order_latin_ea_cs, test_table_cell_run_fonts):
        fn()
        print(f"PASS {fn.__name__}")
