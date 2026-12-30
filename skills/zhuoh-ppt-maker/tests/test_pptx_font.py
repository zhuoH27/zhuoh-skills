# -*- coding: utf-8 -*-
"""set_fonts.py 测试：三属性写入、schema 顺序、旧属性乱序/超链接修复、保存重开持久、预览字体解析。

直接运行（无 pytest 时）也可执行全部 test_* 函数；含 tmp_path 参数的用例由 pytest 驱动。
"""
from __future__ import annotations

import io
import sys
import zipfile
from lxml import etree
from pathlib import Path

from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Pt

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
from set_fonts import make_render_copy, resolve_fonts, set_run_fonts  # noqa: E402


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


def _assert_order(rPr):
    tags = [child.tag for child in rPr]
    idx = [tags.index(qn(t)) for t in ("a:latin", "a:ea", "a:cs")]
    assert idx == sorted(idx), f"schema 顺序错误: {tags}"
    assert len(rPr.findall(qn("a:latin"))) == 1
    assert len(rPr.findall(qn("a:ea"))) == 1
    assert len(rPr.findall(qn("a:cs"))) == 1


def test_three_attrs_written():
    prs, run = _make_run()
    a = _font_attrs(prs, run)
    assert a["latin"] is not None and a["latin"].get("typeface") == "Times New Roman"
    assert a["ea"] is not None and a["ea"].get("typeface") == "Microsoft YaHei"
    assert a["cs"] is not None and a["cs"].get("typeface") == "Times New Roman"


def test_schema_order_latin_ea_cs():
    prs, run = _make_run()
    a = _font_attrs(prs, run)
    _assert_order(a["rPr"])


def test_table_cell_run_fonts():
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
    _assert_order(rPr)


def test_preexisting_scrambled_props_and_hyperlink_order():
    prs, run = _make_run("带链接文本")
    run.hyperlink.address = "https://example.com"
    rPr = run._r.get_or_add_rPr()
    # 人为制造乱序与重复：cs 在 latin 前、重复 ea，hlinkClick 也已存在
    for el in rPr.findall(qn("a:ea")):
        rPr.remove(el)
    cs_old = rPr.makeelement(qn("a:cs"), {"typeface": "OldCS"})
    ea_old = rPr.makeelement(qn("a:ea"), {"typeface": "OldEA"})
    rPr.insert(0, cs_old)
    rPr.insert(1, ea_old)
    rPr.append(rPr.makeelement(qn("a:ea"), {"typeface": "DupEA"}))

    set_run_fonts(run)
    tags = [ch.tag for ch in rPr]
    names = [t.split("}")[-1] for t in tags]
    i_l, i_e, i_c = names.index("latin"), names.index("ea"), names.index("cs")
    assert i_l < i_e < i_c < names.index("hlinkClick"), names
    _assert_order(rPr)


def test_resolve_fonts_prefers_sc_and_metric_serif():
    fc = "Noto Sans CJK SC,Noto Sans CJK SC Bold\nNoto Sans CJK JP\nLiberation Serif\n"
    zh, en, warnings = resolve_fonts(fc)
    assert (zh, en) == ("Noto Sans CJK SC", "Liberation Serif")
    assert any("改用「Noto Sans CJK SC」" in w for w in warnings)
    assert not any("不可控" in w or "日文字形" in w for w in warnings)
    zh_wqy, _, wq = resolve_fonts(fc + "WenQuanYi Zen Hei\n", zh="WenQuanYi Zen Hei", en="Liberation Serif")
    assert zh_wqy == "WenQuanYi Zen Hei" and wq == []
    zh2, en2, w2 = resolve_fonts("Microsoft YaHei\nTimes New Roman\n")
    assert (zh2, en2) == ("Microsoft YaHei", "Times New Roman")
    assert not any("本机未安装" in w or "不可控" in w for w in w2)


def test_make_render_copy_preserves_delivery_original(tmp_path: Path):
    prs, run = _make_run("禽蛋夹持测试 95.2%")
    set_run_fonts(run)
    src = tmp_path / "deliver.pptx"
    preview = tmp_path / "preview" / "render.pptx"
    prs.save(src)
    zh, en, _ = resolve_fonts("Noto Sans CJK SC\nLiberation Serif\n")
    assert (zh, en) == ("Noto Sans CJK SC", "Liberation Serif")
    # 显式调用 make_render_copy，并验证原稿 XML 字体未被改掉
    used_zh, used_en, _ = make_render_copy(src, preview)
    orig_run = Presentation(str(src)).slides[0].shapes[0].text_frame.paragraphs[0].runs[0]
    orig_rpr = orig_run._r.get_or_add_rPr()
    assert orig_rpr.find(qn("a:latin")).get("typeface") == "Times New Roman"
    pv_run = Presentation(str(preview)).slides[0].shapes[0].text_frame.paragraphs[0].runs[0]
    pv_rpr = pv_run._r.get_or_add_rPr()
    assert pv_rpr.find(qn("a:ea")).get("typeface") == used_zh
    assert pv_rpr.find(qn("a:latin")).get("typeface") == used_en



def test_make_render_copy_rewrites_theme_and_master_defaults(tmp_path: Path, monkeypatch):
    monkeypatch.setattr("set_fonts.resolve_fonts", lambda zh, en: (zh, en, []))
    prs = Presentation()
    # 占位符 run 不设置显式字体，测试主题/母版继承路径
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text_frame.text = "继承主题字体的标题"
    src = tmp_path / "theme_src.pptx"
    dst = tmp_path / "theme_preview.pptx"
    prs.save(src)

    orig_theme_blobs = {
        p.partname: p.blob for p in prs.part.package.iter_parts()
        if p.content_type == "application/vnd.openxmlformats-officedocument.theme+xml"
    }
    make_render_copy(src, dst, zh="TestZhFont", en="TestEnFont")
    assert orig_theme_blobs, "应存在主题 part"

    with zipfile.ZipFile(src) as z1, zipfile.ZipFile(dst) as z2:
        names = [n for n in z1.namelist() if n.startswith("ppt/theme/") and n.endswith(".xml")]
        assert names
        for n in names:
            if not z1.read(n).startswith(b"<?xml"):
                pass
            r1 = etree.fromstring(z1.read(n))
            r2 = etree.fromstring(z2.read(n))
            ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
            for tag in ("majorFont", "minorFont"):
                m1 = r1.find(f".//a:{tag}", ns)
                m2 = r2.find(f".//a:{tag}", ns)
                # 原稿 theme 未被改写；预览副本 theme 已改
                assert m1.find("a:latin", ns).get("typeface") != "TestEnFont"
                assert m2.find("a:latin", ns).get("typeface") == "TestEnFont"
                assert m2.find("a:ea", ns).get("typeface") == "TestZhFont"


if __name__ == "__main__":
    test_three_attrs_written()
    test_schema_order_latin_ea_cs()
    test_table_cell_run_fonts()
    test_preexisting_scrambled_props_and_hyperlink_order()
    test_resolve_fonts_prefers_sc_and_metric_serif()
    print("PASS non-fixture font tests")
