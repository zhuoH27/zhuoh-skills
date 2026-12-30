# -*- coding: utf-8 -*-
"""PPTX 字体工具（zhuoh-ppt-maker）：运行级字体写入、本机字体检查、预览副本生成。

- set_run_fonts：重写 a:latin/a:ea/a:cs 并保证 schema 顺序；兼容修改旧 run 中已有的
  乱序或重复属性，且不会插到 a:hlinkClick / a:sym 等后续元素之后。
- resolve_fonts：解析 fc-list 输出，为本机缺失字体选可用替代（优先简中字体与
  Liberation Serif），并返回风险说明。
- make_render_copy：生成仅供 LibreOffice 渲染目检的字体替换副本，不改动交付原稿。

用法:
  python set_fonts.py --check-fonts [zh_font]
  python set_fonts.py --render-copy <in.pptx> <out_preview.pptx> [zh_font]
"""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

from pptx import Presentation
from pptx.oxml.ns import qn

AFTER_CS_TAGS = {
    qn(t) for t in ("a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst")
}
ZH_FALLBACKS = (
    "Noto Sans CJK SC",
    "Source Han Sans SC",
    "Source Han Sans CN",
    "WenQuanYi Micro Hei",
    "WenQuanYi Zen Hei",
    "Noto Sans CJK JP",
)
EN_FALLBACKS = ("Liberation Serif", "Nimbus Roman", "DejaVu Serif")


def set_run_fonts(run, zh="Microsoft YaHei", en="Times New Roman"):
    """重写 run 的 a:latin / a:ea / a:cs，保持 latin→ea→cs 顺序并兼容已有元素。"""
    if not zh or not en:
        raise ValueError("zh 与 en 字体名不能为空")
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        for el in rPr.findall(qn(tag)):
            rPr.remove(el)

    latin = rPr.makeelement(qn("a:latin"), {"typeface": en})
    ea = rPr.makeelement(qn("a:ea"), {"typeface": zh})
    cs = rPr.makeelement(qn("a:cs"), {"typeface": en})

    anchor = next((ch for ch in rPr if ch.tag in AFTER_CS_TAGS), None)
    for el in (latin, ea, cs):
        if anchor is not None:
            anchor.addprevious(el)
        else:
            rPr.append(el)


def parse_fc_families(fc_output: str) -> set[str]:
    """解析 `fc-list : family` 输出（一行可能含逗号分隔的多个字族名），返回小写集合。"""
    families: set[str] = set()
    for line in fc_output.splitlines():
        for part in line.split(","):
            name = part.strip().lower()
            if name:
                families.add(name)
    return families


def resolve_fonts(fc_output=None, zh="Microsoft YaHei", en="Times New Roman"):
    """返回 (zh_resolved, en_resolved, warnings)，用于本机渲染预览，不强行改交付字体。"""
    warnings: list[str] = []
    if fc_output is None:
        try:
            proc = subprocess.run(
                ["fc-list", ":", "family"],
                capture_output=True, text=True, timeout=15, check=False,
            )
            fc_output = proc.stdout if proc.returncode == 0 else ""
        except (OSError, subprocess.SubprocessError):
            fc_output = ""
        if not fc_output:
            warnings.append("fc-list 不可用或未返回字族，无法核对本机字体；渲染可能发生未知回退")
            return zh, en, warnings

    available = parse_fc_families(fc_output)
    zh_res, en_res = zh, en

    if zh.lower() not in available:
        zh_res = next((c for c in ZH_FALLBACKS if c.lower() in available), zh)
        if zh_res.lower() in available:
            warnings.append(f"本机未安装中文字体「{zh}」，渲染预览改用「{zh_res}」")
        else:
            warnings.append(f"本机未安装「{zh}」及常见备选简中字体，中文字体回退不可控")
    if zh_res.lower().endswith("jp"):
        warnings.append(f"「{zh_res}」为日文字形字族，部分汉字字形可能与大陆规范不同")
    elif zh_res.lower().startswith("noto sans cjk"):
        warnings.append(
            f"「{zh_res}」为 TTC 字体合集，本机 LibreOffice 实测可能嵌入 JP 面字形"
            "（全宽汉字步进宽度一致，不影响换行/溢出判断）；若需严格简中字形目检，"
            '可加第 3 参数指定非合集字族，如 "WenQuanYi Zen Hei"'
        )

    if en.lower() not in available:
        en_res = next((c for c in EN_FALLBACKS if c.lower() in available), en)
        if en_res.lower() in available:
            warnings.append(f"本机未安装西文字体「{en}」，渲染预览改用「{en_res}」")
        else:
            warnings.append(f"本机未安装「{en}」及备选衬线字体，西文回退不可控")
    return zh_res, en_res, warnings


def _iter_runs(shapes):
    for shape in shapes:
        if getattr(shape, "has_text_frame", False):
            for p in shape.text_frame.paragraphs:
                yield from p.runs
        if getattr(shape, "has_table", False):
            for row in shape.table.rows:
                for cell in row.cells:
                    for p in cell.text_frame.paragraphs:
                        yield from p.runs
        if hasattr(shape, "shapes"):
            yield from _iter_runs(shape.shapes)


def make_render_copy(src, dst, zh="Microsoft YaHei", en="Times New Roman"):
    """把已有文字 run 替换为本机可渲染字体后另存预览副本；交付原稿保持不变。"""
    src_p, dst_p = Path(src), Path(dst)
    if src_p.resolve() == dst_p.resolve():
        raise ValueError("预览副本路径必须与交付原稿不同，禁止覆盖交付原稿")
    zh_res, en_res, warnings = resolve_fonts(zh=zh, en=en)
    prs = Presentation(str(src_p))
    for slide in prs.slides:
        for run in _iter_runs(slide.shapes):
            set_run_fonts(run, zh=zh_res, en=en_res)
    dst_p.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(dst_p))
    return zh_res, en_res, warnings


def main(argv: list[str]) -> int:
    if len(argv) in (2, 3) and argv[1] == "--check-fonts":
        zh_req = argv[2] if len(argv) == 3 else "Microsoft YaHei"
        zh, en, warnings = resolve_fonts(zh=zh_req)
        print(f"预览中文：{zh}；预览西文：{en}")
        for w in warnings:
            print(f"[注意] {w}")
        return 0
    if len(argv) in (4, 5) and argv[1] == "--render-copy":
        zh_req = argv[4] if len(argv) == 5 else "Microsoft YaHei"
        try:
            zh, en, warnings = make_render_copy(argv[2], argv[3], zh=zh_req)
        except (OSError, ValueError) as e:
            print(f"错误: {e}", file=sys.stderr)
            return 2
        print(f"预览副本已生成（非交付件）：{argv[3]} | 中文={zh} 西文={en}")
        for w in warnings:
            print(f"[注意] {w}")
        return 0
    print(__doc__, file=sys.stderr)
    return 2


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
