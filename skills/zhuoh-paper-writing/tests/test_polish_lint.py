# -*- coding: utf-8 -*-
"""polish_lint.py 规则精度、白名单与 .docx 抽取测试。"""
from __future__ import annotations

import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
import polish_lint as pl  # noqa: E402


def rule_nos(line: str) -> list[int]:
    return [no for no, _ in pl.scan_line(line)]


def test_rule4_false_positives_suppressed():
    allowed = [
        "前期研究已报道该方法（张三, 2021）。",
        "Prior work supports this (Smith et al., 2021).",
        "多项研究一致（张三等，2020；李四, 2022）。",
        "样本量为（n=30），另一组（N = 120）。",
        "差异显著（P<0.05）或（p = 0.01）。",
        "置信区间为（95% CI: 1.2–2.3）。",
        "如式（1）所示，第（2）项见（2021）与（2020, 2021）。",
        "详见（图1A）与（表 2）及（Eq. 3）。",
        "统计量 F(1, 23)=4.56 达到显著。",
    ]
    for s in allowed:
        assert 4 not in rule_nos(s), f"误报: {s} -> {rule_nos(s)}"


def test_rule4_true_positives_still_flagged():
    for s in ("准确率达到（95.2%）。", "误差降低了（18.6%）。", "单产提高了（12.4%）。"):
        assert 4 in rule_nos(s), f"漏报: {s}"


def test_quote_rule_flags_repeat_and_suowei_only():
    # 同一行两个不同首现术语不报；跨行重复同一短术语才报
    assert 2 not in rule_nos("本文提出“柔性夹持”与“主动顺应”两个概念。")
    seen: dict[str, int] = {}
    assert 2 not in [no for no, _ in pl.scan_line("本文提出“柔性夹持”方法。", seen, 1)]
    assert 2 in [no for no, _ in pl.scan_line("后文再次强调“柔性夹持”的优点。", seen, 2)]
    assert 2 in rule_nos('所谓"万能方法"并不成立。')
    assert 2 not in rule_nos('引文“这是一个很长很长的直接引语句子超过十五个字”后文再引“这是一个很长很长的直接引语句子超过十五个字”。')


def test_rule4_context_cues_and_pure_num():
    assert 4 in rule_nos("准确率达到（95）。")
    assert 4 in rule_nos("夹持力为（2 N）。")
    assert 4 not in rule_nos("样品在（60 °C）下干燥 2 h。")
    assert 4 not in rule_nos("文献（1）与式（2）已给出。")


def test_lint_file_quote_state_is_per_file(tmp_path: Path):
    a = tmp_path / "a.md"
    b = tmp_path / "b.md"
    a.write_text("本文提出“柔性夹持”方法。\n", encoding="utf-8")
    b.write_text("后续讨论“柔性夹持”效果。\n", encoding="utf-8")
    assert pl.lint_file(a) == [] and pl.lint_file(b) == []


def test_markdown_skips_headings_and_tables(tmp_path: Path):
    md = tmp_path / "draft.md"
    md.write_text(
        "# 通过实验实现目标\n| 结果 | 通过测试实现 |\n|---|---|\n正文准确率达到（95.2%）。\n",
        encoding="utf-8",
    )
    hits = pl.lint_file(md)
    assert len(hits) == 1 and ":4: [4." in hits[0]


def test_docx_skips_headings_tables_and_deleted_runs(tmp_path: Path):
    # 纯标准库构造最小 OOXML document.xml，不依赖 python-docx
    xml = (
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:body>'
        '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>首先，具有重要意义</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>准确率达到（95.2%）。</w:t></w:r>'
        '<w:del><w:r><w:t>首先，具有重要意义</w:t></w:r></w:del></w:p>'
        '<w:p><w:r><w:t>如式（1）所示，结果见（李四, 2022）。</w:t></w:r></w:p>'
        '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>通过实验实现目标，具有重要意义</w:t></w:r></w:p>'
        '</w:tc></w:tr></w:tbl>'
        '</w:body></w:document>'
    )
    path = tmp_path / "paper.docx"
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("word/document.xml", xml.encode("utf-8"))

    hits = pl.lint_file(path)
    assert len(hits) == 1, hits
    assert ":2: [4." in hits[0], hits


def test_docx_textbox_not_duplicated_and_scope_reported(tmp_path: Path, capsys):
    xml = (
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:body>'
        '<w:p><w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>准确率达到（95.2%）。</w:t></w:r></w:p>'
        '</w:txbxContent></w:drawing></w:r></w:p>'
        '<w:p><w:r><w:t>正常表达一段结果。</w:t></w:r></w:p>'
        '</w:body></w:document>'
    )
    p = tmp_path / "tb.docx"
    with zipfile.ZipFile(p, "w") as zf:
        zf.writestr("word/document.xml", xml.encode("utf-8"))
    hits = pl.lint_file(p)
    assert len(hits) == 1 and "准确率达到" in hits[0], hits
    assert pl.main(["polish_lint.py", str(p)]) == 1
    assert "标题、表格、脚注/尾注、批注未纳入" in capsys.readouterr().out

    clean = tmp_path / "clean.md"
    clean.write_text("本文给出方法定义与结果分析。\n", encoding="utf-8")
    assert pl.main(["polish_lint.py", str(clean)]) == 0
    out = capsys.readouterr().out
    assert "未命中" in out and "未纳入" in out


def test_invalid_docx_and_missing_file_exit_2(tmp_path: Path, capsys):
    bad = tmp_path / "bad.docx"
    bad.write_bytes(b"not a zip file")
    missing = tmp_path / "missing.txt"
    assert pl.main(["polish_lint.py", str(bad)]) == 2
    assert pl.main(["polish_lint.py", str(missing)]) == 2
    assert pl.main(["polish_lint.py"]) == 2
