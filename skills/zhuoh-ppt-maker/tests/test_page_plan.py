# -*- coding: utf-8 -*-
"""page_plan.py 任务单与逐页稿结构校验测试。"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
import page_plan as pp  # noqa: E402


def filled_brief(missing: str | None = None) -> str:
    vals = {
        "讲给谁听": "组会师生",
        "线上/线下": "线下",
        "总时长": "30分钟",
        "听完带走什么": "理解核心方法与边界",
        "最想强调的观点": "方法有效但有前提",
    }
    lines = ["# 分享任务单"]
    for k in pp.BRIEF_FIELDS:
        lines.append(f"- {k}：" + ("" if k == missing else vals[k]))
    return "\n".join(lines) + "\n"


def valid_plan() -> str:
    return (
        "# 逐页设计稿\n\n"
        "| 页码 | 本页任务 | 核心信息（标题句） | 视觉主体 | 备注 |\n"
        "|---|---|---|---|---|\n"
        "| 1 | 交代痛点 | 现有方法在低温下失效 | 失效率对比图 |  |\n"
        "| 2 | 给出方案 | 柔性夹爪降低峰值应力 | 装置原理图 |  |\n"
    )


def test_blank_brief_template_fails():
    issues = pp.check_brief(pp.BRIEF_TEMPLATE)
    assert len(issues) == 5, issues
    assert all("未填写" in x for x in issues)


def test_brief_requires_all_five_fields_nonempty():
    assert len(pp.check_brief(filled_brief("总时长"))) == 1
    assert pp.check_brief(filled_brief()) == []


def test_brief_missing_key_detected():
    text = "# 分享任务单\n- 讲给谁听：专家\n"
    issues = pp.check_brief(text)
    assert len(issues) == 4
    assert any("线上/线下" in x for x in issues)


def test_plan_template_and_partial_rows_fail():
    assert pp.check_plan(pp.PLAN_TEMPLATE)
    text = (
        "| 页码 | 本页任务 | 核心信息 | 视觉主体 | 备注 |\n"
        "|---|---|---|---|---|\n"
        "| 1 | 介绍背景 |  |  |  |\n"
    )
    issues = pp.check_plan(text)
    assert "第 1 页「核心信息」为空" in issues
    assert "第 1 页「视觉主体」为空" in issues


def test_plan_sequence_columns_and_trailing_table():
    assert pp.check_plan(valid_plan()) == []
    bad_seq = valid_plan().replace("| 2 |", "| 3 |")
    assert any("页码不连续" in x for x in pp.check_plan(bad_seq))
    no_title_col = valid_plan().replace("核心信息（标题句）", "标题")
    assert any("缺少必填列" in x for x in pp.check_plan(no_title_col))
    # 表后空行之后的第二个示例表不应混入页码连续性校验
    two_tables = valid_plan() + "\n示例：\n\n| 页码 | 本页任务 |\n|---|---|\n| 99 | 旧例子 |\n"
    assert pp.check_plan(two_tables) == []


def test_cli_exit_codes_and_bad_encoding(tmp_path: Path):
    b = tmp_path / "分享任务单.md"
    b.write_text(filled_brief(), encoding="utf-8")
    assert pp.main(["page_plan.py", "check", str(b)]) == 0
    b.write_text(filled_brief("线上/线下"), encoding="utf-8")
    assert pp.main(["page_plan.py", "check", str(b)]) == 1
    bad = tmp_path / "bad.md"
    bad.write_bytes(b"\xff\xfe\xfa")
    assert pp.main(["page_plan.py", "check", str(bad)]) == 2
    assert pp.main(["page_plan.py", "check", str(tmp_path / "none.md")]) == 2



def test_placeholder_values_rejected_but_inline_words_allowed():
    bad = filled_brief().replace("30分钟", "待定")
    assert any("占位词" in x for x in pp.check_brief(bad))
    ok = filled_brief().replace("理解核心方法与边界", "理解原理与待补充数据边界")
    assert pp.check_brief(ok) == []
    plan_bad = valid_plan().replace("柔性夹爪降低峰值应力", "TODO")
    assert any("占位词" in x for x in pp.check_plan(plan_bad))
