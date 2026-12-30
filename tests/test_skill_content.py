# -*- coding: utf-8 -*-
"""Skill 内容一致性校验（拆层守卫、命名与版本契约；不依赖安装器）。

来源：原 zhuoh-agent-config tests/test_content.py 中只针对 skill 内容的断言，
随 skill 拆仓迁入；安装器/manifest/AGENTS.md 专属断言不随迁。
"""
import re
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent

# 全局铁律锚点（定义于 zhuoh-agent-config 的 AGENTS.md）。
# skill 跨仓库引用用锚点而非编号，此集合防引用悄悄失效。
KNOWN_IRON_ANCHORS = {
    "iron:confirm", "iron:recoverable", "iron:fact-source", "iron:verify-first",
    "iron:task-grades", "iron:first-principles", "iron:report-four", "iron:fuse",
    "iron:handoff", "iron:priority",
}


def _skill_dirs():
    return sorted(d for d in (REPO / "skills").iterdir() if d.is_dir())


def test_iron_anchor_references():
    """skill 引用铁律只允许稳定锚点，且锚点必须在全局规则定义集合内。"""
    scan = list((REPO / "skills").rglob("*.md"))
    assert scan, "skills/ 下应有 Markdown 文件"
    for p in scan:
        text = p.read_text(encoding="utf-8")
        for m in re.finditer(r"iron:[a-z0-9-]+", text):
            assert m.group(0) in KNOWN_IRON_ANCHORS, f"{p.name} 引用了未知锚点 {m.group(0)}"
        assert not re.search(r"铁律第\s*\d+", text), f"{p.name} 仍按编号引用铁律，应改为 iron: 锚点"


def test_pptx_skill_references_script():
    """SKILL.md 应引用 scripts/set_fonts.py 而非内嵌实现（防文档与测试再度漂移）。

    纯文本断言，故不放在 tests/test_pptx_font.py（那边 importorskip pptx 会连坐跳过）。
    """
    skill = (REPO / "skills" / "zhuoh-ppt-maker" / "SKILL.md").read_text(encoding="utf-8")
    assert "scripts/set_fonts.py" in skill
    assert "def set_run_fonts" not in skill, "SKILL.md 不应内嵌实现，应引用 scripts/set_fonts.py"


def test_annotation_vocabulary_uniform():
    """标注词汇应统一为一套（全局铁律的方括号体系）。"""
    for d in _skill_dirs():
        text = (d / "SKILL.md").read_text(encoding="utf-8")
        assert "【需验证】" not in text, f"{d.name} 仍有【需验证】"
        assert "【估算】" not in text, f"{d.name} 仍有【估算】"


def test_skill_versions_declared():
    """每个 SKILL.md frontmatter 带 metadata.version（skill 自身的权威版本）。"""
    for d in _skill_dirs():
        text = (d / "SKILL.md").read_text(encoding="utf-8")
        assert re.search(r'(?ms)^metadata:\s*\n\s+version:\s*"[^"]+"', text), \
            f"{d.name} 的 SKILL.md 缺 metadata.version"


def test_skill_main_size_within_limit():
    """动态遍历：主 SKILL.md 不超过 10KB 警戒阈值（细则应在 references/）。"""
    for d in _skill_dirs():
        skill = d / "SKILL.md"
        size = skill.stat().st_size
        assert size <= 10 * 1024, f"skills/{d.name}/SKILL.md 超过 10KB（{size}B），请拆层到 references/"


def test_idea_eval_main_size():
    """zhuoh-idea-evaluation 主文件只留决策骨架与红线（验收线 6.5KB）。"""
    skill = REPO / "skills" / "zhuoh-idea-evaluation" / "SKILL.md"
    size = skill.stat().st_size
    assert size <= 6656, f"zhuoh-idea-evaluation SKILL.md {size}B 超 6.5KB，继续拆层到 references/"


def test_paper_writing_main_size():
    """paper-writing 主文件只留决策骨架与红线（验收线 6.5KB）。"""
    skill = REPO / "skills" / "zhuoh-paper-writing" / "SKILL.md"
    size = skill.stat().st_size
    assert size <= 6656, f"paper-writing SKILL.md {size}B 超 6.5KB，继续拆层到 references/"


def test_skills_free_of_upstream_check():
    """Skill 内容不夹带更新检查节：更新走仓库发布通道，不污染 skill 文本。"""
    for d in _skill_dirs():
        text = (d / "SKILL.md").read_text(encoding="utf-8")
        assert "调用前置" not in text and "上游更新检查" not in text, \
            f"{d.name} 夹带上游更新检查节"


def test_skill_names_prefixed():
    """动态遍历：Skill 目录名与 frontmatter name 必须带 zhuoh- 前缀且一致。"""
    dirs = [d.name for d in _skill_dirs()]
    assert dirs, "skills/ 下至少应有一个技能"
    assert all(d.startswith("zhuoh-") for d in dirs), f"技能目录名必须带 zhuoh- 前缀: {dirs}"
    for d in _skill_dirs():
        text = (d / "SKILL.md").read_text(encoding="utf-8")
        m = re.search(r"(?m)^name:\s*(\S+)", text)
        assert m and m.group(1) == d.name, f"{d.name} 的 frontmatter name 不一致"
        m2 = re.search(r"(?m)^description:\s*(\S+)", text)
        assert m2 and m2.group(1), f"{d.name} 的 frontmatter 缺 description"


def test_gbt_version_single_sourced():
    """GB/T 7714 版本信息单点维护于 templates.md；body 只引「最新版」不带年份。"""
    base = REPO / "skills" / "zhuoh-paper-writing"
    skill = (base / "SKILL.md").read_text(encoding="utf-8")
    tpl = (base / "references" / "templates.md").read_text(encoding="utf-8")
    assert "GB/T 7714—2025" in tpl and "2025-12-02" in tpl and "2026-07-01" in tpl, \
        "templates.md 应为版本权威单点（版本号+发布/实施日期）"
    assert "最新版 GB/T 7714" in skill, "body 应按「最新版」引用"
    assert not re.search(r"7714[\s—–-]*20\d\d", skill), \
        "body 不应复写版本年份（含 ASCII 连字符/裸年份），版本信息单点在 templates.md"
    assert "据称已发布" not in skill and "据称已发布" not in tpl, "发布状态已核实，不应再写据称/未经核实"
    assert "[DS/OL]" in tpl and "[PP/OL]" in tpl, "2025 版新增类型应在 templates.md 落地"


def test_reference_files_exist_and_linked():
    """细则拆层最低守卫：body 指针 → 文件存在 → 关键节标题在，防止拆层时细则被静默丢弃。"""
    ie = REPO / "skills" / "zhuoh-idea-evaluation"
    pw = REPO / "skills" / "zhuoh-paper-writing"
    ie_body = (ie / "SKILL.md").read_text(encoding="utf-8")
    pw_body = (pw / "SKILL.md").read_text(encoding="utf-8")
    assert "references/rubric.md" in ie_body, "zhuoh-idea-evaluation body 应指向 references/rubric.md"
    assert "references/templates.md" in pw_body, "paper-writing body 应指向 references/templates.md"
    assert "references/review-guide.md" in pw_body, "paper-writing body 应指向 references/review-guide.md"
    rubric = (ie / "references" / "rubric.md").read_text(encoding="utf-8")
    for title in ("裁决类别判定细则", "置信度细则", "验证清单细则", "角色话术与论点判据"):
        assert title in rubric, f"rubric.md 缺关键节「{title}」"
    tpl = (pw / "references" / "templates.md").read_text(encoding="utf-8")
    for title in ("顺序编码制细则", "七项原则判据细则"):
        assert title in tpl, f"templates.md 缺关键节「{title}」"
    review = (pw / "references" / "review-guide.md").read_text(encoding="utf-8")
    for title in ("逐部分检查标准", "常见失败模式清单"):
        assert title in review, f"review-guide.md 缺关键节「{title}」"


def test_layered_details_survive_extraction():
    """抽取细则的行为红线与判据要素不得丢失（终审红队 F1-F3 回归防线）。"""
    rubric = (REPO / "skills" / "zhuoh-idea-evaluation" / "references" / "rubric.md").read_text(encoding="utf-8")
    for phrase in ("不揣测动机", "修辞偏差", "钱/时间/机会成本", "只看未来追加投入与回报", "点出关键问题"):
        assert phrase in rubric, f"rubric.md 丢失关键细则「{phrase}」"
    tpl = (REPO / "skills" / "zhuoh-paper-writing" / "references" / "templates.md").read_text(encoding="utf-8")
    for phrase in ("标题、摘要、引言、综述、正文、讨论、结论与展望", "因变量居右", "类比/推断/个例"):
        assert phrase in tpl, f"templates.md 丢失关键细则「{phrase}」"
