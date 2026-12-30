# -*- coding: utf-8 -*-
"""分享任务单 / 逐页设计稿：脚手架生成与结构校验（zhuoh-ppt-maker）。

生成整套 PPT 前的六步流程中，第 1 步产出「分享任务单」、第 4 步产出「逐页设计稿」。
本脚本只做可靠机械部分：打印模板、校验必填字段（非空且非占位词）与页任务表，不参与内容生成。

校验口径：
- 任务单：5 个必填字段都存在且都非空（按行解析，绝不跨行吞并下一行项目符号）。
- 逐页稿：存在 Markdown 表头，且含「页码 / 本页任务 / 核心信息 / 视觉主体」四列；
  数据行页码从 1 连续递增，上述四列内容均非空（备注列可空）。
  表格单元格内如需字面竖线请写成转义形式；表后空行或非表格行即视为表结束。

用法:
  python page_plan.py brief          # 打印分享任务单模板
  python page_plan.py plan           # 打印逐页设计稿模板
  python page_plan.py check <文件>   # 校验任务单或逐页稿
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

if sys.stdout.encoding and sys.stdout.encoding.lower().replace("-", "") != "utf8":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, OSError):
        pass

BRIEF_FIELDS = (
    "讲给谁听",
    "线上/线下",
    "总时长",
    "听完带走什么",
    "最想强调的观点",
)

BRIEF_TEMPLATE = """# 分享任务单

- 讲给谁听：
- 线上/线下：
- 总时长：
- 听完带走什么：
- 最想强调的观点：
"""

PLAN_TEMPLATE = """# 逐页设计稿

| 页码 | 本页任务 | 核心信息（标题句） | 视觉主体 | 备注 |
|---|---|---|---|---|
| 1 |  |  |  |  |
"""

PLACEHOLDER_RE = re.compile(r"^(?:待定|待填|待补|tbd|todo|xxx+|placeholder)$", re.I)

BULLET_FIELD_RE = re.compile(r"^[ \t]*[-*][ \t]*([^：:\n]+?)[ \t]*[：:][ \t]*(.*)$")
SEP_CELL_RE = re.compile(r"^:?-{3,}:?$")


def check_brief(text: str) -> list[str]:
    """任务单：五个必填字段都必须出现且内容非空。"""
    issues = []
    values: dict[str, str] = {}
    for line in text.splitlines():
        m = BULLET_FIELD_RE.match(line)
        if m and m.group(1).strip() in BRIEF_FIELDS:
            values[m.group(1).strip()] = m.group(2).strip()
    for field in BRIEF_FIELDS:
        if field not in values:
            issues.append(f"缺少字段「{field}」")
        elif not values[field]:
            issues.append(f"字段「{field}」未填写")
        elif PLACEHOLDER_RE.fullmatch(values[field]):
            issues.append(f"字段「{field}」为占位词，未填写有效内容")
    return issues


def _split_row(line: str) -> list[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith("\\|"):
        s = s[:-1]
    cells = re.split(r"(?<!\\)\|", s)
    return [c.strip().replace("\\|", "|") for c in cells]


def _find_plan_header(lines: list[str]):
    for idx, line in enumerate(lines):
        if not line.lstrip().startswith("|"):
            continue
        cells = _split_row(line)
        if cells and cells[0] == "页码":
            return idx, cells
    return None, None


def check_plan(text: str) -> list[str]:
    """逐页稿：校验四个必填列、页码从 1 连续递增，且四列均非空。"""
    lines = text.splitlines()
    header_idx, header = _find_plan_header(lines)
    if header_idx is None or header is None:
        return ["缺少「| 页码 |」表头，无法识别逐页稿"]

    title_idx = next(
        (i for i, c in enumerate(header) if c.startswith("核心信息")), None
    )
    required = {
        "本页任务": header.index("本页任务") if "本页任务" in header else None,
        "核心信息": title_idx,
        "视觉主体": header.index("视觉主体") if "视觉主体" in header else None,
    }
    missing_cols = [name for name, idx in required.items() if idx is None]
    if missing_cols:
        return [f"缺少必填列「{name}」" for name in missing_cols]

    issues: list[str] = []
    rows: list[tuple[int, str, list[str]]] = []
    started = False
    for line_no, line in enumerate(lines[header_idx + 1 :], start=header_idx + 2):
        if not line.strip().startswith("|"):
            if started or line.strip():
                break  # 空行或非表格行：表格结束，避免把后文示例表混进来
            continue
        cells = _split_row(line)
        if cells and all(SEP_CELL_RE.match(c) for c in cells if c):
            started = True
            continue
        started = True
        rows.append((line_no, "", cells))

    if not rows:
        return ["表中无数据行"]

    seen: list[int] = []
    page_by_row: dict[int, int] = {}
    for row_no, _, cells in rows:
        page_raw = cells[0].strip()
        if not page_raw.isdigit():
            issues.append(f"第 {row_no} 行页码不是整数：{page_raw or '空'}")
            continue
        page = int(page_raw)
        seen.append(page)
        page_by_row[row_no] = page

    if seen:
        if seen[0] != 1:
            issues.append(f"首页页码应为 1，实际 {seen[0]}")
        for i in range(1, len(seen)):
            if seen[i] != seen[i - 1] + 1:
                issues.append(f"页码不连续：{seen[i - 1]} → {seen[i]}")

    for row_no, _, cells in rows:
        label = f"第 {page_by_row[row_no]} 页" if row_no in page_by_row else f"第 {row_no} 行"
        for name, idx in required.items():
            if idx is None:
                continue
            if idx >= len(cells) or not cells[idx].strip():
                issues.append(f"{label}「{name}」为空")
            elif PLACEHOLDER_RE.fullmatch(cells[idx].strip()):
                issues.append(f"{label}「{name}」为占位词")
    return issues


def check_file(path: Path) -> list[str]:
    text = path.read_text(encoding="utf-8-sig")
    _, header = _find_plan_header(text.splitlines())
    is_brief = "任务单" in path.name or (any(f in text for f in BRIEF_FIELDS) and header is None)
    return check_brief(text) if is_brief else check_plan(text)


def main(argv: list[str]) -> int:
    if len(argv) == 2 and argv[1] == "brief":
        sys.stdout.write(BRIEF_TEMPLATE)
        return 0
    if len(argv) == 2 and argv[1] == "plan":
        sys.stdout.write(PLAN_TEMPLATE)
        return 0
    if len(argv) == 3 and argv[1] == "check":
        p = Path(argv[2])
        if not p.is_file():
            print(f"错误: 文件不存在 {p}", file=sys.stderr)
            return 2
        try:
            issues = check_file(p)
        except (OSError, UnicodeDecodeError) as e:
            print(f"错误: 无法读取 {p}: {e}", file=sys.stderr)
            return 2
        for it in issues:
            print(f"[命中] {it}")
        print(f"{'有 ' + str(len(issues)) + ' 项待改' if issues else '通过'}: {p}")
        return 1 if issues else 0
    print(__doc__, file=sys.stderr)
    return 2


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
