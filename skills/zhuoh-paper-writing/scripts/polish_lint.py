# -*- coding: utf-8 -*-
"""学术文稿润色机械检查（zhuoh-paper-writing）。

扫描 Markdown/纯文本/Word(.docx) 正文，命中「润色十条」中可机械判定的项并打印位置清单。
语义类（主语缺失、术语堆砌、论据是否充分）不在此判定，由人工/agent 按
references/polish.md 复核。

.docx 支持：用标准库直接读取 word/document.xml，抽取正文段落文本（含修订后插入文本，
排除已删除修订文本），与 Markdown 规则一致地跳过标题样式段落和表格单元格段落。
编号位置 i 为非表格段落的 1 起始序号；不修改原文件。

用法: python polish_lint.py <文件>...
退出码: 0=无命中 1=有命中 2=用法/读取错误
"""
from __future__ import annotations

import re
import sys
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET

if sys.stdout.encoding and sys.stdout.encoding.lower().replace("-", "") != "utf8":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, OSError):
        pass

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# 规则编号对应 references/polish.md「润色十条」；2 与 4 用函数判定避免巨型正则难维护
RULE_NAMES = {
    1: "语气词",
    2: "引号滥用",
    3: "首先类衔接词",
    4: "结果被括号框定",
    5: "空泛表达",
    6: "固定句式",
}

PAT_1 = re.compile(r"[啊吧呢嗯哦呀嘛啦](?=[。！？；，、\s]|$)")
PAT_3 = re.compile(
    r"(?:^|[。；！？])\s*(?:首先|其次|再次)"
    r"|(?:^|[。；！？])\s*最后(?=[，,、])"
    r"|^第[一二三四五][，、]"
)
PAT_5 = re.compile(
    r"具有重要意义|提供有力支撑|具有重要的理论意义|具有重要的实践意义|"
    r"具有深远影响|产生了深远的影响|为[^。；]{0,12}提供了?有力|奠定了[^。；]{0,8}基础"
)
PAT_6 = re.compile(r"通过[^。；\n]{2,24}实现|不仅[^。；\n]{2,24}而且|不但[^。；\n]{2,24}而且")
PAREN_RE = re.compile(r"[（(]([^（）()\n]{1,120})[)）]")
PURE_NUM_OR_YEAR_RE = re.compile(r"^\d+$|^(?:19|20)\d{2}[a-z]?$", re.I)
YEAR_LIST_RE = re.compile(
    r"^(?:19|20)\d{2}[a-z]?(?:\s*[,，;；、]\s*(?:19|20)\d{2}[a-z]?)*$", re.I
)
REF_PAREN_RE = re.compile(
    r"^(?:图|表|式|公式|方程|图版|Fig(?:ure)?\.?|Table|Eq(?:uation)?\.?)\s*"
    r"\d+(?:[A-Za-z]|\s*[-–—]\s*\d+)?(?:\s*[,、和]\s*\d+[A-Za-z]?)*$",
    re.I,
)
STAT_PART_RE = re.compile(
    r"^\s*(?:\d{1,3}\s*%\s*)?"
    r"(?:n|p|α|sd|se|df|r|r²|r2|f|t|χ²|chi2|ci|rr|or|hr|cv|m)\s*"
    r"(?:=|<|>|≤|≥|:)\s*[0-9.]+%?(?:\s*[-–~至]\s*[0-9.]+%?)?\s*$",
    re.I,
)
CITATION_YEAR_RE = re.compile(r"(?:19|20)\d{2}[a-z]?", re.I)


def _quote_abuse(line: str) -> bool:
    if re.search(r"所谓\s*[\"“]", line):
        return True
    curly_spans = re.findall(r"“[^”\n]{1,200}”", line)
    rest = re.sub(r"“[^”\n]{1,200}”", " ", line)
    straight_pairs = len(re.findall(r'"[^"\n]{1,200}"', rest))
    return (len(curly_spans) + straight_pairs) >= 2


def _allowed_numeric_paren(inner: str) -> bool:
    """正常学术括号注记（非裸结果括号）白名单：编号/式号/图表号、文献年份、统计量与样本量。"""
    s = inner.strip()
    if PURE_NUM_OR_YEAR_RE.fullmatch(s) or YEAR_LIST_RE.fullmatch(s):
        return True
    if REF_PAREN_RE.fullmatch(s):
        return True
    parts = [p for p in re.split(r"[,，;；]", s) if p.strip()]
    if parts and all(STAT_PART_RE.fullmatch(p) for p in parts):
        return True
    # 著者-年份引用：含年份与字母/汉字，且带分隔符、空格或“等/et al.”
    if (
        CITATION_YEAR_RE.search(s)
        and re.search(r"[A-Za-z\u4e00-\u9fff]", s)
        and re.search(r"[,，;；]|\s|等|et\s+al", s, re.I)
    ):
        return True
    return False


def _numeric_paren_hit(line: str) -> bool:
    for m in PAREN_RE.finditer(line):
        # 跳过 F(1,23) / t(23) 这类紧跟英文函数名的参数括号
        if m.start() > 0 and line[m.start() - 1].isascii() and line[m.start() - 1].isalpha():
            continue
        inner = m.group(1)
        if re.search(r"\d", inner) and not _allowed_numeric_paren(inner):
            return True
    return False


def scan_line(line: str) -> list[tuple[int, str]]:
    hits = []
    for no in sorted(RULE_NAMES):
        if no == 1:
            matched = bool(PAT_1.search(line))
        elif no == 2:
            matched = _quote_abuse(line)
        elif no == 3:
            matched = bool(PAT_3.search(line))
        elif no == 4:
            matched = _numeric_paren_hit(line)
        elif no == 5:
            matched = bool(PAT_5.search(line))
        else:
            matched = bool(PAT_6.search(line))
        if matched:
            hits.append((no, RULE_NAMES[no]))
    return hits


def _extract_docx_lines(path: Path) -> list[tuple[int, str]]:
    try:
        with zipfile.ZipFile(path) as zf:
            xml_bytes = zf.read("word/document.xml")
    except (zipfile.BadZipFile, KeyError) as e:
        raise ValueError(f"不是有效的 .docx 文档（缺少 document.xml）: {path}") from e
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError as e:
        raise ValueError(f".docx 主文档 XML 解析失败: {path}") from e

    body = root.find(f"{W_NS}body")
    if body is None:
        raise ValueError(f".docx 缺少正文 body: {path}")

    parent_map = {child: parent for parent in root.iter() for child in parent}

    def in_table_or_deleted(el: ET.Element) -> bool:
        cur = el
        while cur is not None and cur is not body:
            if cur.tag in (f"{W_NS}tc", f"{W_NS}del"):
                return True
            cur = parent_map.get(cur)
        return False

    def is_heading(p: ET.Element) -> bool:
        ppr = p.find(f"{W_NS}pPr")
        if ppr is None:
            return False
        outline = ppr.find(f"{W_NS}outlineLvl")
        if outline is not None:
            val = outline.get(f"{W_NS}val", "")
            if val.isdigit() and int(val) <= 8:
                return True
        pstyle = ppr.find(f"{W_NS}pStyle")
        if pstyle is not None:
            sid = pstyle.get(f"{W_NS}val", "").lower()
            if sid.startswith(("heading", "标题", "toc")):
                return True
        return False

    out: list[tuple[int, str]] = []
    pos = 0
    for p in body.iter(f"{W_NS}p"):
        if in_table_or_deleted(p):
            continue
        pos += 1
        if is_heading(p):
            continue
        chunks = []
        for node in p.iter():
            if in_table_or_deleted(node):
                continue
            if node.tag == f"{W_NS}t" and node.text:
                chunks.append(node.text)
            elif node.tag in (f"{W_NS}tab", f"{W_NS}br", f"{W_NS}cr"):
                chunks.append(" ")
        text = "".join(chunks).strip()
        if text:
            out.append((pos, text))
    return out


def iter_lint_lines(path: Path) -> list[tuple[int, str]]:
    if path.suffix.lower() == ".docx":
        return _extract_docx_lines(path)
    text = path.read_text(encoding="utf-8-sig")
    out = []
    for i, line in enumerate(text.splitlines(), 1):
        stripped = line.strip()
        if not stripped or stripped.startswith("#") or stripped.startswith("|"):
            continue  # 标题与 Markdown 表格行不计
        out.append((i, stripped))
    return out


def lint_file(path: Path) -> list[str]:
    out = []
    for pos, text in iter_lint_lines(path):
        for no, name in scan_line(text):
            out.append(f"{path}:{pos}: [{no}.{name}] {text[:60]}")
    return out


def main(argv: list[str]) -> int:
    if len(argv) < 2:
        print(__doc__, file=sys.stderr)
        return 2
    total = 0
    err = False
    for arg in argv[1:]:
        p = Path(arg)
        if not p.is_file():
            print(f"错误: 文件不存在 {p}", file=sys.stderr)
            err = True
            continue
        try:
            hits = lint_file(p)
        except (OSError, UnicodeDecodeError, ValueError) as e:
            print(f"错误: 无法读取 {p}: {e}", file=sys.stderr)
            err = True
            continue
        total += len(hits)
        for h in hits:
            print(h)
    if err:
        return 2
    if total:
        print(f"共 {total} 项命中，请按 references/polish.md 逐条决定改写或保留")
        return 1
    print("通过：未命中可机械判定的润色项")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
