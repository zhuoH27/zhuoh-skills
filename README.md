# zhuoh-skills

作者自用的 3 套 Agent Skill（含少量配套脚本与测试），MIT 许可。

| Skill | 用途 | 版本 |
| --- | --- | --- |
| [`zhuoh-idea-evaluation`](skills/zhuoh-idea-evaluation/) | 评估自己的计划/点子要不要做、值不值得做、要不要继续：最强反对与最强支持正面交锋后给出明确裁决与最便宜的验证路径 | 1.3.0 |
| [`zhuoh-paper-writing`](skills/zhuoh-paper-writing/) | 科技论文写作、润色与重构，GB/T 7714 参考文献与文内引用整理核对，论文审稿评审 | 1.3.0 |
| [`zhuoh-ppt-maker`](skills/zhuoh-ppt-maker/) | PPT/演示文稿与答辩汇报、基于论文/PDF 的文献汇报制作（默认产出 .pptx，用户要求更生动的讲解时做带动效的 HTML 网页） | 1.5.0 |

三套技能有明确分工：文字内容与参考文献归 `zhuoh-paper-writing`，视觉排版与演示结构归 `zhuoh-ppt-maker`，自我决策评估归 `zhuoh-idea-evaluation`。

## 仓库结构

```
skills/
├── zhuoh-idea-evaluation/   # SKILL.md + references/rubric.md
├── zhuoh-paper-writing/     # SKILL.md + references/ + scripts/polish_lint.py
└── zhuoh-ppt-maker/         # SKILL.md + references/ + scripts/ + tests/
```

每个技能目录的约定：

- `SKILL.md`——技能主文档，frontmatter 含 `name`、`description`、`metadata.version`
- `references/`——细则附件，按需查阅
- `scripts/`——配套脚本，由 `SKILL.md` 引用而非内嵌

## 安装

把 `skills/<名称>/` 整个目录拷入宿主的技能目录（Kimi Code `~/.kimi-code/skills/`、Claude Code `~/.claude/skills/`、`~/.agents/skills/` 等），或在宿主技能目录下建符号链接指回本仓库的 `skills/<名称>/`。同名技能先备份再覆盖。

## 环境需求

**先配好环境再使用**：PPT 生成与两套辅助脚本依赖 Python，未配置时对应环节的命令会直接失败，skill 文本未提供降级流程。

| 依赖 | 用途 | 缺失时表现 |
| --- | --- | --- |
| Python 3 | `zhuoh-paper-writing` 的 `scripts/polish_lint.py`、`zhuoh-ppt-maker` 的 `scripts/page_plan.py` | `python: command not found` |
| python-pptx | `zhuoh-ppt-maker` 生成 `.pptx`（含 `scripts/set_fonts.py`） | `ModuleNotFoundError: No module named 'pptx'` |

```bash
python -m pip install python-pptx
```

无需任何环境即可使用的部分：`zhuoh-idea-evaluation` 全部、`zhuoh-paper-writing` 的写作/审稿/引用、讲解网页（HTML）产出。

可选工具（缺失仅影响检查与制图环节，不影响主产出）：pytest（仅开发期测试）、LibreOffice 等（`.pptx` 渲染目检）、Inkscape 或浏览器导出（SVG 转 PNG）。

## 维护约定

- `SKILL.md` frontmatter 的 `metadata.version` 是各技能的权威版本，改动技能内容时随版本提升。
- 主 `SKILL.md` 保持精简（决策骨架与红线），细则放 `references/`；配套脚本放 `scripts/` 并由 `SKILL.md` 引用。
- 技能文本通过 `iron:*` 稳定锚点引用宿主 `AGENTS.md` 全局铁律，不按条文编号耦合。
- `zhuoh-ppt-maker/tests/test_pptx_font.py` 验证 `scripts/set_fonts.py` 的 pptx 字体写入行为，依赖 python-pptx 与 pytest。

## 许可

MIT，见 [LICENSE](LICENSE)。
