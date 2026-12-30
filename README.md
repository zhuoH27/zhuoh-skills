# zhuoh-skills

作者自用的 3 个纯文档型 Skill（含少量配套脚本），从 [zhuoh-agent-config](https://github.com/zhuoH27/zhuoh-agent-config) 拆出的独立技能仓库。MIT 许可。

| Skill | 用途 |
| --- | --- |
| `zhuoh-idea-evaluation` | 评估自己的计划/点子要不要做、值不值得做（议会式对辩裁决） |
| `zhuoh-paper-writing` | 论文写作、GB/T 7714 引用与审稿评审 |
| `zhuoh-ppt-maker` | 演示文稿/PPT 制作与论文汇报网页 |

## 安装

一般不单独安装：让 agent 执行 [zhuoh-agent-config 的 BOOTSTRAP](https://github.com/zhuoH27/zhuoh-agent-config/blob/main/BOOTSTRAP.md)，它会按 `skills.json` 的项目地址把本仓库的技能装进当前宿主。

手动安装：把 `skills/<名称>/` 整个目录拷入宿主的技能目录（Kimi Code `~/.kimi-code/skills/`、Claude Code `~/.claude/skills/`、`~/.agents/skills/` 等），或在宿主 `skills/` 下建符号链接指回本仓库的 `skills/<名称>/`。同名技能先备份再覆盖。

## 与全局铁律的关系

Skill 文本通过稳定锚点（`iron:fact-source` 等）引用 [zhuoh-agent-config](https://github.com/zhuoH27/zhuoh-agent-config) 的 `AGENTS.md` 全局铁律，不按条文编号耦合。锚点集合由 `tests/test_skill_content.py` 守卫；铁律条文本身在 zhuoh-agent-config 维护。

## 维护约定

- `SKILL.md` frontmatter 的 `metadata.version` 是各技能的权威版本，改动技能内容时随版本提升。
- 主 `SKILL.md` 保持精简（决策骨架与红线，≤6.5KB 验收线），细则放 `references/`；配套脚本放 `scripts/` 并被 `SKILL.md` 引用而非内嵌。
- 正文不复写 GB/T 7714 版本年份（单点在 `zhuoh-paper-writing/references/templates.md`）。

## 开发与测试

```bash
python -m pip install -r requirements-dev.txt
python -m pytest tests/ -q
```

`tests/test_pptx_font.py` 需要 python-pptx，缺失时自动跳过。CI（`.github/workflows/ci.yml`）在 Windows 上跑同一套测试。

## 许可

MIT，见 `LICENSE`。
