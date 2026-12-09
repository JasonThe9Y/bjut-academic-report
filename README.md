# 北京工业大学学业情况统计 Skill

在 BJUT 教务系统里**只读**采集成绩、GPA、学分进度、挂科与重修与培养方案缺口，并按每个人的培养方案个性化生成选课/退课建议：

- 对话汇总表
- Excel 明细（概览 / 培养方案与选课 / 学期汇总 / 课程明细 / 挂科与重修）
- 离线可打开的 HTML 报告（含还差哪些课、下学期可退课程）

适用于 Trae、Claude Code 等支持 `SKILL.md` 的 agent。

## 示例报告

在线预览：https://jasonthe9y.github.io/bjut-academic-report/

| 报告总览 | 培养方案进度 |
|---|---|
| ![](docs/screenshots/01-overview.jpg) | ![](docs/screenshots/02-plan.jpg) |

| 还差哪些课 | 下学期选课与退课建议 |
|---|---|
| ![](docs/screenshots/03-gaps.jpg) | ![](docs/screenshots/04-advice.jpg) |

| 挂科与重修 | 课程明细 |
|---|---|
| ![](docs/screenshots/05-failures.jpg) | ![](docs/screenshots/06-courses.jpg) |

[docs/index.html](docs/index.html) 是一份使用虚构数据生成的示例（示例同学 · 计算机科学与技术 2023 级），可直接打开查看报告效果；配套 `docs/sample-report.xlsx` 与 `docs/sample-data.json`。

## 一键安装（macOS / Linux）

```bash
curl -fsSL https://raw.githubusercontent.com/JasonThe9Y/bjut-academic-report/main/install.sh | bash
```

脚本会自动检测本机已安装的 agent，把技能装入其 skills 目录：

| Agent | 安装目录 |
|---|---|
| Trae CN | `~/.trae-cn/skills/bjut-academic-report` |
| Trae | `~/.trae/skills/bjut-academic-report` |
| Claude Code | `~/.claude/skills/bjut-academic-report` |
| Cursor | `~/.cursor/skills/bjut-academic-report` |
| Codex | `~/.codex/skills/bjut-academic-report` |
| OpenCode | `~/.config/opencode/skills/bjut-academic-report` |

指定目录（只装给某一个 agent）：

```bash
curl -fsSL https://raw.githubusercontent.com/JasonThe9Y/bjut-academic-report/main/install.sh | bash -s -- --dir ~/.claude/skills
```

## 手动安装

```bash
git clone https://github.com/JasonThe9Y/bjut-academic-report.git \
  ~/.claude/skills/bjut-academic-report
```

把目录换成对应 agent 的 skills 路径即可。

## 使用

新开会话后直接说：

> 统计一下我的学业情况

流程：用户本人完成统一身份认证登录（验证码 / 双因素不代填）→ 只读采集 → 校验 GPA 与学分 → 生成报告。

## 前置条件

- Python 3.8+（生成 Excel 需要 `openpyxl`，缺失时脚本会提示并跳过 Excel）
- 首次运行需要浏览器工具；没有浏览器能力时只能手动提供数据

## 隐私

- 全程只读，不修改教务系统任何数据
- 不保存密码
- 报告只显示学号后 4 位，完整学号仅存在于本地 `data.json`
- 仓库不包含任何个人数据

## 更新 / 卸载

重复执行安装命令即为更新。

```bash
rm -rf ~/.claude/skills/bjut-academic-report   # 换成实际安装路径
```

## 仓库结构

```
SKILL.md                 技能主文档（agent 读取）
references/browser-recipe.md  浏览器采集参考代码
scripts/build_report.py  Excel + HTML 生成器
install.sh               一键安装脚本
```
