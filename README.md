# dsh-stat-paper-sync（论文实证结果同步与核验插件）

> 面向统计学与实证科研场景的 **DeepSeek Harness 插件 / Agent Skill**：打通「实证代码输出（CSV/Excel/JSON）→ Word 论文排版与表文核验」最后一公里，防止“改完模型漏改论文”的审稿翻车。

---

## 为什么做这个工具？

统计学、计量经济学与社科实证科研中，每次调整样本筛选口径、控制变量或随机种子重跑脚本后，研究者都要手动把 CSV/Excel 里的数字抄回 Word 论文，极易引发三类高频问题：

1. **表文数值不一致**：表格改了正文没改、或者旧样本量残留；
2. **正负号/显著性星号写错**：如 `p = 0.023` 却误标了 `***`，或系数正负号抄反；
3. **重复排版耗时**：每次重跑都要重新调三线表线宽（顶底 1.5pt、栏目线 0.75pt、去竖线），公式用截图粘贴模糊且无法二次编辑。

`dsh-stat-paper-sync` 把这三步封装成 **确定性的 Python 核验与排版引擎 + DeepSeek Harness 原生工具插件**：数值核对与 XML 生成 100% 确定可执行，自然语言编排与审稿建议交给大模型完成。

---

## 核心功能（4 个 DSH 工具）

| 工具名 | 解决的问题 | 核心能力 |
|---|---|---|
| `stat_audit_paper` | **投稿前表文防翻车自查** | 比对 CSV/Excel/JSON 与 Word `.docx`：自动抓出表格数值偏差（`TABLE_VALUE_MISMATCH`）、正负号写反（`SIGN_FLIP`）、p 值与 `* / ** / ***` 错配（`STAR_PVALUE_MISMATCH`）、正文旧数字残留（`PROSE_MISMATCH`），输出 Markdown 审计报告 |
| `stat_make_three_line_table` | **一键生成规范学术三线表** | 统一小数位、可选自动按 p 值加星号，生成顶/底线 1.5pt、栏目线 0.75pt、无竖线的标准三线表，支持原位替换占位符（如 `{{TABLE_1}}`） |
| `stat_insert_equation` | **LaTeX 转 Word 原生可编辑公式** | 轻量纯 Python LaTeX → OMML（`<m:oMath>`）转换器，无需 Pandoc 或本机 Word，支持上下标、分式、根号、求和/积分、希腊字母、上下标帽子及右对齐编号 `(1)` |
| `stat_verify_references` | **参考文献真实性、版本与质量审计** | 接入 Crossref + OpenAlex 免费开放学术元数据（免 API Key）：识别疑似编造/幻觉文献、年份/DOI/标题偏差与已撤稿文献；精准甄别 **正式发表版 / 在线优先版（Online First）/ 预印本（arXiv 等，且自动检索是否已有正式发表版）**；输出被引次数、期刊 2 年篇均被引与 h-index 等客观质量参考 |

---

## 效果展示（实测输出）

### 1. 表文数值核验 + 参考文献真实性/版本/质量审计
![审计报告实测效果](docs/assets/demo_audit_reports.png)

### 2. 自动生成的学术三线表与原生可编辑 Word 公式（OMML）
![Word 三线表与原生公式效果](docs/assets/demo_word_output.png)

---

## 快速安装与使用

### 1. 安装 Python 依赖（仅 3 个轻量库，跨平台可用）

```bash
pip install -r python/requirements.txt
```

### 2. 作为 DeepSeek Harness 插件安装

在 DeepSeek Harness Desktop 的 **设置 → 插件** 中填入本仓库地址，或使用命令行：

```bash
dsh plugin add https://github.com/wjh1946972424-ops/dsh-stat-paper-sync.git
```

安装后 Agent 会自动挂载 `stat_audit_paper`、`stat_make_three_line_table`、`stat_insert_equation`、`stat_verify_references` 四个工具，你可以直接对 Agent 说：

> “帮我用 `regression_results.csv` 核验一下 `论文初稿.docx` 里有没有表文不一致或星号标错的地方，顺便把文末参考文献查一遍（看有没有假文献、预印本、在线优先版以及期刊质量），再把最新结果按三线表替换到 `{{TABLE_1}}`，并在 `{{EQ_1}}` 插入双向固定效应公式。”

### 3. 作为通用 Agent Skill 使用（兼容 Codex / Claude Code / Antigravity）

将 `skills/stat-paper-sync` 目录复制到你的 `~/.agents/skills/` 即可启用。

### 4. 一键运行端到端 Demo 与自动化测试

```bash
# 运行自带实证案例 Demo（自动生成含 4 类典型错误的论文草稿并完成审计 + 三线表 + 公式回填）
npm run demo

# 运行自动化测试
npm test
```

---

## 目录结构

```text
dsh-stat-paper-sync/
├── package.json                 # DSH 插件清单（含 dsh.bundle.patch 与 dshhub 元数据）
├── cordis.patch.yml             # Cordis 运行时挂载声明
├── lib/
│   └── index.js                 # DeepSeek Harness 插件入口（注册 3 个原生工具）
├── python/
│   ├── stat_paper_sync.py       # 核验 / 三线表 / 公式 / 文献审计核心引擎与 CLI
│   ├── omml_converter.py        # 纯 Python LaTeX -> Word 原生 OMML 转换器
│   ├── reference_verifier.py    # Crossref + OpenAlex 参考文献真实性/版本/质量核验器
│   └── requirements.txt
├── skills/
│   └── stat-paper-sync/SKILL.md # 通用 Agent Skill 工作流指令
├── examples/
│   ├── regression_results.csv   # 实证回归示例数据
│   └── run_demo.py              # 一键端到端演示脚本
├── tests/
│   └── plugin.test.mjs          # Node 自动化测试套件
└── docs/
    ├── PRD.md                   # 产品需求文档（痛点、边界与演进规划）
    └── USER_FEEDBACK_LOG.md     # 同学试用反馈与迭代记录模板
```

---

## 文档与迭代记录

- 产品需求与设计取舍见 [docs/PRD.md](docs/PRD.md)
- 同学真实试用反馈与迭代记录见 [docs/USER_FEEDBACK_LOG.md](docs/USER_FEEDBACK_LOG.md)
