# 真实科研压测与用户反馈迭代记录（User Feedback & Iteration Log）

> 说明：记录在真实学术论文与同学试用过程中发现的问题、误判案例与版本迭代，用真实数据驱动产品演进。

---

## 一、v0.2.0 → v0.3.0 真实期刊稿件压测（58 条全量文献）

- **测试对象**：真实英文期刊投稿稿件（*International Journal of Approximate Reasoning*，58 条参考文献，含期刊论文、JMLR 无 DOI 文献、EDBT 会议、Zenodo 数据集 DOI）
- **v0.2.0 原始表现**：39 条通过、15 条元数据偏差、4 条未查到；人工逐条复核后，定位出 **6 条典型假阳性误判 + 若干年份口径误报**：

| 反馈编号 | 发现的真实问题 | 根因分析 | v0.3.0 迭代改动 | 验证结果 |
|---|---|---|---|---|
| F1（P0） | 4 条 **JMLR** 论文（Angelino 2018 / Lawless 2023 / Roy 2024 / Wang 2017）被误判为 `NOT_FOUND`，且展示了置信度仅 0.26 的不相关标题（`Comment on tc-2021-234`） | JMLR 不注册 Crossref DOI；旧版未拦截低置信度模糊候选，直接展示 Crossref 首条结果 | ① 设定 0.65 置信度硬门槛，低于阈值绝不展示垃圾候选标题；② 优化 Elsevier/IJAR 逗号分隔体例标题提取，优先走 OpenAlex 检索 | 4 条 JMLR 假阳性消除，假文献拦截不再展示无关标题 |
| F2（P0） | 2 条合法 DOI（EDBT `10.5441/002/edbt.2021.51`、Zenodo `10.5281/zenodo.15713579`）被误报 `DOI 不一致` 并替换成无关记录 | 这类会议/数据集 DOI 注册在 **DataCite** 而非 Crossref；Crossref 返回空后触发模糊检索覆盖了原 DOI | 接入 **DataCite API** 与官方 **`doi.org/api/handles/`** 解析；凡权威确认存在的 DOI 绝不被模糊检索覆盖 | Zenodo / EDBT DOI 准确通过，零误覆盖 |
| F3（P1） | 12+ 条 Elsevier/IEEE 文献因“在线优先年 vs 正式卷期年差 1 年”（如 2012 vs 2013）被误报为 `MISMATCH` | Crossref `issued` 常取在线发布年，而期刊体例按卷期年著录 | 汇总 Crossref（print/online/issued）+ OpenAlex + DataCite 全部合法年份；差 1 年降级为口径提示（`VERIFIED` + note），差 ≥2 年才报 `MISMATCH` | 在线年/卷期年误报大幅下降，真年份错误（如差 4 年）仍精准检出 |
| F4（P1） | Windows 下通过含中文路径的 `file:` 本地安装 DSH 插件时，PowerShell 编码易导致 `package.json` 出现路径乱码 | Windows PowerShell 5.1 本地路径编码差异 | 改为通过纯 ASCII 的 GitHub 仓库地址安装，规避本地中文路径问题 | 本机 DSH 重装验证通过 |

---

## 二、后续同学试用反馈池（持续收集中）

| 编号 | 试用同学背景 | 测试场景 | 收集到的建议 | 状态 |
|---|---|---|---|---|
| U1 | （待补充） | 中文核心期刊实证表文核验 | （待记录） | 邀约中 |
| U2 | （待补充） | 统计建模大赛报告三线表生成 | （待记录） | 邀约中 |
| U3 | （待补充） | 学位论文参考文献批量体检 | （待记录） | 邀约中 |
