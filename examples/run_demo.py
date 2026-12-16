"""End-to-end demo for dsh-stat-paper-sync.

Creates a realistic empirical Word draft with intentional academic errors
(stale numbers, sign flip, wrong significance stars, plus placeholders),
runs the full audit -> three-line table -> OMML equation pipeline, and
prints the Markdown audit report.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

from docx import Document

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "python"))

from stat_paper_sync import run_audit, run_insert_equation, run_make_table  # noqa: E402
from reference_verifier import run_verify_references  # noqa: E402


def create_sample_draft(path: Path) -> None:
    doc = Document()
    doc.add_heading("数字化转型对企业经营绩效的实证研究（草稿）", level=1)

    doc.add_heading("一、模型设定", level=2)
    doc.add_paragraph("本文构建双向固定效应回归模型如式（1）所示：")
    doc.add_paragraph("{{EQ_1}}")

    doc.add_heading("二、基准回归结果（含刻意埋入的常见翻车点）", level=2)
    doc.add_paragraph(
        "表 1 报告了基准回归结果。可以看到，数字化转型指数的回归系数为 0.315，在 1% 水平下显著正向促进企业绩效；"
        "研发投入强度的回归系数为 0.185，同样显著为正。"
    )

    # Intentionally buggy table:
    # 1) 数字化转型指数 回归系数写错 (0.315 vs 0.342)
    # 2) 研发投入强度 星号与 p_value 错配 (p=0.023 却标了 ***)
    # 3) 资产负债率 正负号写反 (0.127* vs -0.127*)
    # 4) 样本量 残留旧值 (2480 vs 2607)
    tbl = doc.add_table(rows=6, cols=5)
    rows = [
        ["变量", "回归系数", "标准误", "t值", "p_value"],
        ["数字化转型指数", "0.315***", "(0.068)", "5.029", "0.000"],
        ["研发投入强度", "0.185***", "(0.081)", "2.284", "0.023"],
        ["资产负债率", "0.127*", "(0.072)", "-1.764", "0.078"],
        ["企业规模", "0.094", "(0.065)", "1.446", "0.149"],
        ["样本量", "2480", "", "", ""],
    ]
    for ri, r in enumerate(rows):
        for ci, val in enumerate(r):
            tbl.cell(ri, ci).text = val

    doc.add_heading("三、自动回填的标准三线表位置", level=2)
    doc.add_paragraph("{{TABLE_1}}")

    doc.add_heading("参考文献", level=2)
    doc.add_paragraph("[1] Tibshirani, R. (1996). Regression shrinkage and selection via the lasso. Journal of the Royal Statistical Society: Series B, 58(1), 267-288. doi:10.1111/j.2517-6161.1996.tb02080.x")
    doc.add_paragraph("[2] Vaswani, A., Shazeer, N., Parmar, N., et al. (2017). Attention Is All You Need. arXiv:1706.03762.")
    doc.add_paragraph("[3] Breiman, L. (2005). Random Forests. Machine Learning, 45(1), 5-32. doi:10.1023/A:1010933404324")
    doc.add_paragraph("[4] Zhang, W., & Li, Q. (2025). Quantum Hyper-Bayesian Duck-Neck Optimization for Nonexistent Markets. Journal of Imaginary Econometrics, 99(4), 101-120.")

    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)


def main() -> None:
    examples_dir = ROOT / "examples"
    out_dir = examples_dir / "output"
    out_dir.mkdir(parents=True, exist_ok=True)

    draft_docx = out_dir / "draft_paper_with_errors.docx"
    csv_path = examples_dir / "regression_results.csv"
    report_md = out_dir / "audit_report.md"
    synced_docx = out_dir / "paper_synced.docx"

    create_sample_draft(draft_docx)

    print("=== 1. 运行表文一致性审计 ===")
    audit_res = run_audit([str(csv_path)], str(draft_docx), report_out=str(report_md))
    print(audit_res["report_markdown"])

    print("=== 2. 替换 {{TABLE_1}} 生成学术三线表 ===")
    tbl_res = run_make_table(
        data_path=str(csv_path),
        docx_path=str(draft_docx),
        out_path=str(synced_docx),
        title="表 1  基准回归结果（由 StatPaperSync 自动生成）",
        note="注：括号内为稳健标准误；***、**、* 分别表示在 1%、5%、10% 水平下显著。",
        decimals=3,
        placeholder="{{TABLE_1}}",
    )
    print(json.dumps(tbl_res, ensure_ascii=False, indent=2))

    print("=== 3. 替换 {{EQ_1}} 插入原生可编辑 Word 公式 ===")
    eq_res = run_insert_equation(
        latex=r"Y_{it} = \alpha + \beta_1 \mathrm{Digital}_{it} + \sum_{k=1}^{m} \gamma_k Z_{k,it} + \mu_i + \lambda_t + \varepsilon_{it}",
        docx_path=str(synced_docx),
        out_path=str(synced_docx),
        placeholder="{{EQ_1}}",
        eq_number="(1)",
    )
    print(json.dumps(eq_res, ensure_ascii=False, indent=2))

    print("\n=== 4. 核验参考文献真实性、发表版本与期刊质量 ===")
    offline = "--offline" in sys.argv
    refs_report = out_dir / "references_audit_report.md"
    refs_res = run_verify_references(docx_path=str(draft_docx), offline=offline, report_out=str(refs_report))
    print(refs_res["report_markdown"])
    print(f"\nDemo finished! Open {synced_docx} in Word to inspect the three-line table and editable OMML equation.")


if __name__ == "__main__":
    main()
