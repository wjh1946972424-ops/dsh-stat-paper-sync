"""Core engine for dsh-stat-paper-sync.

Provides three deterministic academic research operations:
  1. audit    : Cross-check empirical result files (CSV/XLSX/JSON) against a Word (.docx)
                manuscript for table-value drift, p-value/star mismatch, and prose-vs-table errors.
  2. table    : Generate a publication-grade academic three-line table in Word (.docx),
                with optional in-place placeholder replacement and auto significance stars.
  3. equation : Convert LaTeX math into native editable Word OMML equations with optional
                right-aligned numbering and in-place placeholder replacement.
"""

from __future__ import annotations

import argparse
import csv
import json
import math
import os
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from lxml import etree

from omml_converter import latex_to_omath
from reference_verifier import run_verify_references

# ---------------------------------------------------------------------------
# Data loading & numeric parsing helpers
# ---------------------------------------------------------------------------

STAR_RE = re.compile(r"(\*{1,3})\s*$")
NUM_TOKEN_RE = re.compile(r"[-+]?\d+(?:,\d{3})*(?:\.\d+)?%?")
P_COL_HINTS = ("p_value", "pvalue", "p-value", "p值", "prob", "sig", "p")


def norm_key(s: str) -> str:
    return re.sub(r"[\s_\-—–:：()（）\[\]【】]+", "", str(s or "").strip().lower())


def parse_number(cell: Any) -> tuple[float | None, str, bool]:
    """Parse a table cell into (float_value, stars, is_parenthesized).

    Handles values like '0.537***', '-0.142**', '(0.018)', '88.7%', '2,607'.
    Parenthesized values like '(0.018)' are treated as positive standard errors,
    NOT accounting-style negative numbers.
    """
    raw = str(cell or "").strip()
    if not raw or raw in {"-", "--", "—", "NA", "N/A", "nan", "None"}:
        return None, "", False

    is_paren = raw.startswith("(") and raw.endswith(")")
    inner = raw[1:-1].strip() if is_paren else raw

    stars = ""
    m_star = STAR_RE.search(inner)
    if m_star:
        stars = m_star.group(1)
        inner = inner[: m_star.start()].strip()

    is_pct = inner.endswith("%")
    if is_pct:
        inner = inner[:-1].strip()

    inner = inner.replace(",", "")
    try:
        val = float(inner)
        if is_pct:
            val = val / 100.0
        return val, stars, is_paren
    except ValueError:
        return None, stars, is_paren


def expected_stars(p_val: float) -> str:
    if p_val < 0.01:
        return "***"
    if p_val < 0.05:
        return "**"
    if p_val < 0.10:
        return "*"
    return ""


def is_p_column(col_name: str) -> bool:
    nk = norm_key(col_name)
    return nk in {"p", "pval", "pvalue", "p值", "sig", "prob"} or nk.startswith("pval")


@dataclass
class DataTable:
    source: str
    headers: list[str]
    rows: list[list[str]]


def load_data_file(path: str) -> list[DataTable]:
    p = Path(path)
    ext = p.suffix.lower()
    if ext == ".csv":
        with p.open("r", encoding="utf-8-sig", newline="") as f:
            reader = list(csv.reader(f))
        if not reader:
            return []
        return [DataTable(source=p.name, headers=[c.strip() for c in reader[0]], rows=[[c.strip() for c in r] for r in reader[1:] if any(c.strip() for c in r)])]

    if ext in {".xlsx", ".xlsm"}:
        import openpyxl

        wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
        tables: list[DataTable] = []
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            raw_rows = [[("" if v is None else str(v).strip()) for v in row] for row in ws.iter_rows(values_only=True)]
            raw_rows = [r for r in raw_rows if any(r)]
            if len(raw_rows) >= 2:
                tables.append(DataTable(source=f"{p.name}:{sheet_name}", headers=raw_rows[0], rows=raw_rows[1:]))
        wb.close()
        return tables

    if ext == ".json":
        obj = json.loads(p.read_text(encoding="utf-8"))
        if isinstance(obj, list) and obj and isinstance(obj[0], dict):
            headers = list(obj[0].keys())
            rows = [[str(item.get(h, "")) for h in headers] for item in obj]
            return [DataTable(source=p.name, headers=headers, rows=rows)]
        if isinstance(obj, dict):
            return [DataTable(source=p.name, headers=["metric", "value"], rows=[[str(k), str(v)] for k, v in obj.items()])]

    raise ValueError(f"Unsupported data file format: {path}")


# ---------------------------------------------------------------------------
# 1. AUDIT: Table-vs-Data, P-value Stars, Prose-vs-Data
# ---------------------------------------------------------------------------

@dataclass
class Finding:
    severity: str  # ERROR | WARNING | INFO
    category: str  # TABLE_VALUE_MISMATCH | SIGN_FLIP | STAR_PVALUE_MISMATCH | PROSE_MISMATCH
    location: str
    item: str
    expected: str
    actual: str
    suggestion: str

    def to_dict(self) -> dict[str, str]:
        return {
            "severity": self.severity,
            "category": self.category,
            "location": self.location,
            "item": self.item,
            "expected": self.expected,
            "actual": self.actual,
            "suggestion": self.suggestion,
        }


def _check_p_stars_in_table(headers: list[str], rows: list[list[str]], location_prefix: str) -> list[Finding]:
    findings: list[Finding] = []
    p_cols = [idx for idx, h in enumerate(headers) if is_p_column(h)]
    if not p_cols:
        return findings

    p_idx = p_cols[0]
    for r_idx, row in enumerate(rows, start=1):
        if p_idx >= len(row):
            continue
        p_val, _, _ = parse_number(row[p_idx])
        if p_val is None or p_val < 0 or p_val > 1:
            continue
        exp_star = expected_stars(p_val)
        row_label = row[0] if row else f"Row {r_idx}"

        for c_idx, cell in enumerate(row):
            if c_idx == p_idx:
                continue
            val, stars, is_paren = parse_number(cell)
            if val is None or is_paren:
                continue
            # Check whenever stars are present OR when header looks like coef/beta/estimate
            col_h = headers[c_idx] if c_idx < len(headers) else f"Col {c_idx+1}"
            is_coef_col = any(k in norm_key(col_h) for k in ("coef", "beta", "est", "系数", "估计"))
            if stars or (is_coef_col and exp_star):
                if stars != exp_star:
                    findings.append(
                        Finding(
                            severity="ERROR",
                            category="STAR_PVALUE_MISMATCH",
                            location=f"{location_prefix} / 第{r_idx}行({row_label}) / 列[{col_h}]",
                            item=f"{row_label} · {col_h}",
                            expected=f"p={p_val:.4f} 应标 '{exp_star or '无星号'}'",
                            actual=f"当前单元格为 '{cell}'（星号 '{stars or '无'}'）",
                            suggestion=f"按常规显著性门槛 (*** p<0.01, ** p<0.05, * p<0.10)，建议将 '{cell}' 修正为匹配 p={p_val:.4f} 的星号标记。",
                        )
                    )
    return findings


def _match_and_compare_tables(
    data_tables: list[DataTable],
    word_tables: list[DataTable],
    tolerance: float,
) -> tuple[list[Finding], int]:
    findings: list[Finding] = []
    checked_cells = 0

    for wt_idx, wt in enumerate(word_tables, start=1):
        # Always run internal p-value vs star check on each Word table
        findings.extend(_check_p_stars_in_table(wt.headers, wt.rows, f"Word 表格{wt_idx}"))

        wt_col_map = {norm_key(h): idx for idx, h in enumerate(wt.headers) if norm_key(h)}
        wt_row_map = {norm_key(r[0]): r for r in wt.rows if r and norm_key(r[0])}

        best_dt: DataTable | None = None
        best_overlap = 0
        for dt in data_tables:
            dt_rows = {norm_key(r[0]) for r in dt.rows if r and norm_key(r[0])}
            dt_cols = {norm_key(h) for h in dt.headers if norm_key(h)}
            overlap = len(dt_rows & set(wt_row_map.keys())) + len(dt_cols & set(wt_col_map.keys()))
            if overlap > best_overlap:
                best_overlap = overlap
                best_dt = dt

        if best_dt is None or best_overlap < 2:
            continue

        dt_col_map = {norm_key(h): idx for idx, h in enumerate(best_dt.headers) if norm_key(h)}
        shared_cols = [
            (c_key, dt_col_map[c_key], wt_col_map[c_key], best_dt.headers[dt_col_map[c_key]])
            for c_key in dt_col_map
            if c_key in wt_col_map and dt_col_map[c_key] > 0
        ]

        for dt_row in best_dt.rows:
            if not dt_row:
                continue
            rk = norm_key(dt_row[0])
            if rk not in wt_row_map:
                continue
            wt_row = wt_row_map[rk]

            for _, dt_ci, wt_ci, col_label in shared_cols:
                if dt_ci >= len(dt_row) or wt_ci >= len(wt_row):
                    continue
                d_val, _, d_paren = parse_number(dt_row[dt_ci])
                w_val, _, w_paren = parse_number(wt_row[wt_ci])
                if d_val is None or w_val is None or d_paren != w_paren:
                    continue
                checked_cells += 1
                diff = abs(d_val - w_val)
                # Also allow percentage vs decimal equivalence (e.g. 0.887 vs 88.7)
                if diff > tolerance and abs(d_val * 100 - w_val) <= tolerance * 100:
                    continue
                if diff > tolerance and abs(d_val - w_val * 100) <= tolerance * 100:
                    continue

                if diff > tolerance:
                    is_sign_flip = (d_val * w_val < 0) and abs(abs(d_val) - abs(w_val)) <= max(tolerance, 0.01)
                    findings.append(
                        Finding(
                            severity="ERROR",
                            category="SIGN_FLIP" if is_sign_flip else "TABLE_VALUE_MISMATCH",
                            location=f"Word 表格{wt_idx} / 行[{dt_row[0]}] / 列[{col_label}]",
                            item=f"{dt_row[0]} · {col_label}",
                            expected=f"{dt_row[dt_ci]}（来自 {best_dt.source}）",
                            actual=f"{wt_row[wt_ci]}",
                            suggestion=(
                                f"疑似正负号写反，请核对并更新为 {dt_row[dt_ci]}。"
                                if is_sign_flip
                                else f"与最新实证结果偏差 {diff:.4f}，建议更新为 {dt_row[dt_ci]}。"
                            ),
                        )
                    )

    return findings, checked_cells


def _check_prose_against_data(
    data_tables: list[DataTable],
    paragraphs: list[str],
    tolerance: float,
) -> tuple[list[Finding], int]:
    """Cross-check numeric claims in prose paragraphs against known (row, col) values."""
    findings: list[Finding] = []
    checked_claims = 0

    # Build lookup: (row_label, col_label) -> (raw_str, float_val, source)
    facts: list[tuple[str, str, str, float, str]] = []
    for dt in data_tables:
        for row in dt.rows:
            if not row or not row[0].strip():
                continue
            r_label = row[0].strip()
            for ci in range(1, min(len(row), len(dt.headers))):
                c_label = dt.headers[ci].strip()
                val, _, is_paren = parse_number(row[ci])
                if val is not None and not is_paren:
                    facts.append((r_label, c_label, row[ci], val, dt.source))

    for p_idx, para in enumerate(paragraphs, start=1):
        if not para.strip():
            continue
        # Split paragraph into sentence-level clauses to avoid cross-sentence false matches
        clauses = re.split(r"[。；;！!\n]+", para)
        for clause in clauses:
            c_norm = norm_key(clause)
            if not c_norm:
                continue
            for r_label, c_label, raw_str, truth_val, source in facts:
                rk = norm_key(r_label)
                ck = norm_key(c_label)
                if len(rk) < 2 or len(ck) < 2:
                    continue
                if rk in c_norm and ck in c_norm:
                    # Find numbers appearing right after the metric name in this clause
                    col_pos = clause.lower().find(c_label.lower())
                    search_span = clause[col_pos:] if col_pos >= 0 else clause
                    tokens = NUM_TOKEN_RE.findall(search_span)
                    if not tokens:
                        continue
                    # Pick the first numeric token after the metric mention
                    cand_raw = tokens[0]
                    cand_val, _, _ = parse_number(cand_raw)
                    if cand_val is None:
                        continue
                    checked_claims += 1
                    # Compare directly or with % scaling
                    diffs = [abs(cand_val - truth_val)]
                    if cand_raw.endswith("%") and abs(truth_val) > 1:
                        diffs.append(abs(cand_val * 100 - truth_val))
                    if not cand_raw.endswith("%") and 0 < abs(truth_val) <= 1 and abs(cand_val) > 1:
                        diffs.append(abs(cand_val / 100.0 - truth_val))

                    if min(diffs) > tolerance:
                        findings.append(
                            Finding(
                                severity="WARNING",
                                category="PROSE_MISMATCH",
                                location=f"正文第{p_idx}段",
                                item=f"{r_label} · {c_label}",
                                expected=f"{raw_str}（来自 {source}）",
                                actual=f"正文写为 '{cand_raw}'（原句：{clause.strip()[:60]}）",
                                suggestion=f"正文引用的 {r_label} 的 {c_label} 与实证文件不一致，请核对是否漏改旧数值。",
                            )
                        )
    return findings, checked_claims


def run_audit(
    data_paths: list[str],
    docx_path: str,
    tolerance: float = 0.005,
    report_out: str | None = None,
) -> dict[str, Any]:
    data_tables: list[DataTable] = []
    for dp in data_paths:
        data_tables.extend(load_data_file(dp))

    doc = Document(docx_path)
    paragraphs = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    word_tables: list[DataTable] = []
    for ti, tbl in enumerate(doc.tables, start=1):
        rows = [[cell.text.strip().replace("\n", " ") for cell in row.cells] for row in tbl.rows]
        if len(rows) >= 2:
            word_tables.append(DataTable(source=f"Word表格{ti}", headers=rows[0], rows=rows[1:]))

    findings: list[Finding] = []
    # Also audit source data itself for p-value/star consistency
    for dt in data_tables:
        findings.extend(_check_p_stars_in_table(dt.headers, dt.rows, f"数据文件[{dt.source}]"))

    t_findings, checked_cells = _match_and_compare_tables(data_tables, word_tables, tolerance)
    findings.extend(t_findings)

    p_findings, checked_claims = _check_prose_against_data(data_tables, paragraphs, tolerance)
    findings.extend(p_findings)

    errors = sum(1 for f in findings if f.severity == "ERROR")
    warnings = sum(1 for f in findings if f.severity == "WARNING")

    # Build Markdown report
    lines = [
        "# 论文实证结果一致性审计报告",
        "",
        f"- **核验论文**：`{Path(docx_path).name}`",
        f"- **数据源**：{', '.join(f'`{Path(p).name}`' for p in data_paths)}",
        f"- **核验概况**：共比对表格数值 **{checked_cells}** 处、正文数值引用 **{checked_claims}** 处；发现 **{errors}** 个严重错误（ERROR）、**{warnings}** 个警告（WARNING）。",
        "",
    ]
    if not findings:
        lines.append("✅ **全部核验通过**：未发现表文数值偏差或显著性星号错配。")
    else:
        lines.append("## 发现的问题明细")
        lines.append("")
        lines.append("| 严重等级 | 类型 | 位置 | 指标项 | 数据真值 / 应有标记 | 论文当前值 | 修复建议 |")
        lines.append("|---|---|---|---|---|---|---|")
        for f in findings:
            icon = "🔴 ERROR" if f.severity == "ERROR" else "🟡 WARNING"
            lines.append(
                f"| {icon} | `{f.category}` | {f.location} | {f.item} | {f.expected} | {f.actual} | {f.suggestion} |"
            )

    report_md = "\n".join(lines) + "\n"
    if report_out:
        Path(report_out).parent.mkdir(parents=True, exist_ok=True)
        Path(report_out).write_text(report_md, encoding="utf-8")

    return {
        "status": "PASS" if errors == 0 and warnings == 0 else "ISSUES_FOUND",
        "summary": {
            "checked_table_cells": checked_cells,
            "checked_prose_claims": checked_claims,
            "errors": errors,
            "warnings": warnings,
        },
        "findings": [f.to_dict() for f in findings],
        "report_markdown": report_md,
        "report_out": report_out,
    }


# ---------------------------------------------------------------------------
# 2. TABLE: Academic Three-Line Table Generator
# ---------------------------------------------------------------------------

def _set_cell_border(cell, **kwargs) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.first_child_found_in("w:tcBorders")
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        if edge in kwargs:
            edge_data = kwargs[edge]
            el = tcBorders.find(qn(f"w:{edge}"))
            if el is None:
                el = OxmlElement(f"w:{edge}")
                tcBorders.append(el)
            for k, v in edge_data.items():
                el.set(qn(f"w:{k}"), str(v))


def _set_cell_margins(cell, top=60, bottom=60, left=100, right=100) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _format_run_font(run, font_size: float = 10.0, bold: bool = False) -> None:
    run.bold = bold
    run.font.size = Pt(font_size)
    run.font.name = "Times New Roman"
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), "宋体")


def _insert_paragraph_before(anchor_p, text: str, align=WD_ALIGN_PARAGRAPH.CENTER, bold=False, size=10.5, space_before=6, space_after=4):
    new_p = anchor_p.insert_paragraph_before("")
    new_p.alignment = align
    new_p.paragraph_format.space_before = Pt(space_before)
    new_p.paragraph_format.space_after = Pt(space_after)
    r = new_p.add_run(text)
    _format_run_font(r, font_size=size, bold=bold)
    return new_p


def run_make_table(
    data_path: str,
    out_path: str,
    docx_path: str | None = None,
    title: str = "",
    note: str = "",
    decimals: int = 3,
    placeholder: str | None = None,
    p_col: str | None = None,
    star_col: str | None = None,
) -> dict[str, Any]:
    tables = load_data_file(data_path)
    if not tables:
        raise ValueError(f"No data rows found in {data_path}")
    dt = tables[0]

    # Optional formatting & auto significance stars
    p_idx = dt.headers.index(p_col) if p_col and p_col in dt.headers else -1
    star_idx = dt.headers.index(star_col) if star_col and star_col in dt.headers else -1

    formatted_rows: list[list[str]] = []
    for row in dt.rows:
        out_row: list[str] = []
        p_val_for_row = None
        if p_idx >= 0 and p_idx < len(row):
            p_val_for_row, _, _ = parse_number(row[p_idx])
        for ci, cell in enumerate(row):
            val, stars, is_paren = parse_number(cell)
            if val is not None and not cell.endswith("%"):
                # Keep integers (e.g., sample size N) intact if no decimal point in source
                if "." not in cell and abs(val) >= 10 and ci != p_idx:
                    text = cell
                else:
                    fmt = f"{val:.{decimals}f}"
                    if is_paren:
                        text = f"({fmt})"
                    else:
                        if ci == star_idx and p_val_for_row is not None and not stars:
                            stars = expected_stars(p_val_for_row)
                        text = f"{fmt}{stars}"
            else:
                text = cell
            out_row.append(text)
        formatted_rows.append(out_row)

    doc = Document(docx_path) if docx_path and Path(docx_path).exists() else Document()

    anchor = None
    if placeholder:
        for p in doc.paragraphs:
            if placeholder in p.text:
                anchor = p
                break

    # Build table
    ncols = len(dt.headers)
    nrows = 1 + len(formatted_rows)
    tbl = doc.add_table(rows=nrows, cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True

    # Remove default grid borders at table level
    tblPr = tbl._tbl.tblPr
    tblBorders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement(f"w:{edge}")
        b.set(qn("w:val"), "none")
        tblBorders.append(b)
    tblPr.append(tblBorders)

    # Fill header
    for ci, h in enumerate(dt.headers):
        cell = tbl.cell(0, ci)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_margins(cell, top=70, bottom=70, left=100, right=100)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        r = p.add_run(h)
        _format_run_font(r, font_size=10.0, bold=True)
        _set_cell_border(
            cell,
            top={"val": "single", "sz": 12, "color": "000000"},     # 1.5 pt
            bottom={"val": "single", "sz": 6, "color": "000000"},   # 0.75 pt
            left={"val": "none"},
            right={"val": "none"},
        )

    # Fill data rows
    for ri, row in enumerate(formatted_rows, start=1):
        is_last = ri == nrows - 1
        for ci, val in enumerate(row):
            cell = tbl.cell(ri, ci)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_margins(cell, top=55, bottom=55, left=100, right=100)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            r = p.add_run(val)
            _format_run_font(r, font_size=9.5, bold=False)
            _set_cell_border(
                cell,
                top={"val": "none"},
                bottom={"val": "single", "sz": 12, "color": "000000"} if is_last else {"val": "none"},
                left={"val": "none"},
                right={"val": "none"},
            )

    # Place title, table, and note at placeholder or end of doc
    if anchor is not None:
        if title:
            _insert_paragraph_before(anchor, title, align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=10.5, space_before=6, space_after=4)
        anchor._p.addprevious(tbl._tbl)
        if note:
            _insert_paragraph_before(anchor, note, align=WD_ALIGN_PARAGRAPH.LEFT, bold=False, size=8.5, space_before=3, space_after=6)
        # Remove placeholder paragraph
        anchor._p.getparent().remove(anchor._p)
        replaced = True
    else:
        if title:
            tp = doc.add_paragraph()
            tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            tp.paragraph_format.space_before = Pt(6)
            tp.paragraph_format.space_after = Pt(4)
            r = tp.add_run(title)
            _format_run_font(r, font_size=10.5, bold=True)
            tbl._tbl.addprevious(tp._p)
        if note:
            np = doc.add_paragraph()
            np.alignment = WD_ALIGN_PARAGRAPH.LEFT
            np.paragraph_format.space_before = Pt(3)
            np.paragraph_format.space_after = Pt(6)
            r = np.add_run(note)
            _format_run_font(r, font_size=8.5, bold=False)
        replaced = False

    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    return {
        "status": "OK",
        "out_path": str(Path(out_path).resolve()),
        "rows": len(formatted_rows),
        "cols": ncols,
        "placeholder_replaced": replaced,
    }


# ---------------------------------------------------------------------------
# 3. EQUATION: Native Editable Word OMML Insertion
# ---------------------------------------------------------------------------

def run_insert_equation(
    latex: str,
    out_path: str,
    docx_path: str | None = None,
    placeholder: str | None = None,
    eq_number: str = "",
) -> dict[str, Any]:
    doc = Document(docx_path) if docx_path and Path(docx_path).exists() else Document()
    omath = latex_to_omath(latex)

    anchor = None
    if placeholder:
        for p in doc.paragraphs:
            if placeholder in p.text:
                anchor = p
                break

    if eq_number:
        # Borderless 3-column layout table: [12% spacer | 76% centered OMML | 12% right-aligned number]
        tbl = doc.add_table(rows=1, cols=3)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tblPr = tbl._tbl.tblPr
        tblBorders = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            b = OxmlElement(f"w:{edge}")
            b.set(qn("w:val"), "none")
            tblBorders.append(b)
        tblPr.append(tblBorders)

        widths = [Inches(0.8), Inches(4.8), Inches(0.8)]
        for ci, w in enumerate(widths):
            cell = tbl.cell(0, ci)
            cell.width = w
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

        mid_p = tbl.cell(0, 1).paragraphs[0]
        mid_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        mid_p._p.append(omath)

        num_p = tbl.cell(0, 2).paragraphs[0]
        num_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r = num_p.add_run(eq_number)
        _format_run_font(r, font_size=10.5, bold=False)

        if anchor is not None:
            anchor._p.addprevious(tbl._tbl)
            anchor._p.getparent().remove(anchor._p)
            replaced = True
        else:
            replaced = False
    else:
        if anchor is not None:
            p = anchor.insert_paragraph_before("")
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p._p.append(omath)
            anchor._p.getparent().remove(anchor._p)
            replaced = True
        else:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p._p.append(omath)
            replaced = False

    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    return {
        "status": "OK",
        "out_path": str(Path(out_path).resolve()),
        "latex": latex,
        "eq_number": eq_number,
        "placeholder_replaced": replaced,
    }


# ---------------------------------------------------------------------------
# CLI Entrypoint
# ---------------------------------------------------------------------------

def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="stat-paper-sync", description="Academic empirical paper sync & audit engine")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_audit = sub.add_parser("audit", help="Audit numeric consistency between CSV/XLSX/JSON and Word manuscript")
    p_audit.add_argument("--data", nargs="+", required=True, help="One or more CSV/XLSX/JSON result files")
    p_audit.add_argument("--docx", required=True, help="Target Word (.docx) manuscript")
    p_audit.add_argument("--tolerance", type=float, default=0.005, help="Numeric rounding tolerance (default: 0.005)")
    p_audit.add_argument("--report-out", default=None, help="Optional Markdown report output path")

    p_table = sub.add_parser("table", help="Generate academic three-line table into Word (.docx)")
    p_table.add_argument("--data", required=True, help="CSV/XLSX result table")
    p_table.add_argument("--docx", default=None, help="Optional existing Word (.docx) to insert into")
    p_table.add_argument("--out", required=True, help="Output Word (.docx) path")
    p_table.add_argument("--title", default="", help="Table caption/title")
    p_table.add_argument("--note", default="", help="Table footnote")
    p_table.add_argument("--decimals", type=int, default=3, help="Decimal places for numeric cells")
    p_table.add_argument("--placeholder", default=None, help="Placeholder text to replace in-place, e.g. {{TABLE_1}}")
    p_table.add_argument("--p-col", default=None, help="Optional p-value column name for auto stars")
    p_table.add_argument("--star-col", default=None, help="Optional coefficient column name to append stars")

    p_eq = sub.add_parser("equation", help="Insert native editable Word OMML equation from LaTeX")
    p_eq.add_argument("--latex", required=True, help="LaTeX math expression")
    p_eq.add_argument("--docx", default=None, help="Optional existing Word (.docx)")
    p_eq.add_argument("--out", required=True, help="Output Word (.docx) path")
    p_eq.add_argument("--placeholder", default=None, help="Placeholder text to replace in-place, e.g. {{EQ_1}}")
    p_eq.add_argument("--number", default="", help="Optional right-aligned equation number, e.g. (1)")

    p_refs = sub.add_parser("refs", help="Verify reference existence, publication version (published/online-first/preprint), and quality")
    p_refs.add_argument("--docx", default=None, help="Word (.docx) manuscript containing a References/参考文献 section")
    p_refs.add_argument("--text", default=None, help="Plain text file with one reference per line")
    p_refs.add_argument("--ref", action="append", default=None, help="Inline reference string (repeatable)")
    p_refs.add_argument("--max-refs", type=int, default=30, help="Maximum references to verify (default: 30)")
    p_refs.add_argument("--offline", action="store_true", help="Parse locally without network queries")
    p_refs.add_argument("--report-out", default=None, help="Optional Markdown report output path")

    args = parser.parse_args(argv)
    if args.cmd == "audit":
        res = run_audit(args.data, args.docx, tolerance=args.tolerance, report_out=args.report_out)
    elif args.cmd == "table":
        res = run_make_table(
            data_path=args.data,
            out_path=args.out,
            docx_path=args.docx,
            title=args.title,
            note=args.note,
            decimals=args.decimals,
            placeholder=args.placeholder,
            p_col=args.p_col,
            star_col=args.star_col,
        )
    elif args.cmd == "equation":
        res = run_insert_equation(
            latex=args.latex,
            out_path=args.out,
            docx_path=args.docx,
            placeholder=args.placeholder,
            eq_number=args.number,
        )
    elif args.cmd == "refs":
        res = run_verify_references(
            docx_path=args.docx,
            text_path=args.text,
            references=args.ref,
            max_refs=args.max_refs,
            offline=args.offline,
            report_out=args.report_out,
        )
    else:
        raise ValueError(f"Unknown command: {args.cmd}")

    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
