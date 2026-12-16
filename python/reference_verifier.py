"""Reference verification, publication-version detection, and quality audit.

Uses free, open scholarly metadata APIs (Crossref + OpenAlex) with zero API keys
required and zero extra third-party HTTP dependencies (stdlib urllib only).

Checks for each reference:
  1. Existence & metadata accuracy (title similarity, year match, DOI validity)
  2. Publication version status:
     - 正式发表版 (Published Version, with volume/issue/pages or print record)
     - 在线优先版 (Online First / Early Access, online only without final print/issue)
     - 预印本 (Preprint: arXiv / bioRxiv / SSRN / posted-content), plus checks if
       a formal peer-reviewed published version already exists
     - 已撤稿高危警告 (Retracted)
  3. Academic quality & impact signals (citations, venue type, venue 2yr mean
     citedness ≈ IF proxy, venue h-index, peer-reviewed vs repository)
"""

from __future__ import annotations

import json
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any

from docx import Document

USER_AGENT = "dsh-stat-paper-sync/0.2.0 (mailto:stat-paper-sync@example.org)"

DOI_RE = re.compile(r"\b(10\.\d{4,9}/[-._;()/:A-Za-z0-9]+)\b")
ARXIV_RE = re.compile(r"\barXiv\s*[:：]?\s*(\d{4}\.\d{4,5}(?:v\d+)?)\b", re.IGNORECASE)
YEAR_RE = re.compile(r"\b(19\d{2}|20[0-2]\d)\b")
REF_HEADING_RE = re.compile(r"^\s*(参考文献|references|bibliography)\s*$", re.IGNORECASE)
REF_PREFIX_RE = re.compile(r"^\s*(?:\[\d+\]|\(\d+\)|\d+[\.、\)])\s*")


def _http_get_json(url: str, timeout: float = 12.0) -> dict[str, Any] | None:
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT, "Accept": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return json.loads(resp.read().decode("utf-8", errors="replace"))
    except (urllib.error.URLError, TimeoutError, json.JSONDecodeError, OSError):
        return None


def _norm_title(s: str) -> str:
    return re.sub(r"[^a-z0-9\u4e00-\u9fff]+", " ", (s or "").lower()).strip()


def _title_similarity(a: str, b: str) -> float:
    na, nb = _norm_title(a), _norm_title(b)
    if not na or not nb:
        return 0.0
    if na in nb or nb in na:
        return max(SequenceMatcher(None, na, nb).ratio(), 0.90)
    return SequenceMatcher(None, na, nb).ratio()


def extract_references_from_docx(docx_path: str) -> list[str]:
    """Extract reference entries from the References / 参考文献 section of a .docx."""
    doc = Document(docx_path)
    refs: list[str] = []
    in_refs = False
    for p in doc.paragraphs:
        txt = p.text.strip()
        if not txt:
            continue
        if REF_HEADING_RE.match(txt):
            in_refs = True
            continue
        if in_refs:
            # Stop if another major appendix/acknowledgement heading begins
            if re.match(r"^(致谢|附录|appendix|acknowledg)", txt, re.IGNORECASE) and len(txt) < 20:
                break
            if len(txt) >= 15:
                refs.append(txt)
    return refs


def extract_references_from_text(text: str) -> list[str]:
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    out: list[str] = []
    for ln in lines:
        if REF_HEADING_RE.match(ln):
            continue
        if len(ln) >= 15:
            out.append(ln)
    return out


@dataclass
class ParsedRef:
    index: int
    raw: str
    doi: str | None = None
    arxiv_id: str | None = None
    year: int | None = None
    title_guess: str = ""
    has_vol_issue_page: bool = False


def parse_reference_string(raw: str, index: int) -> ParsedRef:
    cleaned = REF_PREFIX_RE.sub("", raw).strip()
    m_doi = DOI_RE.search(cleaned)
    doi = m_doi.group(1).rstrip(".,;)") if m_doi else None

    m_arxiv = ARXIV_RE.search(cleaned)
    arxiv_id = m_arxiv.group(1) if m_arxiv else None

    years = [int(y) for y in YEAR_RE.findall(cleaned)]
    year = years[0] if years else None

    # Heuristic title extraction:
    # 1) Quoted title "..." or “...” or 《...》
    # 2) GB/T 7714 format: Author. Title[J/OL]. Journal, Year...
    # 3) APA/IEEE format: Author (Year). Title. Journal...
    title_guess = ""
    m_quote = re.search(r'[“"《]([^”"》]{6,220})[”"》]', cleaned)
    if m_quote:
        title_guess = m_quote.group(1).strip()
    else:
        m_gbt = re.search(r"[\.。]\s*([^\.。]{6,220}?)\s*\[(?:J|M|C|D|R|EB|OL|J/OL|EB/OL)\]", cleaned, re.IGNORECASE)
        if m_gbt:
            title_guess = m_gbt.group(1).strip()
        else:
            # Split by period and pick the longest non-author, non-URL segment
            parts = [
                seg.strip()
                for seg in re.split(r"(?<![A-Z])\.\s+|。\s*", cleaned)
                if seg.strip() and "http" not in seg.lower() and "doi" not in seg.lower()
            ]
            # Filter out segments that look purely like author lists or year/volume
            candidates = [p for p in parts[1:] if len(p) >= 10 and not re.match(r"^\(?\d{4}\)?$", p)]
            if candidates:
                title_guess = max(candidates[:3], key=len)
            elif parts:
                title_guess = max(parts, key=len)

    # Remove trailing [J] / (2023) artifacts from title_guess
    title_guess = re.sub(r"\[(?:J|M|C|D|R|EB|OL|J/OL|EB/OL)\]", "", title_guess, flags=re.IGNORECASE).strip(" .。,:;()（）")

    has_vip = bool(
        re.search(r"\b\d+\s*\(\d+\)\s*[:：]\s*\d+", cleaned)
        or re.search(r"pp\.\s*\d+|pages?\s+\d+|\b\d+\s*[-–—]\s*\d+\b", cleaned, re.IGNORECASE)
    )

    return ParsedRef(
        index=index,
        raw=raw,
        doi=doi,
        arxiv_id=arxiv_id,
        year=year,
        title_guess=title_guess,
        has_vol_issue_page=has_vip,
    )


def _query_crossref_by_doi(doi: str) -> dict[str, Any] | None:
    url = f"https://api.crossref.org/works/{urllib.parse.quote(doi, safe='')}"
    data = _http_get_json(url)
    return data.get("message") if isinstance(data, dict) else None


def _query_crossref_by_title(query: str) -> dict[str, Any] | None:
    q = urllib.parse.quote(query[:220])
    url = f"https://api.crossref.org/works?query.bibliographic={q}&rows=3"
    data = _http_get_json(url)
    items = (data or {}).get("message", {}).get("items", [])
    if not items:
        return None
    best = None
    best_sim = -1.0
    for it in items:
        titles = it.get("title") or []
        t = titles[0] if titles else ""
        sim = _title_similarity(query, t)
        if sim > best_sim:
            best_sim = sim
            best = it
    return best


def _query_openalex_by_doi(doi: str) -> dict[str, Any] | None:
    url = f"https://api.openalex.org/works/https://doi.org/{urllib.parse.quote(doi, safe='/')}"
    return _http_get_json(url)


def _query_openalex_by_title(query: str) -> dict[str, Any] | None:
    q = urllib.parse.quote(query[:220])
    url = f"https://api.openalex.org/works?search={q}&per-page=3"
    data = _http_get_json(url)
    results = (data or {}).get("results", [])
    if not results:
        return None
    best = None
    best_sim = -1.0
    for it in results:
        t = it.get("display_name") or it.get("title") or ""
        sim = _title_similarity(query, t)
        if sim > best_sim:
            best_sim = sim
            best = it
    return best


def _query_openalex_source(source_id: str) -> dict[str, Any] | None:
    if not source_id:
        return None
    sid = source_id.rstrip("/").split("/")[-1]
    return _http_get_json(f"https://api.openalex.org/sources/{sid}")


def _extract_crossref_year(cr: dict[str, Any]) -> int | None:
    for key in ("published-print", "published-online", "issued", "created"):
        parts = ((cr.get(key) or {}).get("date-parts") or [[]])[0]
        if parts and isinstance(parts[0], int):
            return parts[0]
    return None


def _classify_version(
    parsed: ParsedRef,
    cr: dict[str, Any] | None,
    oa: dict[str, Any] | None,
) -> tuple[str, list[str]]:
    """Determine publication version status and actionable notes."""
    notes: list[str] = []

    if oa and oa.get("is_retracted"):
        notes.append("OpenAlex 标记该文献已被撤稿（Retracted），强烈建议移除或替换！")
        return "已撤稿（高危）", notes

    cr_type = (cr or {}).get("type", "")
    oa_type = (oa or {}).get("type", "")
    prim_loc = (oa or {}).get("primary_location") or {}
    oa_ver = prim_loc.get("version") or ""
    src_type = ((prim_loc.get("source") or {}).get("type") or "").lower()

    # Check if Crossref explicitly links a preprint to its published version
    relation = (cr or {}).get("relation") or {}
    preprint_of = relation.get("is-preprint-of") or []

    # Check if OpenAlex has a journal/conference location even when cited as arXiv
    all_locs = (oa or {}).get("locations") or []
    published_journal_loc = None
    for loc in all_locs:
        st = ((loc.get("source") or {}).get("type") or "").lower()
        if st in {"journal", "conference"} and loc.get("version") == "publishedVersion":
            published_journal_loc = loc
            break

    is_preprint_record = (
        cr_type == "posted-content"
        or oa_type == "preprint"
        or src_type == "repository"
        or (parsed.arxiv_id is not None and not parsed.doi)
    )

    if is_preprint_record:
        if preprint_of:
            pub_doi = preprint_of[0].get("id", "")
            notes.append(f"该预印本已有正式发表版本（DOI: {pub_doi}），建议替换为正式发表版引用。")
            return "预印本（已有正式版可替换）", notes
        if published_journal_loc:
            vname = (published_journal_loc.get("source") or {}).get("display_name", "正式期刊")
            notes.append(f"原文以预印本形式引用，但检索到其已在《{vname}》正式发表，建议替换为正式发表版。")
            return "预印本（已有正式版可替换）", notes
        notes.append("属于预印本/仓储版本（未经期刊正式同行评审），正式投稿前建议核查是否已正式见刊。")
        return "预印本 / 未正式发表", notes

    has_print = bool((cr or {}).get("published-print"))
    has_online = bool((cr or {}).get("published-online"))
    has_vol_or_page = bool(
        (cr or {}).get("volume")
        or (cr or {}).get("issue")
        or (cr or {}).get("page")
        or ((oa or {}).get("biblio") or {}).get("volume")
        or ((oa or {}).get("biblio") or {}).get("first_page")
    )

    if cr_type in {"journal-article", "proceedings-article", "book-chapter"} or oa_ver == "publishedVersion":
        if has_online and not has_print and not has_vol_or_page:
            notes.append("仅有在线发布日期（Online First / Early Access），尚无正式卷期页码；投稿前请核查是否已分配正式卷期。")
            return "在线优先版（Online First）", notes
        if oa_ver == "acceptedVersion":
            notes.append("当前匹配为录用手稿版（Accepted Manuscript），建议核对正式出版卷期与页码。")
            return "录用未定稿版（Accepted）", notes
        return "正式发表版", notes

    if has_online and not has_vol_or_page:
        notes.append("仅检测到在线版本记录，缺少卷期页码。")
        return "在线版（待核对卷期）", notes

    return "版本待核实", notes


def _assess_quality(
    cr: dict[str, Any] | None,
    oa: dict[str, Any] | None,
    source_meta: dict[str, Any] | None,
    version_status: str,
) -> tuple[str, dict[str, Any]]:
    cited = None
    if oa and isinstance(oa.get("cited_by_count"), int):
        cited = oa["cited_by_count"]
    elif cr and isinstance(cr.get("is-referenced-by-count"), int):
        cited = cr["is-referenced-by-count"]

    prim_src = ((oa or {}).get("primary_location") or {}).get("source") or {}
    venue_name = (
        prim_src.get("display_name")
        or (((cr or {}).get("container-title") or [""])[0])
        or "未知来源"
    )
    venue_type = prim_src.get("type") or (cr or {}).get("type") or "unknown"

    stats = (source_meta or {}).get("summary_stats") or {}
    two_yr = stats.get("2yr_mean_citedness")
    h_idx = stats.get("h_index")

    metrics = {
        "venue": venue_name,
        "venue_type": venue_type,
        "cited_by_count": cited,
        "venue_2yr_mean_citedness": round(two_yr, 2) if isinstance(two_yr, (int, float)) else None,
        "venue_h_index": h_idx if isinstance(h_idx, int) else None,
    }

    if "已撤稿" in version_status:
        return "高危：已撤稿文献", metrics
    if "预印本" in version_status:
        return "预印本（未同行评审）", metrics

    if (isinstance(two_yr, (int, float)) and two_yr >= 5.0) or (isinstance(h_idx, int) and h_idx >= 120) or (isinstance(cited, int) and cited >= 200):
        return "高影响力期刊 / 高被引", metrics
    if (isinstance(two_yr, (int, float)) and two_yr >= 1.5) or (isinstance(h_idx, int) and h_idx >= 40) or venue_type in {"journal", "conference", "journal-article", "proceedings-article"}:
        return "正规同行评审期刊/会议", metrics
    return "一般来源 / 指标缺失", metrics


def verify_single_reference(parsed: ParsedRef, *, offline: bool = False) -> dict[str, Any]:
    if offline:
        return {
            "index": parsed.index,
            "raw": parsed.raw,
            "status": "OFFLINE_PARSED",
            "title_guess": parsed.title_guess,
            "doi": parsed.doi,
            "arxiv_id": parsed.arxiv_id,
            "cited_year": parsed.year,
            "version_status": "预印本 / 未正式发表" if (parsed.arxiv_id and not parsed.doi) else ("正式发表版" if parsed.has_vol_issue_page else "待联网核验"),
            "quality_tier": "离线模式未联网查询",
            "issues": [],
            "notes": [],
        }

    cr = None
    oa = None

    if parsed.doi:
        cr = _query_crossref_by_doi(parsed.doi)
        oa = _query_openalex_by_doi(parsed.doi)
    elif parsed.arxiv_id:
        arxiv_doi = f"10.48550/arXiv.{parsed.arxiv_id.split('v')[0]}"
        cr = _query_crossref_by_doi(arxiv_doi)
        oa = _query_openalex_by_doi(arxiv_doi)
        if oa is None and parsed.title_guess:
            oa = _query_openalex_by_title(parsed.title_guess)
    if cr is None and parsed.title_guess:
        cr = _query_crossref_by_title(parsed.title_guess)
    if oa is None and parsed.title_guess:
        oa = _query_openalex_by_title(parsed.title_guess)

    # Evaluate match confidence
    matched_title = ""
    if oa and (oa.get("display_name") or oa.get("title")):
        matched_title = oa.get("display_name") or oa.get("title")
    elif cr and (cr.get("title") or []):
        matched_title = cr["title"][0]

    sim_title = _title_similarity(parsed.title_guess, matched_title) if matched_title else 0.0
    sim_raw = _title_similarity(parsed.raw, matched_title) if matched_title else 0.0
    best_sim = max(sim_title, sim_raw)

    matched_doi = (cr or {}).get("DOI") or ((oa or {}).get("doi") or "").replace("https://doi.org/", "") or None
    matched_year = (oa or {}).get("publication_year") or (_extract_crossref_year(cr) if cr else None)

    issues: list[str] = []
    if not matched_title or (not parsed.doi and best_sim < 0.55):
        return {
            "index": parsed.index,
            "raw": parsed.raw,
            "status": "NOT_FOUND",
            "match_confidence": round(best_sim, 2),
            "matched_title": matched_title or None,
            "matched_doi": matched_doi,
            "matched_year": matched_year,
            "version_status": "未检索到",
            "quality_tier": "疑似幻觉或严重拼写错误",
            "metrics": {},
            "issues": ["在 Crossref 与 OpenAlex 中均未找到高置信度匹配，请核实是否为编造文献或标题/DOI 存在严重错误。"],
            "notes": [],
        }

    if parsed.doi and matched_doi and parsed.doi.lower() != matched_doi.lower():
        issues.append(f"DOI 不一致：引用为 {parsed.doi}，检索记录为 {matched_doi}")

    if parsed.year and matched_year and abs(parsed.year - matched_year) >= 1:
        issues.append(f"年份不一致：引用写 {parsed.year}，权威记录为 {matched_year}")

    if not parsed.doi and best_sim < 0.80:
        issues.append(f"标题存在一定差异（相似度 {best_sim:.2f}），建议核对标题拼写：{matched_title}")

    source_id = (((oa or {}).get("primary_location") or {}).get("source") or {}).get("id")
    source_meta = _query_openalex_source(source_id) if source_id else None

    version_status, notes = _classify_version(parsed, cr, oa)
    quality_tier, metrics = _assess_quality(cr, oa, source_meta, version_status)

    if "已撤稿" in version_status:
        status = "RETRACTED"
        issues.append("该文献已被撤稿！")
    elif issues:
        status = "MISMATCH"
    elif "预印本" in version_status or "在线优先版" in version_status:
        status = "VERSION_WARNING"
    else:
        status = "VERIFIED"

    return {
        "index": parsed.index,
        "raw": parsed.raw,
        "status": status,
        "match_confidence": round(best_sim, 2),
        "matched_title": matched_title,
        "matched_doi": matched_doi,
        "matched_year": matched_year,
        "version_status": version_status,
        "quality_tier": quality_tier,
        "metrics": metrics,
        "issues": issues,
        "notes": notes,
    }


def run_verify_references(
    *,
    docx_path: str | None = None,
    references: list[str] | None = None,
    text_path: str | None = None,
    max_refs: int = 30,
    offline: bool = False,
    report_out: str | None = None,
) -> dict[str, Any]:
    raw_refs: list[str] = []
    source_label = ""
    if docx_path:
        raw_refs = extract_references_from_docx(docx_path)
        source_label = Path(docx_path).name
    elif text_path:
        raw_refs = extract_references_from_text(Path(text_path).read_text(encoding="utf-8"))
        source_label = Path(text_path).name
    elif references:
        raw_refs = [r.strip() for r in references if r.strip()]
        source_label = "inline_references"
    else:
        raise ValueError("Provide docx_path, text_path, or references list.")

    raw_refs = raw_refs[:max_refs]
    results: list[dict[str, Any]] = []
    for idx, raw in enumerate(raw_refs, start=1):
        parsed = parse_reference_string(raw, idx)
        res = verify_single_reference(parsed, offline=offline)
        results.append(res)
        if not offline and idx < len(raw_refs):
            time.sleep(0.15)  # Polite rate limiting

    summary = {
        "total": len(results),
        "verified": sum(1 for r in results if r["status"] == "VERIFIED"),
        "version_warnings": sum(1 for r in results if r["status"] == "VERSION_WARNING"),
        "mismatches": sum(1 for r in results if r["status"] == "MISMATCH"),
        "not_found": sum(1 for r in results if r["status"] == "NOT_FOUND"),
        "retracted": sum(1 for r in results if r["status"] == "RETRACTED"),
    }

    lines = [
        "# 参考文献真实性、发表版本与质量审计报告",
        "",
        f"- **来源**：`{source_label}`（共核验 **{summary['total']}** 条参考文献）",
        f"- **核验汇总**：✅ 正式通过 **{summary['verified']}** | 🟡 版本提示（预印本/在线优先） **{summary['version_warnings']}** | ⚠️ 元数据异常 **{summary['mismatches']}** | 🔴 疑似不存在/幻觉 **{summary['not_found']}** | 🚨 已撤稿 **{summary['retracted']}**",
        "- **数据依据**：Crossref（DOI/出版日期/卷期与预印本关联）+ OpenAlex（被引数、期刊 2 年篇均被引、h-index、撤稿标记）。",
        "",
        "| # | 状态 | 匹配标题 / 年份 | 期刊/来源 | 发表版本 | 质量参考（被引 / 期刊2年被引 / h指数） | 问题与建议 |",
        "|---|---|---|---|---|---|---|",
    ]

    status_icon = {
        "VERIFIED": "✅ 正常",
        "VERSION_WARNING": "🟡 版本提示",
        "MISMATCH": "⚠️ 信息偏差",
        "NOT_FOUND": "🔴 未查到",
        "RETRACTED": "🚨 已撤稿",
        "OFFLINE_PARSED": "⚪ 离线解析",
    }

    for r in results:
        m = r.get("metrics") or {}
        venue = m.get("venue") or "—"
        cited = m.get("cited_by_count")
        c2 = m.get("venue_2yr_mean_citedness")
        hi = m.get("venue_h_index")
        q_detail = f"{r['quality_tier']}（被引:{cited if cited is not None else '-'} / 2年被引:{c2 if c2 is not None else '-'} / h:{hi if hi is not None else '-'}）"
        title_str = (r.get("matched_title") or r.get("title_guess") or r["raw"][:45])[:55]
        yr = r.get("matched_year") or r.get("cited_year") or "-"
        advice = "；".join((r.get("issues") or []) + (r.get("notes") or [])) or "无异常"
        lines.append(
            f"| {r['index']} | {status_icon.get(r['status'], r['status'])} | {title_str} ({yr}) | {venue} | {r['version_status']} | {q_detail} | {advice} |"
        )

    report_md = "\n".join(lines) + "\n"
    if report_out:
        Path(report_out).parent.mkdir(parents=True, exist_ok=True)
        Path(report_out).write_text(report_md, encoding="utf-8")

    return {
        "status": "PASS" if (summary["mismatches"] == 0 and summary["not_found"] == 0 and summary["retracted"] == 0) else "ISSUES_FOUND",
        "summary": summary,
        "results": results,
        "report_markdown": report_md,
        "report_out": report_out,
    }
