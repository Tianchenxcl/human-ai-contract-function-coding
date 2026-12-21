"""Agent 3: Deterministic whole-contract vs. standard-template statistics, charts, Excel & LLM reports."""

from __future__ import annotations

import json
import math
from collections import Counter
from pathlib import Path

import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from contract_io import (
    CaseSpec,
    LABEL_ZH,
    MACRO_FUNCTION_BY_ID,
    MACRO_ORDER,
    MACRO_ZH,
    section_title,
)
from deepseek_triage import InvalidResponse, object_value, text_field
from routing_inputs import CLASSES, LABELS, atomic_write, digest_json, read_json, write_json


REPORT_FIELDS = (
    "report_title",
    "executive_summary",
    "section_1_statistics_summary",
    "section_2_overall_analysis",
    "section_3_composition_by_section",
    "section_4_differences_from_standard",
    "section_5_practical_implications",
)


def _js_divergence(p: np.ndarray, q: np.ndarray) -> float:
    """Jensen-Shannon divergence (base 2, bounded in [0, 1]) between two probability distributions."""
    p = np.asarray(p, dtype=np.float64)
    q = np.asarray(q, dtype=np.float64)
    if p.sum() <= 0 or q.sum() <= 0:
        return 0.0
    p = p / p.sum()
    q = q / q.sum()
    m = 0.5 * (p + q)
    def _kl(a, b):
        mask = a > 0
        return float(np.sum(a[mask] * np.log2(a[mask] / b[mask])))
    return round(0.5 * _kl(p, m) + 0.5 * _kl(q, m), 6)


def _distribution(records: list[dict], label_key: str = "final_label_id") -> dict:
    n = len(records)
    sub_counts = Counter(int(r[label_key]) for r in records)
    macro_counts = Counter(MACRO_FUNCTION_BY_ID[int(r[label_key])] for r in records)
    return {
        "total_clauses": n,
        "macro_counts": {m: int(macro_counts.get(m, 0)) for m in MACRO_ORDER},
        "macro_shares": {m: round(macro_counts.get(m, 0) / n, 6) if n else 0.0 for m in MACRO_ORDER},
        "sub_counts": {int(k): int(sub_counts.get(k, 0)) for k in CLASSES},
        "sub_shares": {int(k): round(sub_counts.get(k, 0) / n, 6) if n else 0.0 for k in CLASSES},
    }


def compute_contract_comparison_stats(
    spec: CaseSpec,
    final_records: list[dict],
    standard_records: list[dict],
    is_draft_preview: bool = False,
) -> dict:
    """Deterministically compute all whole-contract, section-level, diff, and human-AI stats."""
    actual_dist = _distribution(final_records, "final_label_id")
    std_dist = _distribution(standard_records, "label_id")

    modified_only = [r for r in final_records if r.get("is_modified_from_standard")]
    unchanged_only = [r for r in final_records if not r.get("is_modified_from_standard")]
    mod_dist = _distribution(modified_only, "final_label_id")
    unch_dist = _distribution(unchanged_only, "final_label_id")

    # Macro & Sub comparisons (delta_pp = (actual_share - std_share) * 100)
    macro_comparison = []
    for m in MACRO_ORDER:
        ac = actual_dist["macro_counts"][m]
        ash = actual_dist["macro_shares"][m]
        sc = std_dist["macro_counts"][m]
        ssh = std_dist["macro_shares"][m]
        macro_comparison.append({
            "macro_function": m,
            "macro_zh": MACRO_ZH[m],
            "actual_count": ac,
            "actual_pct": round(ash * 100, 2),
            "standard_count": sc,
            "standard_pct": round(ssh * 100, 2),
            "delta_pp": round((ash - ssh) * 100, 2),
            "modified_clauses_pct": round(mod_dist["macro_shares"][m] * 100, 2),
        })

    sub_comparison = []
    for k in CLASSES:
        ac = actual_dist["sub_counts"][k]
        ash = actual_dist["sub_shares"][k]
        sc = std_dist["sub_counts"][k]
        ssh = std_dist["sub_shares"][k]
        sub_comparison.append({
            "label_id": k,
            "label_name": LABELS[k],
            "label_zh": LABEL_ZH[k],
            "macro_function": MACRO_FUNCTION_BY_ID[k],
            "actual_count": ac,
            "actual_pct": round(ash * 100, 2),
            "standard_count": sc,
            "standard_pct": round(ssh * 100, 2),
            "delta_pp": round((ash - ssh) * 100, 2),
            "modified_clauses_count": mod_dist["sub_counts"][k],
            "modified_clauses_pct": round(mod_dist["sub_shares"][k] * 100, 2),
        })

    p_macro = np.array([actual_dist["macro_counts"][m] for m in MACRO_ORDER])
    q_macro = np.array([std_dist["macro_counts"][m] for m in MACRO_ORDER])
    p_sub = np.array([actual_dist["sub_counts"][k] for k in CLASSES])
    q_sub = np.array([std_dist["sub_counts"][k] for k in CLASSES])

    # Section-by-section comparison (Sections 1..max_section)
    section_comparison = []
    for sec in range(1, spec.max_section + 1):
        act_s = [r for r in final_records if int(r["section_no"]) == sec]
        std_s = [r for r in standard_records if int(r["section_no"]) == sec]
        mod_s = [r for r in act_s if r.get("is_modified_from_standard")]
        ad = _distribution(act_s, "final_label_id")
        sd = _distribution(std_s, "label_id")

        dom_macro = max(MACRO_ORDER, key=lambda m: ad["macro_counts"][m]) if act_s else "None"
        top_sub_id = max(CLASSES, key=lambda k: ad["sub_counts"][k]) if act_s else None
        route_s = Counter(r["route_label"] for r in act_s)

        sec_row = {
            "section_no": sec,
            "section_title": section_title(spec.fidic_edition, sec),
            "actual_clauses": len(act_s),
            "standard_clauses": len(std_s),
            "clause_count_diff": len(act_s) - len(std_s),
            "modified_clauses": len(mod_s),
            "modified_rate_pct": round(len(mod_s) / len(act_s) * 100, 2) if act_s else 0.0,
            "dominant_macro": dom_macro,
            "top_subfunction": LABELS[top_sub_id] if top_sub_id is not None else "None",
            "actual_coordination_pct": round(ad["macro_shares"]["Coordination"] * 100, 2),
            "actual_control_pct": round(ad["macro_shares"]["Control"] * 100, 2),
            "actual_adaptation_pct": round(ad["macro_shares"]["Adaptation"] * 100, 2),
            "standard_coordination_pct": round(sd["macro_shares"]["Coordination"] * 100, 2),
            "standard_control_pct": round(sd["macro_shares"]["Control"] * 100, 2),
            "standard_adaptation_pct": round(sd["macro_shares"]["Adaptation"] * 100, 2),
            "delta_coordination_pp": round((ad["macro_shares"]["Coordination"] - sd["macro_shares"]["Coordination"]) * 100, 2),
            "delta_control_pp": round((ad["macro_shares"]["Control"] - sd["macro_shares"]["Control"]) * 100, 2),
            "delta_adaptation_pp": round((ad["macro_shares"]["Adaptation"] - sd["macro_shares"]["Adaptation"]) * 100, 2),
            "js_divergence_11class": _js_divergence(
                np.array([ad["sub_counts"][k] for k in CLASSES]),
                np.array([sd["sub_counts"][k] for k in CLASSES]),
            ) if (act_s and std_s) else 0.0,
            "route_A": int(route_s.get("A", 0)),
            "route_G": int(route_s.get("G", 0)),
            "route_H": int(route_s.get("H", 0)),
            "actual_sub_counts": {LABELS[k]: ad["sub_counts"][k] for k in CLASSES},
        }
        section_comparison.append(sec_row)

    # Human-AI triage & expert intervention summary
    route_counts = Counter(r["route_label"] for r in final_records)
    source_counts = Counter(r["decision_source"] for r in final_records)
    g_rows = [r for r in final_records if r["route_label"] == "G"]
    h_rows = [r for r in final_records if r["route_label"] == "H"]
    g_reviewed = [r for r in g_rows if r["decision_source"].startswith("G_expert")]
    g_changed_top1 = sum(1 for r in g_reviewed if int(r["final_label_id"]) != int(r["model_top1_id"]))
    g_in_cands = sum(
        1 for r in g_reviewed
        if int(r["final_label_id"]) in (r.get("review_label_ids") or [])
    )
    h_reviewed = [r for r in h_rows if r["decision_source"].startswith("H_expert")]
    h_changed_top1 = sum(1 for r in h_reviewed if int(r["final_label_id"]) != int(r["model_top1_id"]))

    n_tot = len(final_records)
    human_ai_summary = {
        "is_draft_preview": is_draft_preview,
        "total_clauses": n_tot,
        "route_A_count": int(route_counts.get("A", 0)),
        "route_A_pct": round(route_counts.get("A", 0) / n_tot * 100, 2) if n_tot else 0.0,
        "route_G_count": int(route_counts.get("G", 0)),
        "route_G_pct": round(route_counts.get("G", 0) / n_tot * 100, 2) if n_tot else 0.0,
        "route_H_count": int(route_counts.get("H", 0)),
        "route_H_pct": round(route_counts.get("H", 0) / n_tot * 100, 2) if n_tot else 0.0,
        "human_review_workload_pct": round((route_counts.get("G", 0) + route_counts.get("H", 0)) / n_tot * 100, 2) if n_tot else 0.0,
        "decision_source_counts": dict(source_counts),
        "g_expert_reviewed_count": len(g_reviewed),
        "g_expert_modified_top1_count": g_changed_top1,
        "g_expert_modified_top1_pct": round(g_changed_top1 / len(g_reviewed) * 100, 2) if g_reviewed else None,
        "g_expert_selected_recommended_pct": round(g_in_cands / len(g_reviewed) * 100, 2) if g_reviewed else None,
        "h_expert_reviewed_count": len(h_reviewed),
        "h_expert_differs_from_model_top1_count": h_changed_top1,
        "h_expert_differs_from_model_top1_pct": round(h_changed_top1 / len(h_reviewed) * 100, 2) if h_reviewed else None,
    }

    # Select top 5 most heavily modified / shifted sections and extract representative modified clauses for Agent 3 grounding
    ranked_sections = sorted(
        section_comparison,
        key=lambda s: (s["modified_clauses"], abs(s["delta_control_pp"]) + abs(s["delta_adaptation_pp"])),
        reverse=True,
    )
    top_mod_sections = [s["section_no"] for s in ranked_sections[:5] if s["modified_clauses"] > 0]
    highlights = []
    for sec in top_mod_sections:
        sec_mods = [r for r in modified_only if int(r["section_no"]) == sec]
        # Prefer substantive clauses (>= 12 words) with diverse final functions (especially Control/Adaptation/expert-overridden)
        sec_mods.sort(
            key=lambda r: (
                1 if r["decision_source"] in {"G_expert_overridden", "H_expert_coded"} else 0,
                1 if MACRO_FUNCTION_BY_ID[int(r["final_label_id"])] in {"Control", "Adaptation"} else 0,
                min(int(r["word_count"]), 80),
            ),
            reverse=True,
        )
        picked = []
        seen_labels = set()
        for r in sec_mods:
            if len(picked) >= 4:
                break
            lid = int(r["final_label_id"])
            if lid in seen_labels and len(sec_mods) > 6:
                continue
            seen_labels.add(lid)
            excerpt = r["clause_text"]
            if len(excerpt) > 320:
                excerpt = excerpt[:317] + "..."
            picked.append({
                "clause_id": int(r["record_id"]),
                "subclause_id": r["subclause_id"],
                "final_label_id": lid,
                "final_label_name": LABELS[lid],
                "macro_function": MACRO_FUNCTION_BY_ID[lid],
                "route_label": r["route_label"],
                "decision_source": r["decision_source"],
                "clause_excerpt": excerpt,
            })
        highlights.append({
            "section_no": sec,
            "section_title": section_title(spec.fidic_edition, sec),
            "modified_count": len(sec_mods),
            "sample_modified_clauses": picked,
        })

    return {
        "case_metadata": {
            "case_id": spec.case_id,
            "title_zh": spec.title_zh,
            "title_en": spec.title_en,
            "fidic_edition": spec.fidic_edition,
            "fidic_book": spec.fidic_book,
            "delivery_mode": spec.delivery_mode,
            "project_context": spec.project_context,
            "real_contract_file": spec.real_rel_path,
            "standard_template_file": spec.standard_filename,
        },
        "is_draft_preview": is_draft_preview,
        "corpus_size": {
            "actual_total_clauses": len(final_records),
            "standard_total_clauses": len(standard_records),
            "clause_count_delta": len(final_records) - len(standard_records),
            "modified_or_added_clauses": len(modified_only),
            "modified_or_added_pct": round(len(modified_only) / len(final_records) * 100, 2) if final_records else 0.0,
            "unchanged_gc_clauses": len(unchanged_only),
            "unchanged_gc_pct": round(len(unchanged_only) / len(final_records) * 100, 2) if final_records else 0.0,
        },
        "distribution_distance": {
            "js_divergence_macro_3": _js_divergence(p_macro, q_macro),
            "js_divergence_sub_11": _js_divergence(p_sub, q_sub),
        },
        "human_ai_triage_summary": human_ai_summary,
        "macro_comparison": macro_comparison,
        "sub_comparison": sub_comparison,
        "section_comparison": section_comparison,
        "modified_clause_highlights": highlights,
    }


def validate_agent3_report(raw: dict) -> dict:
    raw = object_value(raw, "Agent 3 report")
    cleaned = {}
    for field in REPORT_FIELDS:
        cleaned[field] = text_field(raw.get(field), field).strip()
    return cleaned


def generate_agent3_llm_report(
    client,
    prompt_text: str,
    stats_payload: dict,
    cache_dir: Path,
    output_language: str = "en",
    reasoning_effort: str = "high",
    temperature: float = 0.0,
    run_tag: str = "",
) -> tuple[dict, dict]:
    """Call DeepSeek (with cache) to synthesize Agent 3's grounded contractual function analysis report."""
    payload = {
        "output_language": output_language,
        **stats_payload,
    }
    system = prompt_text.strip()
    key = digest_json({
        "stage": f"04_agent3_report_{output_language}",
        "system": system,
        "input": payload,
        "model": client.model,
        "endpoint": client.endpoint,
        "reasoning_effort": reasoning_effort,
        "temperature": temperature,
        "run_tag": run_tag,
    })
    cache_path = Path(cache_dir) / "04_agent3_report" / f"{key}.json"
    if cache_path.is_file():
        try:
            saved = read_json(cache_path)
            return validate_agent3_report(saved["response"]), {**saved["receipt"], "cached": True}
        except (InvalidResponse, json.JSONDecodeError, KeyError, TypeError):
            pass

    return client.request(
        f"04_agent3_report_{output_language}",
        system,
        payload,
        validate_agent3_report,
        cache_path,
        reasoning_effort=reasoning_effort,
        temperature=temperature,
    )


def render_report_markdown(report: dict, stats: dict, lang: str = "en") -> str:
    meta = stats["case_metadata"]
    draft_banner = ""
    if stats.get("is_draft_preview"):
        draft_banner = (
            "> **[DRAFT PREVIEW — PENDING HUMAN EXPERT REVIEW]** "
            "Some G/H clauses in this preview used preliminary model labels; re-run Stage 2 & Stage 3 after expert review for final publication numbers.\n\n"
            if lang == "en" else
            "> **【预览草稿 — 待专家完成全部 G/H 审阅】** 本报告仅供预览格式，正式论文分析请在专家填完 G/H 复核表后重新运行阶段二与阶段三。\n\n"
        )

    if lang == "en":
        headings = (
            "## Executive Summary",
            "## 1. Summary of Contractual Function Statistics",
            "## 2. Overall Analysis of Contractual Functions",
            "## 3. Functional Composition by Section",
            "## 4. Differences from Standard Contract",
            "## 5. Practical Contract Management Implications",
        )
        subtitle = (
            f"**Case**: {meta['title_en']}  \n"
            f"**Standard Benchmark**: {meta['fidic_book']} (`{meta['standard_template_file']}`)  \n"
            f"**Actual Contract**: `{meta['real_contract_file']}` ({stats['corpus_size']['actual_total_clauses']} clauses, "
            f"{stats['corpus_size']['modified_or_added_pct']:.2f}% modified/added vs. standard)\n\n"
        )
    else:
        headings = (
            "## 摘要（Executive Summary）",
            "## 1. 合同功能统计概览（Summary of Contractual Function Statistics）",
            "## 2. 整合同功能总体分析（Overall Analysis of Contractual Functions）",
            "## 3. 分章节功能构成分析（Functional Composition by Section）",
            "## 4. 与标准合同范本的差异对比（Differences from Standard Contract）",
            "## 5. 国际工程合同管理与风控启示（Practical Implications）",
        )
        subtitle = (
            f"**案例名称**：{meta['title_zh']}  \n"
            f"**对比标准范本**：{meta['fidic_book']}（`{meta['standard_template_file']}`）  \n"
            f"**实际合同文件**：`{meta['real_contract_file']}`（全合同共 {stats['corpus_size']['actual_total_clauses']} 条，"
            f"相对标准范本新增/修订 {stats['corpus_size']['modified_or_added_clauses']} 条，占比 {stats['corpus_size']['modified_or_added_pct']:.2f}%）\n\n"
        )

    parts = [
        f"# {report['report_title']}\n\n",
        draft_banner,
        subtitle,
        f"{headings[0]}\n\n{report['executive_summary']}\n\n",
        f"{headings[1]}\n\n{report['section_1_statistics_summary']}\n\n",
        f"{headings[2]}\n\n{report['section_2_overall_analysis']}\n\n",
        f"{headings[3]}\n\n{report['section_3_composition_by_section']}\n\n",
        f"{headings[4]}\n\n{report['section_4_differences_from_standard']}\n\n",
        f"{headings[5]}\n\n{report['section_5_practical_implications']}\n",
    ]
    return "".join(parts)


def generate_case_figures(stats: dict, fig_dir: Path) -> list[str]:
    """Generate 3 publication-ready 300-DPI English figures per contract using matplotlib."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    fig_dir = Path(fig_dir)
    fig_dir.mkdir(parents=True, exist_ok=True)
    plt.rcParams.update({
        "font.family": "DejaVu Sans",
        "axes.edgecolor": "#cbd5e1",
        "axes.linewidth": 0.8,
        "grid.color": "#e2e8f0",
        "grid.linestyle": "--",
        "grid.linewidth": 0.6,
    })

    meta = stats["case_metadata"]
    saved = []

    # Figure 1: Actual vs Standard (Left: 3 Macro Functions, Right: 11 Sub-Functions + Delta)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(15, 6.2), gridspec_kw={"width_ratios": [1.0, 2.2]})
    macros = [m["macro_function"] for m in stats["macro_comparison"]]
    act_m = [m["actual_pct"] for m in stats["macro_comparison"]]
    std_m = [m["standard_pct"] for m in stats["macro_comparison"]]
    x = np.arange(len(macros))
    w = 0.35
    b1 = ax1.bar(x - w / 2, std_m, w, label=f"Standard ({meta['fidic_book']})", color="#94a3b8")
    b2 = ax1.bar(x + w / 2, act_m, w, label="Actual Contract", color="#1e3a8a")
    for bars in (b1, b2):
        for bar in bars:
            h = bar.get_height()
            ax1.text(bar.get_x() + bar.get_width() / 2, h + 0.8, f"{h:.1f}%", ha="center", va="bottom", fontsize=8.5)
    ax1.set_xticks(x)
    ax1.set_xticklabels(macros, fontsize=10, fontweight="bold")
    ax1.set_ylabel("Share of Clauses (%)", fontsize=10)
    ax1.set_title("A. Macro-Function Distribution", fontsize=11, fontweight="bold", pad=10)
    ax1.set_ylim(0, max(max(act_m), max(std_m)) + 10)
    ax1.grid(axis="y", alpha=0.6)
    ax1.legend(frameon=False, fontsize=8.5)

    subs = stats["sub_comparison"]
    y = np.arange(len(subs))
    act_s = [s["actual_pct"] for s in subs]
    std_s = [s["standard_pct"] for s in subs]
    h_bar = 0.36
    ax2.barh(y + h_bar / 2, std_s, h_bar, label="Standard Template", color="#cbd5e1")
    ax2.barh(y - h_bar / 2, act_s, h_bar, label="Actual Contract", color="#2563eb")
    for i, s in enumerate(subs):
        d = s["delta_pp"]
        color = "#dc2626" if d >= 1.5 else ("#059669" if d <= -1.5 else "#475569")
        mx = max(s["actual_pct"], s["standard_pct"])
        ax2.text(mx + 0.5, i, f"{d:+.2f} pp", va="center", ha="left", fontsize=8.5, color=color, fontweight="bold")
    ax2.set_yticks(y)
    ax2.set_yticklabels([f"{s['label_id']} {s['label_name']}" for s in subs], fontsize=9)
    ax2.invert_yaxis()
    ax2.set_xlabel("Share of Clauses (%)", fontsize=10)
    ax2.set_title(
        f"B. 11 Sub-Function Comparison (JS Div = {stats['distribution_distance']['js_divergence_sub_11']:.4f})",
        fontsize=11, fontweight="bold", pad=10,
    )
    ax2.set_xlim(0, max(max(act_s), max(std_s)) + 6.5)
    ax2.grid(axis="x", alpha=0.6)
    ax2.legend(frameon=False, fontsize=8.5, loc="lower right")

    fig.suptitle(meta["title_en"], fontsize=12.5, fontweight="bold", y=0.98)
    plt.tight_layout(rect=[0, 0, 1, 0.94])
    f1 = fig_dir / "fig1_function_comparison_vs_standard.png"
    fig.savefig(f1, dpi=300)
    plt.close(fig)
    saved.append(str(f1))

    # Figure 2: Functional Composition by Section (Stacked 100% + Modification Intensity)
    secs = stats["section_comparison"]
    sec_labels = [f"S{s['section_no']}" for s in secs]
    coord_p = np.array([s["actual_coordination_pct"] for s in secs])
    ctrl_p = np.array([s["actual_control_pct"] for s in secs])
    adapt_p = np.array([s["actual_adaptation_pct"] for s in secs])
    mod_p = np.array([s["modified_rate_pct"] for s in secs])
    d_ctrl = np.array([s["delta_control_pp"] for s in secs])

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(14, 7.8), sharex=True, gridspec_kw={"height_ratios": [1.5, 1.0]})
    xs = np.arange(len(secs))
    ax1.bar(xs, coord_p, label="Coordination (0–3)", color="#0284c7", width=0.68)
    ax1.bar(xs, ctrl_p, bottom=coord_p, label="Control (4–8)", color="#b45309", width=0.68)
    ax1.bar(xs, adapt_p, bottom=coord_p + ctrl_p, label="Adaptation (9–10)", color="#059669", width=0.68)
    ax1.set_ylabel("Functional Share (%)", fontsize=10)
    ax1.set_ylim(0, 108)
    ax1.set_title(f"{meta['title_en']} — Functional Composition by Section", fontsize=11.5, fontweight="bold")
    ax1.legend(loc="upper right", ncol=3, frameon=True, fontsize=9)
    ax1.grid(axis="y", alpha=0.5)

    colors_dc = ["#dc2626" if v >= 0 else "#2563eb" for v in d_ctrl]
    ax2.bar(xs, d_ctrl, color=colors_dc, alpha=0.75, width=0.55, label="Control Shift vs Standard (pp)")
    ax2.axhline(0, color="#334155", linewidth=0.9)
    ax2.set_ylabel("Control Shift Δ (pp)", fontsize=9.5)
    ax2.set_xticks(xs)
    ax2.set_xticklabels(sec_labels, fontsize=9.5, fontweight="bold")
    ax2.set_xlabel("FIDIC Contract Section", fontsize=10)
    ax2.grid(axis="y", alpha=0.5)

    ax2b = ax2.twinx()
    ax2b.plot(xs, mod_p, color="#0f172a", marker="o", linewidth=1.6, markersize=4.5, label="Modified Clause Rate (%)")
    ax2b.set_ylabel("Modified Rate (%)", fontsize=9.5)
    ax2b.set_ylim(0, 108)
    lines1, labels1 = ax2.get_legend_handles_labels()
    lines2, labels2 = ax2b.get_legend_handles_labels()
    ax2.legend(lines1 + lines2, labels1 + labels2, loc="upper right", frameon=True, fontsize=8.5)

    plt.tight_layout()
    f2 = fig_dir / "fig2_section_composition_and_shifts.png"
    fig.savefig(f2, dpi=300)
    plt.close(fig)
    saved.append(str(f2))

    # Figure 3: Human-AI Triage Breakdown (A / G / H) across Sections
    fig, ax = plt.subplots(figsize=(13.5, 4.8))
    rA = np.array([s["route_A"] for s in secs])
    rG = np.array([s["route_G"] for s in secs])
    rH = np.array([s["route_H"] for s in secs])
    ax.bar(xs, rA, label=f"A: Auto-Accept ({stats['human_ai_triage_summary']['route_A_pct']:.1f}%)", color="#10b981", width=0.68)
    ax.bar(xs, rG, bottom=rA, label=f"G: Assisted Expert Review ({stats['human_ai_triage_summary']['route_G_pct']:.1f}%)", color="#f59e0b", width=0.68)
    ax.bar(xs, rH, bottom=rA + rG, label=f"H: Independent Expert Coding ({stats['human_ai_triage_summary']['route_H_pct']:.1f}%)", color="#e11d48", width=0.68)
    ax.set_xticks(xs)
    ax.set_xticklabels(sec_labels, fontsize=9.5, fontweight="bold")
    ax.set_xlabel("FIDIC Contract Section", fontsize=10)
    ax.set_ylabel("Clause Count", fontsize=10)
    ax.set_title(f"{meta['title_en']} — Multi-Agent Triage Distribution by Section", fontsize=11.5, fontweight="bold")
    ax.legend(frameon=True, fontsize=9)
    ax.grid(axis="y", alpha=0.5)
    plt.tight_layout()
    f3 = fig_dir / "fig3_triage_distribution_by_section.png"
    fig.savefig(f3, dpi=300)
    plt.close(fig)
    saved.append(str(f3))

    return saved


def _style_sheet(ws, col_widths: dict[int, float] | None = None):
    header_fill = PatternFill("solid", fgColor="1E3A5F")
    header_font = Font(bold=True, color="FFFFFF", name="Calibri", size=10.5)
    body_font = Font(name="Calibri", size=10)
    thin = Side(style="thin", color="DCE3EC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[1].height = 26

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = body_font
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    ws.freeze_panes = "A2"
    if col_widths:
        for col_idx, width in col_widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width


def export_case_comparison_excel(stats: dict, final_records: list[dict], output_xlsx: Path):
    """Export a multi-sheet Excel workbook with macro, 11-class, section comparison & finalized clauses."""
    wb = Workbook()

    # Sheet 1: Macro & Overview
    ws1 = wb.active
    ws1.title = "总体与三大功能对比"
    ws1.append(["项目 / 指标", "实际合同", "对应标准范本", "差值 (Δ / pp)", "仅新增修订条款占比(%)"])
    meta = stats["case_metadata"]
    cs = stats["corpus_size"]
    ha = stats["human_ai_triage_summary"]
    ws1.append(["案例名称", meta["title_zh"], meta["fidic_book"], "", ""])
    ws1.append(["条款总数", cs["actual_total_clauses"], cs["standard_total_clauses"], cs["clause_count_delta"], f"修订占比 {cs['modified_or_added_pct']}%"])
    ws1.append(["分流结构 (A / G / H)", f"A={ha['route_A_count']} ({ha['route_A_pct']}%) | G={ha['route_G_count']} ({ha['route_G_pct']}%) | H={ha['route_H_count']} ({ha['route_H_pct']}%)", "人工全量编码基准", f"人工介入率 {ha['human_review_workload_pct']}%", ""])
    ws1.append(["11类分布 JS 散度", stats["distribution_distance"]["js_divergence_sub_11"], "0.0000 (完全一致)", "", ""])
    ws1.append([])
    for m in stats["macro_comparison"]:
        ws1.append([f"{m['macro_zh']} ({m['macro_function']})", f"{m['actual_count']} ({m['actual_pct']}%)", f"{m['standard_count']} ({m['standard_pct']}%)", m["delta_pp"], m["modified_clauses_pct"]])
    _style_sheet(ws1, {1: 30, 2: 40, 3: 28, 4: 22, 5: 22})

    # Sheet 2: 11 Sub-functions
    ws2 = wb.create_sheet("11小类功能对比")
    ws2.append(["ID", "功能名称(英)", "功能名称(中)", "所属大类", "实际条数", "实际占比(%)", "范本条数", "范本占比(%)", "占比差值(pp)", "新增修订条数", "新增修订中占比(%)"])
    for s in stats["sub_comparison"]:
        ws2.append([
            s["label_id"], s["label_name"], s["label_zh"], s["macro_function"],
            s["actual_count"], s["actual_pct"], s["standard_count"], s["standard_pct"],
            s["delta_pp"], s["modified_clauses_count"], s["modified_clauses_pct"],
        ])
    _style_sheet(ws2, {1: 6, 2: 24, 3: 26, 4: 15, 5: 11, 6: 12, 7: 11, 8: 12, 9: 13, 10: 13, 11: 16})

    # Sheet 3: Section-by-Section
    ws3 = wb.create_sheet("分章节对比(Section)")
    ws3.append([
        "章节号", "章节标题", "实际条数", "范本条数", "新增修订条数", "修订率(%)",
        "主导大类", "实际协调(%)", "实际控制(%)", "实际适应(%)",
        "范本协调(%)", "范本控制(%)", "范本适应(%)",
        "Δ协调(pp)", "Δ控制(pp)", "Δ适应(pp)", "11类JS散度", "A类", "G类", "H类",
    ])
    for s in stats["section_comparison"]:
        ws3.append([
            s["section_no"], s["section_title"], s["actual_clauses"], s["standard_clauses"],
            s["modified_clauses"], s["modified_rate_pct"], s["dominant_macro"],
            s["actual_coordination_pct"], s["actual_control_pct"], s["actual_adaptation_pct"],
            s["standard_coordination_pct"], s["standard_control_pct"], s["standard_adaptation_pct"],
            s["delta_coordination_pp"], s["delta_control_pp"], s["delta_adaptation_pp"],
            s["js_divergence_11class"], s["route_A"], s["route_G"], s["route_H"],
        ])
    _style_sheet(ws3, {1: 8, 2: 34, 3: 10, 4: 10, 5: 12, 6: 11, 7: 14})

    # Sheet 4: Finalized Clauses
    ws4 = wb.create_sheet("整合同定稿明细")
    ws4.append([
        "条款ID", "章节号", "子条款号", "是否专用修订", "分流路由", "定稿来源",
        "DeBERTa首选ID", "校准置信度", "最终编码ID", "最终编码名称", "所属大类", "专家备注", "合同条款原文",
    ])
    for r in final_records:
        ws4.append([
            r["record_id"], r["section_no"], r["subclause_id"],
            "是" if r["is_modified_from_standard"] else "否",
            r["route_label"], r["decision_source"],
            r["model_top1_id"], round(float(r["calibrated_top1_probability"]), 4),
            r["final_label_id"], LABELS[int(r["final_label_id"])],
            MACRO_FUNCTION_BY_ID[int(r["final_label_id"])],
            r.get("expert_note", ""), r["clause_text"],
        ])
    _style_sheet(ws4, {1: 9, 2: 8, 3: 11, 4: 12, 5: 9, 6: 22, 7: 13, 8: 11, 9: 11, 10: 22, 11: 14, 12: 24, 13: 70})

    output_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_xlsx)


def export_cross_case_portfolio_summary(case_stats_list: list[dict], output_dir: Path):
    """Export a cross-case comparison Excel + publication chart across all completed real contracts."""
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "4案例跨合同汇总"
    ws.append([
        "案例ID", "案例名称", "发包模式", "标准范本", "实际总条数", "范本条数", "修订占比(%)",
        "A自动(%)", "G辅助(%)", "H独立(%)", "G专家改判率(%)",
        "实际协调(%)", "Δ协调(pp)", "实际控制(%)", "Δ控制(pp)", "实际适应(%)", "Δ适应(pp)",
        "11类JS散度", "状态",
    ])
    for st in case_stats_list:
        m = st["case_metadata"]
        cs = st["corpus_size"]
        ha = st["human_ai_triage_summary"]
        mc = {row["macro_function"]: row for row in st["macro_comparison"]}
        ws.append([
            m["case_id"], m["title_zh"], m["delivery_mode"], m["fidic_book"],
            cs["actual_total_clauses"], cs["standard_total_clauses"], cs["modified_or_added_pct"],
            ha["route_A_pct"], ha["route_G_pct"], ha["route_H_pct"],
            ha["g_expert_modified_top1_pct"] if ha["g_expert_modified_top1_pct"] is not None else "-",
            mc["Coordination"]["actual_pct"], mc["Coordination"]["delta_pp"],
            mc["Control"]["actual_pct"], mc["Control"]["delta_pp"],
            mc["Adaptation"]["actual_pct"], mc["Adaptation"]["delta_pp"],
            st["distribution_distance"]["js_divergence_sub_11"],
            "草稿预览" if st["is_draft_preview"] else "专家定稿",
        ])
    _style_sheet(ws, {1: 26, 2: 38, 3: 20, 4: 20})

    # Sheet 2: 11-class delta matrix across all cases
    ws2 = wb.create_sheet("11小类偏移矩阵(Δpp)")
    ws2.append(["ID", "功能类别", "所属大类", *[st["case_metadata"]["case_id"] for st in case_stats_list]])
    for k in CLASSES:
        row = [k, LABELS[k], MACRO_FUNCTION_BY_ID[k]]
        for st in case_stats_list:
            sub = next(s for s in st["sub_comparison"] if s["label_id"] == k)
            row.append(sub["delta_pp"])
        ws2.append(row)
    _style_sheet(ws2, {1: 6, 2: 24, 3: 15, 4: 20, 5: 20, 6: 20, 7: 20})

    xlsx_path = output_dir / "跨案例汇总对比_国际工程真实合同.xlsx"
    wb.save(xlsx_path)

    # Cross-case macro shift bar chart
    if len(case_stats_list) >= 2:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt

        fig, ax = plt.subplots(figsize=(11.5, 5.2))
        x = np.arange(len(case_stats_list))
        w = 0.25
        for idx, (macro, color) in enumerate((("Coordination", "#0284c7"), ("Control", "#b45309"), ("Adaptation", "#059669"))):
            vals = [
                next(r["delta_pp"] for r in st["macro_comparison"] if r["macro_function"] == macro)
                for st in case_stats_list
            ]
            bars = ax.bar(x + (idx - 1) * w, vals, w, label=f"{macro} Δ (pp)", color=color)
            for b in bars:
                h = b.get_height()
                va = "bottom" if h >= 0 else "top"
                off = 0.25 if h >= 0 else -0.25
                ax.text(b.get_x() + b.get_width() / 2, h + off, f"{h:+.1f}", ha="center", va=va, fontsize=8.5, fontweight="bold")
        ax.axhline(0, color="#334155", linewidth=0.9)
        ax.set_xticks(x)
        ax.set_xticklabels([st["case_metadata"]["fidic_book"] + "\n(" + st["case_metadata"]["case_id"].split("_", 2)[-1] + ")" for st in case_stats_list], fontsize=9.5)
        ax.set_ylabel("Functional Shift vs. Standard Template (percentage points)", fontsize=10)
        ax.set_title("Cross-Case Contractual Function Shifts Relative to Matching FIDIC Standards", fontsize=12, fontweight="bold")
        ax.legend(frameon=True, fontsize=9.5)
        ax.grid(axis="y", alpha=0.5)
        plt.tight_layout()
        fig.savefig(output_dir / "fig_cross_case_macro_shifts.png", dpi=300)
        plt.close(fig)

    return str(xlsx_path)
