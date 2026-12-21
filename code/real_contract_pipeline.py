"""End-to-end 3-stage pipeline for real international construction contracts:
Stage 1: DeBERTa -> OOF Calibration -> Agent 1 & Agent 2 Triage -> Export Expert Review Package (Excel + Offline HTML)
Stage 2: Ingest & Validate Human Expert Review (G & H) -> Merge with A-class Auto-Accepted -> Finalized Whole Contract
Stage 3: Agent 3 Whole-Contract Functional Analysis vs. Matching FIDIC Standard Template (Stats + Figures + EN/ZH Reports)
"""

from __future__ import annotations

import argparse
import json
import os
import sys
import time
from collections import Counter
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from agent3_reporting import (
    compute_contract_comparison_stats,
    export_case_comparison_excel,
    export_cross_case_portfolio_summary,
    generate_agent3_llm_report,
    generate_case_figures,
    render_report_markdown,
)
from case_retrieval import retrieve_cases
from contract_io import (
    CASE_REGISTRY,
    DEFAULT_CASE_ORDER,
    LABEL_ZH,
    MACRO_FUNCTION_BY_ID,
    CaseSpec,
    parse_label_value,
    parse_real_contract_xlsx,
    parse_standard_template_xlsx,
    run_deberta_inference,
)
from deepseek_triage import APIConfigurationError, DeepSeekClient, StageFailure, Triage
from routing_inputs import (
    CLASSES,
    LABELS,
    apply_calibration_and_candidates,
    atomic_write,
    confusion_evidence,
    fit_temperature_scaling,
    historical_counts,
    read_case_archive,
    read_codebook,
    read_json,
    read_predictions,
    read_splits,
    write_csv,
    write_json,
)
from run_triage import (
    BOOK,
    MATRIX,
    PROGRAM,
    STAGES,
    batched_calls,
    decision_trace,
    fallback_h_trace,
    find_file,
)


def resolve_real_contract_paths(args):
    root = args.root.resolve()
    data = root / "数据+特征"
    development = data / "router_feature_results_en_prompt"
    test = data / "router_test_feature_results"
    exports = data / "特征汇总"
    bibliography = PROGRAM / "resources"
    split = "合同编码数据_分层80_20.xlsx"
    feature_dev = "合同分流特征总表.csv"
    evidence = "专家标注_规则证据.jsonl.gz"

    real_root = (
        args.real_contracts_dir
        or next((p for p in (data / "专用合同条件合并", root / "专用合同条件合并") if p.is_dir()), data / "专用合同条件合并")
    ).resolve()
    std_root = (
        args.standard_templates_dir
        or next((p for p in (data / "通用合同条件编码结果", root / "通用合同条件编码结果") if p.is_dir()), data / "通用合同条件编码结果")
    ).resolve()
    deberta_dir = (
        args.deberta_model
        or next(
            (p for p in (test / "deberta_final_model", data / "deberta_final_model", root / "deberta_final_model") if p.is_dir()),
            test / "deberta_final_model",
        )
    ).resolve()

    return {
        "root": root,
        "split": find_file("--split-workbook", [data / split, root / split], args.split_workbook),
        "development": find_file(
            "--development-predictions",
            [development / "fixed_coding_oof_predictions.csv", exports / feature_dev, data / feature_dev],
            args.development_predictions,
        ),
        "archived_rules": find_file(
            "--development-rules",
            [exports / evidence, development / evidence, data / evidence, root / evidence],
            args.development_rules,
        ),
        "codebook": find_file("--codebook", [data / BOOK, root / BOOK, bibliography / BOOK], args.codebook),
        "matrix": find_file("--confusion-matrix", [data / MATRIX, root / MATRIX, bibliography / MATRIX], args.confusion_matrix, optional=True),
        "development_vectors": (args.development_embeddings or development / "embeddings").resolve(),
        "mpnet": (args.mpnet_model or root / "all-mpnet-base-v2").resolve(),
        "deberta_model": deberta_dir,
        "real_contracts_dir": real_root,
        "standard_templates_dir": std_root,
        "output": (args.output_dir or data / "real_contract_case_studies").resolve(),
    }


def _resolve_case_files(spec: CaseSpec, paths: dict) -> tuple[Path, Path]:
    real_path = paths["real_contracts_dir"] / spec.real_rel_path
    if not real_path.is_file():
        # Also allow flat placement directly inside real_contracts_dir
        alt = paths["real_contracts_dir"] / Path(spec.real_rel_path).name
        if alt.is_file():
            real_path = alt
        else:
            raise FileNotFoundError(
                f"找不到案例 {spec.case_id} 的实际合同文件：{real_path}（或 {alt}）。"
                "请将该合同上传到云端 /hy-tmp/数据+特征/专用合同条件合并/ 对应子目录中。"
            )
    std_path = paths["standard_templates_dir"] / spec.standard_filename
    if not std_path.is_file():
        raise FileNotFoundError(
            f"找不到案例 {spec.case_id} 的标准范本文件：{std_path}。"
            "请将对应范本上传到云端 /hy-tmp/数据+特征/通用合同条件编码结果/ 中。"
        )
    return real_path, std_path


def load_shared_resources(args, paths: dict) -> dict:
    """Load frozen development pool, OOF Temperature Scaling model, confusion matrix, archive, codebook, and prompts."""
    print("[Init] 加载开发集 14,222 条冻结池、历史混淆矩阵、Codebook 与 OOF 温度缩放校准模型...", flush=True)
    dev_truth, _ = read_splits(paths["split"])
    development = read_predictions(paths["development"], dev_truth, development=True)
    counts = historical_counts(development, dev_truth, paths["matrix"])
    calibration = fit_temperature_scaling(development, dev_truth)
    development = apply_calibration_and_candidates(
        development,
        calibration,
        counts=counts,
        candidate_margin=args.candidate_margin,
        max_candidates=args.max_candidates,
        include_history_candidates=False,
        history_threshold=args.history_threshold,
    )
    archive = read_case_archive(paths["archived_rules"], development)
    codebook = read_codebook(paths["codebook"])
    prompts = {stage: (args.prompts_dir / f"{stage}.md").read_text(encoding="utf-8-sig") for stage in STAGES}
    agent3_prompt_path = args.prompts_dir / "04_contract_function_report.md"
    if not agent3_prompt_path.is_file():
        raise FileNotFoundError(f"找不到 Agent 3 提示词：{agent3_prompt_path}")
    agent3_prompt = agent3_prompt_path.read_text(encoding="utf-8")

    print(
        f"[Init] 校准完成: T={calibration.temperature:.4f} | NLL {calibration.raw_nll:.4f}->{calibration.calibrated_nll:.4f} | "
        f"ECE {calibration.raw_ece:.4f}->{calibration.calibrated_ece:.4f}",
        flush=True,
    )
    return {
        "dev_truth": dev_truth,
        "development": development,
        "counts": counts,
        "calibration": calibration,
        "archive": archive,
        "codebook": codebook,
        "prompts": prompts,
        "agent3_prompt": agent3_prompt,
    }


def _build_client_and_settings(args):
    stage_efforts = {
        "01_rule_check": args.reasoning_effort or args.rule_reasoning_effort,
        "02_preliminary_decision": args.reasoning_effort or args.preliminary_reasoning_effort,
        "03_retrieval_decision": args.reasoning_effort or args.retrieval_reasoning_effort,
        "04_agent3_report": args.reasoning_effort or args.agent3_reasoning_effort,
    }
    request_settings = {
        "endpoint": args.endpoint,
        "model": args.model,
        "max_tokens": args.max_tokens,
        "temperature": args.temperature,
        "reasoning_effort": args.reasoning_effort,
        "reasoning_effort_by_stage": stage_efforts,
        "run_tag": args.run_tag,
    }
    client = DeepSeekClient(
        args.endpoint,
        args.model,
        args.timeout,
        args.attempts,
        args.max_tokens,
        temperature=args.temperature,
        reasoning_effort=args.reasoning_effort,
    )
    return client, request_settings


def _format_cases_for_human(trace: dict, include_model_oof: bool = True) -> tuple[str, list[dict]]:
    retrieval = trace.get("retrieval") or {}
    raw_cases = retrieval.get("reference_cases") or []
    lines = []
    structured = []
    for idx, c in enumerate(raw_cases, start=1):
        is_err = bool(c.get("matched_direction"))
        if not include_model_oof and is_err:
            continue
        exp = c.get("historical_expert_label") or {}
        oof = c.get("oof_top1") or {}
        sim = float(c.get("cosine_similarity", 0.0))
        clause = str(c.get("clause", "")).strip()
        if include_model_oof:
            tag = "[定向误判案例]" if is_err else f"[相似先例#{idx}]"
            lines.append(
                f"{tag} sim={sim:.3f} | 历史专家={exp.get('label_id')} {exp.get('label_name')} | "
                f"历史模型={oof.get('label_id')} {oof.get('label_name')}\n  {clause}"
            )
            structured.append({
                "sim": round(sim, 4),
                "clause": clause,
                "expert_id": int(exp.get("label_id", 0)),
                "expert_name": str(exp.get("label_name", "")),
                "oof_id": int(oof.get("label_id", 0)) if oof.get("label_id") is not None else None,
                "oof_name": str(oof.get("label_name", "")),
                "is_error_case": is_err,
            })
        else:
            lines.append(
                f"[中性参考先例#{len(structured) + 1}] sim={sim:.3f} | 历史专家={exp.get('label_id')} {exp.get('label_name')}\n  {clause}"
            )
            structured.append({
                "sim": round(sim, 4),
                "clause": clause,
                "expert_id": int(exp.get("label_id", 0)),
                "expert_name": str(exp.get("label_name", "")),
            })
    return "\n\n".join(lines), structured


def _format_evidence_basis(trace: dict) -> str:
    items = []
    for ev in trace.get("selected_evidence") or []:
        src = ev.get("source") or {}
        if "rule_id" in src:
            items.append(f"{src['rule_id']} \"{src.get('quote', '')}\" — {ev.get('point', '')}")
        elif "boundary_id" in src:
            items.append(f"{src['boundary_id']} — {ev.get('point', '')}")
    return " | ".join(items)


def _export_expert_review_excels_and_html(
    spec: CaseSpec,
    clauses_by_id: dict[int, dict],
    predictions: dict[int, object],
    traces: dict[int, dict],
    codebook_text: str,
    review_dir: Path,
) -> dict:
    """Export G-class & H-class Excel workbooks (with 0-10 dropdown validation) + standalone offline HTML reviewer."""
    review_dir.mkdir(parents=True, exist_ok=True)
    header_fill = PatternFill("solid", fgColor="1E3A5F")
    input_fill = PatternFill("solid", fgColor="FEF9C3")
    header_font = Font(bold=True, color="FFFFFF", name="Calibri", size=10.5)
    body_font = Font(name="Calibri", size=10)
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def _add_label_legend_sheet(wb: Workbook):
        ws_ref = wb.create_sheet("编码对照表(0-10)")
        ws_ref.append(["编码ID", "英文标准名称", "中文释义", "所属大类"])
        for k in CLASSES:
            ws_ref.append([k, LABELS[k], LABEL_ZH[k], MACRO_FUNCTION_BY_ID[k]])
        for cell in ws_ref[1]:
            cell.fill = header_fill
            cell.font = header_font
        for col_i, w in {1: 10, 2: 24, 3: 32, 4: 16}.items():
            ws_ref.column_dimensions[get_column_letter(col_i)].width = w

    def _finalize_review_sheet(ws, input_col_letter: str, widths: dict[int, float]):
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        ws.row_dimensions[1].height = 28
        max_r = ws.max_row
        if max_r >= 2:
            dv = DataValidation(type="list", formula1='"0,1,2,3,4,5,6,7,8,9,10"', allow_blank=True)
            dv.error = "请填写 0 到 10 之间的整数编码ID（参考「编码对照表(0-10)」）"
            dv.errorTitle = "无效编码"
            ws.add_data_validation(dv)
            dv.add(f"{input_col_letter}2:{input_col_letter}{max_r}")
            for row in ws.iter_rows(min_row=2, max_row=max_r):
                for cell in row:
                    cell.font = body_font
                    cell.border = border
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
                    if cell.column_letter == input_col_letter or cell.column == ws.max_column:
                        cell.fill = input_fill
        ws.freeze_panes = "A2"
        for idx, w in widths.items():
            ws.column_dimensions[get_column_letter(idx)].width = w

    g_wb = Workbook()
    g_ws = g_wb.active
    g_ws.title = "G类辅助复核"
    g_ws.append([
        "record_id", "章节号", "子条款号", "是否专用修订", "合同条款原文",
        "DeBERTa首选", "校准置信度", "Agent推荐候选(优先对比)", "复核聚焦点(Review Focus)",
        "分流理由与规则引文", "相似历史案例(含定向误判)",
        "专家最终编码(填0-10)", "专家审阅备注(选填)",
    ])

    h_wb = Workbook()
    h_ws = h_wb.active
    h_ws.title = "H类独立编码"
    h_ws.append([
        "record_id", "章节号", "子条款号", "是否专用修订", "合同条款原文",
        "独立编码风险提示(Review Focus)", "中性相似历史先例(不含机器预测)",
        "专家最终编码(填0-10)", "专家审阅备注(选填)",
    ])

    html_items = []
    g_count = 0
    h_count = 0

    for rid in sorted(clauses_by_id):
        tr = traces[rid]
        dec = tr.get("final_decision") or {}
        route = dec.get("route", "")
        if route not in {"G", "H"}:
            continue
        cl = clauses_by_id[rid]
        pr = predictions[rid]
        cal_p = float(pr.active_probabilities[pr.top1])

        if route == "G":
            g_count += 1
            cand_ids = [int(x) for x in (dec.get("review_label_ids") or [pr.top1])]
            cand_str = " / ".join(f"{cid} {LABELS[cid]}" for cid in cand_ids)
            ev_str = _format_evidence_basis(tr)
            reason_full = f"{dec.get('reason', '')}\n\n[规则引文] {ev_str}" if ev_str else dec.get("reason", "")
            cases_txt, cases_struct = _format_cases_for_human(tr, include_model_oof=True)
            g_ws.append([
                rid, cl["section_no"], cl["subclause_id"],
                "是" if cl["is_modified_from_standard"] else "否",
                cl["clause_text"],
                f"{pr.top1} {LABELS[pr.top1]}",
                round(cal_p, 4),
                cand_str,
                dec.get("review_focus", ""),
                reason_full,
                cases_txt,
                "", "",
            ])
            html_items.append({
                "record_id": rid,
                "section_no": cl["section_no"],
                "subclause_id": cl["subclause_id"],
                "is_modified": bool(cl["is_modified_from_standard"]),
                "route": "G",
                "clause": cl["clause_text"],
                "model_top1_id": pr.top1,
                "model_top1_name": LABELS[pr.top1],
                "cal_prob": round(cal_p, 4),
                "review_label_ids": cand_ids,
                "review_focus": dec.get("review_focus", ""),
                "reason": dec.get("reason", ""),
                "evidence_basis": ev_str,
                "similar_cases": cases_struct,
            })
        else:
            h_count += 1
            cases_txt, cases_struct = _format_cases_for_human(tr, include_model_oof=False)
            h_ws.append([
                rid, cl["section_no"], cl["subclause_id"],
                "是" if cl["is_modified_from_standard"] else "否",
                cl["clause_text"],
                dec.get("review_focus", ""),
                cases_txt,
                "", "",
            ])
            html_items.append({
                "record_id": rid,
                "section_no": cl["section_no"],
                "subclause_id": cl["subclause_id"],
                "is_modified": bool(cl["is_modified_from_standard"]),
                "route": "H",
                "clause": cl["clause_text"],
                "review_focus": dec.get("review_focus", ""),
                "similar_cases": cases_struct,
            })

    _add_label_legend_sheet(g_wb)
    _finalize_review_sheet(g_ws, "L", {1: 10, 2: 8, 3: 10, 4: 11, 5: 52, 6: 22, 7: 11, 8: 32, 9: 36, 10: 42, 11: 48, 12: 20, 13: 24})
    g_path = review_dir / "专家审阅工作表_G类辅助复核.xlsx"
    g_wb.save(g_path)

    _add_label_legend_sheet(h_wb)
    _finalize_review_sheet(h_ws, "H", {1: 10, 2: 8, 3: 10, 4: 11, 5: 56, 6: 40, 7: 50, 8: 20, 9: 26})
    h_path = review_dir / "专家审阅工作表_H类独立编码.xlsx"
    h_wb.save(h_path)

    html_path = review_dir / f"专家复核离线工具_{spec.case_id}.html"
    _write_case_review_html(spec, html_items, codebook_text, html_path)

    return {
        "g_review_excel": str(g_path),
        "h_review_excel": str(h_path),
        "review_html": str(html_path),
        "g_count": g_count,
        "h_count": h_count,
    }


def _write_case_review_html(spec: CaseSpec, items: list[dict], codebook_text: str, output_html: Path):
    """Write a clean standalone offline HTML tool so experts can review all G & H clauses of a real contract."""
    payload = {
        "case_id": spec.case_id,
        "title_zh": spec.title_zh,
        "title_en": spec.title_en,
        "fidic_book": spec.fidic_book,
        "items": items,
    }
    cb_paras = [p.strip() for p in codebook_text.splitlines() if p.strip()]
    safe_payload = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
    safe_cb = json.dumps(cb_paras, ensure_ascii=False).replace("</", "<\\/")

    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>真实合同专家复核工具 — {spec.title_zh}</title>
<style>
  :root {{ --bg:#f4f6f9; --card:#fff; --ink:#1e293b; --muted:#64748b; --border:#dce3ec; --primary:#1e3a5f; --accent:#2563eb; }}
  * {{ box-sizing:border-box; }}
  body {{ margin:0; background:var(--bg); color:var(--ink); font-family:"Microsoft YaHei","PingFang SC",sans-serif; line-height:1.55; }}
  .topbar {{ position:sticky; top:0; z-index:20; background:var(--primary); color:#fff; padding:10px 20px; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; }}
  .badge {{ background:rgba(255,255,255,.16); padding:3px 10px; border-radius:999px; font-size:12px; font-weight:600; }}
  .btn {{ border:1px solid transparent; border-radius:8px; padding:7px 14px; font-size:13px; font-weight:600; cursor:pointer; font-family:inherit; }}
  .btn-light {{ background:rgba(255,255,255,.16); color:#fff; border-color:rgba(255,255,255,.3); }}
  .btn-primary {{ background:var(--accent); color:#fff; }}
  .btn-success {{ background:#059669; color:#fff; }}
  .btn-outline {{ background:#fff; color:var(--primary); border-color:var(--border); }}
  .btn:disabled {{ opacity:.45; cursor:not-allowed; }}
  .container {{ max-width:1360px; margin:16px auto 36px; padding:0 18px; }}
  .toolbar {{ display:flex; gap:10px; align-items:center; flex-wrap:wrap; background:#fff; border:1px solid var(--border); border-radius:10px; padding:10px 14px; margin-bottom:14px; }}
  .workspace {{ display:grid; grid-template-columns:1.15fr 1fr; gap:16px; align-items:start; }}
  @media (max-width:960px) {{ .workspace {{ grid-template-columns:1fr; }} }}
  .panel {{ background:var(--card); border:1px solid var(--border); border-radius:12px; padding:18px 20px; }}
  .clause {{ font-family:Georgia,serif; font-size:16.5px; line-height:1.75; background:#f8fafc; border:1px solid #e2e8f0; border-left:4px solid var(--primary); border-radius:8px; padding:14px 16px; white-space:pre-wrap; }}
  .callout {{ margin-top:12px; border-radius:9px; padding:11px 13px; font-size:13px; border:1px solid; }}
  .c-amber {{ background:#fffbeb; border-color:#f59e0b; color:#92400e; }}
  .c-rose {{ background:#fff1f2; border-color:#e11d48; color:#9f1239; }}
  .c-blue {{ background:#eff6ff; border-color:#93c5fd; color:#1e3a8a; }}
  .opt-grid {{ display:grid; grid-template-columns:1fr 1fr; gap:7px; margin-top:8px; }}
  .opt-btn {{ text-align:left; border:1.5px solid var(--border); background:#fff; border-radius:9px; padding:8px 10px; cursor:pointer; font-family:inherit; }}
  .opt-btn:hover {{ border-color:var(--accent); background:#f8fbff; }}
  .opt-btn.selected {{ border-color:var(--accent); background:#eff6ff; box-shadow:0 0 0 2px rgba(37,99,235,.18); }}
  .opt-btn.rec {{ border-color:#f59e0b; background:#fffdf5; }}
  .opt-btn.rec.selected {{ border-color:var(--accent); background:#eff6ff; }}
  .pill {{ display:inline-block; font-size:11px; padding:2px 7px; border-radius:999px; background:#e2e8f0; color:#334155; font-weight:600; }}
  .pill-g {{ background:#fef3c7; color:#92400e; }}
  .pill-h {{ background:#ffe4e6; color:#9f1239; }}
  .drawer {{ position:fixed; top:0; right:-540px; width:520px; max-width:92vw; height:100vh; background:#fff; z-index:40; box-shadow:-4px 0 24px rgba(0,0,0,.18); transition:right .2s; display:flex; flex-direction:column; }}
  .drawer.open {{ right:0; }}
  .case-item {{ border:1px solid #e2e8f0; border-radius:8px; padding:9px 11px; margin-top:8px; font-size:12.5px; background:#fafcff; }}
</style>
</head>
<body>
<div class="topbar">
  <div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap;">
    <strong>{spec.title_zh}</strong>
    <span class="badge" id="hdrProg">已完成 0 / 0</span>
  </div>
  <div style="display:flex;gap:8px;flex-wrap:wrap;">
    <button class="btn btn-light" onclick="toggleDrawer()">📖 编码规则书</button>
    <button class="btn btn-success" onclick="exportDecisions()">⬇ 导出审阅定稿 (expert_review_decisions.json)</button>
  </div>
</div>
<div class="container">
  <div class="toolbar">
    <label style="font-size:13px;">筛选：
      <select id="selFilter" onchange="applyFilter()" style="padding:5px 8px;border-radius:6px;border:1px solid var(--border);">
        <option value="all">全部待审条款 (G + H)</option>
        <option value="pending">仅未完成条款</option>
        <option value="G">仅 G 类辅助复核</option>
        <option value="H">仅 H 类独立编码</option>
        <option value="modified">仅专用条件新增/修订条款</option>
      </select>
    </label>
    <label style="font-size:13px;">跳转序号：<input id="inpJump" type="number" min="1" style="width:72px;padding:4px 7px;border:1px solid var(--border);border-radius:6px;" />
      <button class="btn btn-outline" style="padding:5px 10px;" onclick="jumpTo()">跳转</button>
    </label>
    <span id="filterInfo" style="font-size:12.5px;color:var(--muted);margin-left:auto;"></span>
  </div>
  <div class="workspace">
    <div class="panel">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;margin-bottom:10px;flex-wrap:wrap;">
        <strong style="color:var(--primary);" id="clauseTitle">条款原文</strong>
        <div style="display:flex;gap:6px;flex-wrap:wrap;">
          <span class="pill" id="metaRid"></span>
          <span class="pill" id="metaSec"></span>
          <span class="pill" id="metaMod"></span>
          <span class="pill" id="metaRoute"></span>
        </div>
      </div>
      <div class="clause" id="clauseText"></div>
      <div id="evidenceWrap"></div>
    </div>
    <div class="panel">
      <strong style="color:var(--primary);">请选择最终合同功能编码（单选 · Enter 下一条）</strong>
      <div id="recWrap" style="margin-top:10px;"></div>
      <div style="font-size:12px;color:var(--muted);margin-top:12px;font-weight:700;">全部 11 个功能类别（Coordination 0-3 | Control 4-8 | Adaptation 9-10）：</div>
      <div class="opt-grid" id="allOpts"></div>
      <textarea id="inpNote" rows="2" placeholder="可选：记录专家改判理由或疑难备注" style="width:100%;margin-top:12px;padding:8px;border:1px solid var(--border);border-radius:8px;font-family:inherit;font-size:13px;"></textarea>
      <div style="display:flex;justify-content:space-between;align-items:center;margin-top:12px;">
        <button class="btn btn-outline" id="btnPrev" onclick="step(-1)">← 上一条</button>
        <span id="selHint" style="font-size:13px;color:var(--muted);"></span>
        <button class="btn btn-primary" id="btnNext" onclick="saveAndNext()">保存并下一条 →</button>
      </div>
    </div>
  </div>
</div>
<div class="drawer" id="cbDrawer">
  <div style="background:var(--primary);color:#fff;padding:12px 16px;display:flex;justify-content:space-between;align-items:center;">
    <strong>📖 Construction Contract Function Coding Rules</strong>
    <button class="btn btn-light" style="padding:4px 10px;" onclick="toggleDrawer()">✕ 关闭</button>
  </div>
  <div style="padding:10px;border-bottom:1px solid var(--border);">
    <input id="cbSearch" placeholder="搜索规则关键词..." oninput="renderCb()" style="width:100%;padding:7px 10px;border:1px solid var(--border);border-radius:6px;" />
  </div>
  <div id="cbBody" style="padding:14px;overflow-y:auto;flex:1;font-size:13px;"></div>
</div>
<script>
const CASE_DATA = {safe_payload};
const CB_PARAS = {safe_cb};
const FUNCS = [
  [0,"Interpretations","客观说明/释义","Coord"],[1,"Task descriptions","任务描述","Coord"],
  [2,"Communication","沟通与通知","Coord"],[3,"Positional power","职权授予","Coord"],
  [4,"Rights entitlement","权利赋予","Ctrl"],[5,"Obligations","义务与责任","Ctrl"],
  [6,"Penalties","违约与处罚","Ctrl"],[7,"Behavior restrictions","行为限制","Ctrl"],
  [8,"Adjudication","争议裁决","Ctrl"],[9,"Environmental changes","环境变化适应","Adapt"],
  [10,"Task changes","任务变更适应","Adapt"]
];
const KEY = "real_case_review_v1_" + CASE_DATA.case_id;
let saved = {{}};
try {{ saved = JSON.parse(localStorage.getItem(KEY) || "{{}}"); }} catch(e) {{}}
let filtered = CASE_DATA.items.slice();
let idx = 0;
let curSel = null;

function persist() {{ try {{ localStorage.setItem(KEY, JSON.stringify(saved)); }} catch(e) {{}} }}
function updateHeader() {{
  const done = CASE_DATA.items.filter(it => saved[it.record_id] && saved[it.record_id].selected_label_id !== undefined).length;
  document.getElementById("hdrProg").textContent = "已完成 " + done + " / " + CASE_DATA.items.length + " 条待审";
  document.getElementById("filterInfo").textContent = "当前视图 " + (filtered.length ? (idx+1) : 0) + " / " + filtered.length;
}}
function applyFilter() {{
  const f = document.getElementById("selFilter").value;
  filtered = CASE_DATA.items.filter(it => {{
    if (f === "pending") return !saved[it.record_id];
    if (f === "G") return it.route === "G";
    if (f === "H") return it.route === "H";
    if (f === "modified") return it.is_modified;
    return true;
  }});
  idx = 0; render();
}}
function jumpTo() {{
  const v = parseInt(document.getElementById("inpJump").value, 10);
  if (!isNaN(v) && v >= 1 && v <= filtered.length) {{ idx = v - 1; render(); }}
}}
function esc(s) {{ const d = document.createElement("div"); d.textContent = s || ""; return d.innerHTML; }}
function render() {{
  updateHeader();
  if (!filtered.length) {{
    document.getElementById("clauseText").textContent = "当前筛选条件下没有条款。如已全部完成，请点击右上角「导出审阅定稿」。";
    document.getElementById("evidenceWrap").innerHTML = "";
    document.getElementById("recWrap").innerHTML = "";
    return;
  }}
  const it = filtered[idx];
  const prev = saved[it.record_id];
  curSel = prev ? prev.selected_label_id : null;
  document.getElementById("metaRid").textContent = "ID #" + it.record_id;
  document.getElementById("metaSec").textContent = "Section " + it.section_no + (it.subclause_id ? (" (" + it.subclause_id + ")") : "");
  document.getElementById("metaMod").textContent = it.is_modified ? "专用条件修订" : "通用条件原文";
  const rtEl = document.getElementById("metaRoute");
  rtEl.textContent = it.route === "G" ? "G 类辅助复核" : "H 类独立编码";
  rtEl.className = "pill " + (it.route === "G" ? "pill-g" : "pill-h");
  document.getElementById("clauseText").textContent = it.clause;

  let evHtml = "";
  if (it.route === "G") {{
    evHtml += '<div class="callout c-amber"><strong>🔍 复核重点 (Review Focus)</strong><div style="margin-top:4px;">' + esc(it.review_focus) + '</div></div>';
    evHtml += '<div class="callout c-blue"><strong>📌 分流理由与规则引文</strong><div style="margin-top:4px;">' + esc(it.reason) + '</div>' + (it.evidence_basis ? '<div style="margin-top:6px;font-size:12px;opacity:.9;">' + esc(it.evidence_basis) + '</div>' : '') + '</div>';
  }} else {{
    evHtml += '<div class="callout c-rose"><strong>🧭 H 类独立编码提示（已隐藏机器预测）</strong><div style="margin-top:4px;">' + esc(it.review_focus) + '</div></div>';
  }}
  if (it.similar_cases && it.similar_cases.length) {{
    evHtml += '<details style="margin-top:12px;"><summary style="cursor:pointer;font-weight:700;font-size:13px;color:var(--primary);">📚 相似历史案例（' + it.similar_cases.length + ' 条，点击展开）</summary>';
    it.similar_cases.forEach((c, ci) => {{
      const oof = (it.route === "G" && c.oof_name) ? (' | 历史模型: ' + c.oof_id + ' ' + esc(c.oof_name)) : '';
      evHtml += '<div class="case-item"><div style="font-weight:700;color:#334155;">' + (c.is_error_case ? '[定向误判] ' : '[先例#'+(ci+1)+'] ') + 'sim=' + Number(c.sim).toFixed(3) + ' | 历史专家: ' + c.expert_id + ' ' + esc(c.expert_name) + oof + '</div><div style="margin-top:4px;">' + esc(c.clause) + '</div></div>';
    }});
    evHtml += '</details>';
  }}
  document.getElementById("evidenceWrap").innerHTML = evHtml;

  const recWrap = document.getElementById("recWrap");
  if (it.route === "G" && it.review_label_ids && it.review_label_ids.length) {{
    let rh = '<div style="font-size:12.5px;font-weight:700;color:#92400e;">⭐ Agent 建议复核候选（模型首选: ' + it.model_top1_id + ' ' + esc(it.model_top1_name) + ', 校准置信度 ' + (it.cal_prob*100).toFixed(1) + '%）：</div><div class="opt-grid">';
    it.review_label_ids.forEach(cid => {{
      const fn = FUNCS[cid];
      rh += '<button type="button" class="opt-btn rec" data-id="'+cid+'" onclick="pick('+cid+')"><strong>'+fn[0]+' '+fn[1]+'</strong><div style="font-size:12px;color:var(--muted);">'+fn[2]+(cid===it.model_top1_id?' · 模型首选':'')+'</div></button>';
    }});
    rh += '</div>';
    recWrap.innerHTML = rh;
  }} else {{
    recWrap.innerHTML = "";
  }}

  const allWrap = document.getElementById("allOpts");
  allWrap.innerHTML = FUNCS.map(fn => '<button type="button" class="opt-btn" data-id="'+fn[0]+'" onclick="pick('+fn[0]+')"><strong>'+fn[0]+' '+fn[1]+'</strong><div style="font-size:11.5px;color:var(--muted);">'+fn[2]+' ('+fn[3]+')</div></button>').join("");
  document.getElementById("inpNote").value = prev ? (prev.note || "") : "";
  document.getElementById("btnPrev").disabled = (idx <= 0);
  refreshSel();
}}
function pick(id) {{ curSel = id; refreshSel(); }}
function refreshSel() {{
  document.querySelectorAll(".opt-btn").forEach(b => b.classList.toggle("selected", Number(b.dataset.id) === curSel));
  document.getElementById("btnNext").disabled = (curSel === null);
  document.getElementById("selHint").textContent = curSel === null ? "请选择类别" : ("已选: " + FUNCS[curSel][0] + " " + FUNCS[curSel][1]);
}}
function saveAndNext() {{
  if (curSel === null || !filtered.length) return;
  const it = filtered[idx];
  saved[it.record_id] = {{
    record_id: it.record_id,
    route: it.route,
    selected_label_id: curSel,
    selected_label_name: FUNCS[curSel][1],
    note: document.getElementById("inpNote").value.trim(),
    reviewed_at: new Date().toISOString()
  }};
  persist();
  if (idx + 1 < filtered.length) {{ idx++; render(); }} else {{ updateHeader(); alert("当前列表已全部审阅完毕！请点击右上角导出 JSON 文件上传回云端运行阶段二与 Agent 3。"); }}
}}
function step(d) {{ if (idx + d >= 0 && idx + d < filtered.length) {{ idx += d; render(); }} }}
function exportDecisions() {{
  const out = {{
    schema_version: "real_contract_expert_review_v1",
    case_id: CASE_DATA.case_id,
    exported_at: new Date().toISOString(),
    decisions: Object.values(saved).sort((a,b) => a.record_id - b.record_id)
  }};
  const blob = new Blob([JSON.stringify(out, null, 2)], {{ type: "application/json;charset=utf-8" }});
  const a = document.createElement("a"); a.href = URL.createObjectURL(blob);
  a.download = "expert_review_decisions.json"; document.body.appendChild(a); a.click();
  setTimeout(() => {{ document.body.removeChild(a); URL.revokeObjectURL(a.href); }}, 200);
}}
function toggleDrawer() {{ document.getElementById("cbDrawer").classList.toggle("open"); }}
function renderCb() {{
  const q = (document.getElementById("cbSearch").value || "").trim().toLowerCase();
  document.getElementById("cbBody").innerHTML = CB_PARAS.filter(p => !q || p.toLowerCase().includes(q)).map(p => '<p style="margin:6px 0;">'+esc(p)+'</p>').join("");
}}
document.addEventListener("keydown", e => {{
  if (document.activeElement && document.activeElement.tagName === "TEXTAREA") return;
  if (e.key === "Enter" && curSel !== null) {{ e.preventDefault(); saveAndNext(); }}
}});
renderCb(); render();
</script>
</body>
</html>"""
    atomic_write(output_html, lambda s: s.write(html), encoding="utf-8")


def stage1_triage_case(spec: CaseSpec, args, paths: dict, shared: dict, prepare_only: bool = False) -> dict:
    """Stage 1: Parse contract -> DeBERTa inference -> OOF calibration -> Agent 1 & Agent 2 -> Export expert review pack."""
    real_path, std_path = _resolve_case_files(spec, paths)
    case_dir = paths["output"] / spec.case_id
    case_dir.mkdir(parents=True, exist_ok=True)

    standard_records = parse_standard_template_xlsx(std_path, spec)
    clauses = parse_real_contract_xlsx(real_path, spec, standard_records)
    clauses_by_id = {c["record_id"]: c for c in clauses}

    mod_cnt = sum(1 for c in clauses if c["is_modified_from_standard"])
    print(
        f"\n================ [Stage 1] {spec.title_zh} ================\n"
        f"实际合同: {real_path.name} ({len(clauses)} 条，专用修订 {mod_cnt} 条 [{mod_cnt/len(clauses):.1%}]) | "
        f"对比范本: {std_path.name} ({len(standard_records)} 条)",
        flush=True,
    )

    write_json(case_dir / "parsed_clauses.json", clauses)
    write_json(case_dir / "parsed_standard_template.json", standard_records)

    if prepare_only:
        return {
            "case_id": spec.case_id,
            "case_dir": str(case_dir),
            "clauses": len(clauses),
            "standard_clauses": len(standard_records),
            "modified_clauses": mod_cnt,
            "prepare_only": True,
        }

    # 1. DeBERTa-v3-base inference (cached)
    raw_preds = run_deberta_inference(
        clauses,
        paths["deberta_model"],
        case_dir / "deberta_predictions.csv",
        device=args.embedding_device,
        batch_size=args.deberta_batch_size,
    )

    # 2. Apply frozen OOF Temperature Scaling & candidate set expansion
    predictions = apply_calibration_and_candidates(
        raw_preds,
        shared["calibration"],
        counts=shared["counts"],
        candidate_margin=args.candidate_margin,
        max_candidates=args.max_candidates,
        include_history_candidates=False,
        history_threshold=args.history_threshold,
    )

    # 3. Run Agent 1 & Agent 2
    client, request_settings = _build_client_and_settings(args)
    cache_dir = paths["output"] / "checkpoints"
    engine = Triage(
        client,
        shared["prompts"],
        shared["codebook"],
        cache_dir,
        request_settings,
        calibration=shared["calibration"],
    )

    ids = [c["record_id"] for c in clauses]
    if args.max_rows is not None:
        ids = ids[: args.max_rows]
        print(f"[Stage 1] 试跑模式：仅处理前 {len(ids)} 条条款 (--max-rows)", flush=True)

    first_round = batched_calls(
        ids,
        lambda rid: engine.first_agent(predictions[rid], shared["counts"], args.history_threshold),
        args.workers,
        f"{spec.case_id} Agent 1",
    )

    traces = {}
    deferred = []
    for rid, (first, failure) in first_round.items():
        if failure is not None:
            if args.fallback_error_to_h:
                history = confusion_evidence(predictions[rid], shared["counts"], args.history_threshold)
                base = {
                    "record_id": rid,
                    "clause_text": predictions[rid].text,
                    "prediction": predictions[rid].model_evidence(shared["calibration"]),
                    "raw_prediction": predictions[rid].raw_model_evidence(),
                    "history": history,
                }
                traces[rid] = fallback_h_trace(base, failure)
            else:
                traces[rid] = {"record_id": rid, "state": "error", "error": failure}
        elif first["preliminary_decision"]["route"] == "A":
            traces[rid] = decision_trace(first, first["preliminary_decision"], "agent1", first["references"])
        else:
            traces[rid] = first
            deferred.append(rid)

    if deferred:
        print(f"[Stage 1] {len(deferred)} 条条款转交 Agent 2，正在用 MPNet 检索相似历史案例...", flush=True)
        histories = {rid: traces[rid]["history"] for rid in deferred}
        retrieved, _ = retrieve_cases(
            shared["development"],
            shared["dev_truth"],
            shared["archive"],
            predictions,
            deferred,
            histories,
            paths["development_vectors"],
            None,  # real contracts are newly encoded via local all-mpnet-base-v2
            paths["mpnet"],
            args.embedding_device,
            args.embedding_batch_size,
        )
        second_round = batched_calls(
            deferred,
            lambda rid: engine.second_agent(predictions[rid], traces[rid], retrieved[rid]),
            args.workers,
            f"{spec.case_id} Agent 2",
        )
        for rid, (second, failure) in second_round.items():
            if failure is not None:
                if args.fallback_error_to_h:
                    traces[rid] = fallback_h_trace({**traces[rid], "retrieval": retrieved[rid]}, failure)
                else:
                    traces[rid] = {**traces[rid], "state": "error", "retrieval": retrieved[rid], "error": failure}
            else:
                decision, references, receipt = second
                traces[rid] = decision_trace(traces[rid], decision, "agent2", references, receipt, retrieved[rid])

    # 4. Save full traces & triage table
    atomic_write(
        case_dir / "triage_traces.jsonl",
        lambda s: [s.write(json.dumps(traces[rid], ensure_ascii=False) + "\n") for rid in ids],
    )

    triage_rows = []
    route_counts = Counter()
    error_rows = 0
    for rid in ids:
        tr = traces[rid]
        cl = clauses_by_id[rid]
        pr = predictions[rid]
        dec = tr.get("final_decision") or {}
        route = dec.get("route", "")
        if tr.get("state") == "error":
            error_rows += 1
        else:
            route_counts[route] += 1
        triage_rows.append({
            "record_id": rid,
            "section_no": cl["section_no"],
            "subclause_id": cl["subclause_id"],
            "is_modified_from_standard": int(cl["is_modified_from_standard"]),
            "word_count": cl["word_count"],
            "clause_text": cl["clause_text"],
            "model_top1_id": pr.top1,
            "model_top1_name": LABELS[pr.top1],
            "calibrated_top1_probability": round(float(pr.active_probabilities[pr.top1]), 6),
            "route_label": route,
            "resolved_by": tr.get("resolved_by", ""),
            "accepted_label_id": pr.top1 if route == "A" else "",
            "review_label_ids": ",".join(map(str, dec.get("review_label_ids") or [])),
            "reason": dec.get("reason", ""),
            "review_focus": dec.get("review_focus", ""),
            "state": tr.get("state", ""),
            "error": (tr.get("error") or {}).get("error", "") if isinstance(tr.get("error"), dict) else "",
        })

    write_csv(case_dir / "triage_results.csv", triage_rows, list(triage_rows[0].keys()))

    # 5. Export intermediate Expert Review Pack (G Excel + H Excel + Offline HTML)
    sub_clauses = {rid: clauses_by_id[rid] for rid in ids}
    review_exports = _export_expert_review_excels_and_html(
        spec,
        sub_clauses,
        predictions,
        traces,
        shared["codebook"].text,
        case_dir / "expert_review",
    )

    summary = {
        "case_id": spec.case_id,
        "case_dir": str(case_dir),
        "processed_clauses": len(ids),
        "error_rows": error_rows,
        "route_counts": dict(route_counts),
        "route_A_pct": round(route_counts.get("A", 0) / len(ids) * 100, 2) if ids else 0.0,
        "expert_review_exports": review_exports,
    }
    write_json(case_dir / "stage1_triage_summary.json", summary)
    print(
        f"[Stage 1 完成] {spec.case_id}: A={route_counts.get('A',0)} ({summary['route_A_pct']}%) | "
        f"G={route_counts.get('G',0)} | H={route_counts.get('H',0)} | errors={error_rows}\n"
        f"  -> 请下载并交给专家审阅：{case_dir / 'expert_review'}",
        flush=True,
    )
    return summary


def _read_expert_decisions_from_excel(xlsx_path: Path, expected_route: str) -> dict[int, dict]:
    if not xlsx_path.is_file():
        return {}
    wb = load_workbook(xlsx_path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    if not rows:
        return {}
    headers = [str(h or "").strip() for h in rows[0]]
    rid_idx = next((i for i, h in enumerate(headers) if h.lower() == "record_id"), 0)
    lbl_idx = next((i for i, h in enumerate(headers) if "专家最终编码" in h or "expert_label" in h.lower()), None)
    note_idx = next((i for i, h in enumerate(headers) if "备注" in h or "note" in h.lower()), None)
    if lbl_idx is None:
        raise ValueError(f"{xlsx_path.name} 中未找到「专家最终编码」列，请勿修改表头名称。")

    decisions = {}
    for r in rows[1:]:
        if rid_idx >= len(r) or r[rid_idx] is None or str(r[rid_idx]).strip() == "":
            continue
        rid = int(float(str(r[rid_idx]).strip()))
        raw_lbl = r[lbl_idx] if lbl_idx < len(r) else None
        parsed = parse_label_value(raw_lbl)
        if parsed is not None:
            note = str(r[note_idx]).strip() if (note_idx is not None and note_idx < len(r) and r[note_idx] is not None) else ""
            decisions[rid] = {
                "record_id": rid,
                "route": expected_route,
                "selected_label_id": parsed,
                "note": note,
                "source_file": xlsx_path.name,
            }
    return decisions


def stage2_merge_expert_review(
    spec: CaseSpec,
    paths: dict,
    allow_preview_draft: bool = False,
) -> dict:
    """Stage 2: Load & validate expert decisions for G & H clauses, merge with A-class, and finalize whole contract."""
    case_dir = paths["output"] / spec.case_id
    triage_csv = case_dir / "triage_results.csv"
    if not triage_csv.is_file():
        raise FileNotFoundError(f"找不到 Stage 1 分流结果 {triage_csv}，请先运行阶段一。")

    df = pd.read_csv(triage_csv)
    review_dir = case_dir / "expert_review"

    # Load from Excel files first, then overlay JSON from offline HTML tool if present
    expert_map = {}
    expert_map.update(_read_expert_decisions_from_excel(review_dir / "专家审阅工作表_G类辅助复核.xlsx", "G"))
    expert_map.update(_read_expert_decisions_from_excel(review_dir / "专家审阅工作表_H类独立编码.xlsx", "H"))

    json_candidates = [
        review_dir / "expert_review_decisions.json",
        review_dir / f"expert_review_decisions_{spec.case_id}.json",
    ]
    for jp in json_candidates:
        if jp.is_file():
            payload = read_json(jp)
            for item in payload.get("decisions") or []:
                rid = int(item["record_id"])
                lbl = parse_label_value(item.get("selected_label_id"))
                if lbl is not None:
                    expert_map[rid] = {
                        "record_id": rid,
                        "route": item.get("route", ""),
                        "selected_label_id": lbl,
                        "note": str(item.get("note", "")).strip(),
                        "source_file": jp.name,
                    }

    missing_g, missing_h = [], []
    final_records = []

    for row in df.to_dict(orient="records"):
        rid = int(row["record_id"])
        route = str(row["route_label"]).strip()
        top1 = int(row["model_top1_id"])
        rev_ids = [int(x) for x in str(row.get("review_label_ids") or "").split(",") if str(x).strip().isdigit()]
        base_rec = {
            "record_id": rid,
            "section_no": int(row["section_no"]),
            "subclause_id": "" if pd.isna(row.get("subclause_id")) else str(row["subclause_id"]),
            "is_modified_from_standard": bool(int(row["is_modified_from_standard"])),
            "word_count": int(row["word_count"]),
            "clause_text": str(row["clause_text"]),
            "model_top1_id": top1,
            "calibrated_top1_probability": float(row["calibrated_top1_probability"]),
            "route_label": route,
            "review_label_ids": rev_ids,
        }

        if route == "A":
            final_records.append({
                **base_rec,
                "final_label_id": top1,
                "final_label_name": LABELS[top1],
                "macro_function": MACRO_FUNCTION_BY_ID[top1],
                "decision_source": "A_auto_accepted",
                "expert_note": "",
            })
        elif route in {"G", "H"}:
            dec = expert_map.get(rid)
            if dec is not None:
                sel = int(dec["selected_label_id"])
                if route == "G":
                    src = "G_expert_confirmed" if sel == top1 else "G_expert_overridden"
                else:
                    src = "H_expert_coded"
                final_records.append({
                    **base_rec,
                    "final_label_id": sel,
                    "final_label_name": LABELS[sel],
                    "macro_function": MACRO_FUNCTION_BY_ID[sel],
                    "decision_source": src,
                    "expert_note": dec.get("note", ""),
                })
            else:
                if route == "G":
                    missing_g.append(rid)
                else:
                    missing_h.append(rid)
                if allow_preview_draft:
                    final_records.append({
                        **base_rec,
                        "final_label_id": top1,
                        "final_label_name": LABELS[top1],
                        "macro_function": MACRO_FUNCTION_BY_ID[top1],
                        "decision_source": f"{route}_draft_model_placeholder",
                        "expert_note": "[PENDING EXPERT REVIEW]",
                    })
        else:
            raise ValueError(f"案例 {spec.case_id} 中条款 record_id={rid} 存在未决分流错误(route={route!r})，请先补跑阶段一。")

    total_missing = len(missing_g) + len(missing_h)
    if total_missing > 0 and not allow_preview_draft:
        sample_g = ", ".join(map(str, missing_g[:10]))
        sample_h = ", ".join(map(str, missing_h[:10]))
        raise RuntimeError(
            f"[Stage 2 拦截] 案例 {spec.case_id} 仍有 {total_missing} 条待审条款未填写专家最终编码"
            f"（G 类缺 {len(missing_g)} 条，示例 ID: [{sample_g}]；H 类缺 {len(missing_h)} 条，示例 ID: [{sample_h}]）。\n"
            f"请将专家填完的 G/H Excel 或离线 HTML 导出的 expert_review_decisions.json 放回：{review_dir}\n"
            "（若仅为测试 Stage 3 报告流程，可临时传入 --allow-preview-draft 生成带草稿水印的预览版。）"
        )

    is_draft = total_missing > 0
    write_json(case_dir / "final_coded_contract.json", {
        "case_id": spec.case_id,
        "is_draft_preview": is_draft,
        "missing_expert_review_count": total_missing,
        "records": final_records,
    })
    csv_rows = [
        {**r, "review_label_ids": ",".join(map(str, r["review_label_ids"]))}
        for r in final_records
    ]
    write_csv(case_dir / "final_coded_contract.csv", csv_rows, list(csv_rows[0].keys()))

    src_counts = Counter(r["decision_source"] for r in final_records)
    print(
        f"[Stage 2 完成] {spec.case_id} 定稿 {len(final_records)} 条 "
        f"({'草稿预览模式' if is_draft else '100% 专家复核定稿'}) | 来源分布: {dict(src_counts)}",
        flush=True,
    )
    return {
        "case_id": spec.case_id,
        "is_draft_preview": is_draft,
        "total_clauses": len(final_records),
        "decision_source_counts": dict(src_counts),
        "final_csv": str(case_dir / "final_coded_contract.csv"),
    }


def stage3_agent3_case(
    spec: CaseSpec,
    args,
    paths: dict,
    agent3_prompt: str,
    languages: tuple[str, ...] = ("en", "zh"),
) -> dict:
    """Stage 3: Deterministic comparison vs standard FIDIC template + 300-DPI figures + Agent 3 LLM reports."""
    case_dir = paths["output"] / spec.case_id
    final_json_path = case_dir / "final_coded_contract.json"
    std_json_path = case_dir / "parsed_standard_template.json"
    if not final_json_path.is_file():
        raise FileNotFoundError(f"找不到 Stage 2 定稿文件 {final_json_path}，请先运行阶段二。")

    final_bundle = read_json(final_json_path)
    final_records = final_bundle["records"]
    is_draft = bool(final_bundle.get("is_draft_preview", False))

    if std_json_path.is_file():
        standard_records = read_json(std_json_path)
    else:
        _, std_path = _resolve_case_files(spec, paths)
        standard_records = parse_standard_template_xlsx(std_path, spec)

    # 1. Deterministic statistics & standard template comparison
    stats = compute_contract_comparison_stats(spec, final_records, standard_records, is_draft_preview=is_draft)
    agent3_dir = case_dir / "agent3_report"
    agent3_dir.mkdir(parents=True, exist_ok=True)
    write_json(agent3_dir / "agent3_statistics.json", stats)

    # 2. Export comparison Excel & 300-DPI figures
    xlsx_path = agent3_dir / f"整合同功能对比统计表_{spec.case_id}.xlsx"
    export_case_comparison_excel(stats, final_records, xlsx_path)
    figs = generate_case_figures(stats, agent3_dir / "figures")

    # 3. Call Agent 3 LLM for grounded academic/management reports
    client, request_settings = _build_client_and_settings(args)
    effort = request_settings["reasoning_effort_by_stage"]["04_agent3_report"]
    cache_dir = paths["output"] / "checkpoints"
    report_paths = {}

    for lang in languages:
        print(f"[Stage 3 / Agent 3] 生成 {spec.case_id} ({lang.upper()}) 合同功能分析报告...", flush=True)
        report_obj, receipt = generate_agent3_llm_report(
            client,
            agent3_prompt,
            stats,
            cache_dir,
            output_language=lang,
            reasoning_effort=effort,
            temperature=args.temperature,
            run_tag=args.run_tag,
        )
        md_text = render_report_markdown(report_obj, stats, lang=lang)
        fname = f"Agent3_Contractual_Function_Report_EN_{spec.case_id}.md" if lang == "en" else f"Agent3_合同功能分析报告_中文_{spec.case_id}.md"
        out_md = agent3_dir / fname
        atomic_write(out_md, lambda s, txt=md_text: s.write(txt), encoding="utf-8")
        write_json(agent3_dir / f"agent3_report_{lang}.json", {"report": report_obj, "receipt": receipt})
        report_paths[lang] = str(out_md)

    print(
        f"[Stage 3 完成] {spec.case_id}\n"
        f"  - 对比统计表: {xlsx_path}\n"
        f"  - 高清图({len(figs)}张): {agent3_dir / 'figures'}\n"
        f"  - 报告文件: {report_paths}",
        flush=True,
    )
    return {
        "case_id": spec.case_id,
        "stats": stats,
        "excel": str(xlsx_path),
        "figures": figs,
        "reports": report_paths,
    }


def build_parser():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--stage", choices=("preflight", "stage1", "stage2", "stage3"), required=True)
    parser.add_argument("--cases", nargs="+", default=list(DEFAULT_CASE_ORDER), choices=list(CASE_REGISTRY.keys()))
    parser.add_argument("--root", type=Path, default=Path("/hy-tmp"))
    parser.add_argument("--real-contracts-dir", type=Path)
    parser.add_argument("--standard-templates-dir", type=Path)
    parser.add_argument("--deberta-model", type=Path)
    parser.add_argument("--split-workbook", type=Path)
    parser.add_argument("--development-predictions", type=Path)
    parser.add_argument("--development-rules", type=Path)
    parser.add_argument("--codebook", type=Path)
    parser.add_argument("--confusion-matrix", type=Path)
    parser.add_argument("--development-embeddings", type=Path)
    parser.add_argument("--mpnet-model", type=Path)
    parser.add_argument("--prompts-dir", type=Path, default=PROGRAM / "prompts")
    parser.add_argument("--output-dir", type=Path)
    parser.add_argument("--max-rows", type=int, help="Optional prefix limit for Stage 1 smoke testing.")
    parser.add_argument("--history-threshold", type=float, default=0.075)
    parser.add_argument("--candidate-margin", type=float, default=0.25)
    parser.add_argument("--max-candidates", type=int, default=4)
    parser.add_argument("--embedding-device", default="cuda:0")
    parser.add_argument("--embedding-batch-size", type=int, default=32)
    parser.add_argument("--deberta-batch-size", type=int, default=32)
    parser.add_argument("--model", default=os.environ.get("DEEPSEEK_MODEL", "deepseek-v4.1-flash"))
    parser.add_argument("--endpoint", default=os.environ.get("DEEPSEEK_ENDPOINT", "https://api.deepseek.com/v1/chat/completions"))
    parser.add_argument("--timeout", type=int, default=180)
    parser.add_argument("--attempts", type=int, default=3)
    parser.add_argument("--max-tokens", type=int, default=16384)
    parser.add_argument("--temperature", type=float, default=0.0)
    parser.add_argument("--rule-reasoning-effort", choices=("none", "low", "high", "max"), default="none")
    parser.add_argument("--preliminary-reasoning-effort", choices=("none", "low", "high", "max"), default="high")
    parser.add_argument("--retrieval-reasoning-effort", choices=("none", "low", "high", "max"), default="high")
    parser.add_argument("--agent3-reasoning-effort", choices=("none", "low", "high", "max"), default="high")
    parser.add_argument("--reasoning-effort", choices=("none", "low", "high", "max"))
    parser.add_argument("--workers", type=int, default=4)
    parser.add_argument("--fallback-error-to-h", action="store_true",
                        help="Conservatively route schema/API failures after retries to H (leave unset during initial run so transient 503s can be retried cleanly).")
    parser.add_argument("--allow-preview-draft", action="store_true",
                        help="ONLY for testing Stage 2/3 formatting before experts finish G/H review; watermarks outputs as draft.")
    parser.add_argument("--report-languages", nargs="+", default=["en", "zh"], choices=("en", "zh"))
    parser.add_argument("--run-tag", default="")
    return parser


def run_pipeline(args):
    paths = resolve_real_contract_paths(args)
    selected_specs = [CASE_REGISTRY[cid] for cid in args.cases]

    if args.stage == "preflight":
        out = []
        for spec in selected_specs:
            out.append(stage1_triage_case(spec, args, paths, shared={}, prepare_only=True))
        return out

    if args.stage == "stage1":
        shared = load_shared_resources(args, paths)
        return [stage1_triage_case(spec, args, paths, shared, prepare_only=False) for spec in selected_specs]

    if args.stage == "stage2":
        return [stage2_merge_expert_review(spec, paths, allow_preview_draft=args.allow_preview_draft) for spec in selected_specs]

    if args.stage == "stage3":
        agent3_prompt = (args.prompts_dir / "04_contract_function_report.md").read_text(encoding="utf-8")
        results = [
            stage3_agent3_case(spec, args, paths, agent3_prompt, languages=tuple(args.report_languages))
            for spec in selected_specs
        ]
        if results:
            portfolio_xlsx = export_cross_case_portfolio_summary([r["stats"] for r in results], paths["output"])
            print(f"\n[跨案例汇总] 已生成总对比表：{portfolio_xlsx}", flush=True)
        return results

    raise ValueError(f"Unknown stage: {args.stage}")


def main(argv=None):
    args = build_parser().parse_args(argv)
    run_pipeline(args)


if __name__ == "__main__":
    main()
