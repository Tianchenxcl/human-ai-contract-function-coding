"""Export master summary and blind G/H expert-review Excel workbooks for a triage run."""

import argparse
import csv
import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from routing_inputs import LABELS


LABEL_INFO = (
    (0, "Interpretations", "释义/条款解释", "Coordination (协调)"),
    (1, "Task descriptions", "任务描述", "Coordination (协调)"),
    (2, "Communication", "沟通与通知", "Coordination (协调)"),
    (3, "Positional power", "职权授予", "Coordination (协调)"),
    (4, "Rights entitlement", "权利赋予", "Control (控制)"),
    (5, "Obligations", "责任与义务", "Control (控制)"),
    (6, "Penalties", "违约与处罚补救", "Control (控制)"),
    (7, "Behavior restrictions", "行为限制", "Control (控制)"),
    (8, "Adjudication", "争议裁决", "Control (控制)"),
    (9, "Environmental changes", "环境变化适应", "Adaptation (适应)"),
    (10, "Task changes", "任务变更适应", "Adaptation (适应)"),
)
DROPDOWN_OPTIONS = [f"{code} {name}" for code, name, _, _ in LABEL_INFO]

THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)
HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
SUBHEADER_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
INPUT_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
ROUTE_FILLS = {
    "A": PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid"),
    "G": PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
    "H": PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid"),
}
HEADER_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
SECTION_FONT = Font(name="Microsoft YaHei", size=11, bold=True, color="1F4E78")
BODY_FONT = Font(name="Microsoft YaHei", size=10, color="111111")
BOLD_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color="111111")
WRAP_TOP = Alignment(horizontal="left", vertical="top", wrap_text=True)
CENTER_TOP = Alignment(horizontal="center", vertical="top", wrap_text=True)


def clean_excel_value(value):
    if value is None:
        return ""
    if isinstance(value, str):
        cleaned = ILLEGAL_CHARACTERS_RE.sub("", value)
        # Prevent Excel from interpreting clause text starting with '=', '+', '-', '@' as a formula.
        if cleaned and cleaned[0] in {"=", "+", "@"}:
            cleaned = "'" + cleaned
        return cleaned
    return value


def style_header_row(ws, row_idx, num_cols):
    ws.row_dimensions[row_idx].height = 26
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=row_idx, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER_TOP
        cell.border = THIN_BORDER


def set_col_widths(ws, widths):
    for col_idx, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def add_codebook_reference_sheet(wb, title, intro_lines):
    ws = wb.create_sheet(title=title)
    ws.views.sheetView[0].showGridLines = True
    row = 1
    for idx, line in enumerate(intro_lines):
        cell = ws.cell(row=row, column=1, value=clean_excel_value(line))
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
        cell.font = SECTION_FONT if idx == 0 else BODY_FONT
        cell.alignment = WRAP_TOP
        ws.row_dimensions[row].height = 24 if idx == 0 else 22
        row += 1

    row += 1
    ws.cell(row=row, column=1, value="11 类合同功能编码速查表（下拉选项对应代码）").font = SECTION_FONT
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    row += 1

    headers = ["编码 ID", "英文功能名称", "中文简称", "所属三大功能", "下拉规范值"]
    for col_idx, text in enumerate(headers, 1):
        ws.cell(row=row, column=col_idx, value=text)
    style_header_row(ws, row, len(headers))
    start_opt_row = row + 1
    for code, en_name, zh_name, fn_group in LABEL_INFO:
        row += 1
        vals = [code, en_name, zh_name, fn_group, f"{code} {en_name}"]
        for col_idx, val in enumerate(vals, 1):
            c = ws.cell(row=row, column=col_idx, value=val)
            c.font = BODY_FONT
            c.alignment = CENTER_TOP if col_idx == 1 else WRAP_TOP
            c.border = THIN_BORDER
    end_opt_row = row
    set_col_widths(ws, [10, 24, 18, 22, 28])
    return f"'{title}'!$E${start_opt_row}:$E${end_opt_row}"


def format_similar_cases(trace, include_model_pred=True, limit=5):
    retrieval = trace.get("retrieval") or {}
    cases = retrieval.get("reference_cases") or []
    top5_refs = set(retrieval.get("top5_similar_refs") or [])
    err_refs = set(retrieval.get("top2_directional_error_refs") or [])
    ordered = [c for c in cases if c.get("ref") in top5_refs][:limit]
    if include_model_pred:
        extra_errs = [c for c in cases if c.get("ref") in err_refs and c.get("ref") not in top5_refs]
        ordered.extend(extra_errs)
    lines = []
    for idx, case in enumerate(ordered, 1):
        sim = case.get("cosine_similarity")
        sim_str = f"{sim:.3f}" if isinstance(sim, (int, float)) else "-"
        exp = case.get("historical_expert_label") or {}
        exp_str = f"{exp.get('label_id')} {exp.get('label_name')}"
        tag = "[定向历史误判]" if case.get("ref") in err_refs else "[相似先例]"
        clause = str(case.get("clause", "")).replace("\r", " ").replace("\n", " ").strip()
        if len(clause) > 220:
            clause = clause[:220] + "..."
        if include_model_pred:
            oof = case.get("oof_top1") or {}
            oof_str = f"{oof.get('label_id')} {oof.get('label_name')}"
            lines.append(f"{idx}. {tag} ({case.get('ref')}, 相似度={sim_str}) 历史专家={exp_str} | 历史模型={oof_str} | 原文: {clause}")
        else:
            lines.append(f"{idx}. ({case.get('ref')}, 相似度={sim_str}) 历史专家标签={exp_str} | 原文: {clause}")
    return "\n".join(lines)


def format_pct(value):
    return f"{value:.2%}" if isinstance(value, (int, float)) else "-"


def read_run_artifacts(run_dir):
    run_dir = Path(run_dir)
    summary = json.loads((run_dir / "summary.json").read_text(encoding="utf-8-sig"))
    with (run_dir / "triage_results.csv").open(encoding="utf-8-sig", newline="") as f:
        results = list(csv.DictReader(f))
    with (run_dir / "pilot_evaluation.csv").open(encoding="utf-8-sig", newline="") as f:
        evaluation = {str(row["record_id"]): row for row in csv.DictReader(f)}
    traces = {}
    with (run_dir / "triage_trace.jsonl").open(encoding="utf-8-sig") as f:
        for line in f:
            if line.strip():
                obj = json.loads(line)
                traces[str(obj["record_id"])] = obj
    return summary, results, evaluation, traces


def build_master_workbook(run_dir, summary, results, evaluation):
    wb = Workbook()
    ws_sum = wb.active
    ws_sum.title = "总览指标"
    ws_sum.views.sheetView[0].showGridLines = True

    decided = [r for r in results if r["state"] == "decided"]
    a_agent1 = [r for r in decided if r["route_label"] == "A" and r["resolved_by"] == "agent1"]
    a_agent2 = [r for r in decided if r["route_label"] == "A" and r["resolved_by"] == "agent2"]
    a1_ok = sum(1 for r in a_agent1 if evaluation[str(r["record_id"])]["model_top1_correct"] == "1")
    a2_ok = sum(1 for r in a_agent2 if evaluation[str(r["record_id"])]["model_top1_correct"] == "1")
    a_err = (summary.get("route_breakdown", {}).get("A", {}).get("deberta_error")) or 0
    dec_n = summary.get("decided_rows") or 0
    theoretical_final_acc = (dec_n - a_err) / dec_n if dec_n else None

    cal = summary.get("calibration") or {}
    req = summary.get("request_settings") or {}
    kv_rows = [
        ("运行模式 / 样本范围", f"{summary.get('sample_mode', 'pilot')} | batch={summary.get('sample_batch', '-')}, excluded_batches={summary.get('excluded_pilot_batches', 0)}"),
        ("总请求条款 / 完成决策 / 失败待重试 / 异常兜底H", f"{summary.get('requested_rows')} / {dec_n} / {summary.get('error_rows')} / {summary.get('fallback_h_rows', 0)}"),
        ("模型与推理设置", f"{req.get('model')} | temp={req.get('temperature')} | reasoning={req.get('reasoning_effort_by_stage')}"),
        ("温度校准 (开发集 OOF)", f"T={cal.get('temperature')} | NLL {cal.get('raw_nll')} -> {cal.get('calibrated_nll')} | ECE {cal.get('raw_ece')} -> {cal.get('calibrated_ece')}"),
        ("DeBERTa 原始基线准确率", format_pct(summary.get("baseline_deberta_top1_accuracy_on_decided"))),
        ("A 类自动接收数量 / 覆盖率", f"{summary.get('route_counts', {}).get('A', 0)} 条 ({format_pct(summary.get('automatic_acceptance_share_among_decided'))})"),
        ("A 类接收准确率（总体）", format_pct(summary.get("automatic_acceptance_accuracy_among_A"))),
        ("  其中 Agent 1 直接接收 A", f"{len(a_agent1)} 条 | 准确率 {format_pct(a1_ok / len(a_agent1) if a_agent1 else None)}"),
        ("  其中 Agent 2 检索挽回 A", f"{len(a_agent2)} 条 | 准确率 {format_pct(a2_ok / len(a_agent2) if a_agent2 else None)}"),
        ("G 类辅助复核数量 / 占比", f"{summary.get('route_counts', {}).get('G', 0)} 条 ({format_pct((summary.get('route_counts', {}).get('G', 0) / dec_n) if dec_n else None)})"),
        ("G 类候选真值命中率（全部 / 错判条款）", f"{format_pct(summary.get('g_review_candidate_hit_rate'))} / {format_pct(summary.get('g_error_review_candidate_hit_rate'))}"),
        ("H 类独立编码数量 / 占比", f"{summary.get('route_counts', {}).get('H', 0)} 条 ({format_pct((summary.get('route_counts', {}).get('H', 0) / dec_n) if dec_n else None)})"),
        ("G + H 对机器错判的拦截率", format_pct(summary.get("error_interception_rate_by_GH"))),
        ("人机协同理论终态准确率（假设专家修正 G/H）", format_pct(theoretical_final_acc)),
        ("两级规范化回填引文数", str(summary.get("normalized_quote_backfill_count", 0))),
    ]

    ws_sum.cell(row=1, column=1, value="合同功能多 Agent 分流全量测试汇总报告").font = SECTION_FONT
    ws_sum.merge_cells("A1:H1")
    ws_sum.row_dimensions[1].height = 26

    row = 3
    ws_sum.cell(row=row, column=1, value="指标项")
    ws_sum.cell(row=row, column=2, value="结果")
    style_header_row(ws_sum, row, 2)
    for key, val in kv_rows:
        row += 1
        c1 = ws_sum.cell(row=row, column=1, value=key)
        c2 = ws_sum.cell(row=row, column=2, value=clean_excel_value(val))
        c1.font = BOLD_FONT
        c2.font = BODY_FONT
        c1.alignment = WRAP_TOP
        c2.alignment = WRAP_TOP
        c1.border = THIN_BORDER
        c2.border = THIN_BORDER

    row += 2
    ws_sum.cell(row=row, column=1, value="按模型首选类别（11 类）分流表现明细").font = SECTION_FONT
    ws_sum.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
    row += 1
    cls_headers = ["模型首选类别", "条款总数", "DeBERTa 基线准确率", "A 类数量", "A 类准确率", "A 类漏错数", "G 类数量", "H 类数量"]
    for col_idx, h in enumerate(cls_headers, 1):
        ws_sum.cell(row=row, column=col_idx, value=h)
    style_header_row(ws_sum, row, len(cls_headers))

    for _, label_name, _, _ in LABEL_INFO:
        sub = [r for r in decided if r["model_top1"] == label_name]
        if not sub:
            continue
        base_ok = sum(1 for r in sub if evaluation[str(r["record_id"])]["model_top1_correct"] == "1")
        a_sub = [r for r in sub if r["route_label"] == "A"]
        a_ok = sum(1 for r in a_sub if evaluation[str(r["record_id"])]["model_top1_correct"] == "1")
        g_cnt = sum(1 for r in sub if r["route_label"] == "G")
        h_cnt = sum(1 for r in sub if r["route_label"] == "H")
        row += 1
        vals = [
            label_name,
            len(sub),
            format_pct(base_ok / len(sub)),
            len(a_sub),
            format_pct(a_ok / len(a_sub) if a_sub else None),
            len(a_sub) - a_ok,
            g_cnt,
            h_cnt,
        ]
        for col_idx, val in enumerate(vals, 1):
            c = ws_sum.cell(row=row, column=col_idx, value=val)
            c.font = BODY_FONT
            c.alignment = CENTER_TOP if col_idx > 1 else WRAP_TOP
            c.border = THIN_BORDER

    set_col_widths(ws_sum, [36, 48, 18, 12, 14, 12, 12, 12])

    # Sheet 2: Full triage results
    ws_all = wb.create_sheet(title="全量分流结果")
    all_cols = [
        ("pilot_order", "序号", 8),
        ("record_id", "record_id", 11),
        ("contract_clause", "合同条款原文", 58),
        ("model_top1", "模型首选(Top-1)", 20),
        ("calibrated_top1_probability", "校准Top-1概率", 14),
        ("model_top2", "模型次选(Top-2)", 20),
        ("calibrated_top2_probability", "校准Top-2概率", 14),
        ("dev_oof_band", "开发集置信分档", 15),
        ("agent1_route", "Agent1初判", 12),
        ("route_label", "最终分流(A/G/H)", 14),
        ("resolved_by", "决策节点", 11),
        ("accepted_function", "A类自动接收标签", 20),
        ("review_candidates", "G类建议候选", 28),
        ("review_focus", "复核重点", 40),
        ("reason", "分流理由", 46),
        ("evidence_basis", "规则与案例依据", 52),
        ("state", "状态", 10),
        ("error_stage", "失败阶段", 18),
        ("error", "失败原因", 30),
    ]
    for col_idx, (_, title, _) in enumerate(all_cols, 1):
        ws_all.cell(row=1, column=col_idx, value=title)
    style_header_row(ws_all, 1, len(all_cols))
    for r_idx, row_data in enumerate(results, 2):
        route = row_data.get("route_label", "")
        fill = ROUTE_FILLS.get(route)
        for col_idx, (field, _, _) in enumerate(all_cols, 1):
            val = clean_excel_value(row_data.get(field, ""))
            cell = ws_all.cell(row=r_idx, column=col_idx, value=val)
            cell.font = BODY_FONT
            cell.alignment = CENTER_TOP if field in {"pilot_order", "record_id", "agent1_route", "route_label", "resolved_by", "state"} else WRAP_TOP
            cell.border = THIN_BORDER
            if fill is not None and field == "route_label":
                cell.fill = fill
    ws_all.freeze_panes = "A2"
    ws_all.auto_filter.ref = f"A1:{get_column_letter(len(all_cols))}{len(results) + 1}"
    set_col_widths(ws_all, [w for _, _, w in all_cols])

    # Sheet 3: Post-hoc evaluation (researcher-only)
    ws_eval = wb.create_sheet(title="事后对照评估")
    eval_cols = [
        ("序号", 8), ("record_id", 11), ("最终分流", 10), ("决策节点", 11),
        ("校准Top-1概率", 14), ("模型首选(Top-1)", 20), ("历史专家参考标签", 20),
        ("模型Top-1是否正确", 16), ("A类接收是否正确", 16), ("G类建议候选", 28),
        ("G类候选是否命中真值", 18), ("合同条款原文", 58),
    ]
    for col_idx, (title, _) in enumerate(eval_cols, 1):
        ws_eval.cell(row=1, column=col_idx, value=title)
    style_header_row(ws_eval, 1, len(eval_cols))
    for r_idx, row_data in enumerate(results, 2):
        rid = str(row_data["record_id"])
        ev = evaluation.get(rid, {})
        vals = [
            row_data.get("pilot_order", ""),
            row_data.get("record_id", ""),
            row_data.get("route_label", ""),
            row_data.get("resolved_by", ""),
            row_data.get("calibrated_top1_probability", ""),
            row_data.get("model_top1", ""),
            ev.get("expert_function", ""),
            ev.get("model_top1_correct", ""),
            ev.get("accepted_correct", ""),
            row_data.get("review_candidates", ""),
            ev.get("expert_in_review_candidates", ""),
            row_data.get("contract_clause", ""),
        ]
        for col_idx, val in enumerate(vals, 1):
            c = ws_eval.cell(row=r_idx, column=col_idx, value=clean_excel_value(val))
            c.font = BODY_FONT
            c.alignment = CENTER_TOP if col_idx in {1, 2, 3, 4, 8, 9, 11} else WRAP_TOP
            c.border = THIN_BORDER
    ws_eval.freeze_panes = "A2"
    ws_eval.auto_filter.ref = f"A1:{get_column_letter(len(eval_cols))}{len(results) + 1}"
    set_col_widths(ws_eval, [w for _, w in eval_cols])

    out_path = Path(run_dir) / "全量测试结果汇总.xlsx"
    wb.save(out_path)
    return out_path


def build_g_review_workbook(run_dir, results, traces):
    wb = Workbook()
    wb.remove(wb.active)
    opt_range = add_codebook_reference_sheet(
        wb,
        "复核说明与编码表",
        [
            "G 类（辅助人工复核）专家复核表 — 使用说明",
            "1. 本表仅包含多 Agent 系统分流为 G 类（辅助人工复核）的合同条款，不含任何历史参考答案，供专家独立核验。",
            "2. 请结合【合同条款原文】、【建议复核候选类别】、【复核重点】及【规则与相似历史案例依据】进行快速判断。",
            "3. 请在黄色底纹的【专家最终编码】列通过下拉菜单选择最终功能标签（如认为均不属于建议候选，可在全部 11 类中任选），并在【专家复核用时_秒】列记录单条复核耗时（或记录整批总耗时）。",
        ],
    )
    ws = wb.create_sheet(title="G类待复核条款")
    cols = [
        ("序号", 8),
        ("record_id", 11),
        ("合同条款原文", 56),
        ("模型首选预测", 20),
        ("校准置信度", 12),
        ("建议复核候选类别", 28),
        ("复核重点 (Review Focus)", 40),
        ("分流判断理由", 42),
        ("规则证据与相似历史案例", 62),
        ("专家最终编码", 24),
        ("专家复核用时_秒", 16),
        ("复核备注", 28),
    ]
    for col_idx, (title, _) in enumerate(cols, 1):
        ws.cell(row=1, column=col_idx, value=title)
    style_header_row(ws, 1, len(cols))

    g_rows = [r for r in results if r["state"] == "decided" and r["route_label"] == "G"]
    for idx, row_data in enumerate(g_rows, 1):
        r_idx = idx + 1
        rid = str(row_data["record_id"])
        trace = traces.get(rid, {})
        dec = trace.get("final_decision") or {}
        cand_ids = dec.get("review_label_ids") or []
        cand_text = "\n".join(f"{code} {LABELS[code]}" for code in cand_ids) if cand_ids else row_data.get("review_candidates", "")
        evidence_parts = []
        if row_data.get("evidence_basis"):
            evidence_parts.append("【核心引用】" + row_data["evidence_basis"])
        sim_text = format_similar_cases(trace, include_model_pred=True, limit=5)
        if sim_text:
            evidence_parts.append("【检索相似案例】\n" + sim_text)
        vals = [
            idx,
            row_data["record_id"],
            row_data["contract_clause"],
            row_data["model_top1"],
            row_data["calibrated_top1_probability"],
            cand_text,
            row_data["review_focus"],
            row_data["reason"],
            "\n\n".join(evidence_parts),
            "",
            "",
            "",
        ]
        for col_idx, val in enumerate(vals, 1):
            c = ws.cell(row=r_idx, column=col_idx, value=clean_excel_value(val))
            c.font = BODY_FONT
            c.alignment = CENTER_TOP if col_idx in {1, 2, 5, 10, 11} else WRAP_TOP
            c.border = THIN_BORDER
            if col_idx in {10, 11}:
                c.fill = INPUT_FILL

    if g_rows:
        dv = DataValidation(type="list", formula1=f"={opt_range}", allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"J2:J{len(g_rows) + 1}")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{max(2, len(g_rows) + 1)}"
    set_col_widths(ws, [w for _, w in cols])

    out_path = Path(run_dir) / "专家复核表_G类辅助复核.xlsx"
    wb.save(out_path)
    return out_path, len(g_rows)


def build_h_review_workbook(run_dir, results, traces):
    wb = Workbook()
    wb.remove(wb.active)
    opt_range = add_codebook_reference_sheet(
        wb,
        "独立编码说明与编码表",
        [
            "H 类（独立人工编码）专家编码表 — 使用说明",
            "1. 本表仅包含多 Agent 系统分流为 H 类（现有模型与辅助证据不足以可靠判断，需独立人工编码）的合同条款。",
            "2. 为避免锚定偏见，本表刻意隐藏了机器预测标签及模型置信度，仅提供条款原文、缺失上下文/需独立判断提示及 Top-5 相似历史条款供参考。",
            "3. 请依据《Construction Contract Function Coding Rules》独立判断，并在黄色底纹的【专家独立编码】下拉列及【专家编码用时_秒】列填写结果。",
        ],
    )
    ws = wb.create_sheet(title="H类待独立编码条款")
    cols = [
        ("序号", 8),
        ("record_id", 11),
        ("合同条款原文", 58),
        ("独立判断要点与缺失上下文", 44),
        ("相似历史参考案例 (Top-5, 仅供参考)", 64),
        ("专家独立编码", 24),
        ("专家编码用时_秒", 16),
        ("编码依据与备注", 30),
    ]
    for col_idx, (title, _) in enumerate(cols, 1):
        ws.cell(row=1, column=col_idx, value=title)
    style_header_row(ws, 1, len(cols))

    h_rows = [r for r in results if r["state"] == "decided" and r["route_label"] == "H"]
    for idx, row_data in enumerate(h_rows, 1):
        r_idx = idx + 1
        rid = str(row_data["record_id"])
        trace = traces.get(rid, {})
        sim_text = format_similar_cases(trace, include_model_pred=False, limit=5)
        vals = [
            idx,
            row_data["record_id"],
            row_data["contract_clause"],
            row_data["review_focus"],
            sim_text,
            "",
            "",
            "",
        ]
        for col_idx, val in enumerate(vals, 1):
            c = ws.cell(row=r_idx, column=col_idx, value=clean_excel_value(val))
            c.font = BODY_FONT
            c.alignment = CENTER_TOP if col_idx in {1, 2, 6, 7} else WRAP_TOP
            c.border = THIN_BORDER
            if col_idx in {6, 7}:
                c.fill = INPUT_FILL

    if h_rows:
        dv = DataValidation(type="list", formula1=f"={opt_range}", allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"F2:F{len(h_rows) + 1}")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{max(2, len(h_rows) + 1)}"
    set_col_widths(ws, [w for _, w in cols])

    out_path = Path(run_dir) / "专家复核表_H类独立编码.xlsx"
    wb.save(out_path)
    return out_path, len(h_rows)


def export_run_excel_reports(run_dir):
    summary, results, evaluation, traces = read_run_artifacts(run_dir)
    master_path = build_master_workbook(run_dir, summary, results, evaluation)
    g_path, g_count = build_g_review_workbook(run_dir, results, traces)
    h_path, h_count = build_h_review_workbook(run_dir, results, traces)
    return {
        "master_excel": str(master_path),
        "g_review_excel": str(g_path),
        "g_review_rows": g_count,
        "h_review_excel": str(h_path),
        "h_review_rows": h_count,
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("run_dir", type=Path, help="Path to a completed run_... output directory.")
    args = parser.parse_args()
    exported = export_run_excel_reports(args.run_dir)
    print(json.dumps(exported, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
