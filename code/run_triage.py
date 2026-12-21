"""Run the pilot from already-segmented test clauses to DeepSeek routing."""

import argparse
import json
import os
import sys
import time
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from case_retrieval import VECTOR_FILES, retrieve_cases
from deepseek_triage import APIConfigurationError, DeepSeekClient, StageFailure, Triage
from export_excel_reports import export_run_excel_reports
from routing_inputs import (
    LABELS, apply_calibration_and_candidates, atomic_write, confusion_evidence, digest_json, file_hash,
    fit_temperature_scaling, historical_counts, read_case_archive, read_codebook, read_predictions,
    read_splits, remaining_blind_split, stratified_pilot, text_hash, write_csv, write_json,
)


PROGRAM = Path(__file__).resolve().parent
BOOK = "Construction Contract Function Coding Rules.docx"
MATRIX = "DeBERTa_五折历史混淆矩阵.xlsx"
STAGES = ("01_rule_check", "02_preliminary_decision", "03_retrieval_decision")


def find_file(option, paths, explicit=None, optional=False):
    candidates = [explicit] if explicit is not None else paths
    for file in candidates:
        if file.is_file():
            return file.resolve()
    if optional and explicit is None:
        return None
    raise FileNotFoundError(f"{option}: expected one of {', '.join(map(str, candidates))}")


def resolve_paths(args):
    root = args.root.resolve()
    data = root / "数据+特征"
    development = data / "router_feature_results_en_prompt"
    test = data / "router_test_feature_results"
    exports = data / "特征汇总"
    bibliography = PROGRAM / "resources"
    split = "合同编码数据_分层80_20.xlsx"
    feature_test = "合同测试集分流特征.csv"
    feature_dev = "合同分流特征总表.csv"
    evidence = "专家标注_规则证据.jsonl.gz"
    return {
        "split": find_file("--split-workbook", [data / split, root / split], args.split_workbook),
        "development": find_file("--development-predictions", [
            development / "fixed_coding_oof_predictions.csv", exports / feature_dev, data / feature_dev,
        ], args.development_predictions),
        "testing": find_file("--test-predictions", [
            test / "fixed_coding_test_predictions.csv", test / feature_test, exports / feature_test,
            data / feature_test, root / feature_test,
        ], args.test_predictions),
        "archived_rules": find_file("--development-rules", [
            exports / evidence, development / evidence, data / evidence, root / evidence,
        ], args.development_rules),
        "codebook": find_file("--codebook", [data / BOOK, root / BOOK, bibliography / BOOK], args.codebook),
        "matrix": find_file("--confusion-matrix", [data / MATRIX, root / MATRIX, bibliography / MATRIX],
                            args.confusion_matrix, optional=True),
        "development_vectors": (args.development_embeddings or development / "embeddings").resolve(),
        "test_vectors": (args.test_embeddings or test / "embeddings").resolve(),
        "mpnet": (args.mpnet_model or root / "all-mpnet-base-v2").resolve(),
        "output": (args.output_dir or data / "agent_routing_pilot").resolve(),
    }


def arguments(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path("/hy-tmp"))
    parser.add_argument("--split-workbook", type=Path)
    parser.add_argument("--development-predictions", type=Path)
    parser.add_argument("--test-predictions", type=Path)
    parser.add_argument("--development-rules", type=Path)
    parser.add_argument("--codebook", type=Path)
    parser.add_argument("--confusion-matrix", type=Path)
    parser.add_argument("--development-embeddings", type=Path)
    parser.add_argument("--test-embeddings", type=Path)
    parser.add_argument("--mpnet-model", type=Path)
    parser.add_argument("--prompts-dir", type=Path, default=PROGRAM / "prompts")
    parser.add_argument("--output-dir", type=Path)
    parser.add_argument("--sample-mode", choices=("pilot", "remaining_blind"), default="pilot",
                        help="'pilot' draws one stratified batch; 'remaining_blind' evaluates all test clauses not in the first --exclude-pilot-batches batches (default: %(default)s).")
    parser.add_argument("--sample-fraction", type=float, default=0.10,
                        help="Fraction of the test set per pilot batch (default: %(default)s).")
    parser.add_argument("--sample-batch", type=int, default=1,
                        help="1-indexed disjoint stratified sample batch in pilot mode (default: %(default)s).")
    parser.add_argument("--exclude-pilot-batches", type=int, default=2,
                        help="Number of initial pilot batches to exclude in remaining_blind mode (default: %(default)s).")
    parser.add_argument("--seed", type=int, default=42)
    parser.add_argument("--max-rows", type=int, help="Run a prefix of the fixed pilot sample.")
    parser.add_argument("--history-threshold", type=float, default=0.075,
                        help="Directional history rate that triggers Agent 2 error-case retrieval (default: %(default)s).")
    parser.add_argument("--candidate-margin", type=float, default=0.25,
                        help="Calibrated probability margin from top-1 for adding competing candidates (default: %(default)s).")
    parser.add_argument("--max-candidates", type=int, default=4,
                        help="Maximum number of evaluated labels per clause (default: %(default)s).")
    parser.add_argument("--include-history-candidates", action="store_true",
                        help="Optional ablation: also force high-confusion historical partners into Agent 1 call 1 candidates.")
    parser.add_argument("--embedding-device", default="cuda:0")
    parser.add_argument("--embedding-batch-size", type=int, default=32)
    parser.add_argument("--model", default=os.environ.get("DEEPSEEK_MODEL", "deepseek-v4.1-flash"))
    parser.add_argument("--endpoint", default=os.environ.get("DEEPSEEK_ENDPOINT", "https://api.deepseek.com/v1/chat/completions"))
    parser.add_argument("--timeout", type=int, default=180)
    parser.add_argument("--attempts", type=int, default=3)
    parser.add_argument("--max-tokens", type=int, default=16384)
    parser.add_argument("--temperature", type=float, default=0.0,
                        help="Sampling temperature for DeepSeek calls (default: %(default)s).")
    parser.add_argument("--rule-reasoning-effort", choices=("none", "low", "high", "max"), default="none",
                        help="Reasoning effort for Agent 1 call 1 rule check (default: %(default)s).")
    parser.add_argument("--preliminary-reasoning-effort", choices=("none", "low", "high", "max"), default="high",
                        help="Reasoning effort for Agent 1 call 2 preliminary decision (default: %(default)s).")
    parser.add_argument("--retrieval-reasoning-effort", choices=("none", "low", "high", "max"), default="high",
                        help="Reasoning effort for Agent 2 retrieval decision (default: %(default)s).")
    parser.add_argument("--reasoning-effort", choices=("none", "low", "high", "max"),
                        help="Optional global reasoning_effort override applied to all three stages.")
    parser.add_argument("--workers", type=int, default=4)
    parser.add_argument("--fallback-error-to-h", action="store_true",
                        help="Conservatively route clauses that fail automated schema validation after retries to H (independent expert coding).")
    parser.add_argument("--run-tag", default="", help="Set a new tag for independent API calls with otherwise unchanged inputs.")
    parser.add_argument("--prepare-only", action="store_true", help="Check local inputs and export pilot IDs without calling DeepSeek.")
    args = parser.parse_args(argv)
    if not 0 <= args.history_threshold <= 1 or not 0 < args.sample_fraction <= 1 or args.seed < 0 or args.sample_batch < 1 or args.exclude_pilot_batches < 1:
        parser.error("Use a history threshold in [0, 1], a fraction in (0, 1], a nonnegative seed, and positive batch counts.")
    if not 0 <= args.candidate_margin <= 1 or args.max_candidates < 2:
        parser.error("Use --candidate-margin in [0, 1] and --max-candidates >= 2.")
    if not 0 <= args.temperature <= 2:
        parser.error("Use --temperature in [0, 2].")
    for field in ("max_rows", "workers", "attempts", "timeout", "max_tokens", "embedding_batch_size"):
        value = getattr(args, field)
        if value is not None and value < 1:
            parser.error(f"--{field.replace('_', '-')} must be positive.")
    return args


def batched_calls(ids, evaluate, workers, label):
    def call(rid):
        try:
            return rid, evaluate(rid), None
        except StageFailure as error:
            return rid, None, {"stage": error.stage, "error": str(error)}

    output = {}
    started = time.monotonic()
    with ThreadPoolExecutor(max_workers=workers) as pool:
        for start in range(0, len(ids), workers):
            end = min(start + workers, len(ids))
            for rid, result, problem in pool.map(call, ids[start:end]):
                output[rid] = (result, problem)
            if start == 0 or end == len(ids) or start // 20 != end // 20:
                elapsed = time.monotonic() - started
                rate = end / elapsed if elapsed > 0 else 0
                eta_min = ((len(ids) - end) / rate / 60.0) if rate > 0 else 0.0
                print(
                    f"{label} {end}/{len(ids)} ({end / len(ids):.1%}) | "
                    f"elapsed {elapsed / 60.0:.1f}m | ETA {eta_min:.1f}m",
                    flush=True,
                )
    return output


def decision_trace(first, decision, resolved_by, references, receipt=None, retrieval=None):
    selected = [
        {**evidence, "source": references[evidence["ref"]]} for evidence in decision["evidence"]
    ]
    return {**first, "state": "decided", "resolved_by": resolved_by, "final_decision": decision,
            "selected_evidence": selected, "retrieval": retrieval,
            "api": {**first["api"], **({"03_retrieval_decision": receipt} if receipt is not None else {})}}


def fallback_h_trace(base, failure):
    stage = failure.get("stage", "unknown")
    decision = {
        "route": "H",
        "reason": f"Automated evidence validation failed at {stage} after retries; conservatively routed to independent expert coding (H).",
        "review_focus": f"Perform independent coding using the Codebook; automated validation failed at {stage}.",
        "review_label_ids": [],
        "evidence": [],
        "new_rule_evidence": [],
    }
    return {
        **base,
        "state": "decided",
        "resolved_by": "fallback_error_guard",
        "final_decision": decision,
        "selected_evidence": [],
        **failure,
    }


def run_decisions(args, paths, ids, development, developer_truth, archive, testing, counts,
                  decision_engine):
    traces = {}
    first_round = batched_calls(
        ids, lambda rid: decision_engine.first_agent(testing[rid], counts, args.history_threshold),
        args.workers, "Agent 1",
    )
    deferred = []
    for rid, (first, failure) in first_round.items():
        if failure is not None:
            base = {"record_id": rid, "clause_text": testing[rid].text}
            traces[rid] = (
                fallback_h_trace(base, failure)
                if args.fallback_error_to_h
                else {**base, "state": "error", **failure}
            )
        elif first["preliminary_decision"]["route"] == "A":
            traces[rid] = decision_trace(first, first["preliminary_decision"], "agent1", first["references"])
        else:
            deferred.append(rid)
    if not deferred:
        return traces, None

    try:
        bundles, retrieval_provenance = retrieve_cases(
            development, developer_truth, archive, testing, deferred,
            {rid: first_round[rid][0]["history"] for rid in deferred},
            paths["development_vectors"], paths["test_vectors"], paths["mpnet"],
            args.embedding_device, args.embedding_batch_size,
        )
    except (OSError, ValueError, RuntimeError, ImportError, KeyError) as error:
        failure = {"stage": "agent2_retrieval", "error": str(error)}
        for rid in deferred:
            base = first_round[rid][0]
            traces[rid] = (
                fallback_h_trace(base, failure)
                if args.fallback_error_to_h
                else {**base, "state": "error", **failure}
            )
        return traces, {"error": str(error)}

    second_round = batched_calls(
        deferred, lambda rid: decision_engine.second_agent(testing[rid], first_round[rid][0], bundles[rid]),
        args.workers, "Agent 2",
    )
    for rid, (result, failure) in second_round.items():
        first = first_round[rid][0]
        if failure is not None:
            base = {**first, "retrieval": bundles[rid]}
            traces[rid] = (
                fallback_h_trace(base, failure)
                if args.fallback_error_to_h
                else {**base, "state": "error", **failure}
            )
            continue
        decision, references, receipt = result
        traces[rid] = decision_trace(first, decision, "agent2", references, receipt, bundles[rid])
    return traces, retrieval_provenance


def count_backfilled_quotes(trace):
    total = 0
    rule_check = trace.get("current_rule_check", {})
    for cls in rule_check.get("classes", []):
        for field in ("support", "counter"):
            total += sum(1 for item in cls.get(field, []) if item.get("quote_match") == "normalized_backfilled")
    for bnd in rule_check.get("boundaries", []):
        if bnd.get("quote_match") == "normalized_backfilled":
            total += 1
    prelim = trace.get("preliminary_decision") or {}
    total += sum(1 for item in prelim.get("new_rule_evidence", []) if item.get("quote_match") == "normalized_backfilled")
    if trace.get("resolved_by") == "agent2":
        final = trace.get("final_decision") or {}
        total += sum(1 for item in final.get("new_rule_evidence", []) if item.get("quote_match") == "normalized_backfilled")
    return total


def result_row(position, prediction, trace, calibration):
    decision = trace.get("final_decision", {})
    route = decision.get("route", "")
    material = []
    for item in trace.get("selected_evidence", []):
        ref = item["ref"]
        source = item["source"]
        key = source.get("rule_id") or source.get("boundary_id") or ref
        quote = source.get("quote")
        identifier = f'{key} "{quote}"' if quote else key
        material.append(f'{identifier} — {item["relevance"]}')
    material.extend(f'{entry["rule_id"]} "{entry["quote"]}"' for entry in decision.get("new_rule_evidence", []))
    cal_probs = prediction.active_probabilities
    band = calibration.lookup_band(cal_probs, prediction.top1, prediction.top2)
    return {
        "pilot_order": position,
        "record_id": prediction.record_id,
        "contract_clause": prediction.text,
        "model_top1": LABELS[prediction.top1],
        "model_top1_probability": prediction.probabilities[prediction.top1],
        "model_top2": LABELS[prediction.top2],
        "model_top2_probability": prediction.probabilities[prediction.top2],
        "calibrated_top1_probability": round(cal_probs[prediction.top1], 6),
        "calibrated_top2_probability": round(cal_probs[prediction.top2], 6),
        "calibrated_margin": round(cal_probs[prediction.top1] - cal_probs[prediction.top2], 6),
        "dev_oof_band": band.label,
        "dev_oof_band_accuracy": round(band.dev_accuracy, 4),
        "evaluated_labels": ", ".join(LABELS[code] for code in prediction.evaluated_labels),
        "agent1_route": trace.get("preliminary_decision", {}).get("route", ""),
        "route_label": route,
        "resolved_by": trace.get("resolved_by", ""),
        "accepted_label_id": prediction.top1 if route == "A" else "",
        "accepted_function": LABELS[prediction.top1] if route == "A" else "",
        "reason": decision.get("reason", ""),
        "review_focus": decision.get("review_focus", ""),
        "review_candidates": ", ".join(LABELS[code] for code in decision.get("review_label_ids", [])),
        "evidence_basis": " | ".join(material),
        "state": trace["state"],
        "error_stage": trace.get("stage", ""),
        "error": trace.get("error", ""),
    }


def save_results(out, ids, testing, testing_truth, traces, calibration):
    rows = [result_row(index, testing[rid], traces[rid], calibration) for index, rid in enumerate(ids, 1)]
    write_csv(out / "triage_results.csv", rows, tuple(rows[0]))

    def save_traces(stream):
        for rid in ids:
            stream.write(json.dumps(traces[rid], ensure_ascii=False, allow_nan=False) + "\n")

    atomic_write(out / "triage_trace.jsonl", save_traces)
    # Access held-out labels only for stratification and this separate, post-decision comparison.
    evaluation = []
    for row in rows:
        rid = row["record_id"]
        truth = testing_truth[rid].expert_label
        match = int(testing[rid].top1 == truth)
        route = row["route_label"]
        review_ids = traces[rid].get("final_decision", {}).get("review_label_ids", []) if row["state"] == "decided" else []
        hit = int(truth in review_ids) if (route == "G" and review_ids) else ""
        evaluation.append({
            "record_id": rid,
            "route_label": route,
            "expert_function_id": truth,
            "expert_function": LABELS[truth],
            "model_top1_correct": match,
            "accepted_correct": match if route == "A" else "",
            "review_label_ids": json.dumps(review_ids) if route == "G" else "",
            "expert_in_review_candidates": hit,
        })
    write_csv(out / "pilot_evaluation.csv", evaluation, tuple(evaluation[0]))

    decided_eval = [item for item, row in zip(evaluation, rows) if row["state"] == "decided"]
    counts = Counter(item["route_label"] for item in decided_eval)
    decided = len(decided_eval)
    accepted_correct = sum(item["accepted_correct"] for item in decided_eval if item["route_label"] == "A")
    baseline_correct = sum(item["model_top1_correct"] for item in decided_eval)
    baseline_errors = decided - baseline_correct
    gh_rows = [item for item in decided_eval if item["route_label"] in {"G", "H"}]
    gh_errors = sum(1 - item["model_top1_correct"] for item in gh_rows)
    g_nonempty = [item for item in decided_eval if item["route_label"] == "G" and item["expert_in_review_candidates"] != ""]
    g_nonempty_errors = [item for item in g_nonempty if item["model_top1_correct"] == 0]

    route_breakdown = {}
    for route_name in ("A", "G", "H"):
        subset = [item for item in decided_eval if item["route_label"] == route_name]
        ok = sum(item["model_top1_correct"] for item in subset)
        route_breakdown[route_name] = {
            "count": len(subset),
            "deberta_correct": ok,
            "deberta_error": len(subset) - ok,
            "deberta_accuracy": ok / len(subset) if subset else None,
        }

    return {
        "decided_rows": decided,
        "error_rows": len(rows) - decided,
        "fallback_h_rows": sum(row["resolved_by"] == "fallback_error_guard" for row in rows),
        "baseline_deberta_top1_accuracy_on_decided": baseline_correct / decided if decided else None,
        "route_counts": {key: counts[key] for key in ("A", "G", "H")},
        "route_breakdown": route_breakdown,
        "early_acceptances": sum(row["resolved_by"] == "agent1" for row in rows),
        "automatic_acceptance_share_among_decided": counts["A"] / decided if decided else None,
        "automatic_acceptance_correct_count": accepted_correct,
        "automatic_acceptance_accuracy_among_A": accepted_correct / counts["A"] if counts["A"] else None,
        "error_interception_rate_by_GH": gh_errors / baseline_errors if baseline_errors else None,
        "gh_error_rate": gh_errors / len(gh_rows) if gh_rows else None,
        "g_review_candidate_nonempty_count": len(g_nonempty),
        "g_review_candidate_hit_rate": (
            sum(item["expert_in_review_candidates"] for item in g_nonempty) / len(g_nonempty)
            if g_nonempty else None
        ),
        "g_error_review_candidate_hit_rate": (
            sum(item["expert_in_review_candidates"] for item in g_nonempty_errors) / len(g_nonempty_errors)
            if g_nonempty_errors else None
        ),
        "normalized_quote_backfill_count": sum(count_backfilled_quotes(traces[rid]) for rid in ids),
    }


def run(args, transport=None):
    paths = resolve_paths(args)
    dev_truth, test_truth = read_splits(paths["split"])
    development = read_predictions(paths["development"], dev_truth, development=True)
    testing = read_predictions(paths["testing"], test_truth, development=False)
    archive = read_case_archive(paths["archived_rules"], development)
    counts = historical_counts(development, dev_truth, paths["matrix"])
    calibration = fit_temperature_scaling(development, dev_truth, testing=testing)
    development = apply_calibration_and_candidates(development, calibration)
    testing = apply_calibration_and_candidates(
        testing, calibration, counts=counts,
        history_threshold=args.history_threshold,
        candidate_margin=args.candidate_margin,
        max_candidates=args.max_candidates,
        include_history_candidates=args.include_history_candidates,
    )
    codebook = read_codebook(paths["codebook"])
    prompts = {stage: (args.prompts_dir / f"{stage}.md").read_text(encoding="utf-8-sig") for stage in STAGES}
    excluded_ids = []
    if args.sample_mode == "remaining_blind":
        pilot, strata, excluded_ids = remaining_blind_split(
            test_truth, args.sample_fraction, args.seed, exclude_batches=args.exclude_pilot_batches,
        )
    else:
        pilot, strata = stratified_pilot(test_truth, args.sample_fraction, args.seed, batch=args.sample_batch)
    ids = pilot[:args.max_rows]
    reasoning_effort_by_stage = {
        "01_rule_check": args.reasoning_effort or args.rule_reasoning_effort,
        "02_preliminary_decision": args.reasoning_effort or args.preliminary_reasoning_effort,
        "03_retrieval_decision": args.reasoning_effort or args.retrieval_reasoning_effort,
    }
    request_settings = {
        "endpoint": args.endpoint,
        "model": args.model,
        "max_tokens": args.max_tokens,
        "temperature": args.temperature,
        "reasoning_effort_by_stage": reasoning_effort_by_stage,
        "run_tag": args.run_tag,
    }
    sources = {name: file_hash(paths[name]) for name in ("split", "development", "testing", "archived_rules", "codebook")}
    if paths["matrix"] is not None:
        sources["matrix"] = file_hash(paths["matrix"])
    cache_availability = {}
    for name in ("development_vectors", "test_vectors"):
        cache_availability[name] = all((paths[name] / member).is_file() for member in VECTOR_FILES)
        if cache_availability[name]:
            sources[name] = file_hash(paths[name] / "completed.json")
    manifest = {
        "source_sha256": sources,
        "prompt_sha256": {stage: text_hash(value) for stage, value in prompts.items()},
        "implementation_sha256": {name: file_hash(PROGRAM / name) for name in (
            "routing_inputs.py", "case_retrieval.py", "deepseek_triage.py", "run_triage.py",
        )},
        "request": request_settings,
        "calibration": calibration.summary_dict(),
        "sample_mode": args.sample_mode,
        "sample_fraction": args.sample_fraction,
        "sample_batch": args.sample_batch if args.sample_mode == "pilot" else None,
        "excluded_pilot_batches": args.exclude_pilot_batches if args.sample_mode == "remaining_blind" else 0,
        "seed": args.seed,
        "sample_record_ids": pilot,
        "requested_rows": len(ids),
        "history_retrieval_threshold": args.history_threshold,
        "candidate_margin": args.candidate_margin,
        "max_candidates": args.max_candidates,
        "include_history_candidates": args.include_history_candidates,
        "embedding_device": args.embedding_device,
        "embedding_batch_size": args.embedding_batch_size,
        "fallback_error_to_h": args.fallback_error_to_h,
        "mode": "prepare_only" if args.prepare_only else "mock" if transport is not None else "deepseek",
    }
    run_dir = paths["output"] / f'run_{digest_json(manifest)[:12]}'
    manifest.update({"paths": {name: str(path) if path is not None else None for name, path in paths.items()},
                     "confusion_matrix_order": {"rows": "OOF predicted label", "columns": "expert label"},
                     "confusion_counts": counts.tolist()})
    write_json(run_dir / "run_manifest.json", manifest)
    write_csv(run_dir / "pilot_sample.csv", [
        {"pilot_order": position, "record_id": rid, "text_sha256": testing[rid].text_sha256}
        for position, rid in enumerate(pilot, 1)
    ], ("pilot_order", "record_id", "text_sha256"))
    write_csv(run_dir / "pilot_strata.csv", strata, tuple(strata[0]))
    cand_counts = [len(testing[rid].evaluated_labels) for rid in pilot]
    summary = {
        "run_dir": str(run_dir), "mode": manifest["mode"],
        "sample_mode": args.sample_mode,
        "development_rows": len(development), "test_rows": len(testing),
        "pilot_rows": len(pilot), "requested_rows": len(ids),
        "sample_batch": args.sample_batch if args.sample_mode == "pilot" else None,
        "excluded_pilot_batches": args.exclude_pilot_batches if args.sample_mode == "remaining_blind" else 0,
        "excluded_pilot_rows": len(excluded_ids),
        "source_matrix": str(paths["matrix"]) if paths["matrix"] is not None else "joined development OOF",
        "embedding_caches_present": cache_availability,
        "calibration": calibration.summary_dict(),
        "request_settings": {
            "model": args.model,
            "temperature": args.temperature,
            "reasoning_effort_by_stage": reasoning_effort_by_stage,
        },
        "candidate_settings": {
            "candidate_margin": args.candidate_margin,
            "max_candidates": args.max_candidates,
            "history_threshold": args.history_threshold,
            "include_history_candidates": args.include_history_candidates,
            "pilot_mean_evaluated_labels": round(sum(cand_counts) / len(cand_counts), 3),
            "pilot_evaluated_label_count_dist": {str(k): v for k, v in sorted(Counter(cand_counts).items())},
        },
        "pilot_rows_with_a_high_history_direction": sum(
            any(pair["retrieve_directional_errors"] for pair in confusion_evidence(testing[rid], counts, args.history_threshold)["directional_pairs"])
            for rid in pilot
        ),
    }
    cal = calibration
    split_desc = (
        f"remaining blind ({len(pilot)} rows, excluded {len(excluded_ids)} from first {args.exclude_pilot_batches} batches)"
        if args.sample_mode == "remaining_blind"
        else f"pilot batch {args.sample_batch} ({len(pilot)} rows)"
    )
    print(f"Development {len(development)} | test {len(testing)} | {split_desc} | selected {len(ids)}", flush=True)
    print(
        f"Calibration ({'OOF Temperature Scaling' if cal.applied else 'Fallback raw'}): "
        f"T={cal.temperature:.4f} | NLL {cal.raw_nll:.4f} -> {cal.calibrated_nll:.4f} | "
        f"ECE {cal.raw_ece:.4f} -> {cal.calibrated_ece:.4f} | "
        f"margin>=0.999 {cal.raw_margin_ge_0999_share:.1%} -> {cal.calibrated_margin_ge_0999_share:.1%}",
        flush=True,
    )
    print(
        f"Pilot evaluated labels: mean={summary['candidate_settings']['pilot_mean_evaluated_labels']} "
        f"| dist={summary['candidate_settings']['pilot_evaluated_label_count_dist']} "
        f"| high-history rows={summary['pilot_rows_with_a_high_history_direction']}/{len(pilot)}",
        flush=True,
    )
    if not args.prepare_only:
        client = transport if transport is not None else DeepSeekClient(
            args.endpoint, args.model, args.timeout, args.attempts, args.max_tokens,
            temperature=args.temperature,
        )
        cache = paths["output"] / ("mock_checkpoints" if transport is not None else "checkpoints")
        engine = Triage(client, prompts, codebook, cache, request_settings, calibration=calibration)
        traces, retrieval_provenance = run_decisions(
            args, paths, ids, development, dev_truth, archive, testing, counts, engine,
        )
        summary.update(save_results(run_dir, ids, testing, test_truth, traces, calibration))
        summary["retrieval"] = retrieval_provenance
        write_json(run_dir / "summary.json", summary)
        summary["excel_exports"] = export_run_excel_reports(run_dir)
    write_json(run_dir / "summary.json", summary)
    return summary


def main():
    try:
        summary = run(arguments())
    except (APIConfigurationError, FileNotFoundError, ValueError) as error:
        print(f"Pilot could not proceed. {error}", file=sys.stderr)
        return 2
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 2 if summary.get("error_rows") else 0


if __name__ == "__main__":
    raise SystemExit(main())
