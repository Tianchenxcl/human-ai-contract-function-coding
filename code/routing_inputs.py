"""Read the project's frozen coding outputs and prepare a blind pilot."""

import csv
import gzip
import hashlib
import json
import math
import os
import re
import tempfile
from collections import defaultdict
from dataclasses import dataclass, replace
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import numpy as np
from openpyxl import load_workbook


LABELS = (
    "Interpretations", "Task descriptions", "Communication", "Positional power",
    "Rights entitlement", "Obligations", "Penalties", "Behavior restrictions",
    "Adjudication", "Environmental changes", "Task changes",
)
CLASSES = tuple(range(len(LABELS)))
DEV_ROLES = {"fresh_fixed_epoch_development_oof", "reused_model_selection_oof"}
TEST_ROLES = {"heldout_full_development_refit"}
RULE_ID = re.compile(r"\bR(?:0[0-9]|10)_[A-Z][A-Z0-9_]*\b")
BOUNDARY_ID = re.compile(r"\bB(?:0[1-9]|1[0-6])\b")
CALIBRATED_CONFIDENCE_EDGES = (0.0, 0.50, 0.65, 0.75, 0.80, 0.85, 0.92, 1.000001)
RAW_MARGIN_EDGES = (0.0, 0.90, 0.99, 0.999, 0.9999, 0.99999, 1.000001)


def text_hash(text):
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def digest_json(value):
    return text_hash(json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":"), allow_nan=False))


def file_hash(path):
    with Path(path).open("rb") as stream:
        digest = hashlib.sha256()
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def read_json(path):
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def atomic_write(path, write, encoding="utf-8"):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile("w", encoding=encoding, newline="", dir=path.parent, delete=False) as stream:
        stage = Path(stream.name)
        try:
            write(stream)
        except BaseException:
            stream.close()
            stage.unlink(missing_ok=True)
            raise
    try:
        os.replace(stage, path)
    finally:
        stage.unlink(missing_ok=True)


def write_json(path, value):
    atomic_write(path, lambda stream: json.dump(value, stream, ensure_ascii=False, indent=2, allow_nan=False))


def write_csv(path, records, columns):
    def write(stream):
        writer = csv.DictWriter(stream, fieldnames=columns)
        writer.writeheader()
        writer.writerows(records)

    atomic_write(path, write, encoding="utf-8-sig")


def integer(value):
    if isinstance(value, bool) or value is None:
        raise ValueError(f"Expected an integer, got {type(value).__name__}")
    text = str(value).strip()
    if not re.fullmatch(r"-?\d+(?:\.0+)?", text):
        raise ValueError(f"Invalid integer field: {text!r}")
    return int(text.split(".", maxsplit=1)[0])


def label_id(value):
    result = integer(value)
    if result not in CLASSES:
        raise ValueError(f"Function label outside 0–10: {result}")
    return result


def named_label(code):
    return {"label_id": code, "label_name": LABELS[code]}


@dataclass(frozen=True)
class Unit:
    text: str
    expert_label: int


@dataclass(frozen=True)
class ConfidenceBand:
    metric: str
    low: float
    high: float
    label: str
    dev_count: int
    dev_share: float
    dev_accuracy: float

    def to_dict(self):
        return {
            "metric": self.metric,
            "band": self.label,
            "dev_oof_count": self.dev_count,
            "dev_oof_share": round(self.dev_share, 4),
            "dev_oof_accuracy": round(self.dev_accuracy, 4),
        }


@dataclass(frozen=True)
class CalibrationModel:
    applied: bool
    temperature: float
    source: str
    dev_rows: int
    raw_nll: float
    calibrated_nll: float
    raw_ece: float
    calibrated_ece: float
    raw_margin_ge_0999_share: float
    calibrated_margin_ge_0999_share: float
    confidence_bands: tuple

    def lookup_band(self, probabilities, top1, top2):
        value = probabilities[top1] if self.applied else probabilities[top1] - probabilities[top2]
        for band in self.confidence_bands:
            if band.low <= value < band.high:
                return band
        return self.confidence_bands[-1]

    def summary_dict(self):
        return {
            "applied": self.applied,
            "method": "oof_temperature_scaling" if self.applied else "raw_uncalibrated_fallback",
            "source": self.source,
            "temperature": round(self.temperature, 6),
            "dev_rows": self.dev_rows,
            "raw_nll": round(self.raw_nll, 6),
            "calibrated_nll": round(self.calibrated_nll, 6),
            "raw_ece": round(self.raw_ece, 6),
            "calibrated_ece": round(self.calibrated_ece, 6),
            "raw_margin_ge_0999_share": round(self.raw_margin_ge_0999_share, 4),
            "calibrated_margin_ge_0999_share": round(self.calibrated_margin_ge_0999_share, 4),
            "confidence_bands": [band.to_dict() for band in self.confidence_bands],
        }


@dataclass(frozen=True)
class Prediction:
    record_id: int
    text: str
    text_sha256: str
    top1: int
    top2: int
    probabilities: tuple
    candidates: tuple
    fold: int | None = None
    logits: tuple | None = None
    calibrated_probabilities: tuple | None = None
    evaluated_candidate_ids: tuple | None = None
    evaluated_candidate_sources: tuple = ()

    @property
    def active_probabilities(self):
        return self.calibrated_probabilities if self.calibrated_probabilities is not None else self.probabilities

    @property
    def evaluated_labels(self):
        if self.evaluated_candidate_ids is not None:
            return self.evaluated_candidate_ids
        return tuple(dict.fromkeys((self.top1, self.top2, *self.candidates)))

    def raw_model_evidence(self):
        probs = self.probabilities
        return {
            "top1": {**named_label(self.top1), "probability": probs[self.top1]},
            "top2": {**named_label(self.top2), "probability": probs[self.top2]},
            "probability_margin": probs[self.top1] - probs[self.top2],
            "frozen_candidate_label_ids": list(self.candidates),
            "all_probabilities": [{**named_label(code), "probability": probs[code]} for code in CLASSES],
        }

    def model_evidence(self, calibration=None):
        probs = self.active_probabilities
        evidence = {
            "probability_scale": "oof_temperature_calibrated" if (
                calibration is not None and calibration.applied and self.calibrated_probabilities is not None
            ) else "raw_uncalibrated",
            "top1": {**named_label(self.top1), "probability": round(probs[self.top1], 6)},
            "top2": {**named_label(self.top2), "probability": round(probs[self.top2], 6)},
            "probability_margin": round(probs[self.top1] - probs[self.top2], 6),
            "evaluated_label_ids": list(self.evaluated_labels),
            "all_probabilities": [
                {**named_label(code), "probability": round(probs[code], 6)} for code in CLASSES
            ],
        }
        if self.evaluated_candidate_sources:
            evidence["evaluated_label_sources"] = [
                {**named_label(code), "sources": list(sources)}
                for code, sources in self.evaluated_candidate_sources
            ]
        if calibration is not None:
            if calibration.applied:
                evidence["calibration_temperature"] = round(calibration.temperature, 4)
            band = calibration.lookup_band(probs, self.top1, self.top2)
            evidence["confidence_reference"] = {
                **band.to_dict(),
                "note": (
                    "Empirical DeBERTa top-1 accuracy on development OOF clauses in this confidence band; "
                    "use as a reliability anchor alongside rule and historical confusion evidence."
                ),
            }
        return evidence


def read_splits(path):
    def read_sheet(sheet):
        rows = sheet.iter_rows(values_only=True)
        header = next(rows)
        positions = {name: header.index(name) for name in ("record_id", "text", "master_final_label")}
        units = {}
        for row in rows:
            if all(value is None for value in row):
                continue
            rid = integer(row[positions["record_id"]])
            text = row[positions["text"]]
            gold = label_id(row[positions["master_final_label"]])
            if rid in units or not isinstance(text, str) or not text.strip():
                raise ValueError(f"{sheet.title}: duplicate ID or missing text for {rid}")
            units[rid] = Unit(text, gold)
        if not units:
            raise ValueError(f"Empty split: {sheet.title}")
        return units

    book = load_workbook(path, read_only=True, data_only=True)
    try:
        development, testing = (read_sheet(book[name]) for name in ("训练验证集", "测试集"))
    finally:
        book.close()
    if development.keys() & testing.keys():
        raise ValueError("Development and test record IDs overlap.")
    return development, testing


def read_predictions(path, units, development):
    roles = DEV_ROLES if development else TEST_ROLES
    expected_columns = {
        "record_id", "text", "text_sha256", "predicted_label", "second_label", "coding_prediction_role",
        *(f"prob_{code}" for code in CLASSES),
    }
    if development:
        expected_columns.add("base_fold")
    logit_columns = tuple(f"logit_{code}" for code in CLASSES)
    predictions = {}
    observed_roles = set()
    with Path(path).open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.DictReader(stream)
        fieldnames = set(reader.fieldnames or [])
        missing = expected_columns - fieldnames
        if missing:
            raise ValueError(f"{path}: missing columns {sorted(missing)}. Use the original full CSV export.")
        has_logits = set(logit_columns) <= fieldnames
        for row in reader:
            rid = integer(row["record_id"])
            if rid in predictions or rid not in units:
                raise ValueError(f"{path}: duplicate or out-of-split record {rid}")
            text = row["text"]
            sha = text_hash(text)
            if sha != row["text_sha256"] or text.strip() != units[rid].text.strip():
                raise ValueError(f"{path}: text does not match the split and saved hash for {rid}")
            observed_roles.add(row["coding_prediction_role"])
            top1, top2 = label_id(row["predicted_label"]), label_id(row["second_label"])
            probs = tuple(float(row[f"prob_{code}"]) for code in CLASSES)
            if any(not math.isfinite(p) or not 0 <= p <= 1 for p in probs) or not math.isclose(sum(probs), 1, abs_tol=1e-6):
                raise ValueError(f"{path}: invalid probabilities for {rid}")
            ranking = sorted(CLASSES, key=lambda code: -probs[code])
            if top1 == top2 or probs[top1] + 1e-8 < probs[ranking[0]] or probs[top2] + 1e-8 < probs[ranking[1]]:
                raise ValueError(f"{path}: saved top choices do not match the probabilities for {rid}")
            logits = None
            if has_logits:
                raw_logits = tuple(float(row[col]) for col in logit_columns)
                if any(not math.isfinite(v) for v in raw_logits):
                    raise ValueError(f"{path}: non-finite logits for {rid}")
                logits = raw_logits
            saved = row.get("candidate_labels")
            candidates = (
                tuple(label_id(value) for value in json.loads(saved)) if saved
                else tuple(code for code in ranking if probs[top1] - probs[code] <= 0.20 + 1e-12)
            )
            if not candidates or candidates[0] != top1 or len(set(candidates)) != len(candidates):
                raise ValueError(f"{path}: invalid frozen candidates for {rid}")
            fold = integer(row["base_fold"]) if development else None
            if development and fold not in range(1, 6):
                raise ValueError(f"{path}: invalid OOF validation fold for {rid}")
            predictions[rid] = Prediction(rid, text, sha, top1, top2, probs, candidates, fold, logits=logits)
    if predictions.keys() != units.keys() or len(observed_roles) != 1 or not observed_roles <= roles:
        raise ValueError(f"{path}: coverage or prediction role does not match the frozen split: {observed_roles}")
    if development and {item.fold for item in predictions.values()} != set(range(1, 6)):
        raise ValueError(f"{path}: expected all five original validation folds")
    return predictions


def softmax_matrix(logits, temperature=1.0):
    scaled = np.asarray(logits, dtype=np.float64) / float(temperature)
    shifted = scaled - np.max(scaled, axis=1, keepdims=True)
    exp_values = np.exp(shifted)
    return exp_values / np.sum(exp_values, axis=1, keepdims=True)


def expected_calibration_error(probs, labels, bins=15):
    confidences = np.max(probs, axis=1)
    predicted = np.argmax(probs, axis=1)
    correct = (predicted == labels).astype(np.float64)
    edges = np.linspace(0.0, 1.0, bins + 1)
    ece = 0.0
    total = len(labels)
    for idx in range(bins):
        lo, hi = edges[idx], edges[idx + 1]
        mask = (confidences >= lo) & (confidences <= hi if idx == bins - 1 else confidences < hi)
        count = int(mask.sum())
        if count:
            ece += (count / total) * abs(float(correct[mask].mean()) - float(confidences[mask].mean()))
    return float(ece)


def build_confidence_bands(values, correct, edges, metric_name):
    total = len(values)
    bands = []
    for idx in range(len(edges) - 1):
        lo, hi = edges[idx], edges[idx + 1]
        mask = (values >= lo) & (values < hi)
        count = int(mask.sum())
        if count == 0:
            continue
        hi_label = 1.0 if hi > 1.0 else hi
        if metric_name == "raw_probability_margin":
            label = f"[{lo:.5g}, {hi_label:.5g}]" if hi > 1.0 else f"[{lo:.5g}, {hi_label:.5g})"
        else:
            label = f"[{lo:.2f}, {hi_label:.2f}]" if hi > 1.0 else f"[{lo:.2f}, {hi_label:.2f})"
        bands.append(ConfidenceBand(
            metric=metric_name,
            low=float(lo),
            high=float(hi),
            label=label,
            dev_count=count,
            dev_share=count / total,
            dev_accuracy=float(correct[mask].mean()),
        ))
    return tuple(bands)


def fit_temperature_scaling(development, dev_truth, testing=None):
    rids = sorted(development)
    raw_probs = np.asarray([development[rid].probabilities for rid in rids], dtype=np.float64)
    labels = np.asarray([dev_truth[rid].expert_label for rid in rids], dtype=np.int64)
    top1 = np.asarray([development[rid].top1 for rid in rids], dtype=np.int64)
    top2 = np.asarray([development[rid].top2 for rid in rids], dtype=np.int64)
    correct = (top1 == labels).astype(np.float64)

    clipped_raw = np.clip(raw_probs[np.arange(len(rids)), labels], 1e-15, 1.0)
    raw_nll = float(-np.mean(np.log(clipped_raw)))
    raw_ece = expected_calibration_error(raw_probs, labels)
    raw_margins = raw_probs[np.arange(len(rids)), top1] - raw_probs[np.arange(len(rids)), top2]
    raw_sat = float(np.mean(raw_margins >= 0.999))

    dev_has_logits = all(development[rid].logits is not None for rid in rids)
    test_has_logits = True if testing is None else all(item.logits is not None for item in testing.values())
    if dev_has_logits and test_has_logits:
        logits = np.asarray([development[rid].logits for rid in rids], dtype=np.float64)
        source = "development_oof_logits"
    else:
        # Softmax is shift-invariant, so log(prob) is mathematically equivalent to logits up to a per-row constant.
        logits = np.log(np.clip(raw_probs, 1e-15, 1.0))
        source = "development_oof_log_probabilities"
    row_idx = np.arange(len(rids))
    target_logits = logits[row_idx, labels]

    def objective(beta):
        scaled = logits * beta
        shifted = scaled - np.max(scaled, axis=1, keepdims=True)
        exp_s = np.exp(shifted)
        sum_exp = np.sum(exp_s, axis=1, keepdims=True)
        probs = exp_s / sum_exp
        log_probs = shifted - np.log(sum_exp)
        nll = float(-np.mean(log_probs[row_idx, labels]))
        expected_z = np.sum(probs * logits, axis=1)
        grad = float(np.mean(expected_z - target_logits))
        hess = float(np.mean(np.sum(probs * (logits - expected_z[:, None]) ** 2, axis=1)))
        return nll, grad, hess

    beta = 1.0
    nll, grad, hess = objective(beta)
    for _ in range(60):
        if abs(grad) < 1e-10 or hess <= 1e-15:
            break
        step = grad / hess
        alpha = 1.0
        improved = False
        while alpha >= 1e-6:
            candidate = min(20.0, max(1e-4, beta - alpha * step))
            cand_nll, cand_grad, cand_hess = objective(candidate)
            if cand_nll <= nll - 1e-12:
                beta, nll, grad, hess = candidate, cand_nll, cand_grad, cand_hess
                improved = True
                break
            alpha *= 0.5
        if not improved:
            break

    temperature = 1.0 / beta
    cal_probs = softmax_matrix(logits, temperature)
    cal_ece = expected_calibration_error(cal_probs, labels)
    cal_margins = cal_probs[row_idx, top1] - cal_probs[row_idx, top2]
    cal_sat = float(np.mean(cal_margins >= 0.999))
    cal_top1 = cal_probs[row_idx, top1]
    bands = build_confidence_bands(cal_top1, correct, CALIBRATED_CONFIDENCE_EDGES, "calibrated_top1_probability")
    return CalibrationModel(
        applied=True,
        temperature=float(temperature),
        source=source,
        dev_rows=len(rids),
        raw_nll=raw_nll,
        calibrated_nll=nll,
        raw_ece=raw_ece,
        calibrated_ece=cal_ece,
        raw_margin_ge_0999_share=raw_sat,
        calibrated_margin_ge_0999_share=cal_sat,
        confidence_bands=bands,
    )


def apply_calibration_and_candidates(predictions, calibration, counts=None,
                                     history_threshold=0.075, candidate_margin=0.25, max_candidates=4,
                                     include_history_candidates=False):
    updated = {}
    for rid, pred in predictions.items():
        if calibration.applied:
            if calibration.source == "development_oof_logits" and pred.logits is not None:
                scores = np.asarray([pred.logits], dtype=np.float64)
            else:
                scores = np.log(np.clip(np.asarray([pred.probabilities], dtype=np.float64), 1e-15, 1.0))
            cal_probs = tuple(float(v) for v in softmax_matrix(scores, calibration.temperature)[0])
        else:
            cal_probs = pred.probabilities

        sources_by_code = {pred.top1: ["top1"], pred.top2: ["top2"]}
        ordered = [pred.top1, pred.top2]

        margin_rank = sorted(CLASSES, key=lambda code: -cal_probs[code])
        margin_extras = []
        for code in margin_rank:
            if code == pred.top1:
                continue
            if cal_probs[pred.top1] - cal_probs[code] <= candidate_margin + 1e-12:
                if code in sources_by_code:
                    sources_by_code[code].append("calibrated_margin")
                else:
                    margin_extras.append(code)

        history_set = set()
        history_extras = []
        if counts is not None:
            row = counts[pred.top1]
            denom = int(row.sum())
            if denom > 0:
                hist_pairs = [
                    (int(row[code]) / denom, code)
                    for code in CLASSES
                    if code != pred.top1 and int(row[code]) > 0 and (int(row[code]) / denom) >= history_threshold
                ]
                hist_pairs.sort(key=lambda item: (-item[0], item[1]))
                for _, code in hist_pairs:
                    history_set.add(code)
                    if code in sources_by_code:
                        sources_by_code[code].append("historical_confusion")
                    elif include_history_candidates:
                        history_extras.append(code)

        margin_set = set(margin_extras)
        if include_history_candidates:
            both = [code for code in margin_extras if code in history_set]
            margin_only = [code for code in margin_extras if code not in history_set]
            history_only = [code for code in history_extras if code not in margin_set]
            priority = [*both, *margin_only[:1], *history_only, *margin_only[1:]]
        else:
            priority = margin_extras

        for code in priority:
            if len(ordered) >= max_candidates:
                break
            ordered.append(code)
            tags = []
            if code in margin_set:
                tags.append("calibrated_margin")
            if code in history_set:
                tags.append("historical_confusion")
            sources_by_code[code] = tags

        updated[rid] = replace(
            pred,
            calibrated_probabilities=cal_probs,
            evaluated_candidate_ids=tuple(ordered),
            evaluated_candidate_sources=tuple((code, tuple(sources_by_code[code])) for code in ordered),
        )
    return updated


def stratified_pilot(units, fraction, seed, batch=1):
    if not 0 < fraction <= 1:
        raise ValueError("Sample fraction must be in (0, 1].")
    if batch < 1:
        raise ValueError("Sample batch must be a positive integer (>= 1).")
    groups = defaultdict(list)
    for rid in sorted(units):
        groups[units[rid].expert_label].append(rid)
    target = max(1, math.floor(len(units) * fraction + 0.5))
    desired = {code: len(ids) * fraction for code, ids in groups.items()}
    quota = {code: math.floor(count) for code, count in desired.items()}
    order = sorted(desired, key=lambda code: (quota[code] - desired[code], code))
    for code in order[:target - sum(quota.values())]:
        quota[code] += 1
    rng = np.random.default_rng(seed)
    used = set()
    ids = []
    for current in range(1, batch + 1):
        batch_ids = []
        for code in sorted(groups):
            available = [rid for rid in groups[code] if rid not in used]
            if len(available) < quota[code]:
                raise ValueError(
                    f"Not enough remaining rows in class {code} ({LABELS[code]}) for disjoint batch {current} "
                    f"at fraction {fraction} (need {quota[code]}, left {len(available)})."
                )
            chosen = rng.choice(available, quota[code], replace=False)
            batch_ids.extend(int(rid) for rid in chosen)
        rng.shuffle(batch_ids)
        used.update(batch_ids)
        ids = batch_ids
    strata = [
        {"label_id": code, "label_name": LABELS[code], "test_rows": len(groups[code]), "pilot_rows": quota[code]}
        for code in sorted(groups)
    ]
    return ids, strata


def remaining_blind_split(units, pilot_fraction, seed, exclude_batches=2):
    """Select all held-out test clauses NOT used in the first `exclude_batches` disjoint pilot batches."""
    if not 0 < pilot_fraction < 1:
        raise ValueError("Pilot fraction must be in (0, 1) when selecting the remaining blind split.")
    if exclude_batches < 1:
        raise ValueError("exclude_batches must be >= 1.")
    groups = defaultdict(list)
    for rid in sorted(units):
        groups[units[rid].expert_label].append(rid)
    target = max(1, math.floor(len(units) * pilot_fraction + 0.5))
    desired = {code: len(ids) * pilot_fraction for code, ids in groups.items()}
    quota = {code: math.floor(count) for code, count in desired.items()}
    order = sorted(desired, key=lambda code: (quota[code] - desired[code], code))
    for code in order[:target - sum(quota.values())]:
        quota[code] += 1

    rng = np.random.default_rng(seed)
    excluded = set()
    for current in range(1, exclude_batches + 1):
        batch_ids = []
        for code in sorted(groups):
            available = [rid for rid in groups[code] if rid not in excluded]
            if len(available) < quota[code]:
                raise ValueError(
                    f"Not enough rows in class {code} ({LABELS[code]}) to exclude batch {current}."
                )
            chosen = rng.choice(available, quota[code], replace=False)
            batch_ids.extend(int(rid) for rid in chosen)
        rng.shuffle(batch_ids)
        excluded.update(batch_ids)

    remaining_ids = []
    strata = []
    for code in sorted(groups):
        left = [int(rid) for rid in groups[code] if rid not in excluded]
        remaining_ids.extend(left)
        strata.append({
            "label_id": code,
            "label_name": LABELS[code],
            "test_rows": len(groups[code]),
            "excluded_pilot_rows": len(groups[code]) - len(left),
            "pilot_rows": len(left),
        })
    rng.shuffle(remaining_ids)
    return remaining_ids, strata, sorted(excluded)


def read_case_archive(path, development):
    cases = {}
    opener = gzip.open if Path(path).suffix == ".gz" else open
    with opener(path, "rt", encoding="utf-8-sig") as stream:
        for line in stream:
            if not line.strip():
                continue
            row = json.loads(line)
            rid = integer(row["record_id"])
            if rid in cases or rid not in development or row["text_sha256"] != development[rid].text_sha256:
                raise ValueError(f"{path}: duplicate, out-of-pool or misaligned archive row {rid}")
            if not isinstance(row.get("classes"), list) or not isinstance(row.get("boundaries"), list):
                raise ValueError(f"{path}: expected the detailed historical evidence export for {rid}")
            cases[rid] = row
    if cases.keys() != development.keys():
        raise ValueError(f"{path}: archive does not cover the complete development database")
    return cases


def historical_counts(development, expert, matrix_path=None):
    paired = np.zeros((len(LABELS), len(LABELS)), dtype=int)
    for rid, predicted in development.items():
        paired[predicted.top1, expert[rid].expert_label] += 1
    if matrix_path is None:
        return paired

    book = load_workbook(matrix_path, read_only=True, data_only=True)
    try:
        rows = list(book["历史混淆矩阵"].iter_rows(min_row=7, max_row=18, min_col=1, max_col=12, values_only=True))
    finally:
        book.close()
    if len(rows) != 12 or rows[0][0] != "模型首选":
        raise ValueError(f"{matrix_path}: cannot locate the original count matrix")
    headers = [str(value).split(maxsplit=1) for value in rows[0][1:]]
    row_labels = [str(row[0]).split(maxsplit=1) for row in rows[1:]]
    expected = [[str(code), LABELS[code]] for code in CLASSES]
    if headers != expected or row_labels != expected:
        raise ValueError(f"{matrix_path}: expected predicted rows and expert columns in LabelCodebook order")
    saved = np.asarray([[integer(value) for value in row[1:]] for row in rows[1:]], dtype=int)
    if not np.array_equal(saved, paired):
        raise ValueError(f"{matrix_path}: count matrix differs from the joined development OOF records")
    return saved


def confusion_evidence(prediction, counts, threshold):
    top1 = prediction.top1
    row = counts[top1]
    denominator = int(row.sum())
    pairs = []
    for other in prediction.evaluated_labels[1:]:
        count = int(row[other])
        rate = count / denominator if denominator else None
        pairs.append({
            "ref": f"H{top1}_{other}",
            "predicted_label": named_label(top1),
            "expert_alternative": named_label(other),
            "count": count,
            "row_denominator": denominator,
            "rate": rate,
            "retrieve_directional_errors": count > 0 and rate is not None and rate >= threshold,
        })
    return {
        "definition": "OOF frequency of an expert label conditional on the model's top-1 prediction",
        "predicted_row_total": denominator,
        "predicted_row_error_rate": (denominator - int(row[top1])) / denominator if denominator else None,
        "directional_pairs": pairs,
    }


@dataclass(frozen=True)
class Codebook:
    text: str
    rules: frozenset
    boundaries: frozenset


def read_codebook(path):
    word = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    with ZipFile(path) as archive:
        body = ET.fromstring(archive.read("word/document.xml")).find(word + "body")
    paragraphs = []
    for element in body.iter(word + "p"):
        content = "".join(
            node.text or "" if node.tag == word + "t" else "\t" if node.tag == word + "tab" else "\n"
            for node in element.iter() if node.tag in {word + "t", word + "tab", word + "br"}
        )
        if content.strip():
            paragraphs.append(content)
    text = "\n".join(paragraphs)
    rules = frozenset(RULE_ID.findall(text))
    boundaries = frozenset(BOUNDARY_ID.findall(text))
    if "General Rules" not in paragraphs or not rules or not boundaries:
        raise ValueError(f"{path}: expected the contract function codebook with general rules, rule IDs and boundaries")
    return Codebook(text, rules, boundaries)
