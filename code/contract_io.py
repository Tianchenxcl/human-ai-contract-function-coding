"""Parse real international construction contracts, FIDIC standard templates, and run DeBERTa inference."""

from __future__ import annotations

import gc
import re
from dataclasses import dataclass
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook

from routing_inputs import CLASSES, LABELS, Prediction, text_hash, write_csv


# Macro-function mapping matching the published Automation in Construction framework
MACRO_FUNCTION_BY_ID = {
    0: "Coordination",
    1: "Coordination",
    2: "Coordination",
    3: "Coordination",
    4: "Control",
    5: "Control",
    6: "Control",
    7: "Control",
    8: "Control",
    9: "Adaptation",
    10: "Adaptation",
}

MACRO_ORDER = ("Coordination", "Control", "Adaptation")

MACRO_ZH = {
    "Coordination": "协调功能",
    "Control": "控制功能",
    "Adaptation": "适应功能",
}

LABEL_ZH = {
    0: "客观说明 (Interpretations)",
    1: "任务描述 (Task descriptions)",
    2: "相互沟通 (Communication)",
    3: "明晰职权 (Positional power)",
    4: "权利分配 (Rights entitlement)",
    5: "义务划分 (Obligations)",
    6: "惩罚条款 (Penalties)",
    7: "限制行为 (Behavior restrictions)",
    8: "第三方裁决 (Adjudication)",
    9: "环境变化 (Environmental changes)",
    10: "任务变化 (Task changes)",
}

# Exact Chinese sub-category strings found in 通用合同条件编码结果/*.xlsx
ZH_SUBLABEL_TO_ID = {
    "客观说明": 0,
    "释义": 0,
    "任务描述": 1,
    "相互沟通": 2,
    "沟通": 2,
    "明晰职权": 3,
    "职位权力": 3,
    "权利分配": 4,
    "权利赋予": 4,
    "义务": 5,
    "义务划分": 5,
    "责任与义务": 5,
    "惩罚条款": 6,
    "违约与处罚": 6,
    "限制行为": 7,
    "行为限制": 7,
    "受第三方控制": 8,
    "第三方裁决": 8,
    "争议裁决": 8,
    "外生性": 9,
    "环境变化": 9,
    "内生性": 10,
    "任务变化": 10,
}

EN_LABEL_TO_ID = {name.lower(): idx for idx, name in enumerate(LABELS)}

# Canonical FIDIC 1999 & 2017 Chapter Titles
FIDIC_1999_SECTIONS = {
    1: "General Provisions",
    2: "The Employer",
    3: "The Engineer / Employer's Administration",
    4: "The Contractor",
    5: "Nominated Subcontractors / Design",
    6: "Staff and Labour",
    7: "Plant, Materials and Workmanship",
    8: "Commencement, Delays and Suspension",
    9: "Tests on Completion",
    10: "Employer's Taking Over",
    11: "Defects Liability",
    12: "Measurement & Evaluation / Tests after Completion",
    13: "Variations and Adjustments",
    14: "Contract Price and Payment",
    15: "Termination by Employer",
    16: "Suspension and Termination by Contractor",
    17: "Risk and Responsibility",
    18: "Insurance",
    19: "Force Majeure",
    20: "Claims, Disputes and Arbitration",
}

FIDIC_2017_SECTIONS = {
    1: "General Provisions",
    2: "The Employer",
    3: "The Engineer",
    4: "The Contractor",
    5: "Subcontracting",
    6: "Staff and Labour",
    7: "Plant, Materials and Workmanship",
    8: "Commencement, Delays and Suspension",
    9: "Tests on Completion",
    10: "Employer's Taking Over",
    11: "Defects after Taking Over",
    12: "Measurement and Valuation",
    13: "Variations and Adjustments",
    14: "Contract Price and Payment",
    15: "Termination by Employer",
    16: "Suspension and Termination by Contractor",
    17: "Care of the Works and Indemnities",
    18: "Exceptional Events",
    19: "Insurance",
    20: "Employer's and Contractor's Claims",
    21: "Disputes and Arbitration",
}


@dataclass(frozen=True)
class CaseSpec:
    case_id: str
    title_zh: str
    title_en: str
    fidic_edition: str  # "1999" or "2017"
    fidic_book: str     # "Red Book", "Yellow Book", "Silver Book"
    delivery_mode: str  # "DBB", "DB", "EPC"
    project_context: str
    real_rel_path: str       # relative to 专用合同条件合并
    standard_filename: str   # inside 通用合同条件编码结果
    max_section: int


# The 4 selected unseen real international engineering contract cases
CASE_REGISTRY = {
    "case1_99red_qatar_port": CaseSpec(
        case_id="case1_99red_qatar_port",
        title_zh="案例1：卡塔尔港口工程项目（FIDIC 1999 红皮书 / DBB）",
        title_en="Case 1: Qatar Port Project (FIDIC 1999 Red Book / DBB)",
        fidic_edition="1999",
        fidic_book="FIDIC 1999 Red Book",
        delivery_mode="DBB (Construction)",
        project_context="Large-scale maritime port infrastructure project in Qatar.",
        real_rel_path="real_contracts/case1_fidic1999_red.xlsx",
        standard_filename="standard_fidic1999_red.xlsx",
        max_section=20,
    ),
    "case2_99yellow_srilanka_db": CaseSpec(
        case_id="case2_99yellow_srilanka_db",
        title_zh="案例2：斯里兰卡港口与市政工程项目（FIDIC 1999 黄皮书 / DB）",
        title_en="Case 2: Sri Lanka Port and Municipal Project (FIDIC 1999 Yellow Book / DB)",
        fidic_edition="1999",
        fidic_book="FIDIC 1999 Yellow Book",
        delivery_mode="DB (Plant & Design-Build)",
        project_context="International Design-Build port and municipal infrastructure project in Sri Lanka.",
        real_rel_path="real_contracts/case2_fidic1999_yellow.xlsx",
        standard_filename="standard_fidic1999_yellow.xlsx",
        max_section=20,
    ),
    "case3_99silver_bot_power": CaseSpec(
        case_id="case3_99silver_bot_power",
        title_zh="案例3：国际项目融资电厂项目（FIDIC 1999 银皮书 / EPC）",
        title_en="Case 3: International Project-Financed Power Plant (FIDIC 1999 Silver Book / EPC)",
        fidic_edition="1999",
        fidic_book="FIDIC 1999 Silver Book",
        delivery_mode="EPC / Turnkey",
        project_context="Turnkey EPC power plant contract under international project financing.",
        real_rel_path="real_contracts/case3_fidic1999_silver.xlsx",
        standard_filename="standard_fidic1999_silver.xlsx",
        max_section=20,
    ),
    "case4_17red_peru_infra": CaseSpec(
        case_id="case4_17red_peru_infra",
        title_zh="案例4：秘鲁交通基础设施项目（FIDIC 2017 红皮书 / DBB）",
        title_en="Case 4: Peru Transport Infrastructure Project (FIDIC 2017 Red Book / DBB)",
        fidic_edition="2017",
        fidic_book="FIDIC 2017 Red Book",
        delivery_mode="DBB (Construction, 2017 Edition)",
        project_context="Large-scale transport infrastructure project in Peru adopting FIDIC 2017 Red Book.",
        real_rel_path="real_contracts/case4_fidic2017_red.xlsx",
        standard_filename="standard_fidic2017_red.xlsx",
        max_section=21,
    ),
}

DEFAULT_CASE_ORDER = tuple(CASE_REGISTRY.keys())


def normalize_clause_text(text: str) -> str:
    if not text:
        return ""
    return re.sub(r"[^a-z0-9]+", " ", str(text).lower()).strip()


def section_title(fidic_edition: str, sec_no: int) -> str:
    table = FIDIC_2017_SECTIONS if fidic_edition == "2017" else FIDIC_1999_SECTIONS
    if sec_no in table:
        return f"Section {sec_no}: {table[sec_no]}"
    if sec_no == 0:
        return "Section 0: Preamble / Unassigned"
    return f"Section {sec_no}: Additional Provisions"


def _detect_heading(text: str, max_section: int):
    """Detect whether a row is a FIDIC chapter/subclause heading rather than a substantive clause."""
    s = text.strip()
    # Pattern 1: Sub-clause heading like "1.1 Definitions", "14.2 Advance Payment", "20.1 Contractor's Claims"
    m = re.match(r"^(\d{1,2})\.(\d{1,2}(?:\.\d{1,2})?)\s*([A-Za-z].*)$", s)
    if m and len(s) < 95:
        ch = int(m.group(1))
        sub = f"{m.group(1)}.{m.group(2)}"
        rest = m.group(3).strip()
        # Distinguish headings from full sentences (headings usually don't end with period/semicolon or contain "means"/"shall")
        if 1 <= ch <= max_section and not re.search(r"\b(shall|means|must|may not|is entitled)\b", rest, re.I):
            if len(rest.split()) <= 14 and not rest.endswith((".", ";", ":")):
                return ch, sub, True
    # Pattern 2: Main chapter heading like "1 General Provisions", "4 The Contractor", "CLAUSE 14 ..."
    m2 = re.match(r"^(?:CLAUSE\s+|SECTION\s+)?(\d{1,2})[\.\s]+([A-Z][A-Za-z0-9 ,/&'\-\(\)]+)$", s)
    if m2 and len(s) < 75:
        ch = int(m2.group(1))
        rest = m2.group(2).strip()
        if 1 <= ch <= max_section and len(rest.split()) <= 10 and not re.search(r"\b(shall|means)\b", rest, re.I):
            return ch, str(ch), True
    # Pattern 3: Subclause number prefix inside a real clause (e.g. "1.1.1.1 'Contract' means...") -> update section/subclause, NOT a heading
    m3 = re.match(r"^(\d{1,2})\.(\d{1,2}(?:\.\d{1,2})*)\b", s)
    if m3:
        ch = int(m3.group(1))
        if 1 <= ch <= max_section:
            return ch, f"{m3.group(1)}.{m3.group(2)}", False
    return None, None, False


def _read_first_sheet_rows(xlsx_path: Path, max_cols: int = 6):
    wb = load_workbook(xlsx_path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        rows = []
        for raw in ws.iter_rows(max_col=max_cols, values_only=True):
            vals = ["" if v is None else str(v).strip() for v in raw]
            while len(vals) < max_cols:
                vals.append("")
            rows.append(vals)
        return rows
    finally:
        wb.close()


def _detect_text_column(rows, candidates=(0, 1)) -> int:
    totals = {}
    sample = rows[:60]
    for col in candidates:
        totals[col] = sum(len(r[col]) for r in sample if col < len(r))
    return max(totals, key=totals.get)


def parse_label_value(raw_value) -> int | None:
    """Parse an expert/template label from integer (0-10), English name, or Chinese sub-category."""
    if raw_value is None:
        return None
    s = str(raw_value).strip()
    if not s:
        return None
    # Numeric 0..10 (including "5.0")
    if re.fullmatch(r"\d+(?:\.0+)?", s):
        val = int(s.split(".", 1)[0])
        if val in CLASSES:
            return val
        return None
    # Leading digit prefix like "5 Obligations" or "5 - Obligations"
    m = re.match(r"^(\d{1,2})\s*[\-\.\:\s]", s)
    if m:
        val = int(m.group(1))
        if val in CLASSES:
            return val
    # Exact Chinese sub-label
    if s in ZH_SUBLABEL_TO_ID:
        return ZH_SUBLABEL_TO_ID[s]
    # Exact English label
    low = s.lower()
    if low in EN_LABEL_TO_ID:
        return EN_LABEL_TO_ID[low]
    # Fuzzy containment for bilingual strings like "义务划分 (Obligations)"
    for zh, idx in ZH_SUBLABEL_TO_ID.items():
        if zh in s:
            return idx
    for en, idx in EN_LABEL_TO_ID.items():
        if en in low:
            return idx
    return None


def parse_standard_template_xlsx(xlsx_path: Path, spec: CaseSpec) -> list[dict]:
    """Parse a human-coded standard FIDIC template Excel into clean labeled clause records with section tags."""
    rows = _read_first_sheet_rows(xlsx_path, max_cols=6)
    text_col = _detect_text_column(rows, candidates=(0, 1))
    # In 99 templates: col0=text, col1=major_zh, col2=sub_zh
    # In 17 templates: col0=index, col1=text, col2=major_zh, col3=sub_zh
    sub_col = 3 if text_col == 1 else 2

    cur_sec = 0
    cur_sub = ""
    records = []
    for row_idx, r in enumerate(rows, start=1):
        text = r[text_col].strip()
        raw_sub = r[sub_col].strip() if sub_col < len(r) else ""
        if not text:
            continue
        if text in {"试编码单位语句", "合同条款", "clause", "text"} or raw_sub in {"小类", "label"}:
            continue

        ch, sub, is_heading = _detect_heading(text, spec.max_section)
        if ch is not None:
            cur_sec = ch
            if sub:
                cur_sub = sub
        if is_heading:
            continue

        lbl = parse_label_value(raw_sub)
        if lbl is None:
            # Skip non-clause summary rows or blank-label headings
            continue

        if cur_sec == 0:
            cur_sec = 1
        records.append({
            "template_row": row_idx,
            "section_no": cur_sec,
            "section_title": section_title(spec.fidic_edition, cur_sec),
            "subclause_id": cur_sub,
            "clause_text": text,
            "norm_text": normalize_clause_text(text),
            "label_id": lbl,
            "label_name": LABELS[lbl],
            "macro_function": MACRO_FUNCTION_BY_ID[lbl],
        })

    if not records:
        raise ValueError(f"No labeled clauses parsed from standard template: {xlsx_path}")
    return records


def parse_real_contract_xlsx(xlsx_path: Path, spec: CaseSpec, standard_records: list[dict]) -> list[dict]:
    """Parse a merged real international contract (GC+PC) into clean clause units with section & diff tags."""
    rows = _read_first_sheet_rows(xlsx_path, max_cols=5)
    text_col = _detect_text_column(rows, candidates=(0, 1))
    std_norm_set = {rec["norm_text"] for rec in standard_records if len(rec["norm_text"]) >= 15}

    cur_sec = 0
    cur_sub = ""
    records = []
    clause_id = 0

    for row_idx, r in enumerate(rows, start=1):
        text = r[text_col].strip()
        if not text:
            continue
        if text in {"试编码单位语句", "合同条款", "clause", "text"}:
            continue

        ch, sub, is_heading = _detect_heading(text, spec.max_section)
        if ch is not None:
            cur_sec = ch
            if sub:
                cur_sub = sub
        if is_heading:
            continue

        # Filter out pure numbering artifacts / tiny non-clause fragments (<4 words)
        words = text.split()
        if len(words) < 4:
            continue

        if cur_sec == 0:
            cur_sec = 1

        clause_id += 1
        norm = normalize_clause_text(text)
        matches_std = (len(norm) >= 15 and norm in std_norm_set)
        records.append({
            "record_id": clause_id,  # 1-indexed sequential ID within this contract
            "source_row": row_idx,
            "section_no": cur_sec,
            "section_title": section_title(spec.fidic_edition, cur_sec),
            "subclause_id": cur_sub,
            "clause_text": text,
            "word_count": len(words),
            "text_sha256": text_hash(text),
            "norm_text": norm,
            "is_modified_from_standard": not matches_std,
        })

    if not records:
        raise ValueError(f"No substantive clauses parsed from real contract: {xlsx_path}")
    return records


def _softmax(logits: np.ndarray) -> np.ndarray:
    shifted = logits - np.max(logits, axis=1, keepdims=True)
    exp = np.exp(shifted)
    return exp / np.sum(exp, axis=1, keepdims=True)


def run_deberta_inference(
    clauses: list[dict],
    deberta_model_dir: Path,
    cache_csv: Path,
    device: str = "cuda:0",
    batch_size: int = 32,
    max_length: int = 256,
) -> dict[int, Prediction]:
    """Run (or load cached) DeBERTa-v3-base inference on a contract's clauses, returning Prediction objects."""
    cache_csv = Path(cache_csv)
    expected_ids = [c["record_id"] for c in clauses]
    expected_hashes = {c["record_id"]: c["text_sha256"] for c in clauses}

    if cache_csv.is_file():
        df = pd.read_csv(cache_csv)
        if (
            len(df) == len(clauses)
            and list(df["record_id"].astype(int)) == expected_ids
            and all(str(h) == expected_hashes[int(rid)] for rid, h in zip(df["record_id"], df["text_sha256"]))
        ):
            print(f"[DeBERTa] 复用本地缓存预测: {cache_csv} ({len(df)} 条)", flush=True)
            return _dataframe_to_predictions(df)

    import torch
    from transformers import AutoModelForSequenceClassification, DebertaV2Tokenizer

    model_dir = Path(deberta_model_dir)
    if not (model_dir / "config.json").is_file():
        raise FileNotFoundError(
            f"找不到已微调的 DeBERTa 模型目录: {model_dir}。"
            "请确认云端存在 /hy-tmp/数据+特征/router_test_feature_results/deberta_final_model，"
            "或在配置中填写 --deberta-model 指向正确的微调模型目录。"
        )

    dev = torch.device(device if (device.startswith("cuda") and torch.cuda.is_available()) else "cpu")
    print(f"[DeBERTa] 加载模型 {model_dir} -> {dev}，开始推理 {len(clauses)} 条条款...", flush=True)
    tokenizer = DebertaV2Tokenizer.from_pretrained(model_dir, local_files_only=True)
    model = AutoModelForSequenceClassification.from_pretrained(model_dir, local_files_only=True).to(dev).eval()

    texts = [c["clause_text"] for c in clauses]
    all_logits = []
    with torch.inference_mode():
        for start in range(0, len(texts), batch_size):
            batch_texts = texts[start : start + batch_size]
            enc = tokenizer(
                batch_texts,
                truncation=True,
                max_length=max_length,
                padding=True,
                return_tensors="pt",
            )
            enc = {k: v.to(dev) for k, v in enc.items()}
            out = model(**enc).logits.float().cpu().numpy()
            all_logits.append(out)

    del model
    gc.collect()
    if dev.type == "cuda":
        torch.cuda.empty_cache()

    logits = np.vstack(all_logits).astype(np.float64)
    if logits.shape != (len(clauses), len(CLASSES)) or not np.isfinite(logits).all():
        raise ValueError(f"DeBERTa 输出 logits 维度或数值异常: {logits.shape}")

    probs = _softmax(logits)
    order = np.argsort(-probs, axis=1, kind="stable")

    rows = []
    for idx, c in enumerate(clauses):
        t1 = int(order[idx, 0])
        t2 = int(order[idx, 1])
        p = probs[idx]
        cands = [int(k) for k in order[idx] if (p[t1] - p[k]) <= 0.15]
        if t2 not in cands:
            cands.append(t2)
        row = {
            "record_id": c["record_id"],
            "section_no": c["section_no"],
            "subclause_id": c["subclause_id"],
            "clause_text": c["clause_text"],
            "text_sha256": c["text_sha256"],
            "predicted_label": t1,
            "predicted_label_name": LABELS[t1],
            "second_label": t2,
            "second_label_name": LABELS[t2],
            "candidate_labels": ",".join(map(str, cands)),
        }
        for k in CLASSES:
            row[f"prob_{k}"] = round(float(p[k]), 10)
            row[f"logit_{k}"] = round(float(logits[idx, k]), 8)
        rows.append(row)

    columns = [
        "record_id", "section_no", "subclause_id", "clause_text", "text_sha256",
        "predicted_label", "predicted_label_name", "second_label", "second_label_name", "candidate_labels",
        *[f"prob_{k}" for k in CLASSES],
        *[f"logit_{k}" for k in CLASSES],
    ]
    write_csv(cache_csv, rows, columns)
    print(f"[DeBERTa] 推理完成并缓存至: {cache_csv}", flush=True)
    return _dataframe_to_predictions(pd.DataFrame(rows))


def _dataframe_to_predictions(df: pd.DataFrame) -> dict[int, Prediction]:
    out = {}
    for row in df.to_dict(orient="records"):
        rid = int(row["record_id"])
        text = str(row["clause_text"])
        probs = tuple(float(row[f"prob_{k}"]) for k in CLASSES)
        logits = tuple(float(row[f"logit_{k}"]) for k in CLASSES)
        t1 = int(row["predicted_label"])
        t2 = int(row["second_label"])
        cands = tuple(int(x) for x in str(row["candidate_labels"]).split(",") if x.strip())
        out[rid] = Prediction(
            record_id=rid,
            text=text,
            text_sha256=str(row["text_sha256"]),
            top1=t1,
            top2=t2,
            probabilities=probs,
            candidates=cands,
            logits=logits,
        )
    return out
