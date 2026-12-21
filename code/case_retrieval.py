"""Find cases in the frozen development pool using the original MPNet space."""

from pathlib import Path

import numpy as np

from routing_inputs import file_hash, integer, named_label, read_json


MPNET_LENGTH = 384
VECTOR_FILES = ("stage_manifest.json", "completed.json", "vectors.npy")


def read_vectors(directory, predictions, selected_ids):
    directory = Path(directory)
    manifest, completed, vectors = (directory / name for name in VECTOR_FILES)
    if not all(path.is_file() for path in (manifest, completed, vectors)):
        raise FileNotFoundError(f"MPNet cache at {directory} needs {', '.join(VECTOR_FILES)}")
    policy = read_json(manifest)["details"]
    ids = [integer(value) for value in policy["ids"]]
    if len(ids) != len(predictions) or set(ids) != predictions.keys():
        raise ValueError(f"{directory}: vector IDs do not match the prediction split")
    if policy["texts"] != [predictions[rid].text_sha256 for rid in ids]:
        raise ValueError(f"{directory}: MPNet text hashes do not match the prediction split")
    if policy.get("max_length") != MPNET_LENGTH or policy.get("long_policy") != "chunk_weighted_normalized_mean":
        raise ValueError(f"{directory}: expected the original 384-token MPNet window policy")
    saved_hash = read_json(completed)["sha256"]
    if file_hash(vectors) != saved_hash:
        raise ValueError(f"{directory}: vectors.npy differs from completed.json")
    matrix = np.load(vectors, mmap_mode="r", allow_pickle=False)
    # The original cache can append 11 category-definition vectors after the clauses.
    expected_rows = len(ids) + len(policy.get("definitions", []))
    if matrix.shape != (expected_rows, 768):
        raise ValueError(f"{directory}: invalid vector shape {matrix.shape}")
    positions = {rid: i for i, rid in enumerate(ids)}
    selected = np.asarray(matrix[[positions[rid] for rid in selected_ids]], dtype=np.float32)
    if not np.isfinite(selected).all() or not np.allclose(np.linalg.norm(selected, axis=1), 1, atol=1e-3):
        raise ValueError(f"{directory}: non-finite or non-normalized MPNet vectors")
    return selected, policy["model"], saved_hash


def encode_queries(texts, model_dir, expected_model, device, batch_size):
    import torch
    import torch.nn.functional as F
    from transformers import AutoModel, AutoTokenizer

    model_dir = Path(model_dir)
    if not (model_dir / "config.json").is_file():
        raise FileNotFoundError(f"Upload the original test MPNet cache or the local model at {model_dir}")
    for name, digest in expected_model.items():
        file = model_dir / name
        if not file.is_file() or file_hash(file) != digest:
            raise ValueError(f"{file}: differs from the model used to create the development embeddings")
    device = torch.device(device)
    if device.type == "cuda" and not torch.cuda.is_available():
        raise RuntimeError("CUDA is unavailable. Reuse the test cache or select --embedding-device cpu.")
    tokenizer = AutoTokenizer.from_pretrained(model_dir, local_files_only=True)
    model = AutoModel.from_pretrained(model_dir, local_files_only=True).to(device).eval()
    if model.config.model_type != "mpnet" or model.config.hidden_size != 768:
        raise ValueError("Expected the original all-mpnet-base-v2 model")

    window_size = MPNET_LENGTH - tokenizer.num_special_tokens_to_add(pair=False)
    windows, owners, weights = [], [], []
    for owner, text in enumerate(texts):
        tokens = tokenizer.encode(text, add_special_tokens=False, truncation=False, verbose=False)
        if not tokens:
            raise ValueError("A deferred clause has no MPNet content tokens")
        for start in range(0, len(tokens), window_size):
            chunk = tokens[start:start + window_size]
            windows.append(tokenizer.prepare_for_model(chunk, add_special_tokens=True, truncation=False,
                                                       return_attention_mask=True, verbose=False))
            owners.append(owner)
            weights.append(len(chunk))

    sums = np.zeros((len(texts), 768), dtype=np.float64)
    totals = np.asarray(np.bincount(owners, weights=weights, minlength=len(texts)))
    with torch.inference_mode():
        for start in range(0, len(windows), batch_size):
            end = start + batch_size
            batch = tokenizer.pad(windows[start:end], padding=True, return_tensors="pt")
            batch = {name: values.to(device) for name, values in batch.items()}
            states = model(**batch).last_hidden_state.float()
            mask = batch["attention_mask"].unsqueeze(-1).to(states.dtype)
            pooled = (states * mask).sum(1) / mask.sum(1).clamp_min(1)
            vectors = F.normalize(pooled, p=2, dim=1).cpu().numpy()
            np.add.at(sums, owners[start:end], vectors * np.asarray(weights[start:end])[:, None])
    average = sums / totals[:, None]
    norms = np.linalg.norm(average, axis=1, keepdims=True)
    if not np.isfinite(average).all() or (norms <= 0).any():
        raise ValueError("Invalid MPNet query encoding")
    return np.asarray(average / norms, dtype=np.float32)


def historical_rule_notes(record, prediction, expert):
    state = record.get("llm_check_state")
    summary = {"source": "archived development DeepSeek rule check", "archived_check_state": state,
               "classes": [], "boundaries": []}
    if state not in {"valid", "locally_repaired"}:
        return summary

    def verified_quotes(evidence):
        quotes = []
        for entry in evidence:
            quote = entry.get("quote")
            start, end = entry.get("start"), entry.get("end")
            if isinstance(quote, str) and quote and isinstance(start, int) and isinstance(end, int):
                if 0 <= start < end <= len(prediction.text) and prediction.text[start:end] == quote:
                    quotes.append(quote)
        return quotes

    relevant = {prediction.top1, expert}
    for item in record["classes"]:
        if item["label_id"] in relevant:
            summary["classes"].append({
                **named_label(item["label_id"]),
                "status": item["status"],
                "historical_rule_ids": item["rule_ids"],
                "support_quotes": verified_quotes(item["support_evidence"]),
                "counter_quotes": verified_quotes(item["counter_evidence"]),
                "reason": item["reason"],
            })
    for item in record["boundaries"]:
        if item["considered_labels"] and set(item["considered_labels"]) <= relevant:
            summary["boundaries"].append({
                "historical_boundary_id": item["boundary_id"], "decision": item["decision"],
                "reason": item["reason"], "quotes": verified_quotes(item["evidence"]),
            })
    return summary


def retrieve_cases(development, developer_truth, archive, testing, deferred, histories,
                   development_cache, test_cache, model_dir, device, batch_size):
    reference_ids = sorted(development)
    matrix, reference_model, reference_hash = read_vectors(development_cache, development, reference_ids)
    test_source = None
    if test_cache is not None and all((test_cache / name).is_file() for name in VECTOR_FILES):
        queries, query_model, test_source = read_vectors(test_cache, testing, deferred)
        if query_model != reference_model:
            raise ValueError("Test and development vectors use different MPNet weights or tokenizer.")
    else:
        queries = encode_queries([testing[rid].text for rid in deferred], model_dir, reference_model, device, batch_size)

    predicted = np.asarray([development[rid].top1 for rid in reference_ids])
    expert = np.asarray([developer_truth[rid].expert_label for rid in reference_ids])
    result = {}
    for rid, query in zip(deferred, queries):
        similarities = matrix @ query
        ranking = np.argsort(-similarities, kind="stable")
        general = ranking[:5]
        high_pairs = [pair for pair in histories[rid]["directional_pairs"] if pair["retrieve_directional_errors"]]
        alternatives = [pair["expert_alternative"]["label_id"] for pair in high_pairs]
        candidates = (predicted == testing[rid].top1) & np.isin(expert, alternatives)
        errors = ranking[candidates[ranking]][:2]
        error_positions = set(map(int, errors))
        cases = []
        for pos in dict.fromkeys(map(int, [*general, *errors])):
            historical_id = reference_ids[pos]
            item = development[historical_id]
            known_label = int(expert[pos])
            probs = item.active_probabilities
            historical = {
                "ref": f"C{historical_id}",
                "record_id": historical_id,
                "clause": item.text,
                "cosine_similarity": float(np.clip(similarities[pos], -1, 1)),
                "oof_fold": item.fold,
                "oof_top1": {**named_label(item.top1), "probability": round(probs[item.top1], 6)},
                "oof_top2": {**named_label(item.top2), "probability": round(probs[item.top2], 6)},
                "historical_expert_label": named_label(known_label),
                "rule_analysis": historical_rule_notes(archive[historical_id], item, known_label),
            }
            if pos in error_positions:
                historical["oof_probabilities_in_label_order_0_to_10"] = [round(p, 6) for p in probs]
                historical["matched_direction"] = f"H{item.top1}_{known_label}"
            cases.append(historical)
        result[rid] = {
            "top5_similar_refs": [f"C{reference_ids[pos]}" for pos in general],
            "top2_directional_error_refs": [f"C{reference_ids[pos]}" for pos in errors],
            "triggered_directions": [pair["ref"] for pair in high_pairs],
            "reference_cases": cases,
        }
    return result, {"development_vectors_sha256": reference_hash, "test_vectors_sha256": test_source,
                    "query_source": "cached_test_mpnet" if test_source else "local_mpnet_inference"}
