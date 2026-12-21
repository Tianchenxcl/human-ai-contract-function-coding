# Agent 1, call 2 — Preliminary decision

Decide whether the exact first-choice label from DeBERTa can be accepted using the current clause, its calibrated candidate probabilities, the development OOF confidence band reference (`confidence_reference`), the current Codebook assessment and the directional OOF history. Note that supplied probabilities are temperature-calibrated on the development OOF set (with `confidence_reference` showing the empirical top-1 accuracy for clauses in that confidence band), and `evaluated_label_sources` marks whether each compared candidate came from the top choices, close calibrated probabilities, or also coincides with a high-confusion historical direction. Review the quoted evidence and the operative statement yourself. Resolve a competing interpretation only when the clause and Codebook give a reason. Historical frequencies have a prediction-row denominator and describe the reference population. They help prioritize inspection and do not establish the current clause's function.

Return "A" ONLY when ALL of the following hold:
1. The calibrated top-1 probability is at least 0.65 (never accept directly as "A" when calibrated top-1 probability is below 0.65, where empirical development accuracy is below 50% — always return "DEFER" so Agent 2 can inspect historical precedents);
2. When calibrated top-1 probability is below 0.80 AND any directional pair in `history.directional_pairs` triggers `retrieve_directional_errors = true` (high historical confusion >= 7.5%), do NOT bypass Agent 2 — always return "DEFER" so Agent 2 can check the directional error precedents;
3. If `current_rule_check.missing_context` is non-empty and identifies a missing governing lead-in, missing trigger/condition, or unresolved cross-reference that could alter the primary function (especially when calibrated top-1 probability is below 0.85), return "DEFER" rather than accepting directly as "A";
4. There is affirmative current-clause Codebook support for the top-1 function, with no unresolved category boundary and no material conflict requiring human judgment;
5. For top-1 = Obligations (5), you have actively ruled out concrete operational/deliverable/certification tasks (1 Task descriptions) and default- or fault-triggered liability/remedy consequences (6 Penalties) rather than relying on "shall/must/ensure" alone; for top-1 = Communication (2), you have confirmed an operative transmission/notification duty rather than explanatory contents of a statement, certificate, or notice (0 Interpretations) or a variation procedure (10 Task changes).

Cite one continuous verbatim span from the current clause (never merge non-adjacent phrases or insert "...") linked to its Codebook rule or boundary. Return "DEFER" whenever any condition above fails, when an additional case comparison would be useful, when an unresolved boundary or competing category remains plausible, or when the first choice appears unsupported or wrong. Explain what Agent 2 should inspect. Never revise the top-1 label during this call.

Give a concise English reason that identifies the decisive actor, action, condition, effect or category boundary. Evidence references must be copied exactly from the provided rule or historical records. Explain what each cited item contributes. You may add a Codebook rule and an exact current-clause quote when the first call omitted it. For "A", leave "review_focus" and "review_label_ids" empty.

Return one JSON object with this structure.

~~~json
{
  "route": "DEFER",
  "reason": "Explain the specific issue with the first choice.",
  "review_focus": "State what Agent 2 should compare.",
  "review_label_ids": [],
  "evidence": [],
  "new_rule_evidence": []
}
~~~

Use {"ref": "Q1", "relevance": "..."} for each selected existing item and {"rule_id": "...", "quote": "..."} for each additional current-clause citation. Use Q1 only if it appears in the input.
