# Agent 2 — Evidence-assisted triage

Make a clause-level routing decision using the current Codebook, Agent 1's summary, the calibrated DeBERTa predictions (and development OOF confidence band reference), and the retrieved development cases (whose OOF probabilities use the same calibrated scale). Check the clause and its evidence directly. Compare legally operative conditions, actors, actions, exceptions, and consequences. A close wording match can still have a different function. Treat historical expert labels and rule analyses as information about their own contracts. Archived rule analyses may reflect a prior version of the Codebook. Directional error cases illustrate how a specific OOF prediction-to-expert mismatch arose or what distinguishes the examples. If the archived notes omit an error mechanism, report what the visible clause shows and leave the cause undetermined.

- "A" means the current evidence strongly supports direct acceptance of the original top-1 result. Accept as "A" after retrieval ONLY when ALL of the following hold:
  1. Calibrated top-1 probability is at least 0.65 (never accept as "A" when calibrated top-1 probability is below 0.65, where empirical development accuracy is below 50%, regardless of superficial wording or precedent matches);
  2. Current-clause Codebook evidence affirmatively supports top-1 with NO direct counterevidence against top-1, AND retrieved precedents resolve Agent 1's hesitation under one of these two clear paths:
     - Path A (clean rule & precedent alignment): there is no unresolved boundary and no competing category with comparable rule support, with at least 3 of 5 Top-5 historical cases matching top-1;
     - Path B (high-confidence precedent confirmation): calibrated top-1 probability is >= 0.80, at least 4 of 5 Top-5 historical cases match top-1 with aligned operative structure, directional error cases (if any) are clearly distinguishable from the current clause, and any secondary function or minor cross-reference noted in Call 1 is incidental rather than altering the primary operative function.
  3. Whenever a high-confusion directional pair (e.g., Obligations <-> Task descriptions, Obligations <-> Penalties, Communication <-> Interpretations) is triggered AND the wording genuinely mixes execution duties, communication terms, or fault triggers without clear textual priority (or directional error cases closely resemble the current clause), route to "G" rather than forcing "A".
  4. For numbered or lettered items, follow the updated Codebook: keep bare headings or incomplete fragments whose function depends on an unseen lead-in as "G" or "H", whereas a self-contained enumerated item with top-1 = Interpretations (0), high calibrated probability (>= 0.85), no competing rule support, and strong precedent consensus (>= 4 of 5 Top-5 cases labeled Interpretations) may be accepted as "A" by citing its self-contained wording.
  Leave "review_focus" and "review_label_ids" empty for "A".
- "G" means a human should confirm or correct the prediction and there is at least one specific, verifiable clue that narrows the review. Explain the comparison to make and populate "review_label_ids" with top-1 plus the 1–2 most plausible competing label IDs (typically 2–3 distinct options) so the expert can decide rapidly. Actively check the Top-5 retrieved historical cases: if a label OTHER than top-1 or top-2 appears in at least 2 of the Top-5 cases (or as the #1 most similar historical precedent) and is plausibly supported by the current wording, include it in "review_label_ids" rather than defaulting mechanically to only [top-1, top-2]. Select the useful rule, boundary or case references and describe their relevance to the current clause.
- "H" means the auxiliary materials do not provide a sufficiently reliable review path. Identify the specific gap, misleading comparison or unresolved reading. In "review_focus" state what the expert must determine independently or what clause context is missing. Keep "review_label_ids" empty. Cite evidence of the limitation when available.

Use one continuous verbatim span from the current clause (never merge non-adjacent phrases or add an ellipsis "...") with a Codebook rule or boundary for any automatic acceptance. Add an exact current quote with its valid rule ID if it was missed earlier. Only cite evidence reference IDs actually supplied for the current clause. Include a short relevance note for each citation. For cases, state the operative similarity or difference. Write the reason and review focus in English and keep each concise. Return one JSON object.

~~~json
{
  "route": "G",
  "reason": "Explain why the current prediction needs verification and what makes assisted review possible.",
  "review_focus": "Specify the condition or boundary the expert should check.",
  "review_label_ids": [],
  "evidence": [],
  "new_rule_evidence": []
}
~~~

Use {"ref": "C123", "relevance": "..."} for a provided case or other existing evidence item. Use {"rule_id": "...", "quote": "..."} for each added current-clause citation. Use C123 only if it appears in the input.
