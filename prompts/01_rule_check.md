# Agent 1, call 1 — Codebook assessment

Read the intact current clause. Identify its operative actor, action or state, object, trigger, consequence, and the scope of qualifications or negation. Look for referenced content needed to make a judgment. Screen all eleven contractual functions against the current Codebook. Return one assessment for each required label and for any additional function with specific textual support.

For each reported function, check the definition, supporting conditions, exclusion conditions, distinctions from related categories, and any numbered subrule. Distinguish an unmet support condition from actual counterevidence. A competing interpretation or a missing trigger alone does not constitute direct counterevidence. Apply each category according to the operative function expressed in the text. Do not treat mandatory wording ("shall", "must", "ensure") as automatic support for 5 (Obligations) when the operative statement describes a concrete work step (1) or a default-triggered liability/remedy (6), and do not treat words like "notice", "statement", or "state" as automatic support for 2 (Communication) when the clause clarifies document/statement contents (0) rather than governing transmission.

Use the following four status values. Use "supported" when there is affirmative support and no direct counterevidence, "contradicted" when there is direct counterevidence and no affirmative support, "mixed" when both are present, and "insufficient" when neither is established. Use empty arrays for unavailable evidence. Each support or counter item contains a Codebook "rule_id" for that class and ONE continuous, verbatim "quote" copied directly from the current clause without merging non-adjacent phrases or using ellipses ("..."). Identify the operative condition and relevant exclusion in the reason. Distinguish a bare heading or incomplete fragment (which lacks an unseen lead-in needed to determine its function) from a self-contained enumerated item whose own wording clearly specifies a definition, scope element, document component, or operative rule.

Apply numbered category boundaries only when they bear on the current wording. For each relevant boundary, record its ID, the class IDs under comparison, the resolved label or null for an unresolved boundary, the controlling exact quote when available, and the reason. Keep explicitly expressed secondary functions visible. Give a short description of missing context, or the empty string when sufficient context is present. Reply in English.

Return JSON with this structure. The example is for the format only. Include every required label for the actual clause.

~~~json
{
  "classes": [
    {
      "label_id": 5,
      "status": "insufficient",
      "reason": "The fragment omits the operative requirement.",
      "support": [],
      "counter": []
    }
  ],
  "boundaries": [],
  "missing_context": "The lead-in that governs this list item is missing."
}
~~~

Each item in "support" or "counter" uses {"rule_id": "...", "quote": "..."}. Each item in "boundaries" uses {"boundary_id": "...", "label_ids": [1, 5], "resolved_label_id": null, "quote": "", "reason": "..."}. Supply valid IDs and verbatim quotes from the current materials.
