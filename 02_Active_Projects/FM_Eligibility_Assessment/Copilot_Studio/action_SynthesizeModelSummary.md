# Copilot Studio Action / Topic Spec: `SynthesizeModelSummary`

## Purpose
Invoked **once per run** in Power Automate **Flow 2** immediately after Loop 2A (`C1`–`C8`) succeeds. Synthesises the 8 validated `criterion_summary` objects and adverse event titles into the 6 Model Assessment Summary fields conforming to `schemas/schema_model_summary_output.json`, for deterministic insertion by `02b_PopulateModelSummary.osts`.

---

## 1. Input Variables

| Variable Name | Type | Required | Power Automate Binding |
| :--- | :--- | :--- | :--- |
| `assessmentMetadataJson` | `String` | Yes | Compact JSON object: `{ AssessmentID, OfficialModelName, ModelVersionSnapshot, Developer, AssessmentJurisdiction, RouteSpecificAssessment, AssessmentLevel }` |
| `eightCriterionSummariesJson` | `String` | Yes | `@{string(body('Select_CompactCriterionSummaries'))}` *(array of 8 compact objects containing ONLY `criterion_code`, `criterion`, `criterion_risk_profile`, `consolidated_finding`, `risk_implication`, `risk_rationale`, `recommended_restrictions`, `downstream_requirements`, `reassessment_trigger`, and `adverse_event_titles[]` — no raw web extracts)* |

---

## 2. Prompt Template (`SynthesizeModelSummary`)

```text
Synthesise the eight validated criterion summaries below into the six Model Assessment Summary fields for `Criterion Summary` (B25:B29, B33).

ASSESSMENT OBJECT
{{assessmentMetadataJson}}

EIGHT CRITERION SUMMARIES & ADVERSE EVENT TITLES (VALIDATED STAGE 1 INPUTS)
{{eightCriterionSummariesJson}}

STRICT GOVERNANCE RULES
1. Describe the eight criterion profiles separately and faithfully. Do NOT compute, imply, or invent an overall risk score, overall risk rating, aggregate risk level, risk count, or average.
2. NEVER use any prohibited term: "overall risk rating", "overall score", "aggregate risk", "approved", "endorsed", "cleared", "whitelisted".
3. Catalogue publication records the public-evidence assessment only; do not recommend approval or rejection.
4. Keep each field concise, factual, plain ASCII-friendly prose suitable for direct insertion into Excel cells (`B25:B29`, `B33`).
5. Return ONLY a single valid JSON object matching `schema_model_summary_output.json` with keys:
   - `assessment_summary`
   - `material_risk_areas`
   - `material_evidence_limitations`
   - `recommended_restrictions`
   - `downstream_verification_requirements`
   - `reassessment_triggers`
```

---

## 3. Output Binding & Grounding Settings

| Setting | Value |
| :--- | :--- |
| **Output Variable** | `modelSummaryJson` (`String` / Structured Object) |
| **Response Format / Schema** | Bind to `schemas/schema_model_summary_output.json` (Strict JSON mode) |
| **Web Search / Public Grounding** | **OFF** (Pure deterministic synthesis over the 8 validated Stage 1 JSON payloads only) |
| **Temperature** | `0.1` (low variance, faithful synthesis) |
