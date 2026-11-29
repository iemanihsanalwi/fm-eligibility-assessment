# Copilot Studio Action / Topic Spec: `RunCriterionResearch`

## Purpose
Executes public-evidence web research for **one criterion at a time** (`C1`–`C8`) inside Power Automate **Flow 2 — Loop 2A** (`concurrency = 2..3`), returning a strict Draft-07 JSON payload conforming to `schemas/schema_criterion_research_output.json`.

---

## 1. Input Variables

| Variable Name | Type | Required | Power Automate WDL Binding (from `FM_Assessment_Intake_Runs` + `criterion_questions_lookup.json`) |
| :--- | :--- | :--- | :--- |
| `assessmentId` | `String` | Yes | `@{triggerOutputs()?['body/AssessmentID']}` |
| `officialModelName` | `String` | Yes | `@{triggerOutputs()?['body/OfficialModelName']}` |
| `modelVersionSnapshot` | `String` | Yes | `@{triggerOutputs()?['body/ModelVersionSnapshot']}` |
| `modelReleaseDate` | `String` | No | `@{coalesce(triggerOutputs()?['body/ModelReleaseDate'], 'Not stated in intake')}` |
| `developer` | `String` | Yes | `@{triggerOutputs()?['body/Developer']}` |
| `modelAvailabilityType` | `String` | Yes | `@{triggerOutputs()?['body/ModelAvailabilityType/Value']}` |
| `assessmentJurisdiction` | `String` | Yes | `@{triggerOutputs()?['body/AssessmentJurisdiction']}` |
| `routeSpecificAssessment` | `String` | Yes | `@{coalesce(triggerOutputs()?['body/RouteSpecificAssessment/Value'], 'No')}` |
| `deliveryRoute` | `String` | No | `@{if(equals(triggerOutputs()?['body/RouteSpecificAssessment/Value'], 'Yes'), coalesce(triggerOutputs()?['body/DeliveryRoute/Value'], ''), '')}` |
| `serviceProviderDistributor` | `String` | No | `@{if(equals(triggerOutputs()?['body/RouteSpecificAssessment/Value'], 'Yes'), coalesce(triggerOutputs()?['body/ServiceProviderDistributor'], ''), '')}` |
| `serviceName` | `String` | No | `@{if(equals(triggerOutputs()?['body/RouteSpecificAssessment/Value'], 'Yes'), coalesce(triggerOutputs()?['body/ServiceName'], ''), '')}` |
| `publicServiceTier` | `String` | No | `@{if(equals(triggerOutputs()?['body/RouteSpecificAssessment/Value'], 'Yes'), coalesce(triggerOutputs()?['body/PublicServiceTier'], ''), '')}` |
| `publicConfigOptions` | `String` | No | `@{if(equals(triggerOutputs()?['body/RouteSpecificAssessment/Value'], 'Yes'), coalesce(triggerOutputs()?['body/PublicConfigOptions'], ''), '')}` |
| `routeSpecificLimitation` | `String` | No | `@{if(equals(triggerOutputs()?['body/RouteSpecificAssessment/Value'], 'Yes'), coalesce(triggerOutputs()?['body/RouteSpecificLimitation'], ''), '')}` |
| `criterionCode` | `String` | Yes | `@{item()?['criterion_code']}` |
| `criterionName` | `String` | Yes | `@{item()?['criterion_name']}` |
| `criterionQuestionsJson` | `String` | Yes | `@{string(item()?['questions'])}` |
| `onboardingCatalogJson` | `String` | Yes | `@{string(outputs('Compose_CriterionLookup')?['onboarding_requirements'])}` |
| `researchDateIso` | `String` | Yes | `@{utcNow('yyyy-MM-dd')}` |

---

## 2. Prompt Template (`RunCriterionResearch`)

```text
Execute public-evidence research ONLY for Criterion {{criterionCode}} ({{criterionName}}) for the single assessment object below.

ASSESSMENT OBJECT (READ-ONLY — DO NOT ALTER OR BROADEN)
- assessment_id: {{assessmentId}}
- official_model_name: {{officialModelName}}
- model_version_snapshot: {{modelVersionSnapshot}}
- model_release_date: {{modelReleaseDate}}
- developer: {{developer}}
- model_availability_type: {{modelAvailabilityType}}
- assessment_jurisdiction: {{assessmentJurisdiction}}
- route_specific_assessment: {{routeSpecificAssessment}}
- delivery_route: {{deliveryRoute}}
- service_provider_distributor: {{serviceProviderDistributor}}
- service_name: {{serviceName}}
- public_service_tier: {{publicServiceTier}}
- public_config_options: {{publicConfigOptions}}
- route_specific_limitation: {{routeSpecificLimitation}}
- research_date: {{researchDateIso}}

QUESTIONS TO RESEARCH (COVER ALL VERBATIM)
{{criterionQuestionsJson}}

VALID ONBOARDING REQUIREMENT IDS (MAP DEFERRED MATTERS ONLY TO THESE IDS)
{{onboardingCatalogJson}}

EXECUTION RULES
1. Search public web sources only, prioritising official legal terms, model/system cards, technical reports, API docs, trust centres, status pages, regulator/court records, and independent evaluations.
2. Check exact-model applicability for every source. If `route_specific_assessment` is "No", mark route-only questions (e.g., C3-Q01..Q04, C5-Q02, C7-Q01) as `evidence_availability = "Not applicable"`, `question_outcome = "Not applicable"`, and state the model-level scope boundary in `evidence_finding`.
3. Prefix all source IDs as `EV-{{criterionCode}}-001`, `EV-{{criterionCode}}-002`, etc., and adverse event IDs as `AE-{{criterionCode}}-001`, etc.
4. Use exact enum values from `schema_criterion_research_output.json`. Dates must be `YYYY-MM-DD` (or `null` if unknown for `publication_date`, `event_date`, `discovery_date`).
5. Ensure `adverse_evidence_identified = "Yes"` iff `question_outcome = "Adverse evidence identified"`.
6. Assign `criterion_risk_profile` by structured 10-factor judgement (never mechanically from question counts) and write a complete `risk_rationale` citing `EV-{{criterionCode}}-...` IDs.
7. Return ONLY the valid JSON object matching `schema_criterion_research_output.json` with zero markdown fences or surrounding text.
```

---

## 3. Output Binding & Grounding Settings

| Setting | Value |
| :--- | :--- |
| **Output Variable** | `criterionPayloadJson` (`String` / Structured Object) |
| **Response Format / Schema** | Bind to `schemas/schema_criterion_research_output.json` (Strict JSON mode) |
| **Web Search / Public Grounding** | **ON** (Public web only; SharePoint/OneDrive/Graph grounding **OFF**) |
| **Paywall / Blocked Source Fallback** | Record URL + access failure in `evidence_register[]` (`access_status = "Search-result snippet"` or `"Unresolved claim"`, `evidence_status = "Pending review"`), populate `evidence_limitation`, set `question_outcome = "Insufficient public basis"` or `"Supported with limitation"`, and list gap in `completeness_check.open_gaps`. Never fabricate or guess blocked content. |
