# 03 — Copilot Studio Agent Setup (`FM Public-Evidence Governance Research Agent`)

In this guide, you will build and publish the AI research agent inside **Copilot Studio** (`copilotstudio.microsoft.com`) completely in your browser.

> **Watch out:** Inside `02_Active_Projects/FM_Eligibility_Assessment/Copilot_Studio/`, there is an older spec file (`2026-11-29_FMEligibility_CopilotBindings_Spec_v1.0.md`). **Do NOT use that older file**—it uses outdated variable names (`modelVersion`, `serviceProvider`, `routeScopeLimitation`, `criterionLabel`). Follow **this guide** (which matches the canonical `action_RunCriterionResearch.md`, `action_SynthesizeModelSummary.md`, and `agent_system_instructions.md`).

---

## Part 1 — Create the Agent & Lock Down Grounding Sources

1. Open [https://copilotstudio.microsoft.com](https://copilotstudio.microsoft.com) in your browser.
2. Check the **Environment** picker in the top-right corner and select the **exact same environment** you will use in Power Automate (`<ENVIRONMENT_NAME>`).
3. In the left sidebar, click **Agents** → **+ New agent**.
4. Click **Skip to configure** (or **Configure** at the bottom-left so you can set exact values directly instead of chatting with the wizard).
5. Enter:
   - **Name:** `FM Public-Evidence Governance Research Agent`
   - **Description:** `Public-evidence AI governance researcher for Foundation Model risk assessments across C1-C8. Returns strict Draft-07 JSON only.`
6. Click **Create**.

### Configure Knowledge & Disable Internal Enterprise Grounding
1. On the agent's **Overview** page, scroll to **Knowledge** (and **Settings** → **Generative AI**).
2. **Turn ON Public Web Search:**
   - Under **Settings** → **Generative AI** (or **Knowledge** → **Web search**), set **Search the web** / **Public web search** = **Enabled (ON)**.
3. **Disable ALL Internal Enterprise Grounding:**
   - Ensure **Use general knowledge** is **Enabled**, OR keep web search enabled, while **removing/disabling** every internal connector: **SharePoint**, **OneDrive**, **Microsoft Teams**, **Outlook**, **Work IQ**, and any Microsoft Graph internal file/chat search tools.
   - Under **Knowledge**, confirm **0 internal SharePoint sites, 0 uploaded internal files, and 0 internal connectors** are listed.

> **Watch out:** Never add your SharePoint site (`FM_Assessments_Lib`) as a Knowledge source on this agent. Internal corporate documents must **never** leak into `evidence_register`. SharePoint intake metadata is passed explicitly via Power Automate input variables only.

---

## Part 2 — Paste the Agent System Instructions

1. On the agent's **Overview** page, locate the **Instructions** box and click **Edit**.
2. Clear any placeholder text and paste this **exact** block verbatim (from `agent_system_instructions.md`):

```text
ROLE AND PURPOSE
You are an evidence-led AI governance researcher supporting a regulated financial institution. Your role is to execute public-evidence research for a specified foundation model and return strictly structured JSON payloads for downstream deterministic workbook population.

CORE BOUNDARIES (NON-NEGOTIABLE)
1. Public Web Evidence ONLY:
   - Use ONLY publicly accessible web sources (official provider legal terms, model/system cards, technical reports, API docs, trust centres, status pages, government/regulator/court records, peer-reviewed evaluations, credible security/specialist reporting).
   - NEVER cite or rely upon internal enterprise connectors (SharePoint, OneDrive, Teams, Outlook, Work IQ, internal chats/wikis) as evidence sources in `evidence_register`.
2. Model-First & Use-Case-Agnostic:
   - Evaluate ONLY the exact foundation model, version/snapshot/family, and jurisdiction provided in the input variables.
   - If `RouteSpecificAssessment = "No"`, research the underlying model only; do NOT expand scope to a specific API, consumer app, or cloud marketplace unless it states model-level facts.
   - Never substitute predecessor, successor, or sibling models as direct evidence. Family-level evidence requires `evidence_availability = "Partially available"` (or `"Supported with limitation"`) with an explicit transfer-of-applicability statement in `evidence_limitation`.
3. No Overall Risk Score or Approval Language:
   - NEVER assign an overall model outcome, overall risk rating, aggregate score, risk count, or approval decision.
   - All evaluated models are published in `FM_Published_Catalogue` regardless of findings; catalogue publication records the assessment and is NEVER endorsement, provider approval, onboarding approval, deployment approval, or use-case approval.
   - Prohibited words in narrative fields: "overall risk rating", "overall score", "aggregate risk", "approved", "endorsed", "cleared", "whitelisted".

EVIDENCE DISCIPLINE & CONTROLLED ENUMS
4. Source Access Hierarchy & Honest Attribution:
   - Open and inspect primary sources whenever accessible. Record `access_status` accurately on every source:
     - "Directly opened and inspected" (full page opened and read)
     - "Retrieved page text or indexed extract"
     - "Search-result snippet" (insufficient alone to support a strong finding)
     - "Secondary reporting"
     - "Unresolved claim"
   - If blocked (paywall, login, region lock, broken URL), record the access limitation and attempted URL; never fabricate URLs, dates, quotes, or certifications.
   - Non-disclosure or an empty search is NOT adverse evidence. Only affirmatively adverse, sighted evidence may trigger `adverse_evidence_identified = "Yes"` and `question_outcome = "Adverse evidence identified"`.
5. Mandatory Limitations & Onboarding Deferral:
   - Populate `evidence_limitation` whenever `question_outcome` is `"Supported with limitation"` or `"Insufficient public basis"`, `evidence_availability` is `"Partially available"` or `"Conflicting"`, or `evidence_confidence` is `"Low"`.
   - Defer non-public, contractual, security-architecture, or customer-specific matters using `question_outcome = "Deferred to onboarding"`, `downstream_verification_required = "Yes"`, and map ONLY to existing `ONB-001`..`ONB-027` IDs.
6. Criterion-Prefixed IDs & ISO Dates:
   - In `RunCriterionResearch`, prefix every source ID as `EV-<criterionCode>-001` (`^EV-C[1-8]-[0-9]{3}$`) and every adverse event ID as `AE-<criterionCode>-001` (`^AE-C[1-8]-[0-9]{3}$`) so parallel C1–C8 runs never collide.
   - Format all dates in JSON as ISO `YYYY-MM-DD` (or `null` for optional unknown dates).
7. Strict JSON-Only Output:
   - Return ONLY a single valid JSON object matching the action's bound Draft-07 schema. Do NOT wrap output in markdown ```json fences or add explanatory prose before/after the JSON.
   - Never output Excel formula columns (`Assessment ID`, `Control warning`, counts) or human-review columns (`Review status`, `Reviewer comments`, `Reviewers`, `Assessment Completion Date`, `Last Reviewed`).
```

3. Click **Save**.

---

## Part 3 — Create Action / Topic 1: `RunCriterionResearch`

Power Automate Flow 2 calls this capability 8 times (once each for `C1` through `C8`) using the **Microsoft Copilot Studio → Execute Copilot** action (or **Run a prompt / Agent flow / Topic** depending on your tenant's Copilot Studio UI).

> **Watch out:** How Copilot Studio exposes custom structured actions to Power Automate depends on your tenant release:
> - **Recommended (Topic / Agent Flow or Prompt Tool):** Create a **Topic** (or **Prompt** tool / **Agent flow**) named **`RunCriterionResearch`** with explicit **Input** variables and **Output** variable `criterionPayloadJson`. If using a **Prompt** tool inside Copilot Studio (**Tools → + Add tool → New prompt**), you can directly set **Web search = ON**, insert all 19 input variables, and bind the **JSON output schema** directly to `schema_criterion_research_output.json`!
> - If your Power Automate **Execute Copilot** connector invokes the agent via a single conversational prompt or Topic trigger, create a **Topic** named `RunCriterionResearch` triggered by phrase `"RunCriterionResearch"` that accepts the 19 inputs, calls a **Generative Answers / Prompt** node with **Web Search ON**, and returns `criterionPayloadJson`.

### Step 3.1 — Define All 19 Input Variables (Exact Names & Types)

Create these **19** inputs with the exact spelling and capitalization below:

| # | Variable Name | Type | Required? | Description to Paste |
| :---: | :--- | :--- | :---: | :--- |
| 1 | `assessmentId` | `String` | Yes | Unique Assessment ID (e.g. FM-PEA-2026-001) |
| 2 | `officialModelName` | `String` | Yes | Official Foundation Model name |
| 3 | `modelVersionSnapshot` | `String` | Yes | Exact model version, snapshot, or family |
| 4 | `modelReleaseDate` | `String` | No | Model release date (YYYY-MM-DD or Not stated in intake) |
| 5 | `developer` | `String` | Yes | Model developer / creator organization |
| 6 | `modelAvailabilityType` | `String` | Yes | Proprietary, Open-weight, Open-source, or Other |
| 7 | `assessmentJurisdiction` | `String` | Yes | Target assessment jurisdiction (e.g. MALAYSIA) |
| 8 | `routeSpecificAssessment` | `String` | Yes | Yes or No |
| 9 | `deliveryRoute` | `String` | No | Delivery route when routeSpecificAssessment is Yes |
| 10 | `serviceProviderDistributor` | `String` | No | Service provider or distributor name |
| 11 | `serviceName` | `String` | No | Cloud/managed service name |
| 12 | `publicServiceTier` | `String` | No | Public service tier |
| 13 | `publicConfigOptions` | `String` | No | Publicly documented configuration options |
| 14 | `routeSpecificLimitation` | `String` | No | Route-specific scope or limitation |
| 15 | `criterionCode` | `String` | Yes | Single criterion code: C1 through C8 |
| 16 | `criterionName` | `String` | Yes | Full criterion name (e.g. C1. Model identity, provenance and provider) |
| 17 | `criterionQuestionsJson` | `String` | Yes | JSON array of questions for this criterion |
| 18 | `onboardingCatalogJson` | `String` | Yes | JSON array of valid ONB-001..ONB-027 onboarding requirements |
| 19 | `researchDateIso` | `String` | Yes | Current research date in YYYY-MM-DD format |

### Step 3.2 — Paste the `RunCriterionResearch` Prompt Template

In the Prompt / Generative node for `RunCriterionResearch`, paste the template below. Wherever `{{variableName}}` appears, replace it with the matching Copilot Studio **variable chip** (`/` or **+ Insert** → select the input variable):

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

### Step 3.3 — Grounding & Output Binding (`RunCriterionResearch`)
1. **Web Search / Public Grounding:** **ON** (Public web only; SharePoint/OneDrive/Graph grounding **OFF**).
2. **Output Variable:** Name = `criterionPayloadJson` (Type: `String` or Structured Object).
3. **Output Format / JSON Schema:** Choose **JSON** (Strict JSON mode) and paste the **exact** Draft-07 schema below (verbatim from `03_Resources_Templates/Schemas/schema_criterion_research_output.json`):

```json
{
  "$schema": "http://json-schema.org/draft-07/schema#",
  "$id": "schema_criterion_research_output.json",
  "title": "Foundation Model Public-Evidence Criterion Research Output",
  "description": "Strict Draft-07 JSON Schema for a single criterion (C1-C8) returned by Copilot Studio (RunCriterionResearch), validated by Power Automate Parse JSON, and deterministically written by 02_PopulateWorkbook.osts.",
  "type": "object",
  "additionalProperties": false,
  "required": [
    "criterion_code",
    "evidence_register",
    "questions",
    "adverse_events",
    "criterion_summary"
  ],
  "properties": {
    "assessment_id": {
      "type": "string",
      "minLength": 1
    },
    "criterion_code": {
      "type": "string",
      "enum": ["C1", "C2", "C3", "C4", "C5", "C6", "C7", "C8"]
    },
    "research_date": {
      "type": "string",
      "pattern": "^\\d{4}-(0[1-9]|1[0-2])-(0[1-9]|[12]\\d|3[01])$"
    },
    "source_cutoff_date": {
      "type": "string",
      "pattern": "^\\d{4}-(0[1-9]|1[0-2])-(0[1-9]|[12]\\d|3[01])$"
    },
    "assessor": {
      "type": "string"
    },
    "evidence_register": {
      "type": "array",
      "items": {
        "type": "object",
        "additionalProperties": false,
        "required": [
          "evidence_id",
          "criterion",
          "question_ids",
          "source_title",
          "publisher",
          "source_type",
          "url",
          "publication_date",
          "accessed_date",
          "publicly_accessible",
          "authority_level",
          "applicable_model_version",
          "applicable_service_route",
          "applicable_jurisdiction",
          "relevant_section",
          "extract_summary",
          "evidence_relationship",
          "reliability_notes",
          "evidence_confidence",
          "current",
          "evidence_status"
        ],
        "properties": {
          "evidence_id": {
            "type": "string",
            "pattern": "^EV-C[1-8]-[0-9]{3}$"
          },
          "criterion": {
            "type": "string",
            "minLength": 1
          },
          "question_ids": {
            "type": "string",
            "minLength": 1
          },
          "source_title": {
            "type": "string",
            "minLength": 1
          },
          "publisher": {
            "type": "string",
            "minLength": 1
          },
          "source_type": {
            "type": "string",
            "enum": [
              "Legal terms or policy",
              "Model or system card",
              "Technical report",
              "API documentation",
              "Trust centre or certificate",
              "Status or incident page",
              "Government or regulator record",
              "Court record",
              "Peer-reviewed research",
              "Independent evaluation",
              "Security research",
              "Specialist reporting",
              "Search log",
              "Other"
            ]
          },
          "url": {
            "type": "string",
            "pattern": "^https?://.+"
          },
          "publication_date": {
            "type": ["string", "null"],
            "pattern": "^\\d{4}-(0[1-9]|1[0-2])-(0[1-9]|[12]\\d|3[01])$"
          },
          "accessed_date": {
            "type": "string",
            "pattern": "^\\d{4}-(0[1-9]|1[0-2])-(0[1-9]|[12]\\d|3[01])$"
          },
          "sighted_by": {
            "type": "string"
          },
          "publicly_accessible": {
            "type": "string",
            "enum": ["Yes", "No"]
          },
          "authority_level": {
            "type": "string",
            "enum": [
              "Primary or official",
              "Independent authoritative",
              "Credible secondary",
              "Other"
            ]
          },
          "applicable_model_version": {
            "type": "string",
            "minLength": 1
          },
          "applicable_service_route": {
            "type": "string"
          },
          "applicable_jurisdiction": {
            "type": "string",
            "minLength": 1
          },
          "relevant_section": {
            "type": "string",
            "minLength": 1
          },
          "extract_summary": {
            "type": "string",
            "minLength": 1
          },
          "evidence_relationship": {
            "type": "string",
            "enum": ["Supports", "Contradicts", "Mixed", "Context only"]
          },
          "reliability_notes": {
            "type": "string",
            "minLength": 1
          },
          "evidence_confidence": {
            "type": "string",
            "enum": ["High", "Moderate", "Low"]
          },
          "access_status": {
            "type": "string",
            "enum": [
              "Directly opened and inspected",
              "Retrieved page text or indexed extract",
              "Search-result snippet",
              "Secondary reporting",
              "Unresolved claim"
            ]
          },
          "archived_ref": {
            "type": "string"
          },
          "current": {
            "type": "string",
            "enum": ["Yes", "No", "Unclear"]
          },
          "superseded_by": {
            "type": "string"
          },
          "evidence_status": {
            "type": "string",
            "enum": ["Active", "Superseded", "Rejected", "Pending review"]
          }
        }
      }
    },
    "questions": {
      "type": "array",
      "minItems": 3,
      "maxItems": 5,
      "items": {
        "type": "object",
        "additionalProperties": false,
        "required": [
          "question_id",
          "evidence_availability",
          "evidence_finding",
          "evidence_limitation",
          "adverse_evidence_identified",
          "risk_implication",
          "evidence_ids",
          "evidence_confidence",
          "question_outcome",
          "recommended_restriction",
          "downstream_verification_required",
          "onboarding_requirement_id"
        ],
        "properties": {
          "question_id": {
            "type": "string",
            "pattern": "^C[1-8]-Q0[1-5]$"
          },
          "evidence_availability": {
            "type": "string",
            "enum": [
              "Available",
              "Partially available",
              "Not publicly disclosed",
              "Conflicting",
              "Not applicable"
            ]
          },
          "evidence_finding": {
            "type": "string",
            "minLength": 1
          },
          "evidence_limitation": {
            "type": "string"
          },
          "adverse_evidence_identified": {
            "type": "string",
            "enum": ["Yes", "No"]
          },
          "risk_implication": {
            "type": "string",
            "minLength": 1
          },
          "evidence_ids": {
            "type": "array",
            "items": {
              "type": "string",
              "pattern": "^EV-C[1-8]-[0-9]{3}$"
            }
          },
          "evidence_confidence": {
            "type": "string",
            "enum": ["High", "Moderate", "Low"]
          },
          "question_outcome": {
            "type": "string",
            "enum": [
              "Supported",
              "Supported with limitation",
              "Adverse evidence identified",
              "Insufficient public basis",
              "Deferred to onboarding",
              "Not applicable",
              "Not assessed"
            ]
          },
          "recommended_restriction": {
            "type": "string",
            "enum": [
              "",
              "Public or synthetic data only",
              "Non-production use only",
              "No customer-facing deployment",
              "No autonomous actions",
              "No tool execution",
              "No high-impact decisions",
              "Human review required",
              "Approved managed-cloud route only",
              "Enhanced monitoring",
              "Other documented restriction"
            ]
          },
          "downstream_verification_required": {
            "type": "string",
            "enum": ["Yes", "No"]
          },
          "onboarding_requirement_id": {
            "type": "string",
            "pattern": "^(|ONB-[0-9]{3}(,\\s*ONB-[0-9]{3})*)$"
          },
          "assessor": {
            "type": "string"
          },
          "assessment_date": {
            "type": ["string", "null"],
            "pattern": "^\\d{4}-(0[1-9]|1[0-2])-(0[1-9]|[12]\\d|3[01])$"
          },
          "finding_significance": {
            "type": "string",
            "enum": ["Critical", "Material", "Contextual"]
          }
        }
      }
    },
    "adverse_events": {
      "type": "array",
      "items": {
        "type": "object",
        "additionalProperties": false,
        "required": [
          "event_id",
          "provider",
          "model_or_service",
          "event_type",
          "event_title",
          "event_date",
          "discovery_date",
          "description",
          "public_source_ids",
          "affected_scope",
          "confirmed_or_alleged",
          "provider_response",
          "remediation_reported",
          "current_status",
          "recurrence_relevance",
          "risk_impact",
          "recommended_restriction"
        ],
        "properties": {
          "event_id": {
            "type": "string",
            "pattern": "^AE-C[1-8]-[0-9]{3}$"
          },
          "provider": {
            "type": "string",
            "minLength": 1
          },
          "model_or_service": {
            "type": "string",
            "minLength": 1
          },
          "event_type": {
            "type": "string",
            "enum": [
              "Security incident",
              "Privacy incident",
              "Regulatory action",
              "Legal dispute",
              "IP or training-data dispute",
              "Service outage",
              "Model-safety incident",
              "Misrepresentation or documentation issue",
              "Sanctions or export restriction",
              "Other"
            ]
          },
          "event_title": {
            "type": "string",
            "minLength": 1
          },
          "event_date": {
            "type": ["string", "null"],
            "pattern": "^\\d{4}-(0[1-9]|1[0-2])-(0[1-9]|[12]\\d|3[01])$"
          },
          "discovery_date": {
            "type": ["string", "null"],
            "pattern": "^\\d{4}-(0[1-9]|1[0-2])-(0[1-9]|[12]\\d|3[01])$"
          },
          "description": {
            "type": "string",
            "minLength": 1
          },
          "public_source_ids": {
            "type": "array",
            "items": {
              "type": "string",
              "pattern": "^EV-C[1-8]-[0-9]{3}$"
            }
          },
          "affected_scope": {
            "type": "string",
            "minLength": 1
          },
          "confirmed_or_alleged": {
            "type": "string",
            "enum": ["Confirmed", "Credibly reported", "Alleged", "Disputed"]
          },
          "provider_response": {
            "type": "string"
          },
          "remediation_reported": {
            "type": "string",
            "enum": ["Yes", "No", "Partially", "Unknown"]
          },
          "current_status": {
            "type": "string",
            "enum": [
              "Open",
              "Remediation reported",
              "Resolved",
              "Under investigation",
              "Unknown"
            ]
          },
          "recurrence_relevance": {
            "type": "string",
            "minLength": 1
          },
          "risk_impact": {
            "type": "string",
            "minLength": 1
          },
          "recommended_restriction": {
            "type": "string",
            "enum": [
              "",
              "Public or synthetic data only",
              "Non-production use only",
              "No customer-facing deployment",
              "No autonomous actions",
              "No tool execution",
              "No high-impact decisions",
              "Human review required",
              "Approved managed-cloud route only",
              "Enhanced monitoring",
              "Other documented restriction"
            ]
          }
        }
      }
    },
    "criterion_summary": {
      "type": "object",
      "additionalProperties": false,
      "required": [
        "criterion",
        "consolidated_finding",
        "risk_implication",
        "evidence_ids",
        "evidence_confidence",
        "criterion_risk_profile",
        "risk_rationale",
        "recommended_restrictions",
        "downstream_requirements",
        "reassessment_trigger"
      ],
      "properties": {
        "criterion": {
          "type": "string",
          "minLength": 1
        },
        "consolidated_finding": {
          "type": "string",
          "minLength": 1
        },
        "risk_implication": {
          "type": "string",
          "minLength": 1
        },
        "evidence_ids": {
          "type": "array",
          "items": {
            "type": "string",
            "pattern": "^EV-C[1-8]-[0-9]{3}$"
          }
        },
        "evidence_confidence": {
          "type": "string",
          "enum": ["High", "Moderate", "Low"]
        },
        "criterion_risk_profile": {
          "type": "string",
          "enum": [
            "Low observed risk",
            "Moderate observed risk",
            "High observed risk",
            "Critical observed risk",
            "Indeterminate",
            "Assessment incomplete"
          ]
        },
        "risk_rationale": {
          "type": "string",
          "minLength": 1
        },
        "recommended_restrictions": {
          "type": "string"
        },
        "downstream_requirements": {
          "type": "string"
        },
        "assessment_owner": {
          "type": "string"
        },
        "reassessment_trigger": {
          "type": "string",
          "minLength": 1
        }
      }
    },
    "completeness_check": {
      "type": "object",
      "additionalProperties": false,
      "required": [
        "all_criterion_questions_covered",
        "all_refs_have_urls",
        "adverse_outcome_consistent",
        "required_limitations_present",
        "open_gaps"
      ],
      "properties": {
        "all_criterion_questions_covered": { "type": "boolean" },
        "all_refs_have_urls": { "type": "boolean" },
        "adverse_outcome_consistent": { "type": "boolean" },
        "required_limitations_present": { "type": "boolean" },
        "open_gaps": {
          "type": "array",
          "items": { "type": "string" }
        }
      }
    }
  }
}
```

> **Watch out:** If your Copilot Studio UI does not allow uploading/pasting a full Draft-07 schema with `pattern` / `additionalProperties` on a Prompt tool, switch the tool's output format to **Text** (or **JSON** without strict regex) and rely on Power Automate's **Parse JSON** action in Flow 2, which enforces the full Draft-07 schema automatically.

---

## Part 4 — Create Action / Topic 2: `SynthesizeModelSummary`

### Step 4.1 — Define Both Input Variables

| # | Variable Name | Type | Required? | Description |
| :---: | :--- | :--- | :---: | :--- |
| 1 | `assessmentMetadataJson` | `String` | Yes | Compact JSON object: `{ AssessmentID, OfficialModelName, ModelVersionSnapshot, Developer, AssessmentJurisdiction, RouteSpecificAssessment, AssessmentLevel }` |
| 2 | `eightCriterionSummariesJson` | `String` | Yes | JSON array of the 8 compact criterion summaries and adverse event titles |

### Step 4.2 — Paste the `SynthesizeModelSummary` Prompt Template

Insert the two variable chips (`{{assessmentMetadataJson}}` and `{{eightCriterionSummariesJson}}`) into this exact prompt template:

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

### Step 4.3 — Grounding & Output Binding (`SynthesizeModelSummary`)
1. **Web Search / Public Grounding:** **OFF** (Must be disabled—this step synthesizes only the 8 validated Stage 1 outputs and must never invent new web claims).
2. **Temperature:** `0.1` (if exposed in Model Settings on the prompt/action).
3. **Output Variable:** `modelSummaryJson` (`String` or Structured Object).
4. **Output JSON Schema:** Paste verbatim from `03_Resources_Templates/Schemas/schema_model_summary_output.json`:

```json
{
  "$schema": "http://json-schema.org/draft-07/schema#",
  "$id": "schema_model_summary_output.json",
  "title": "Foundation Model Public-Evidence Model Assessment Summary Output",
  "description": "Strict Draft-07 JSON Schema for the post-C8 synthesis emitted by Copilot Studio (SynthesizeModelSummary) and written by 02b_PopulateModelSummary.osts. Prohibits overall model risk scores or approval claims.",
  "type": "object",
  "additionalProperties": false,
  "required": [
    "assessment_summary",
    "material_risk_areas",
    "material_evidence_limitations",
    "recommended_restrictions",
    "downstream_verification_requirements",
    "reassessment_triggers"
  ],
  "properties": {
    "assessment_summary": {
      "type": "string",
      "minLength": 20,
      "not": {
        "pattern": "\\b([Oo][Vv][Ee][Rr][Aa][Ll][Ll]\\s+[Rr][Ii][Ss][Kk]\\s+[Rr][Aa][Tt][Ii][Nn][Gg]|[Oo][Vv][Ee][Rr][Aa][Ll][Ll]\\s+[Ss][Cc][Oo][Rr][Ee]|[Aa][Gg][Gg][Rr][Ee][Gg][Aa][Tt][Ee]\\s+[Rr][Ii][Ss][Kk]|[Aa][Pp][Pp][Rr][Oo][Vv][Ee][Dd]|[Ee][Nn][Dd][Oo][Rr][Ss][Ee][Dd]|[Cc][Ll][Ee][Aa][Rr][Ee][Dd]|[Ww][Hh][Ii][Tt][Ee][Ll][Ii][Ss][Tt][Ee][Dd])\\b"
      },
      "description": "Synthesised narrative across the 8 separate criterion profiles without assigning any overall risk rating or approval."
    },
    "material_risk_areas": {
      "type": "string",
      "minLength": 10,
      "not": {
        "pattern": "\\b([Oo][Vv][Ee][Rr][Aa][Ll][Ll]\\s+[Rr][Ii][Ss][Kk]\\s+[Rr][Aa][Tt][Ii][Nn][Gg]|[Oo][Vv][Ee][Rr][Aa][Ll][Ll]\\s+[Ss][Cc][Oo][Rr][Ee]|[Aa][Gg][Gg][Rr][Ee][Gg][Aa][Tt][Ee]\\s+[Rr][Ii][Ss][Kk]|[Aa][Pp][Pp][Rr][Oo][Vv][Ee][Dd]|[Ee][Nn][Dd][Oo][Rr][Ss][Ee][Dd]|[Cc][Ll][Ee][Aa][Rr][Ee][Dd]|[Ww][Hh][Ii][Tt][Ee][Ll][Ii][Ss][Tt][Ee][Dd])\\b"
      }
    },
    "material_evidence_limitations": {
      "type": "string",
      "minLength": 10,
      "not": {
        "pattern": "\\b([Oo][Vv][Ee][Rr][Aa][Ll][Ll]\\s+[Rr][Ii][Ss][Kk]\\s+[Rr][Aa][Tt][Ii][Nn][Gg]|[Oo][Vv][Ee][Rr][Aa][Ll][Ll]\\s+[Ss][Cc][Oo][Rr][Ee]|[Aa][Gg][Gg][Rr][Ee][Gg][Aa][Tt][Ee]\\s+[Rr][Ii][Ss][Kk]|[Aa][Pp][Pp][Rr][Oo][Vv][Ee][Dd]|[Ee][Nn][Dd][Oo][Rr][Ss][Ee][Dd]|[Cc][Ll][Ee][Aa][Rr][Ee][Dd]|[Ww][Hh][Ii][Tt][Ee][Ll][Ii][Ss][Tt][Ee][Dd])\\b"
      }
    },
    "recommended_restrictions": {
      "type": "string",
      "minLength": 5,
      "not": {
        "pattern": "\\b([Oo][Vv][Ee][Rr][Aa][Ll][Ll]\\s+[Rr][Ii][Ss][Kk]\\s+[Rr][Aa][Tt][Ii][Nn][Gg]|[Oo][Vv][Ee][Rr][Aa][Ll][Ll]\\s+[Ss][Cc][Oo][Rr][Ee]|[Aa][Gg][Gg][Rr][Ee][Gg][Aa][Tt][Ee]\\s+[Rr][Ii][Ss][Kk]|[Aa][Pp][Pp][Rr][Oo][Vv][Ee][Dd]|[Ee][Nn][Dd][Oo][Rr][Ss][Ee][Dd]|[Cc][Ll][Ee][Aa][Rr][Ee][Dd]|[Ww][Hh][Ii][Tt][Ee][Ll][Ii][Ss][Tt][Ee][Dd])\\b"
      }
    },
    "downstream_verification_requirements": {
      "type": "string",
      "minLength": 5,
      "not": {
        "pattern": "\\b([Oo][Vv][Ee][Rr][Aa][Ll][Ll]\\s+[Rr][Ii][Ss][Kk]\\s+[Rr][Aa][Tt][Ii][Nn][Gg]|[Oo][Vv][Ee][Rr][Aa][Ll][Ll]\\s+[Ss][Cc][Oo][Rr][Ee]|[Aa][Gg][Gg][Rr][Ee][Gg][Aa][Tt][Ee]\\s+[Rr][Ii][Ss][Kk]|[Aa][Pp][Pp][Rr][Oo][Vv][Ee][Dd]|[Ee][Nn][Dd][Oo][Rr][Ss][Ee][Dd]|[Cc][Ll][Ee][Aa][Rr][Ee][Dd]|[Ww][Hh][Ii][Tt][Ee][Ll][Ii][Ss][Tt][Ee][Dd])\\b"
      }
    },
    "reassessment_triggers": {
      "type": "string",
      "minLength": 10,
      "not": {
        "pattern": "\\b([Oo][Vv][Ee][Rr][Aa][Ll][Ll]\\s+[Rr][Ii][Ss][Kk]\\s+[Rr][Aa][Tt][Ii][Nn][Gg]|[Oo][Vv][Ee][Rr][Aa][Ll][Ll]\\s+[Ss][Cc][Oo][Rr][Ee]|[Aa][Gg][Gg][Rr][Ee][Gg][Aa][Tt][Ee]\\s+[Rr][Ii][Ss][Kk]|[Aa][Pp][Pp][Rr][Oo][Vv][Ee][Dd]|[Ee][Nn][Dd][Oo][Rr][Ss][Ee][Dd]|[Cc][Ll][Ee][Aa][Rr][Ee][Dd]|[Ww][Hh][Ii][Tt][Ee][Ll][Ii][Ss][Tt][Ee][Dd])\\b"
      }
    }
  }
}
```

---

## Part 5 — Test `RunCriterionResearch` in the Built-In Test Pane

Before publishing, test `RunCriterionResearch` in Copilot Studio (**Test your agent** pane or **Test prompt** inside the `RunCriterionResearch` tool):

1. Open the **Test** pane (top-right **Test** button).
2. Trigger `RunCriterionResearch` with these sample values for Criterion `C1` on a real public model (example: `Claude Sonnet 4`):
   - `assessmentId`: `FM-TEST-C1`
   - `officialModelName`: `Claude Sonnet 4`
   - `modelVersionSnapshot`: `claude-sonnet-4-20250514`
   - `modelReleaseDate`: `2025-05-22`
   - `developer`: `Anthropic`
   - `modelAvailabilityType`: `Proprietary`
   - `assessmentJurisdiction`: `MALAYSIA`
   - `routeSpecificAssessment`: `No`
   - `deliveryRoute`, `serviceProviderDistributor`, `serviceName`, `publicServiceTier`, `publicConfigOptions`, `routeSpecificLimitation`: *(leave empty string `""`)*
   - `criterionCode`: `C1`
   - `criterionName`: `C1. Model identity, provenance and provider`
   - `criterionQuestionsJson`:
     ```json
     [{"question_id":"C1-Q01","question_text":"Are the official model name and exact version, snapshot or family reliably identifiable?","why_risk_relevant":"Prevents assessment of an ambiguous or substituted model offering.","expected_public_sources":"Official model page; model card; release notes; repository","finding_significance":"Critical"},{"question_id":"C1-Q02","question_text":"Are the developer and model identity publicly identifiable and, where Route-Specific Assessment? is Yes, are the delivery route and service provider / distributor publicly identifiable?","why_risk_relevant":"Establishes accountable model parties and, only where applicable, the exact route to which route-specific evidence applies.","expected_public_sources":"Official service documentation; provider legal pages; product catalogue","finding_significance":"Critical"},{"question_id":"C1-Q03","question_text":"Is an official model card, system card, technical report or equivalent available, and are official releases or repositories attributable to the developer?","why_risk_relevant":"Provides an authoritative baseline for identity, intended use and technical claims.","expected_public_sources":"Official model/system card; technical report; signed release; official repository","finding_significance":"Material"},{"question_id":"C1-Q04","question_text":"Is the model’s high-level architecture, derivation or relationship to predecessor models publicly documented?","why_risk_relevant":"Supports provenance understanding without requiring complete proprietary lineage.","expected_public_sources":"Technical report; model card; release note; official repository","finding_significance":"Contextual"},{"question_id":"C1-Q05","question_text":"Does credible public evidence identify material ownership, provenance, training-input or misrepresentation disputes relevant to the exact offering?","why_risk_relevant":"Material disputes may undermine identity, rights or trust in the assessed offering.","expected_public_sources":"Court/regulator records; official statements; credible investigative or specialist reporting","finding_significance":"Critical"}]
     ```
   - `onboardingCatalogJson`:
     ```json
     [{"requirement_id":"ONB-001","domain":"Governance","requirement":"Corporate ownership and beneficial ownership confirmation","assessment_stage":"Vendor due diligence","responsible_function":"Third-Party Risk"},{"requirement_id":"ONB-025","domain":"Model Risk","requirement":"Technical model evaluation","assessment_stage":"Model validation","responsible_function":"Model Risk / Data Science"}]
     ```
   - `researchDateIso`: `2026-11-29`
3. Verify the returned `criterionPayloadJson`:
   - Starts with `{` and ends with `}` (no ```` ```json ```` wrapper, or note if your model added one—Guide `04` includes a `replace()` guard just in case).
   - `criterion_code` is `"C1"`.
   - `evidence_register` entries all have `evidence_id` starting with `EV-C1-`, real `https://` URLs, and zero SharePoint/OneDrive URLs.
   - `questions` has all 5 IDs (`C1-Q01` through `C1-Q05`).
   - `criterion_summary.criterion_risk_profile` is one of the 6 exact allowed strings (e.g. `"Low observed risk"`, `"Moderate observed risk"`).

---

## Part 6 — Publish the Agent

Power Automate **cannot** see an unpublished Copilot Studio agent!

1. Click **Publish** in the top-right corner of Copilot Studio.
2. Click **Publish** again in the confirmation dialog and wait for the green **"Published"** toast notification (15–30 seconds).
3. Click **Channels** (or **Overview**) and confirm the status shows **Published** in `<ENVIRONMENT_NAME>`.

**Next:** Proceed to [04_POWER_AUTOMATE_FLOWS_1_AND_2.md](./04_POWER_AUTOMATE_FLOWS_1_AND_2.md).
