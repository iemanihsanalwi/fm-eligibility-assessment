# Copilot Studio Configuration Specification (`FM_Public_Evidence_Risk_Assessment_Master_v3`)

## Agent Global Settings
- **Agent Name:** `FM Public-Evidence Governance Research Agent`
- **Model Selection:** Primary reasoning model with Web Search / Public Grounding enabled ONLY for `RunCriterionResearch`; Web Search **DISABLED** for `SynthesizeModelSummary` (pure deterministic synthesis over validated Stage 1 JSON).
- **Authentication & Connectors:** **Zero internal enterprise connectors** enabled (SharePoint, OneDrive, Graph, Mail, and Teams search tools must be OFF on the agent so internal content can never pollute `tblEvidenceRegister` per `.Rules`).

---

## Action / Topic A: `RunCriterionResearch`
**Invocation:** Called 8 times in parallel/batched (`concurrency = 2..3`) inside Power Automate **Flow 2 — Loop 2A**.

### 1. Input Variables (`RunCriterionResearch`)

| Variable Name | Copilot Studio Type | Required | Power Automate WDL Binding Expression (from SharePoint Intake + Lookup) |
|:---|:---|:---|:---|
| `assessmentId` | `String` | Yes | `@{triggerOutputs()?['body/AssessmentID']}` |
| `officialModelName` | `String` | Yes | `@{triggerOutputs()?['body/OfficialModelName']}` |
| `modelVersion` | `String` | Yes | `@{triggerOutputs()?['body/ModelVersion']}` |
| `modelReleaseDate` | `String` | No | `@{coalesce(triggerOutputs()?['body/ModelReleaseDate'], 'Not stated in intake')}` |
| `developer` | `String` | Yes | `@{triggerOutputs()?['body/Developer']}` |
| `modelAvailabilityType` | `String` | Yes | `@{triggerOutputs()?['body/ModelAvailabilityType/Value']}` |
| `assessmentJurisdiction` | `String` | Yes | `@{triggerOutputs()?['body/AssessmentJurisdiction']}` |
| `routeSpecificAssessment` | `String` | Yes | `@{if(equals(triggerOutputs()?['body/RouteSpecificAssessment'], true), 'Yes', 'No')}` |
| `deliveryRoute` | `String` | No | `@{if(equals(triggerOutputs()?['body/RouteSpecificAssessment'], true), coalesce(triggerOutputs()?['body/DeliveryRoute/Value'], ''), '')}` |
| `serviceProvider` | `String` | No | `@{if(equals(triggerOutputs()?['body/RouteSpecificAssessment'], true), coalesce(triggerOutputs()?['body/ServiceProvider'], ''), '')}` |
| `serviceName` | `String` | No | `@{if(equals(triggerOutputs()?['body/RouteSpecificAssessment'], true), coalesce(triggerOutputs()?['body/ServiceName'], ''), '')}` |
| `publicServiceTier` | `String` | No | `@{if(equals(triggerOutputs()?['body/RouteSpecificAssessment'], true), coalesce(triggerOutputs()?['body/PublicServiceTier'], ''), '')}` |
| `publicConfigOptions` | `String` | No | `@{if(equals(triggerOutputs()?['body/RouteSpecificAssessment'], true), coalesce(triggerOutputs()?['body/PublicConfigOptions'], ''), '')}` |
| `routeScopeLimitation` | `String` | No | `@{if(equals(triggerOutputs()?['body/RouteSpecificAssessment'], true), coalesce(triggerOutputs()?['body/RouteScopeLimitation'], ''), '')}` |
| `criterionCode` | `String` | Yes | `@{item()}` *(current iteration `'C1'`..`'C8'`)* |
| `criterionLabel` | `String` | Yes | `@{outputs('Compose_CriterionQuestionMap')?[item()]?['criterion_label']}` |
| `criterionQuestionsJson` | `String` | Yes | `@{string(outputs('Compose_CriterionQuestionMap')?[item()]?['questions'])}` |
| `researchDateIso` | `String` | Yes | `@{utcNow('yyyy-MM-dd')}` |

#### Static Criterion-Question Lookup Object (`Compose_CriterionQuestionMap` in Flow 2)
Paste this exact JSON object into a Power Automate `Compose` action named `Compose_CriterionQuestionMap` right before Loop 2A:

```json
{
  "C1": {
    "criterion_label": "C1. Model identity, provenance and provider",
    "questions": [
      { "question_id": "C1-Q01", "significance": "Critical", "question": "Are the official model name and exact version, snapshot or family reliably identifiable?", "expected_sources": "Official model page; model card; release notes; repository" },
      { "question_id": "C1-Q02", "significance": "Critical", "question": "Are the developer and model identity publicly identifiable and, where Route-Specific Assessment? is Yes, are the delivery route and service provider / distributor publicly identifiable?", "expected_sources": "Official service documentation; provider legal pages; product catalogue" },
      { "question_id": "C1-Q03", "significance": "Material", "question": "Is an official model card, system card, technical report or equivalent available, and are official releases or repositories attributable to the developer?", "expected_sources": "Official model/system card; technical report; signed release; official repository" },
      { "question_id": "C1-Q04", "significance": "Contextual", "question": "Is the model’s high-level architecture, derivation or relationship to predecessor models publicly documented?", "expected_sources": "Technical report; model card; release note; official repository" },
      { "question_id": "C1-Q05", "significance": "Critical", "question": "Does credible public evidence identify material ownership, provenance, training-input or misrepresentation disputes relevant to the exact offering?", "expected_sources": "Court/regulator records; official statements; credible investigative or specialist reporting" }
    ]
  },
  "C2": {
    "criterion_label": "C2. Legal availability, jurisdiction and regulatory posture",
    "questions": [
      { "question_id": "C2-Q01", "significance": "Material", "question": "Are the developer’s principal jurisdiction and publicly identifiable legal entity stated and, where a route is assessed, are the provider’s governing law and dispute jurisdiction stated?", "expected_sources": "Official corporate pages; service terms; privacy notice; company register" },
      { "question_id": "C2-Q02", "significance": "Critical", "question": "Is an applicable model licence publicly available and does it permit anticipated commercial or enterprise evaluation in the Assessment Jurisdiction; where Route-Specific Assessment? is Yes, are applicable route terms also available?", "expected_sources": "Service terms; licence; enterprise terms summary; distribution terms" },
      { "question_id": "C2-Q03", "significance": "Critical", "question": "Are material geographic, customer, sector or use restrictions—including applicable sanctions, export restrictions or government prohibitions—publicly documented?", "expected_sources": "Official terms; government/regulator/sanctions records; export notices" },
      { "question_id": "C2-Q04", "significance": "Critical", "question": "Does credible public evidence identify material regulatory actions affecting the developer, model or, where assessed, the specified service route?", "expected_sources": "Regulator decisions; government notices; court records; provider response" },
      { "question_id": "C2-Q05", "significance": "Material", "question": "Are material model-access, licence-change or termination rights publicly stated and, where a route is assessed, are material service suspension or modification rights stated?", "expected_sources": "Applicable service terms; acceptable-use policy; deprecation policy" }
    ]
  },
  "C3": {
    "criterion_label": "C3. Publicly stated data handling and service geography",
    "questions": [
      { "question_id": "C3-Q01", "significance": "Material", "question": "Where Route-Specific Assessment? is Yes, does the provider publicly state whether prompts or outputs may be used for training or service improvement and whether a no-training or opt-out option exists; otherwise select Not applicable?", "expected_sources": "Privacy policy; service terms; API data-use policy; enterprise documentation" },
      { "question_id": "C3-Q02", "significance": "Material", "question": "Where Route-Specific Assessment? is Yes, is default retention stated and is zero or configurable retention publicly advertised for the assessed route or tier; otherwise select Not applicable?", "expected_sources": "Data retention documentation; API policy; enterprise tier documentation" },
      { "question_id": "C3-Q03", "significance": "Material", "question": "Where Route-Specific Assessment? is Yes, are principal processing or storage regions and a public subprocessor list identified for the assessed service; otherwise select Not applicable?", "expected_sources": "Privacy notice; regional documentation; subprocessor list; trust centre" },
      { "question_id": "C3-Q04", "significance": "Material", "question": "Where Route-Specific Assessment? is Yes, are material human-review practices for prompts, outputs, abuse monitoring or support publicly described; otherwise select Not applicable?", "expected_sources": "Privacy policy; safety/abuse documentation; support terms" }
    ]
  },
  "C4": {
    "criterion_label": "C4. Licensing, usage rights and public legal terms",
    "questions": [
      { "question_id": "C4-Q01", "significance": "Critical", "question": "Is the applicable model licence identifiable and does it permit the anticipated commercial use; where Route-Specific Assessment? is Yes, is the applicable service agreement also identifiable?", "expected_sources": "Model licence; service agreement; distribution terms; official repository" },
      { "question_id": "C4-Q02", "significance": "Material", "question": "Are rights and restrictions for model use and outputs publicly stated and, where a route is assessed, are provider rights over customer inputs and customer rights over outputs stated?", "expected_sources": "Service terms; IP terms; privacy/data-use terms" },
      { "question_id": "C4-Q03", "significance": "Material", "question": "Are material acceptable-use restrictions, including prohibited or high-impact uses, documented?", "expected_sources": "Acceptable-use policy; licence restrictions; safety policy" },
      { "question_id": "C4-Q04", "significance": "Material", "question": "Are material accuracy, non-infringement and warranty disclaimers, and any public IP indemnity obligations, stated?", "expected_sources": "Service terms; licence; indemnity terms; product documentation" },
      { "question_id": "C4-Q05", "significance": "Critical", "question": "Are publicly applicable model-licence terms and, where a route is assessed, service liability limitations materially incompatible with regulated institutional evaluation?", "expected_sources": "Applicable terms; liability clauses; official legal FAQs" }
    ]
  },
  "C5": {
    "criterion_label": "C5. Public security posture and adverse record",
    "questions": [
      { "question_id": "C5-Q01", "significance": "Material", "question": "Does the developer maintain public security information relevant to the model and, where a route is assessed, does the provider maintain a public trust centre with scoped certification claims?", "expected_sources": "Trust centre; certificate register; certification statement" },
      { "question_id": "C5-Q02", "significance": "Material", "question": "Where Route-Specific Assessment? is Yes, are high-level encryption and access-control practices publicly described for the assessed service; otherwise select Not applicable?", "expected_sources": "Security documentation; trust centre; technical documentation" },
      { "question_id": "C5-Q03", "significance": "Contextual", "question": "Is a vulnerability-disclosure policy or bug-bounty mechanism publicly available?", "expected_sources": "Security.txt; vulnerability disclosure policy; bug-bounty page" },
      { "question_id": "C5-Q04", "significance": "Critical", "question": "Are material publicly reported security incidents or unresolved vulnerabilities identified, and does credible evidence describe remediation?", "expected_sources": "Official incident page; regulator/government notice; CVE/security research; provider response" },
      { "question_id": "C5-Q05", "significance": "Critical", "question": "Are material regulatory or enforcement actions relating to security or privacy identified for the developer, model or, where assessed, the specified service?", "expected_sources": "Regulator decisions; court records; official enforcement releases" }
    ]
  },
  "C6": {
    "criterion_label": "C6. Model transparency, evaluation and limitations",
    "questions": [
      { "question_id": "C6-Q01", "significance": "Critical", "question": "Are intended uses, prohibited or discouraged uses, and fundamental model limitations publicly documented?", "expected_sources": "Model/system card; safety policy; technical report; acceptable-use policy" },
      { "question_id": "C6-Q02", "significance": "Material", "question": "Is high-level training-data composition or data-source methodology described without requiring disclosure of complete proprietary datasets?", "expected_sources": "Technical report; model card; data statement; research paper" },
      { "question_id": "C6-Q03", "significance": "Contextual", "question": "Are benchmark results published with benchmark names, datasets and evaluation settings sufficiently identified?", "expected_sources": "Technical report; model card; evaluation repository" },
      { "question_id": "C6-Q04", "significance": "Material", "question": "Are safety evaluations, red-team results or harmful-capability evaluations publicly reported?", "expected_sources": "System card; safety report; red-team report; recognised evaluation" },
      { "question_id": "C6-Q05", "significance": "Material", "question": "Are relevant multilingual or regional capabilities, version history and material official-source inconsistencies documented, and are significant claims supported or challenged by credible independent evaluation?", "expected_sources": "Release notes; change log; official documentation; peer-reviewed research; independent evaluations" }
    ]
  },
  "C7": {
    "criterion_label": "C7. Operational maturity, continuity signals and concentration",
    "questions": [
      { "question_id": "C7-Q01", "significance": "Material", "question": "Where Route-Specific Assessment? is Yes, is a public status page available with meaningful incident or outage history for the assessed service; otherwise select Not applicable?", "expected_sources": "Official status page; incident history; service health documentation" },
      { "question_id": "C7-Q02", "significance": "Material", "question": "Are model deprecation or migration notices publicly documented and, where a route is assessed, are API versioning or service change-notification practices documented?", "expected_sources": "Deprecation policy; release notes; API versioning documentation; migration notices" },
      { "question_id": "C7-Q03", "significance": "Contextual", "question": "Are alternative model availability or deployment routes publicly documented, and is material dependence on a single proprietary route evident?", "expected_sources": "Official product catalogue; cloud marketplaces; deployment documentation" },
      { "question_id": "C7-Q04", "significance": "Contextual", "question": "Is there credible public evidence of sustained provider, platform or ecosystem support?", "expected_sources": "Release history; public roadmap; ecosystem documentation; recognised reporting" }
    ]
  },
  "C8": {
    "criterion_label": "C8. Responsible AI and known model-behaviour concerns",
    "questions": [
      { "question_id": "C8-Q01", "significance": "Material", "question": "Does the provider publish responsible-AI, safety or model-behaviour documentation covering harmful capabilities and known bias, toxicity, hallucination, privacy or misuse limitations?", "expected_sources": "Responsible-AI policy; system/model card; safety report; technical report" },
      { "question_id": "C8-Q02", "significance": "Material", "question": "Do credible independent studies or public incident records identify material model-behaviour concerns or misuse events relevant to the exact model and, where assessed, the specified route?", "expected_sources": "Peer-reviewed research; recognised evaluations; incident records; credible specialist reporting" },
      { "question_id": "C8-Q03", "significance": "Material", "question": "Do public restrictions or recommendations require prohibiting high-impact or autonomous uses, requiring human oversight, or otherwise defining an initial controlled-evaluation envelope?", "expected_sources": "Acceptable-use policy; system card; regulator guidance; safety documentation" }
    ]
  }
}
