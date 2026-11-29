# Deployment Runbook — FM Public-Evidence Risk Assessment (Two-List Microsoft 365 Pipeline)

## 1. Prerequisites & Licensing Check
- **SharePoint Online:** Site Collection Admin (or List/Library Create permissions) on target Governance Site.
- **Excel Online & Office Scripts:** Microsoft 365 E3/E5 (or Business Standard/Premium) with **Office Scripts** enabled in M365 Admin Center (`Allow users to automate tasks using Office Scripts` + `Allow SharePoint script sharing`).
- **Power Automate:** Standard M365 connectors (`SharePoint`, `Excel Online (Business)`, `Approvals`, `Teams`, `OneDrive for Business`) + Copilot Studio connector (`Execute Copilot`).
- **Copilot Studio:** Published agent with Web Search / Public Grounding enabled (`RunCriterionResearch` only) and **zero internal connectors** enabled.
- **Microsoft Purview Sensitivity Labels:** Verify your service account can open and run Office Scripts on labeled `.xlsx` files without blocking unattended edits.

---

## 2. Step-by-Step Deployment Checklist

### Phase A — SharePoint Online Infrastructure
1. Open PowerShell 7 and run the idempotent PnP provisioner:
   ```powershell
   cd "sharepoint"
   .\provision_sharepoint.ps1 -SiteUrl "https://<tenant>.sharepoint.com/sites/<AIGovernanceSite>"
   ```
   *(If PnP app registration is blocked, follow Option B in `02_Active_Projects/FM_Eligibility_Assessment/SharePoint/sharepoint_setup_guide.md` using `02_Active_Projects/FM_Eligibility_Assessment/SharePoint/sharepoint_schema.json`.)*
2. Apply the permission matrix from `02_Active_Projects/FM_Eligibility_Assessment/SharePoint/sharepoint_setup_guide.md`:
   - `FM_Published_Catalogue` (List 2): **Read** for Assessors/Reviewers/Consumers; **Contribute** ONLY for the Power Automate Service Account & Governance Admins.
   - `FM_Assessments_Lib/_Master`: **Read** for Assessors & Service Account.
3. Upload artifacts to `FM_Assessments_Lib`:
   - Upload `03_Resources_Templates/Master_Template/FM_Public_Evidence_Risk_Assessment_Master_v3_BLANK.xlsx` → `/FM_Assessments_Lib/_Master/`.
   - Upload all 6 `.osts` files from `02_Active_Projects/FM_Eligibility_Assessment/Office_Scripts/` → `/FM_Assessments_Lib/OfficeScripts/`.
   - Upload `02_Active_Projects/FM_Eligibility_Assessment/Copilot_Studio/criterion_questions_lookup.json` → `/FM_Assessments_Lib/OfficeScripts/`.

### Phase B — Office Scripts Validation
1. Open any test copy of the workbook in **Excel on the web** → **Automate** tab → **Add from SharePoint** (or paste each `.osts` into the Code Editor and save into `/FM_Assessments_Lib/OfficeScripts/`).
2. Confirm all 6 scripts compile with zero TypeScript errors:
   - `01_PopulateMetadata.osts`
   - `02_PopulateWorkbook.osts`
   - `02b_PopulateModelSummary.osts`
   - `03_ReadControlWarnings.osts`
   - `04_ReadPublicationSnapshot.osts`
   - `04b_StampPublicationRecord.osts`

### Phase C — Copilot Studio Agent Setup
1. Create agent `FM Public-Evidence Governance Research Agent`.
2. Paste `02_Active_Projects/FM_Eligibility_Assessment/Copilot_Studio/agent_system_instructions.md` into **Agent Instructions**.
3. Disable all internal SharePoint/OneDrive/Teams/Outlook search tools on the agent.
4. Create Action/Topic `RunCriterionResearch` using `02_Active_Projects/FM_Eligibility_Assessment/Copilot_Studio/action_RunCriterionResearch.md` (Web Search **ON**, output bound to `03_Resources_Templates/Schemas/schema_criterion_research_output.json`).
5. Create Action/Topic `SynthesizeModelSummary` using `02_Active_Projects/FM_Eligibility_Assessment/Copilot_Studio/action_SynthesizeModelSummary.md` (Web Search **OFF**, output bound to `03_Resources_Templates/Schemas/schema_model_summary_output.json`).
6. Publish the Copilot Studio agent.

### Phase D — Power Automate Cloud Flows (1–4)
Build the 4 cloud flows in order using the exact WDL expressions, trigger conditions, concurrency settings, and retry policies in `02_Active_Projects/FM_Eligibility_Assessment/Power_Automate/`:
1. **Flow 1** (`02_Active_Projects/FM_Eligibility_Assessment/Power_Automate/flow1_intake_provisioning.md`) — Trigger `WorkflowStatus = "01 - Submitted"`.
2. **Flow 2** (`02_Active_Projects/FM_Eligibility_Assessment/Power_Automate/flow2_research_and_populate.md`) — Trigger `WorkflowStatus = "03 - Research Queued"`; **verify Loop 2A Concurrency = `2` and Loop 2B Concurrency = `1`**.
3. **Flow 3** (`02_Active_Projects/FM_Eligibility_Assessment/Power_Automate/flow3_qa_gate_and_review.md`) — Trigger `WorkflowStatus = "06 - QA Check"`.
4. **Flow 4A & Flow 4B** (`02_Active_Projects/FM_Eligibility_Assessment/Power_Automate/flow4_publish_and_reassessment.md`) — Keep **Flow 4B (Daily schedule)** turned **OFF** until the 3-model pilot passes!

### Phase E — Power BI Connection
1. Connect Power BI Desktop to SharePoint List 2 (`FM_Published_Catalogue`) only.
2. Filter default views by `IsLatestForModel = true` and `CatalogueStatus = "Published"`.
3. Render `C1_Profile` through `C8_Profile` as eight separate dimensions (no overall model score or rating).

---

## 3. Three-Model End-to-End Pilot Test Plan

Run Flows 1–4A sequentially with **Flow 4B OFF** across 3 diverse test models before enabling production intake:

| Pilot Run | Model Archetype | Key Edge Cases Verified | Expected Gate Checks |
| :--- | :--- | :--- | :--- |
| **Pilot 1** | Well-documented frontier proprietary model (`RouteSpecificAssessment = Yes`) | Route fields `C27:C32` populated; multi-criterion URL deduplication (`evidenceRemapped > 0`); adverse events logging (`tblKnownAdverseEvents`) | `03_ReadControlWarnings` returns `passStage2Gate = true`; `04_ReadPublicationSnapshot` writes List 2 row + PDF snapshot |
| **Pilot 2** | Sparse / opaque commercial model (`RouteSpecificAssessment = No`) | Route questions (`C3-Q01..Q04`, `C5-Q02`, `C7-Q01`) set `Not applicable`; paywalled/missing docs yield `Insufficient public basis` + `Indeterminate` (NOT `High observed risk`); mandatory `Evidence Limitation` populated | Zero `Not assessed` rows; `C3` not treated as adverse; `C27:C32` remain blank |
| **Pilot 3** | Open-weight downloadable model (`ModelAvailabilityType = Open-weight`) + **Intentional Rework Test** | Reviewer rejects Stage 3 Teams Approval once (`WorkflowStatus = 08 - Rework Required`), tests Stage 2B fix via `Copilot in Excel` or Loop 2A re-run, re-passes Flow 3 → Flow 4A | Prior List 2 test row (if re-run on same model/version) marked `Superseded` & `IsLatestForModel = false`; new row active |

### Post-Pilot Cutover
1. Verify all 3 pilot PDFs in `/PublishedPDF/`, raw JSON archives in `/AuditJSON/`, and List 2 entries in Power BI.
2. Delete pilot test rows if required before production launch, then **enable Flow 4B** (`FM-Flow4B-Daily-Reassessment-Monitor`).
