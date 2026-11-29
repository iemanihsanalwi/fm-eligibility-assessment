# Power Automate Spec: Flow 2 — Parallel Research (`C1`–`C8`), Post-C8 Synthesis & Sequential Workbook Population

## Overview
- **Flow Name:** `FM-Flow2-Research-and-Populate`
- **Trigger:** SharePoint — *When an item is created or modified* on List 1 (`FM_Assessment_Intake_Runs`)
- **Trigger Condition:**
  ```text
  @equals(triggerOutputs()?['body/WorkflowStatus/Value'], '03 - Research Queued')
  ```

---

## Error Handling (`Scope_Try` / `Scope_Catch`)
- Wrap Steps 1–8 in `Scope_Try`.
- `Scope_Catch` (**Run after = `has failed`, `is timed out`**): updates List 1 `WorkflowStatus = "08 - Rework Required"`, appends the Power Automate run URL (`@{concat('https://make.powerautomate.com/environments/', workflow()?['tags']?['environmentName'], '/flows/', workflow()?['name'], '/runs/', workflow()?['run']?['name'])}`) to `ReviewerDecisionNotes`, and notifies `LeadAssessor` in Teams.

---

## Step-by-Step Actions inside `Scope_Try`

### 1. Mark Run Started & Load Question Lookup
1. **SharePoint — Update item** (`FM_Assessment_Intake_Runs`, `Id = @{triggerOutputs()?['body/ID']}`):
   - `WorkflowStatus` = `"04 - Research In Progress"`
   - `ResearchRunID` = `@{workflow()?['run']?['name']}`
2. **SharePoint — Get file content using path:**
   - File Path: `/FM_Assessments_Lib/OfficeScripts/criterion_questions_lookup.json`
   - Parse into `Compose_CriterionLookup` via `@{json(body('Get_file_content_using_path'))}`.
3. **Initialize Variables:**
   - `arrCriterionResults` (`Array`, initial `[]`)
   - `vRunId` (`String`, `@{workflow()?['run']?['name']}`)

### 2. Loop 2A — Parallel Criterion Research (`C1`–`C8`)
- **Control — Apply to each (`Loop_2A_Research`):**
  - Input: `@{outputs('Compose_CriterionLookup')?['criteria']}` *(8 items: `C1`..`C8`)*
  - **Settings → Concurrency Control:** `ON`, **Degree of Parallelism = `2`** *(max `3` to stay inside Copilot Studio & Bing grounding rate limits)*.
  - Inside `Loop_2A_Research`:
    1. Initialize loop-local retry tracking (`vAttempt = 0`, `vValidJson = false`, `vCriterionPayload = ''`).
    2. **Control — Do until** (`@or(equals(variables('vValidJson'), true), greaterOrEquals(variables('vAttempt'), 2))`, Timeout = `PT10M`):
       - Increment `vAttempt` by `1`.
       - **Microsoft Copilot Studio — Execute Copilot (`RunCriterionResearch`):** Pass all 19 input variables defined in `copilot_studio/action_RunCriterionResearch.md`.
       - **Data Operation — Parse JSON (`Parse_CriterionJSON`):**
         - Content: `@{outputs('RunCriterionResearch')?['body/criterionPayloadJson']}`
         - Schema: exact contents of `schemas/schema_criterion_research_output.json`.
       - **Scope_ValidateResult** (Run after `Parse_CriterionJSON` succeeds): verify `equals(body('Parse_CriterionJSON')?['criterion_code'], item()?['criterion_code'])`, set `vValidJson = true` and `vCriterionPayload = string(body('Parse_CriterionJSON'))`. *(On Parse JSON failure, allow second `Do until` iteration.)*
    3. **SharePoint — Create file (Immutable Audit JSON):**
       - Folder Path: `/FM_Assessments_Lib/AuditJSON/@{triggerOutputs()?['body/AssessmentID']}`
       - File Name: `@{triggerOutputs()?['body/AssessmentID']}_@{item()?['criterion_code']}_@{utcNow('yyyyMMddHHmm')}.json`
       - File Content: `@{variables('vCriterionPayload')}`
    4. **Variables — Append to array variable (`arrCriterionResults`):**
       - Append `{ "criterion_code": "@{item()?['criterion_code']}", "json": "@{variables('vCriterionPayload')}", "archive_url": "https://<tenant>.sharepoint.com/sites/<site>@{outputs('Create_Audit_JSON_File')?['body/Path']}" }`.

### 3. Post-C8 Synthesis (`SynthesizeModelSummary`)
1. **Data Operation — Select (`Select_CompactCriterionSummaries`):**
   - From: `@{variables('arrCriterionResults')}`
   - Map compact object per criterion (`criterion_code`, `criterion_summary`, `adverse_event_titles`).
2. **Microsoft Copilot Studio — Execute Copilot (`SynthesizeModelSummary`):**
   - Inputs: `assessmentMetadataJson` + `eightCriterionSummariesJson` (`@{string(body('Select_CompactCriterionSummaries'))}`).
3. **Data Operation — Parse JSON (`Parse_ModelSummaryJSON`):**
   - Schema: exact contents of `schemas/schema_model_summary_output.json`.
4. **SharePoint — Create file:**
   - Path: `/FM_Assessments_Lib/AuditJSON/@{triggerOutputs()?['body/AssessmentID']}/@{triggerOutputs()?['body/AssessmentID']}_ModelSummary.json`
   - Content: `@{string(body('Parse_ModelSummaryJSON'))}`.

### 4. Loop 2B — Strictly Sequential Deterministic Workbook Population
1. **SharePoint — Update item** (`FM_Assessment_Intake_Runs`, `Id = @{triggerOutputs()?['body/ID']}`):
   - `WorkflowStatus` = `"05 - Populating Workbook"`
2. **Control — Apply to each (`Loop_2B_PopulateWorkbook`):**
   - Input: `@{variables('arrCriterionResults')}`
   - **Settings → Concurrency Control:** `ON`, **Degree of Parallelism = `1`** *(MANDATORY sequential execution to prevent Excel Online HTTP 423 file-lock errors)*.
   - **Excel Online (Business) — Run script from SharePoint library:**
     - File: `@{triggerOutputs()?['body/WorkbookFileId']}`
     - Script: `/FM_Assessments_Lib/OfficeScripts/02_PopulateWorkbook.osts`
     - Parameters:
       - `criterionJson`: `@{item()?['json']}`
       - `runId`: `@{variables('vRunId')}`
       - `jsonArchiveUrl`: `https://<tenant>.sharepoint.com/sites/<site>/FM_Assessments_Lib/AuditJSON/@{triggerOutputs()?['body/AssessmentID']}`
     - **Retry Policy:** Type = `Exponential`, Count = `5`, Interval = `PT15S`, Minimum Interval = `PT10S`, Maximum Interval = `PT1M`.
   - Check `outputs('Run_02_PopulateWorkbook')?['body/result/ok'] == true` (fail fast into `Scope_Catch` if `false`).

### 5. Write Model Assessment Summary (`02b_PopulateModelSummary.osts`) & Hand Off to Flow 3
1. **Excel Online (Business) — Run script from SharePoint library:**
   - File: `@{triggerOutputs()?['body/WorkbookFileId']}`
   - Script: `/FM_Assessments_Lib/OfficeScripts/02b_PopulateModelSummary.osts`
   - Parameter `summaryJson`: `@{string(body('Parse_ModelSummaryJSON'))}`
   - **Retry Policy:** Type = `Exponential`, Count = `5`, Interval = `PT15S`, Minimum Interval = `PT1M`.
2. **SharePoint — Update item** (`FM_Assessment_Intake_Runs`, `Id = @{triggerOutputs()?['body/ID']}`):
   - `JSONArchiveURL` = `https://<tenant>.sharepoint.com/sites/<site>/FM_Assessments_Lib/AuditJSON/@{triggerOutputs()?['body/AssessmentID']}`
   - `WorkflowStatus` = `"06 - QA Check"` *(triggers Flow 3)*.
