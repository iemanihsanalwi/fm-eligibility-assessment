# Power Automate Spec: Flow 3 — Automated QA Gate & Stage 3 Human Review Routing

## Overview
- **Flow Name:** `FM-Flow3-QA-Gate-and-Human-Review`
- **Trigger:** SharePoint — *When an item is created or modified* on List 1 (`FM_Assessment_Intake_Runs`)
- **Trigger Condition:**
  ```text
  @equals(triggerOutputs()?['body/WorkflowStatus/Value'], '06 - QA Check')
  ```

---

## Step-by-Step Actions inside `Scope_Try` (with `Scope_Catch` fallback to `08 - Rework Required`)

### 1. Run Deterministic QA Script (`03_ReadControlWarnings.osts`)
- **Excel Online (Business) — Run script from SharePoint library:**
  - File: `@{triggerOutputs()?['body/WorkbookFileId']}`
  - Script: `/FM_Assessments_Lib/OfficeScripts/03_ReadControlWarnings.osts`
  - **Retry Policy:** Type = `Exponential`, Count = `4`, Interval = `PT15S`, Minimum Interval = `PT10S`, Maximum Interval = `PT1M`.

### 2. Persist QA Counts on List 1 (`FM_Assessment_Intake_Runs`)
- **SharePoint — Update item** (`Id = @{triggerOutputs()?['body/ID']}`):
  - `OpenBlockerCount` = `@{outputs('Run_03_ReadControlWarnings')?['body/result/hardBlockerCount']}`
  - `PreReviewAdvisoryCount` = `@{outputs('Run_03_ReadControlWarnings')?['body/result/advisoryCount']}`

### 3. Branch on `passStage2Gate`
- **Condition:** `@equals(outputs('Run_03_ReadControlWarnings')?['body/result/passStage2Gate'], true)`

#### Branch A (`false` — Hard Blockers Detected)
1. **SharePoint — Update item** (`FM_Assessment_Intake_Runs`):
   - `WorkflowStatus` = `"08 - Rework Required"`
   - `ReviewerDecisionNotes` = `@{string(outputs('Run_03_ReadControlWarnings')?['body/result/hardBlockers'])}`
2. **Microsoft Teams — Post adaptive card in a chat or channel** to `@{triggerOutputs()?['body/LeadAssessor/Email']}`:
   - Displays `AssessmentID`, `OfficialModelName`, `hardBlockerCount`, formatted `hardBlockers` table (`sheet`, `rowId`, `message`), direct `WorkbookURL` link, and instructions to resolve either by:
     - Re-running targeted criteria in Copilot Studio (`RunCriterionResearch`), OR
     - Opening the workbook and using **Copilot in Excel** (`Copilot in Excel Prompt` — Stage 2B Exception mode), then re-triggering `06 - QA Check`.

#### Branch B (`true` — Automated QA Gate Passed)
1. **SharePoint — Update item** (`FM_Assessment_Intake_Runs`):
   - `WorkflowStatus` = `"07 - In Human Review"`
2. **Prepare Reviewer Email List & Advisory Summary:**
   - *Data Operation — Select* over `@{triggerOutputs()?['body/DesignatedReviewers']}` extracting `Email`, then `join(body('Select_ReviewerEmails'), ';')`.
   - Format `preReviewAdvisories` (`outputs('Run_03_ReadControlWarnings')?['body/result/preReviewAdvisories']`) into a concise Markdown table highlighting any `Adverse evidence requires review` items.
3. **Approvals — Start and wait for an approval:**
   - Approval type: `Approve/Reject - Everyone must approve` *(Wait for all `DesignatedReviewers`)*
   - Title: `Stage 3 Human Validation Required: @{triggerOutputs()?['body/AssessmentID']} — @{triggerOutputs()?['body/OfficialModelName']}`
   - Assigned to: `@{join(body('Select_ReviewerEmails'), ';')}`
   - Item link: `@{triggerOutputs()?['body/WorkbookURL']}`
   - Details:
     - Open the workbook at `WorkbookURL`.
     - Verify cited public sources, adverse events, `Criterion Risk Profile`s (`C1`–`C8`), and `Risk Rationale`s.
     - Complete human-only fields in Excel: `Review status` (`T6:T41`), `Reviewer comments` (`U6:U41`), `Last Reviewed` (`T14:T21`), `Assessment Metadata!C18` (`Reviewers`), `C20` (`Assessment Completion Date`), and `C21` (`Target Reassessment Date`, if authorised).
     - Review Pre-Review Advisories (`@{outputs('Run_03_ReadControlWarnings')?['body/result/advisoryCount']}`): `@{outputs('Compose_AdvisoryMarkdown')}`.
4. **Condition on Approval Outcome (`@equals(outputs('Start_and_wait_for_an_approval')?['body/outcome'], 'Approve')`):**
   - **If `true`:**
     - *SharePoint — Update item* (`FM_Assessment_Intake_Runs`):
       - `WorkflowStatus` = `"09 - Approved for Publication"` *(triggers Flow 4A)*
       - `ReviewerDecisionNotes` = `@{outputs('Start_and_wait_for_an_approval')?['body/responses']}`
   - **If `false`:**
     - *SharePoint — Update item* (`FM_Assessment_Intake_Runs`):
       - `WorkflowStatus` = `"08 - Rework Required"`
       - `ReviewerDecisionNotes` = `@{string(outputs('Start_and_wait_for_an_approval')?['body/responses'])}`
     - *Teams notify* `LeadAssessor` with reviewer rejection comments for Stage 1 or Stage 2B (`Copilot in Excel`) rework.
