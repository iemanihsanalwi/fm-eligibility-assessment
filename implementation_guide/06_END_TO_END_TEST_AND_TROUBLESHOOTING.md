# 06 — End-to-End 1-Model Smoke Test & Troubleshooting Cheat Sheet

Before running real assessments, prove your entire browser-built pipeline works end-to-end with **1 test model**.

---

## Part 1 — 1-Model Smoke Test Walkthrough

### Step 0 — Confirm Flow On/Off States
In [https://make.powerautomate.com](https://make.powerautomate.com) → **My flows**:
- `FM-Flow1-Intake-and-Provisioning`: **ON**
- `FM-Flow2-Research-and-Populate`: **ON**
- `FM-Flow3-QA-Gate-and-Human-Review`: **ON**
- `FM-Flow4A-TwoList-Publish-and-PDF`: **ON**
- `FM-Flow4B-Daily-Reassessment-Monitor`: **OFF** *(must remain OFF during smoke testing!)*

---

### Step 1 — Create 1 Test Row in SharePoint List 1 (`FM_Assessment_Intake_Runs`)
1. Open List 1 (**`FM Assessment Intake & Runs`**) in SharePoint and click **+ New**.
2. Fill in these exact test values (set yourself as both `LeadAssessor` and `DesignatedReviewers` so all Teams approvals come directly to you):

| List 1 Column | Smoke Test Value |
| :--- | :--- |
| `AssessmentID` (`Assessment ID`) | `FM-SMOKE-2026-001` |
| `OfficialModelName` (`Official Model Name`) | `Claude Sonnet 4` |
| `ModelVersionSnapshot` | `claude-sonnet-4-20250514` |
| `ModelReleaseDate` | `5/22/2025` *(or leave blank to test optional date handling)* |
| `Developer` | `Anthropic` |
| `ModelAvailabilityType` | `Proprietary` |
| `AssessmentJurisdiction` | `MALAYSIA` |
| `RouteSpecificAssessment` | `No` |
| `LeadAssessor` | *(Your own M365 user account)* |
| `DesignatedReviewers` | *(Your own M365 user account)* |
| `AssessmentStartDate` | *(Today's date)* |
| `AssessmentStatus` | `Not Started` |
| `WorkflowStatus` | `01 - Submitted` |

3. Click **Save**.

---

### Step 2 — Watch Flow 1 & Approve Stage 0 in Microsoft Teams
1. Wait 15–30 seconds and open **Flow 1** (`FM-Flow1-Intake-and-Provisioning`) → **28-day run history**.
   - Click the active run and confirm `Condition_ValidateIntake` took the **True** branch, `Copy_file` succeeded, and `Run_01_PopulateMetadata` returned `"ok": true`.
   - Flow 1 will pause in **Running** status at `Start_and_wait_for_an_approval` (waiting for you).
2. Refresh List 1 in SharePoint: confirm `WorkbookURL` and `WorkbookFileId` are populated and `AssessmentStatus` = `In Progress`.
3. Open **Microsoft Teams** → **Approvals** (or **Activity** bell) → find **`Stage 0 Boundary Approval: FM-SMOKE-2026-001 — Claude Sonnet 4`**.
4. Click **Approve** (optional comment: `Smoke test Stage 0 approved`).
5. Within ~10 seconds, Flow 1 finishes (`Succeeded`) and sets List 1 `WorkflowStatus` to `03 - Research Queued`.

---

### Step 3 — Watch Flow 2 Run History, `/AuditJSON/` & Excel Population
1. Open **Flow 2** (`FM-Flow2-Research-and-Populate`) → **28-day run history** (wait 1–5 minutes while Copilot Studio researches `C1`–`C8` at concurrency = `2`).
2. Watch List 1 `WorkflowStatus` transition automatically:
   `03 - Research Queued` → `04 - Research In Progress` → `05 - Populating Workbook` → `06 - QA Check`.
3. Once Flow 2 shows **Succeeded**, verify **SharePoint `/AuditJSON/FM-SMOKE-2026-001/`**:
   - Confirm **9 JSON files** exist: 8 criterion files (`FM-SMOKE-2026-001_C1_...json` through `_C8_...json`) plus `FM-SMOKE-2026-001_ModelSummary.json`.
4. Open the provisioned workbook via the `WorkbookURL` link on List 1 in **Excel Online (Read-Only check first)** and verify:
   - **`Evidence Register`**: populated with `EV-C1-...` through `EV-C8-...` rows and real `https://` URLs.
   - **`Public-Evidence Assessment`**: all 36 rows (`C1-Q01`–`C8-Q03`) populated in columns `G:S`; route-only questions (`C3-Q01..Q04`, `C5-Q02`, `C7-Q01`) show `Not applicable`.
   - **`Criterion Summary`**: rows `14:21` populated in `J:S`, and Model Assessment Summary cells `B25:B29` + `B33` populated with zero prohibited words.
   - **Close the Excel Online browser tab** before Flow 3 runs (or if Flow 3 already started, keep it closed until Flow 3 sends the Teams approval).

---

### Step 4 — Watch Flow 3 & Complete Stage 3 Human Review in Excel Online
1. Open **Flow 3** (`FM-Flow3-QA-Gate-and-Human-Review`) → **28-day run history**.
   - If `OpenBlockerCount = 0` and `passStage2Gate = true`, List 1 `WorkflowStatus` changes to **`07 - In Human Review`**.
   - *(If `OpenBlockerCount > 0`, read `ReviewerDecisionNotes` on List 1 to see which blocker `03_ReadControlWarnings.osts` caught, fix it, and set `WorkflowStatus` back to `06 - QA Check`.)*
2. Open **Microsoft Teams** → **Approvals** → find **`Stage 3 Human Validation Required: FM-SMOKE-2026-001 — Claude Sonnet 4`**.
3. **Before clicking Approve**, click the workbook link in the approval card to open it in **Excel Online** and fill in all required human sign-off cells:
   - **`Public-Evidence Assessment`**: set column **`T` (`T6:T41`, Review status)** to `Reviewed` (or `Accepted`—any allowed status other than blank, `Not reviewed`, or `Rework required`), and add optional notes in **`U6:U41` (`Reviewer comments`)**.
   - **`Criterion Summary`**: enter today's date in column **`T` (`T14:T21`, Last Reviewed)** for all 8 rows `C1`–`C8`.
   - **`Assessment Metadata`**:
     - `C18` (`Reviewers`): enter your name (e.g. `Smoke Test Reviewer`)
     - `C20` (`Assessment Completion Date`): enter today's date
     - `C21` (`Target Reassessment Date`): enter a date 6 or 12 months from today (e.g. `29-Nov-2027`)
4. **CRITICAL:** **Close the Excel Online browser tab** and wait 10 seconds so Excel releases the file lock!

> **Watch out:** If you leave the workbook open in Excel Online and immediately click **Approve** in Teams, Flow 4A's `04_ReadPublicationSnapshot.osts` or `04b_StampPublicationRecord.osts` can hit an **HTTP 423 Locked** error. Always close the workbook tab first.

5. Return to **Teams → Approvals** and click **Approve** (`Smoke test Stage 3 approved`).

---

### Step 5 — Watch Flow 4A & Verify Publication + PDF Archive
1. Open **Flow 4A** (`FM-Flow4A-TwoList-Publish-and-PDF`) → **28-day run history** and wait ~30–60 seconds for it to finish (**Succeeded**).
2. Verify all 4 final outputs:
   - **SharePoint List 1 (`FM_Assessment_Intake_Runs`):** `WorkflowStatus` = **`10 - Published`**, `AssessmentStatus` = **`Completed`**, and `PublishedCatalogueItemID` has the new List 2 item ID (e.g. `1`).
   - **SharePoint List 2 (`FM_Published_Catalogue`):** New row exists for `FM-SMOKE-2026-001` with `CatalogueStatus` = **`Published`**, `IsLatestForModel` = **`Yes`**, all 8 separate `C1_Profile`–`C8_Profile` populated, and a clickable `PDFArchiveURL`.
   - **SharePoint `/FM_Assessments_Lib/PublishedPDF/`:** `FM-SMOKE-2026-001_Published_<YYYYMMDD>.pdf` exists and opens cleanly.
   - **Workbook `Assessment Metadata` (via `WorkbookURL`):** `C50` = `10 - Published`, `C54` = `Synced to FM_Published_Catalogue (ID ...)`, `C55` = List 2 ID.

---

### Step 6 — Clean Up Smoke Test Data (Before Pilot / Production)
1. Delete the test item `FM-SMOKE-2026-001` from **List 1** (`FM_Assessment_Intake_Runs`) and **List 2** (`FM_Published_Catalogue`).
2. Delete folder `/FM_Assessments_Lib/Assessments/FM-SMOKE-2026-001/`.
3. Delete folder `/FM_Assessments_Lib/AuditJSON/FM-SMOKE-2026-001/`.
4. Delete `FM-SMOKE-2026-001_Published_<YYYYMMDD>.pdf` from `/FM_Assessments_Lib/PublishedPDF/`.
5. **Recommended before enabling Flow 4B:** Run the 3-model pilot described in [2026-11-29_FMEligibility_Deployment_Runbook_v1.0.md](../01_Governance_Admin/2026-11-29_FMEligibility_Deployment_Runbook_v1.0.md) (1 frontier route-specific model, 1 opaque/sparse model, 1 open-weight model with an intentional Stage 3 rejection/rework test). Once all 3 pilot runs succeed, **Turn ON Flow 4B** (`FM-Flow4B-Daily-Reassessment-Monitor`).

---

## Part 2 — Beginner Troubleshooting Cheat Sheet

| Error Symptom | Exact Cause | Browser-Only Fix |
| :--- | :--- | :--- |
| **`Action failed: Column 'XYZ' does not exist`** (or `Property 'WorkflowStatus' doesn't exist`) | You created a SharePoint column with a space in its name (e.g. `Workflow Status`), so SharePoint permanently set its internal name to `Workflow_x0020_Status`. | Open the list → ⚙️ **List settings** → click the column → check `&Field=...` in the browser URL bar. If it shows `_x0020_`, **delete the column and recreate it** using the exact no-space `internal_name` from Guide 01 FIRST, then rename the display name afterward. |
| **`HTTP 423 Locked`** on Excel Online `Run script from SharePoint library` | Either `Loop_2B_PopulateWorkbook` has Concurrency > 1 (two scripts hitting the file simultaneously), OR a human reviewer still has the workbook open in Excel Online. | 1) In Flow 2, open `Loop_2B_PopulateWorkbook` → **Settings** → set **Concurrency Control = ON** and **Degree of Parallelism = `1`**. 2) Ensure the **Retry Policy** is `Exponential` (`Count = 5`, `PT15S`). 3) Close all open Excel Online browser tabs of that workbook and re-run. |
| **`Parse JSON` type mismatch** (`Invalid type. Expected String but got Null`) | Copilot Studio returned `null` for an optional string field (e.g. `applicable_service_route`, `provider_response`, or `evidence_limitation`), or `Parse JSON` received a string instead of an object. | 1) Confirm `Parse_CriterionJSON` **Content** uses `json(outputs('Compose_CleanCriterionJson'))`. 2) Check which field returned `null` in the failed run's raw output; if Copilot Studio keeps returning `null` for `evidence_limitation` or `recommended_restriction`, update that field's schema entry in `Parse_CriterionJSON` from `"type": "string"` to `"type": ["string", "null"]` (only for optional non-null-guarded fields) or strengthen the prompt rule to use `""` instead of `null`. |
| **Office Script does not appear in Power Automate dropdown** | The `.osts` script was saved to your personal OneDrive (`/Documents/Office Scripts/`) instead of the SharePoint library, OR SharePoint script sharing is blocked by tenant policy. | Open SharePoint `FM_Assessments_Lib/OfficeScripts/` and confirm all 6 `.osts` files are physically there. In Power Automate's `Run script from SharePoint library`, double-check **Site Address** = `<SITE_URL>` and **Document Library** = `FM_Assessments_Lib`. If still missing, revisit Guide 00 Check (b) IT Ticket. |
| **Flow 1 infinite trigger loop** (runs over and over on the same item) | The **Trigger Condition** on Flow 1's SharePoint trigger was forgotten or entered without the leading `@`. | Open Flow 1 → click `...` on the trigger → **Settings** → **Trigger Conditions** → verify it has `@equals(triggerOutputs()?['body/WorkflowStatus/Value'], '01 - Submitted')`. Save the flow, then cancel any runaway runs in **Run history**. |
| **Copilot Studio returns ```` ```json ```` markdown fences** (causing `json(...)` or `Parse JSON` to fail) | The LLM wrapped its JSON output in markdown code fences despite instructions. | Verify `Compose_CleanCriterionJson` (and `Compose_CleanSummaryJson`) uses: `trim(replace(replace(string(...), '```json', ''), '```', ''))` BEFORE passing into `json(...)` and `Parse JSON`. Also check the Copilot Studio run output in Flow 2 to verify whether the output key is `body/criterionPayloadJson` or another property name from your connector. |
| **Corporate DLP policy blocking a connector** (red error banner on Save / Flow checker) | Your environment's Data Loss Prevention (DLP) policy separates one of the connectors (often `Microsoft Copilot Studio`, `OneDrive for Business`, or `Excel Online (Business)`) into a different data group (Business vs. Non-Business) from `SharePoint`. | Open **Flow checker** to see which two connectors conflict. Submit the **Guide 00 Check (c) IT Ticket** requesting all 6 connectors (`SharePoint`, `Excel Online (Business)`, `Approvals`, `Microsoft Teams`, `OneDrive for Business`, `Microsoft Copilot Studio`) be placed in the same Business DLP group in `<ENVIRONMENT_NAME>`. |
| **Flow 1 crashes with `InvalidTemplate` on `formatDateTime` when `ModelReleaseDate` is blank** | `ModelReleaseDate` is optional on List 1 (`null` when empty), and `formatDateTime(null, 'yyyy-MM-dd')` throws an error before `coalesce()` runs. | In Flow 1's `Compose_MetadataJson`, make sure `ModelReleaseDate` uses `if(empty(triggerOutputs()?['body/ModelReleaseDate']), '', formatDateTime(triggerOutputs()?['body/ModelReleaseDate'], 'yyyy-MM-dd'))` (see Guide 04, Step 1.5). |
| **Flow 4A sets `08 - Rework Required` with `Stage 4 publication gate blocked`** | A reviewer clicked **Approve** in Teams without filling all required human sign-off cells in Excel, OR `04_ReadPublicationSnapshot.osts` found `Not reviewed` rows. | Read `ReviewerDecisionNotes` on List 1 for the exact list of missing cells (usually `T6:T41` Review status, `T14:T21` Last Reviewed, `C18` Reviewers, or `C20` Completion Date). Fill them in Excel Online, close the tab, and set List 1 `WorkflowStatus` back to `09 - Approved for Publication` to re-run Flow 4A. |
