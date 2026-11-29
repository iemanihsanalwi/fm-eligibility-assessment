# 04 — Power Automate Flows 1 & 2 (Intake, Provisioning & AI Research)

In this guide, you will upload the question lookup file and build the first two Power Automate cloud flows in your browser at [https://make.powerautomate.com](https://make.powerautomate.com):
1. **Flow 1:** `FM-Flow1-Intake-and-Provisioning`
2. **Flow 2:** `FM-Flow2-Research-and-Populate`

---

## Before You Start: 3 Essential Power Automate Rules

1. **Classic Designer vs. New Designer:**
   - In the top-right bar of the flow editor, you will see a toggle for **New designer**.
   - Both designers work, **but Classic Designer** (toggle **New designer OFF**) puts **Settings** (`Trigger Conditions`, `Concurrency Control`, `Retry Policy`) and **Configure run after** under a single `...` menu on every action, and its **Expression (`fx`)** box is much less prone to cursor glitches when pasting long expressions. You can toggle back and forth at any time.
2. **How to Enter Expressions (`@{...}`) Correctly:**
   - **Never** paste `@{...}` directly as plain text into an action input unless the field accepts mixed text + dynamic chips!
   - Instead, click inside the input box → click the **Expression** (`fx`) tab (in Classic Designer) or click the **⚡ / `fx`** button (in New Designer) → paste the expression **without** the outer `@` or `{ }` (for example, to enter `@{triggerOutputs()?['body/AssessmentID']}`, paste `triggerOutputs()?['body/AssessmentID']` into the `fx` box and click **OK / Add**).
   - **Exception:** In **Settings → Trigger Conditions**, you **MUST** include the leading `@` (for example: `@equals(triggerOutputs()?['body/WorkflowStatus/Value'], '01 - Submitted')`).
   - **Exception:** Inside a **Compose** JSON block or **Approval Details / Teams Message** text box, you can paste text mixed with `@{...}` directly or insert each `fx` chip inline.
3. **Rename Every Action to the Exact Name Shown:**
   - Power Automate expressions like `outputs('Copy_file')?['body/Id']` reference the action's **display name** (with spaces replaced by `_`). Always click `...` → **Rename** on each action and type the exact name shown in this guide.

---

## Pre-Step — Upload `criterion_questions_lookup.json` to SharePoint

Flow 2 reads the 36 governance questions and 27 onboarding IDs (`ONB-001`–`ONB-027`) from SharePoint instead of hardcoding them.

1. Open SharePoint (`<SITE_URL>`) → `FM_Assessments_Lib` → **`OfficeScripts`**.
2. Click **Upload** → **Files** and upload:
   ```text
   02_Active_Projects\FM_Eligibility_Assessment\Copilot_Studio\criterion_questions_lookup.json
   ```
3. Confirm the file appears at `/FM_Assessments_Lib/OfficeScripts/criterion_questions_lookup.json`.

---

## Part 1 — Build Flow 1: `FM-Flow1-Intake-and-Provisioning`

### Step 1.1 — Create the Automated Cloud Flow & Trigger
1. Go to [https://make.powerautomate.com](https://make.powerautomate.com) → confirm top-right **Environment** = `<ENVIRONMENT_NAME>`.
2. Left menu → **+ Create** → **Automated cloud flow**.
3. **Flow name:** `FM-Flow1-Intake-and-Provisioning`
4. Search trigger: **`When an item is created or modified`** (Connector: **SharePoint**) → click **Create**.
5. Configure the Trigger:
   - **Site Address:** `<SITE_URL>`
   - **List Name:** `FM_Assessment_Intake_Runs` *(shows as `FM Assessment Intake & Runs`)*
6. **Set Trigger Condition (CRITICAL — prevents infinite loop!):**
   - Click `...` (or **Settings** tab in New Designer) on the trigger → **Settings** → **Trigger Conditions** → **+ Add**.
   - Paste **exactly**:
     ```text
     @equals(triggerOutputs()?['body/WorkflowStatus/Value'], '01 - Submitted')
     ```
   - Click **Done**.

> **Watch out:** Without this Trigger Condition, every time Flow 1 updates `WorkflowStatus` or `WorkbookURL` on List 1, SharePoint immediately triggers Flow 1 again in an endless loop!

---

### Step 1.2 — Add `Scope_Try` (Main Actions Container)
1. Click **+ New step** → search **`Scope`** (Connector: **Control**) → select **Scope**.
2. Rename it to: **`Scope_Try`**.
3. **All steps 1.3 through 1.7 below go INSIDE `Scope_Try`.**

---

### Step 1.3 — Validate Mandatory Intake & Conditional Route Fields (`Condition_ValidateIntake`)
1. Inside `Scope_Try`, click **Add an action** → search **`Condition`** (Connector: **Control**).
2. Rename it to: **`Condition_ValidateIntake`**.
3. In the left condition box, click **Expression (`fx`)** and paste:
   ```text
   and(
     not(empty(triggerOutputs()?['body/AssessmentID'])),
     not(empty(triggerOutputs()?['body/OfficialModelName'])),
     not(empty(triggerOutputs()?['body/ModelVersionSnapshot'])),
     not(empty(triggerOutputs()?['body/Developer'])),
     not(empty(triggerOutputs()?['body/ModelAvailabilityType/Value'])),
     not(empty(triggerOutputs()?['body/AssessmentJurisdiction'])),
     not(empty(triggerOutputs()?['body/LeadAssessor/DisplayName'])),
     not(empty(triggerOutputs()?['body/AssessmentStartDate'])),
     or(
       not(equals(triggerOutputs()?['body/RouteSpecificAssessment/Value'], 'Yes')),
       and(
         not(empty(triggerOutputs()?['body/DeliveryRoute/Value'])),
         not(empty(triggerOutputs()?['body/ServiceProviderDistributor'])),
         not(empty(triggerOutputs()?['body/ServiceName'])),
         not(empty(triggerOutputs()?['body/RouteSpecificLimitation']))
       )
     )
   )
   ```
   *(If pasting with newlines fails in the `fx` box, paste it on a single line without line breaks.)*
4. Operator: **`is equal to`** | Right box: click **Expression (`fx`)** → type `true` → **OK**.

#### Inside the `If no` (False) Branch of `Condition_ValidateIntake`:
1. Click **Add an action** → **SharePoint — `Update item`**, rename to **`Update_Item_ValidationFailed`**:
   - **Site Address:** `<SITE_URL>`
   - **List Name:** `FM_Assessment_Intake_Runs`
   - **Id:** `fx` → `triggerOutputs()?['body/ID']`
   - **WorkflowStatus Value:** `08 - Rework Required`
   - **ReviewerDecisionNotes:**
     ```text
     Flow 1 intake validation failed: complete all mandatory identity fields and (if RouteSpecificAssessment = Yes) DeliveryRoute, ServiceProviderDistributor, ServiceName, and RouteSpecificLimitation.
     ```
   *(Note: SharePoint `Update item` requires all **Required** columns to be filled or preserved if shown in the form. For any Required column you are not changing—like `AssessmentID`, `OfficialModelName`, etc.—select its matching Dynamic Content from the trigger!)*
2. Click **Add an action** → **Microsoft Teams — `Post message in a chat or channel`**, rename to **`Notify_Teams_ValidationFailed`**:
   - **Post as:** `Flow bot`
   - **Post in:** `Chat with Flow bot`
   - **Recipient:** `fx` → `triggerOutputs()?['body/LeadAssessor/Email']`
   - **Message:** Tell the Lead Assessor which `AssessmentID` failed validation and to fix the missing fields in List 1, then reset `Workflow Status` to `01 - Submitted`.
3. Click **Add an action** → **Control — `Terminate`**, rename to **`Terminate_ValidationFailed`**:
   - **Status:** `Succeeded`

---

### Step 1.4 — Provision Per-Assessment Workbook (Inside `If yes` Branch)
1. Inside the **`If yes` (True)** branch of `Condition_ValidateIntake`, click **Add an action** → **SharePoint — `Create new folder`**, rename to **`Create_Assessment_Folder`**:
   - **Site Address:** `<SITE_URL>`
   - **List or Library:** `FM_Assessments_Lib`
   - **Folder Path:** `Assessments/` followed by `fx` → `triggerOutputs()?['body/AssessmentID']`
2. Click **Add an action** → **SharePoint — `Copy file`**, rename to **`Copy_file`**:
   - **Current Site Address:** `<SITE_URL>`
   - **File to Copy:** Click the folder picker and browse to `/FM_Assessments_Lib/_Master/FM_Public_Evidence_Risk_Assessment_Master_v3_BLANK.xlsx`
   - **Destination Site Address:** `<SITE_URL>`
   - **Destination Folder:** `/FM_Assessments_Lib/Assessments/` followed by `fx` → `triggerOutputs()?['body/AssessmentID']`
   - **If another file is already there:** `Copy with a new name` *(or `Replace` if re-running)*

---

### Step 1.5 — Delay & Populate Workbook Metadata (`01_PopulateMetadata.osts`)
1. Below `Copy_file` (still in `If yes`), click **Add an action** → **Schedule — `Delay`**, rename to **`Delay_Indexing`**:
   - **Count:** `5`
   - **Unit:** `Second`
2. Click **Add an action** → **Data Operation — `Compose`**, rename to **`Compose_MetadataJson`**:
   - Click inside **Inputs** and build this exact JSON object using `fx` expressions for each value:

```json
{
  "AssessmentID": "@{triggerOutputs()?['body/AssessmentID']}",
  "OfficialModelName": "@{triggerOutputs()?['body/OfficialModelName']}",
  "ModelVersionSnapshot": "@{triggerOutputs()?['body/ModelVersionSnapshot']}",
  "ModelReleaseDate": "@{if(empty(triggerOutputs()?['body/ModelReleaseDate']), '', formatDateTime(triggerOutputs()?['body/ModelReleaseDate'], 'yyyy-MM-dd'))}",
  "Developer": "@{triggerOutputs()?['body/Developer']}",
  "ModelAvailabilityType": "@{triggerOutputs()?['body/ModelAvailabilityType/Value']}",
  "AssessmentJurisdiction": "@{triggerOutputs()?['body/AssessmentJurisdiction']}",
  "LeadAssessor": "@{triggerOutputs()?['body/LeadAssessor/DisplayName']}",
  "AssessmentStartDate": "@{formatDateTime(triggerOutputs()?['body/AssessmentStartDate'], 'yyyy-MM-dd')}",
  "AssessmentStatus": "In Progress",
  "RouteSpecificAssessment": "@{coalesce(triggerOutputs()?['body/RouteSpecificAssessment/Value'], 'No')}",
  "DeliveryRoute": "@{coalesce(triggerOutputs()?['body/DeliveryRoute/Value'], '')}",
  "ServiceProviderDistributor": "@{coalesce(triggerOutputs()?['body/ServiceProviderDistributor'], '')}",
  "ServiceName": "@{coalesce(triggerOutputs()?['body/ServiceName'], '')}",
  "PublicServiceTier": "@{coalesce(triggerOutputs()?['body/PublicServiceTier'], '')}",
  "PublicConfigOptions": "@{coalesce(triggerOutputs()?['body/PublicConfigOptions'], '')}",
  "RouteSpecificLimitation": "@{coalesce(triggerOutputs()?['body/RouteSpecificLimitation'], '')}",
  "SharePointIntakeItemID": "@{triggerOutputs()?['body/ID']}",
  "WorkflowStatus": "01 - Submitted"
}
```

> **Watch out:** Notice `ModelReleaseDate` uses `if(empty(...), '', formatDateTime(...))` instead of `coalesce(formatDateTime(...), '')`. In Power Automate, `formatDateTime(null, ...)` crashes if `ModelReleaseDate` is left blank on List 1! Using `if(empty(...))` makes blank release dates completely safe.

3. Click **Add an action** → **Excel Online (Business) — `Run script from SharePoint library`**, rename to **`Run_01_PopulateMetadata`**:
   - **Site Address:** `<SITE_URL>`
   - **Document Library:** `FM_Assessments_Lib`
   - **File:** Click **Enter custom value** → `fx` → `outputs('Copy_file')?['body/Id']`
   - **Script:** Browse to `/FM_Assessments_Lib/OfficeScripts/01_PopulateMetadata.osts`
   - *(Once the script loads, the **`metadataJson`** parameter box appears automatically.)*
   - **metadataJson:** `fx` → `string(outputs('Compose_MetadataJson'))`
4. Configure Retry Policy on **`Run_01_PopulateMetadata`**:
   - Click `...` → **Settings** → **Retry Policy**:
     - **Type:** `Exponential`
     - **Count:** `4`
     - **Interval:** `PT10S`
     - **Minimum Interval:** `PT5S`
     - **Maximum Interval:** `PT1M`
   - Click **Done**.

---

### Step 1.6 — Save Workbook References & Request Stage 0 Boundary Approval
1. Click **Add an action** → **SharePoint — `Update item`**, rename to **`Update_Item_WorkbookRefs`**:
   - **Site Address:** `<SITE_URL>`
   - **List Name:** `FM_Assessment_Intake_Runs`
   - **Id:** `fx` → `triggerOutputs()?['body/ID']`
   - **WorkbookURL:** `fx` → `outputs('Copy_file')?['body/{Link}']`
   - **WorkbookFileId:** `fx` → `outputs('Copy_file')?['body/Id']`
   - **AssessmentStatus Value:** `In Progress`
   *(Again, fill any required List 1 columns using their matching trigger dynamic values.)*
2. Click **Add an action** → **Approvals — `Start and wait for an approval`**, rename to **`Start_and_wait_for_an_approval`**:
   - **Approval type:** `Approve/Reject - First to respond`
   - **Title:** `Stage 0 Boundary Approval: ` + `fx` `triggerOutputs()?['body/AssessmentID']` + ` — ` + `fx` `triggerOutputs()?['body/OfficialModelName']`
   - **Assigned to:** `fx` → `triggerOutputs()?['body/LeadAssessor/Email']`
   - **Item link:** `fx` → `outputs('Copy_file')?['body/{Link}']`
   - **Item link description:** `Open Provisioned Workbook`
   - **Details:** Include Model, Version (`ModelVersionSnapshot`), Developer (`Developer`), Jurisdiction (`AssessmentJurisdiction`), `RouteSpecificAssessment`, and this line:
     `Approving Stage 0 authorizes public-evidence research ONLY. It is not a model endorsement or onboarding approval.`

---

### Step 1.7 — Handle Stage 0 Approval Outcome
1. Click **Add an action** → **Control — `Condition`**, rename to **`Condition_BoundaryApproved`**:
   - Left box: `fx` → `outputs('Start_and_wait_for_an_approval')?['body/outcome']`
   - Operator: **`is equal to`**
   - Right box: `Approve`
2. **Inside `If yes` (Approved):**
   - **SharePoint — `Update item`** (rename **`Update_Item_BoundaryApproved`**):
     - `Id`: `fx` → `triggerOutputs()?['body/ID']`
     - `WorkflowStatus Value`: `02 - Boundary Approved`
   - **SharePoint — `Update item`** (rename **`Update_Item_QueueResearch`**):
     - `Id`: `fx` → `triggerOutputs()?['body/ID']`
     - `WorkflowStatus Value`: `03 - Research Queued` *(this automatically triggers Flow 2!)*
3. **Inside `If no` (Rejected):**
   - **SharePoint — `Update item`** (rename **`Update_Item_BoundaryRejected`**):
     - `Id`: `fx` → `triggerOutputs()?['body/ID']`
     - `WorkflowStatus Value`: `08 - Rework Required`
     - `ReviewerDecisionNotes`: `fx` → `concat('Stage 0 Boundary Rejected: ', coalesce(outputs('Start_and_wait_for_an_approval')?['body/responses']?[0]?['comments'], 'No comment'))`

---

### Step 1.8 — Add `Scope_Catch` (Error Handler) & Save Flow 1
1. Collapse `Scope_Try` and click **+ New step** **OUTSIDE** `Scope_Try` → **Control — `Scope`**, rename to **`Scope_Catch`**.
2. Click `...` on `Scope_Catch` → **Configure run after**:
   - **Uncheck** `is successful`
   - **Check** `has failed` and `is timed out`
   - Click **Done**.
3. Inside `Scope_Catch`:
   - **SharePoint — `Update item`** (rename **`Update_Item_Flow1Error`**):
     - `Id`: `fx` → `triggerOutputs()?['body/ID']`
     - `WorkflowStatus Value`: `08 - Rework Required`
     - `ReviewerDecisionNotes`: `fx` → `concat('Flow 1 failed: https://make.powerautomate.com/environments/', workflow()?['tags']?['environmentName'], '/flows/', workflow()?['name'], '/runs/', workflow()?['run']?['name'])`
   - **Microsoft Teams — `Post message in a chat or channel`** to `fx` → `triggerOutputs()?['body/LeadAssessor/Email']` with the same Flow Run URL.
4. Click **Save** (top right) → click **Flow checker** → verify **0 Errors, 0 Warnings**.

---

## Part 2 — Build Flow 2: `FM-Flow2-Research-and-Populate`

### Step 2.1 — Create Flow 2 & Set Trigger Condition
1. Go to **+ Create** → **Automated cloud flow**.
2. **Flow name:** `FM-Flow2-Research-and-Populate`
3. Trigger: **SharePoint — `When an item is created or modified`** → **Create**.
   - **Site Address:** `<SITE_URL>`
   - **List Name:** `FM_Assessment_Intake_Runs`
4. Click `...` → **Settings** → **Trigger Conditions** → **+ Add**:
   ```text
   @equals(triggerOutputs()?['body/WorkflowStatus/Value'], '03 - Research Queued')
   ```
   Click **Done**.

### Step 2.2 — Initialize Top-Level Variables (MUST Be Outside `Scope_Try`!)

> **Watch out:** Power Automate only allows **Initialize variable** actions at the top level of a flow—never inside a `Scope` or `Apply to each` loop! Put these two actions directly below the Trigger **before** creating `Scope_Try`.

1. Click **+ New step** → **Variable — `Initialize variable`**, rename to **`Init_arrCriterionResults`**:
   - **Name:** `arrCriterionResults`
   - **Type:** `Array`
   - **Value:** `[]`
2. Click **+ New step** → **Variable — `Initialize variable`**, rename to **`Init_vRunId`**:
   - **Name:** `vRunId`
   - **Type:** `String`
   - **Value:** `fx` → `workflow()?['run']?['name']`

---

### Step 2.3 — Create `Scope_Try` & Load Question Lookup
1. Click **+ New step** → **Control — `Scope`**, rename to **`Scope_Try`**.
2. Inside `Scope_Try`:
   - **Action 1 — SharePoint — `Update item`**, rename to **`Update_Item_ResearchStarted`**:
     - `Id`: `fx` → `triggerOutputs()?['body/ID']`
     - `WorkflowStatus Value`: `04 - Research In Progress`
     - `ResearchRunID`: `fx` → `variables('vRunId')`
   - **Action 2 — SharePoint — `Get file content using path`**, rename to **`Get_file_content_using_path`**:
     - **Site Address:** `<SITE_URL>`
     - **File Path:** `/FM_Assessments_Lib/OfficeScripts/criterion_questions_lookup.json`
   - **Action 3 — Data Operation — `Compose`**, rename to **`Compose_CriterionLookup`**:
     - **Inputs:** `fx` → `json(body('Get_file_content_using_path'))`

---

### Step 2.4 — Loop 2A: Parallel Criterion Research (`C1`–`C8`, Concurrency = 2)

> **Watch out (Concurrency Safety):** In Power Automate, variables created with `Initialize variable` are global to the whole flow run. If you run a `Do until` loop that writes to shared variables like `vValidJson` while `Concurrency = 2`, two criteria running at once will overwrite each other's variables!
> Therefore, use the **race-free parallel design below** (every step inside `Loop_2A_Research` uses local `outputs(...)` + an **Exponential Retry Policy** on Copilot Studio). If you ever need an explicit `Do until` retry loop with `vAttempt`/`vValidJson`/`vCriterionPayload`, you must set `Loop_2A_Research` Concurrency to `1`.

1. Inside `Scope_Try`, click **Add an action** → **Control — `Apply to each`**, rename to **`Loop_2A_Research`**.
2. **Select an output from previous steps:** `fx` → `outputs('Compose_CriterionLookup')?['criteria']`
3. Click `...` on `Loop_2A_Research` → **Settings**:
   - **Concurrency Control:** **ON**
   - **Degree of Parallelism:** **`2`** *(do not exceed `3`, or Copilot Studio / Bing Search may throttle requests)*
   - Click **Done**.

Add these **5 actions** inside **`Loop_2A_Research`**:

#### Action 2A.1 — Call Copilot Studio (`RunCriterionResearch`)
1. Click **Add an action** → **Microsoft Copilot Studio — `Execute Copilot`** (or select your `RunCriterionResearch` action on `FM Public-Evidence Governance Research Agent`), rename to **`RunCriterionResearch`**.
2. Pass all **19** inputs using the **Expression (`fx`)** tab for each field:

| Input Variable | Expression to Paste in `fx` Tab |
| :--- | :--- |
| `assessmentId` | `triggerOutputs()?['body/AssessmentID']` |
| `officialModelName` | `triggerOutputs()?['body/OfficialModelName']` |
| `modelVersionSnapshot` | `triggerOutputs()?['body/ModelVersionSnapshot']` |
| `modelReleaseDate` | `coalesce(triggerOutputs()?['body/ModelReleaseDate'], 'Not stated in intake')` |
| `developer` | `triggerOutputs()?['body/Developer']` |
| `modelAvailabilityType` | `triggerOutputs()?['body/ModelAvailabilityType/Value']` |
| `assessmentJurisdiction` | `triggerOutputs()?['body/AssessmentJurisdiction']` |
| `routeSpecificAssessment` | `coalesce(triggerOutputs()?['body/RouteSpecificAssessment/Value'], 'No')` |
| `deliveryRoute` | `if(equals(triggerOutputs()?['body/RouteSpecificAssessment/Value'], 'Yes'), coalesce(triggerOutputs()?['body/DeliveryRoute/Value'], ''), '')` |
| `serviceProviderDistributor` | `if(equals(triggerOutputs()?['body/RouteSpecificAssessment/Value'], 'Yes'), coalesce(triggerOutputs()?['body/ServiceProviderDistributor'], ''), '')` |
| `serviceName` | `if(equals(triggerOutputs()?['body/RouteSpecificAssessment/Value'], 'Yes'), coalesce(triggerOutputs()?['body/ServiceName'], ''), '')` |
| `publicServiceTier` | `if(equals(triggerOutputs()?['body/RouteSpecificAssessment/Value'], 'Yes'), coalesce(triggerOutputs()?['body/PublicServiceTier'], ''), '')` |
| `publicConfigOptions` | `if(equals(triggerOutputs()?['body/RouteSpecificAssessment/Value'], 'Yes'), coalesce(triggerOutputs()?['body/PublicConfigOptions'], ''), '')` |
| `routeSpecificLimitation` | `if(equals(triggerOutputs()?['body/RouteSpecificAssessment/Value'], 'Yes'), coalesce(triggerOutputs()?['body/RouteSpecificLimitation'], ''), '')` |
| `criterionCode` | `item()?['criterion_code']` |
| `criterionName` | `item()?['criterion_name']` |
| `criterionQuestionsJson` | `string(item()?['questions'])` |
| `onboardingCatalogJson` | `string(outputs('Compose_CriterionLookup')?['onboarding_requirements'])` |
| `researchDateIso` | `utcNow('yyyy-MM-dd')` |

3. Click `...` on `RunCriterionResearch` → **Settings** → **Retry Policy**:
   - **Type:** `Exponential`, **Count:** `3`, **Interval:** `PT15S`, **Minimum Interval:** `PT10S`, **Maximum Interval:** `PT1M` → **Done**.

#### Action 2A.2 — Strip Accidental Markdown Fences (`Compose_CleanCriterionJson`)
Even with strict instructions, LLMs occasionally wrap JSON in ```` ```json ```` fences. Clean it automatically:
1. Click **Add an action** → **Data Operation — `Compose`**, rename to **`Compose_CleanCriterionJson`**.
2. **Inputs:** `fx` →
   ```text
   trim(replace(replace(string(outputs('RunCriterionResearch')?['body/criterionPayloadJson']), '```json', ''), '```', ''))
   ```
   *(If your Copilot Studio connector returns the output under `responses` instead of `body/criterionPayloadJson`, adjust the field name after testing once—see Guide 06.)*

#### Action 2A.3 — Validate Strict Draft-07 Schema (`Parse_CriterionJSON`)
1. Click **Add an action** → **Data Operation — `Parse JSON`**, rename to **`Parse_CriterionJSON`**.
2. **Content:** `fx` → `json(outputs('Compose_CleanCriterionJson'))`
3. **Schema:** Paste the entire contents of `03_Resources_Templates/Schemas/schema_criterion_research_output.json` (the same JSON schema from Guide 03, Part 3.3).

#### Action 2A.4 — Verify Matching Criterion Code (`Condition_VerifyCriterionCode`)
1. Click **Add an action** → **Control — `Condition`**, rename to **`Condition_VerifyCriterionCode`**:
   - Left: `fx` → `body('Parse_CriterionJSON')?['criterion_code']` | **`is equal to`** | Right: `fx` → `item()?['criterion_code']`
   - In **`If no`**: add **Control — `Terminate`** (`Status = Failed`, `Message = Criterion code mismatch`).

#### Action 2A.5 — Save Immutable Audit JSON & Append to Array
*(Place directly below `Condition_VerifyCriterionCode` inside `Loop_2A_Research`)*
1. **SharePoint — `Create file`**, rename to **`Create_Audit_JSON_File`**:
   - **Site Address:** `<SITE_URL>`
   - **Folder Path:** `/FM_Assessments_Lib/AuditJSON/` + `fx` `triggerOutputs()?['body/AssessmentID']`
   - **File Name:** `fx` `triggerOutputs()?['body/AssessmentID']` + `_` + `fx` `item()?['criterion_code']` + `_` + `fx` `utcNow('yyyyMMddHHmm')` + `.json`
   - **File Content:** `fx` → `string(body('Parse_CriterionJSON'))`
2. **Variable — `Append to array variable`**, rename to **`Append_CriterionResult`**:
   - **Name:** `arrCriterionResults`
   - **Value:**
     ```json
     {
       "criterion_code": "@{item()?['criterion_code']}",
       "json": "@{string(body('Parse_CriterionJSON'))}",
       "archive_url": "<SITE_URL>@{outputs('Create_Audit_JSON_File')?['body/Path']}"
     }
     ```
     *(Replace `<SITE_URL>` with your actual site URL without a trailing slash, e.g. `https://contoso.sharepoint.com/sites/AIGovernance`.)*

---

### Step 2.5 — Post-C8 Synthesis (`SynthesizeModelSummary`)
*(All actions below sit **outside/below** `Loop_2A_Research`, still inside `Scope_Try`.)*

1. **Data Operation — `Select`**, rename to **`Select_CompactCriterionSummaries`**:
   - **From:** `fx` → `variables('arrCriterionResults')`
   - **Map (key-value mode):**

| Key | Value (use `fx` tab) |
| :--- | :--- |
| `criterion_code` | `item()?['criterion_code']` |
| `criterion` | `json(item()?['json'])?['criterion_summary']?['criterion']` |
| `criterion_risk_profile` | `json(item()?['json'])?['criterion_summary']?['criterion_risk_profile']` |
| `consolidated_finding` | `json(item()?['json'])?['criterion_summary']?['consolidated_finding']` |
| `risk_implication` | `json(item()?['json'])?['criterion_summary']?['risk_implication']` |
| `risk_rationale` | `json(item()?['json'])?['criterion_summary']?['risk_rationale']` |
| `recommended_restrictions` | `json(item()?['json'])?['criterion_summary']?['recommended_restrictions']` |
| `downstream_requirements` | `json(item()?['json'])?['criterion_summary']?['downstream_requirements']` |
| `reassessment_trigger` | `json(item()?['json'])?['criterion_summary']?['reassessment_trigger']` |
| `adverse_events` | `json(item()?['json'])?['adverse_events']` |

2. **Data Operation — `Compose`**, rename to **`Compose_AssessmentMetadata`**:
   ```json
   {
     "AssessmentID": "@{triggerOutputs()?['body/AssessmentID']}",
     "OfficialModelName": "@{triggerOutputs()?['body/OfficialModelName']}",
     "ModelVersionSnapshot": "@{triggerOutputs()?['body/ModelVersionSnapshot']}",
     "Developer": "@{triggerOutputs()?['body/Developer']}",
     "AssessmentJurisdiction": "@{triggerOutputs()?['body/AssessmentJurisdiction']}",
     "RouteSpecificAssessment": "@{coalesce(triggerOutputs()?['body/RouteSpecificAssessment/Value'], 'No')}",
     "AssessmentLevel": "@{if(equals(triggerOutputs()?['body/RouteSpecificAssessment/Value'], 'Yes'), 'Model + service-route', 'Model-level')}"
   }
   ```
3. **Microsoft Copilot Studio — `Execute Copilot`** (`SynthesizeModelSummary`), rename to **`SynthesizeModelSummary`**:
   - `assessmentMetadataJson`: `fx` → `string(outputs('Compose_AssessmentMetadata'))`
   - `eightCriterionSummariesJson`: `fx` → `string(body('Select_CompactCriterionSummaries'))`
4. **Data Operation — `Compose`**, rename to **`Compose_CleanSummaryJson`**:
   - **Inputs:** `fx` → `trim(replace(replace(string(outputs('SynthesizeModelSummary')?['body/modelSummaryJson']), '```json', ''), '```', ''))`
5. **Data Operation — `Parse JSON`**, rename to **`Parse_ModelSummaryJSON`**:
   - **Content:** `fx` → `json(outputs('Compose_CleanSummaryJson'))`
   - **Schema:** Paste the exact contents of `03_Resources_Templates/Schemas/schema_model_summary_output.json` (from Guide 03, Part 4.3).
6. **SharePoint — `Create file`**, rename to **`Create_ModelSummary_JSON_File`**:
   - **Site Address:** `<SITE_URL>`
   - **Folder Path:** `/FM_Assessments_Lib/AuditJSON/` + `fx` `triggerOutputs()?['body/AssessmentID']`
   - **File Name:** `fx` `triggerOutputs()?['body/AssessmentID']` + `_ModelSummary.json`
   - **File Content:** `fx` → `string(body('Parse_ModelSummaryJSON'))`

---

### Step 2.6 — Loop 2B: Strictly Sequential Workbook Population (`Concurrency = 1`)

1. **SharePoint — `Update item`**, rename to **`Update_Item_PopulatingWorkbook`**:
   - `Id`: `fx` → `triggerOutputs()?['body/ID']`
   - `WorkflowStatus Value`: `05 - Populating Workbook`
2. **Control — `Apply to each`**, rename to **`Loop_2B_PopulateWorkbook`**:
   - **Select an output from previous steps:** `fx` → `variables('arrCriterionResults')`
   - **CRITICAL SETTINGS:** Click `...` → **Settings** → **Concurrency Control: ON** → **Degree of Parallelism: `1`** → **Done**.

> **Watch out:** NEVER leave Concurrency OFF or > 1 on `Loop_2B_PopulateWorkbook`! Running two Excel scripts at the same time on the same workbook causes **HTTP 423 Locked** crashes and corrupts Evidence ID deduplication.

3. Inside **`Loop_2B_PopulateWorkbook`**:
   - **Excel Online (Business) — `Run script from SharePoint library`**, rename to **`Run_02_PopulateWorkbook`**:
     - **Site Address:** `<SITE_URL>`
     - **Document Library:** `FM_Assessments_Lib`
     - **File:** `fx` → `triggerOutputs()?['body/WorkbookFileId']`
     - **Script:** `/FM_Assessments_Lib/OfficeScripts/02_PopulateWorkbook.osts`
     - **criterionJson:** `fx` → `item()?['json']`
     - **runId:** `fx` → `variables('vRunId')`
     - **jsonArchiveUrl:** `<SITE_URL>/FM_Assessments_Lib/AuditJSON/` + `fx` `triggerOutputs()?['body/AssessmentID']`
     - **Settings → Retry Policy:** `Exponential`, **Count:** `5`, **Interval:** `PT15S`, **Minimum Interval:** `PT10S`, **Maximum Interval:** `PT1M`.
   - **Control — `Condition`**, rename to **`Condition_CheckPopulateOk`**:
     - Left: `fx` → `outputs('Run_02_PopulateWorkbook')?['body/result/ok']` | **`is equal to`** | Right: `fx` → `true`
     - In **`If no`**: add **Control — `Terminate`** (`Status = Failed`, `Message = 02_PopulateWorkbook returned ok=false`).

---

### Step 2.7 — Write Model Summary (`02b_PopulateModelSummary.osts`) & Hand Off to Flow 3
*(Outside/below `Loop_2B_PopulateWorkbook`, still inside `Scope_Try`.)*

1. **Excel Online (Business) — `Run script from SharePoint library`**, rename to **`Run_02b_PopulateModelSummary`**:
   - **Site Address:** `<SITE_URL>`
   - **Document Library:** `FM_Assessments_Lib`
   - **File:** `fx` → `triggerOutputs()?['body/WorkbookFileId']`
   - **Script:** `/FM_Assessments_Lib/OfficeScripts/02b_PopulateModelSummary.osts`
   - **summaryJson:** `fx` → `string(body('Parse_ModelSummaryJSON'))`
   - **Settings → Retry Policy:** `Exponential`, **Count:** `5`, **Interval:** `PT15S`, **Maximum Interval:** `PT1M`.
2. **SharePoint — `Update item`**, rename to **`Update_Item_QueueQA`**:
   - `Id`: `fx` → `triggerOutputs()?['body/ID']`
   - `JSONArchiveURL`: `<SITE_URL>/FM_Assessments_Lib/AuditJSON/` + `fx` `triggerOutputs()?['body/AssessmentID']`
   - `WorkflowStatus Value`: `06 - QA Check` *(triggers Flow 3!)*

---

### Step 2.8 — Add `Scope_Catch` & Save Flow 2
1. Outside `Scope_Try`, add **Control — `Scope`** named **`Scope_Catch`**.
2. Click `...` → **Configure run after** → uncheck `is successful`, check **`has failed`** and **`is timed out`** → **Done**.
3. Inside `Scope_Catch`:
   - **SharePoint — `Update item`** (`Id = triggerOutputs()?['body/ID']`):
     - `WorkflowStatus Value`: `08 - Rework Required`
     - `ReviewerDecisionNotes`: `fx` → `concat('Flow 2 failed: https://make.powerautomate.com/environments/', workflow()?['tags']?['environmentName'], '/flows/', workflow()?['name'], '/runs/', workflow()?['run']?['name'])`
   - **Microsoft Teams — `Post message in a chat or channel`** to `fx` → `triggerOutputs()?['body/LeadAssessor/Email']` with the Flow Run URL.
4. Click **Save** → **Flow checker** → verify **0 Errors**.

**Next:** Proceed to [05_POWER_AUTOMATE_FLOWS_3_AND_4.md](./05_POWER_AUTOMATE_FLOWS_3_AND_4.md).
