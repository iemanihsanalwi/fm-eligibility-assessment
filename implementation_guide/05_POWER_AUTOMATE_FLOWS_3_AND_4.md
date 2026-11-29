# 05 — Power Automate Flows 3 & 4 (QA Gate, Human Review, Publication & Reassessment)

In this guide, you will build the remaining three Power Automate flows in [https://make.powerautomate.com](https://make.powerautomate.com):
1. **Flow 3:** `FM-Flow3-QA-Gate-and-Human-Review`
2. **Flow 4A:** `FM-Flow4A-TwoList-Publish-and-PDF`
3. **Flow 4B:** `FM-Flow4B-Daily-Reassessment-Monitor` *(keep turned **OFF** until Guide 06 passes!)*

Remember from Guide 04: rename every action to the **exact** name shown, and enter expressions via the **Expression (`fx`)** tab (without the outer `@` or `{ }`, except in **Trigger Conditions** where `@` is required).

---

## Part 1 — Build Flow 3: `FM-Flow3-QA-Gate-and-Human-Review`

### Step 1.1 — Create Flow 3 & Set Trigger Condition
1. Go to **+ Create** → **Automated cloud flow**.
2. **Flow name:** `FM-Flow3-QA-Gate-and-Human-Review`
3. Trigger: **SharePoint — `When an item is created or modified`** → **Create**.
   - **Site Address:** `<SITE_URL>`
   - **List Name:** `FM_Assessment_Intake_Runs`
4. Click `...` → **Settings** → **Trigger Conditions** → **+ Add**:
   ```text
   @equals(triggerOutputs()?['body/WorkflowStatus/Value'], '06 - QA Check')
   ```
   Click **Done**.

---

### Step 1.2 — Add `Scope_Try` & Run Deterministic QA Gate (`03_ReadControlWarnings.osts`)
1. Click **+ New step** → **Control — `Scope`**, rename to **`Scope_Try`**.
2. Inside `Scope_Try`, click **Add an action** → **Excel Online (Business) — `Run script from SharePoint library`**, rename to **`Run_03_ReadControlWarnings`**:
   - **Site Address:** `<SITE_URL>`
   - **Document Library:** `FM_Assessments_Lib`
   - **File:** `fx` → `triggerOutputs()?['body/WorkbookFileId']`
   - **Script:** `/FM_Assessments_Lib/OfficeScripts/03_ReadControlWarnings.osts`
   - **Settings → Retry Policy:** `Exponential`, **Count:** `4`, **Interval:** `PT15S`, **Minimum Interval:** `PT10S`, **Maximum Interval:** `PT1M` → **Done**.
3. Click **Add an action** → **SharePoint — `Update item`**, rename to **`Update_Item_QACounts`**:
   - **Site Address:** `<SITE_URL>`
   - **List Name:** `FM_Assessment_Intake_Runs`
   - **Id:** `fx` → `triggerOutputs()?['body/ID']`
   - **OpenBlockerCount:** `fx` → `outputs('Run_03_ReadControlWarnings')?['body/result/hardBlockerCount']`
   - **PreReviewAdvisoryCount:** `fx` → `outputs('Run_03_ReadControlWarnings')?['body/result/advisoryCount']`
   *(Fill any required List 1 fields shown in the action using their matching Dynamic Content from the trigger.)*

---

### Step 1.3 — Branch on `passStage2Gate` (`Condition_PassStage2Gate`)
1. Click **Add an action** → **Control — `Condition`**, rename to **`Condition_PassStage2Gate`**:
   - Left box: `fx` → `outputs('Run_03_ReadControlWarnings')?['body/result/passStage2Gate']`
   - Operator: **`is equal to`**
   - Right box: `fx` → `true`

#### Branch A — Inside `If no` (False — Hard Blockers Detected)
1. **SharePoint — `Update item`**, rename to **`Update_Item_HardBlockers`**:
   - `Id`: `fx` → `triggerOutputs()?['body/ID']`
   - `WorkflowStatus Value`: `08 - Rework Required`
   - `ReviewerDecisionNotes`: `fx` → `string(outputs('Run_03_ReadControlWarnings')?['body/result/hardBlockers'])`
2. **Microsoft Teams — `Post adaptive card in a chat or channel`** *(or **`Post message in a chat or channel`** for simpler setup)*, rename to **`Notify_Teams_HardBlockers`**:
   - **Post as:** `Flow bot`
   - **Post in:** `Chat with Flow bot`
   - **Recipient:** `fx` → `triggerOutputs()?['body/LeadAssessor/Email']`
   - **Message / Card Body:** Include:
     - `AssessmentID`: `@{triggerOutputs()?['body/AssessmentID']}`
     - `OfficialModelName`: `@{triggerOutputs()?['body/OfficialModelName']}`
     - `Hard Blocker Count`: `@{outputs('Run_03_ReadControlWarnings')?['body/result/hardBlockerCount']}`
     - `Hard Blockers`: `@{string(outputs('Run_03_ReadControlWarnings')?['body/result/hardBlockers'])}`
     - `Workbook Link`: `@{triggerOutputs()?['body/WorkbookURL']}`
     - Instructions: *Resolve blockers by re-running targeted criteria in Copilot Studio (`RunCriterionResearch`) OR opening the workbook and using **Copilot in Excel** (`Copilot in Excel Prompt` — Stage 2B Exception mode), then set `WorkflowStatus` back to `06 - QA Check`.*

#### Branch B — Inside `If yes` (True — Automated QA Gate Passed)
1. **SharePoint — `Update item`**, rename to **`Update_Item_InHumanReview`**:
   - `Id`: `fx` → `triggerOutputs()?['body/ID']`
   - `WorkflowStatus Value`: `07 - In Human Review`
2. **Data Operation — `Select`**, rename to **`Select_ReviewerEmails`**:
   - **From:** `fx` → `triggerOutputs()?['body/DesignatedReviewers']`
   - **Map:** Click the small **`T` (Switch Map to text mode)** icon on the right side of the Map field so there is only ONE single text box (not Key/Value pairs!).
   - Inside that single Map box, enter `fx` → `item()?['Email']`

> **Watch out:** Switching `Select` to **Text mode (`T` icon)** is essential! If you leave `Select` in Key-Value mode, `join(body('Select_ReviewerEmails'), ';')` will produce `{"email":"a@b.com"};{"email":"c@d.com"}` and **Approvals** will fail. In Text mode, it produces `a@b.com;c@d.com`.

3. **Data Operation — `Compose`**, rename to **`Compose_AdvisoryMarkdown`**:
   - **Inputs:** `fx` →
     ```text
     if(equals(outputs('Run_03_ReadControlWarnings')?['body/result/advisoryCount'], 0), 'None (0 pre-review advisories).', string(outputs('Run_03_ReadControlWarnings')?['body/result/preReviewAdvisories']))
     ```
4. **Approvals — `Start and wait for an approval`**, rename to **`Start_and_wait_for_an_approval`**:
   - **Approval type:** `Approve/Reject - Everyone must approve` *(Wait for ALL `DesignatedReviewers`)*
   - **Title:** `Stage 3 Human Validation Required: ` + `fx` `triggerOutputs()?['body/AssessmentID']` + ` — ` + `fx` `triggerOutputs()?['body/OfficialModelName']`
   - **Assigned to:** `fx` → `join(body('Select_ReviewerEmails'), ';')`
   - **Item link:** `fx` → `triggerOutputs()?['body/WorkbookURL']`
   - **Item link description:** `Open Assessment Workbook in Excel Online`
   - **Details:** Paste this text (replacing `@{...}` with `fx` chips or pasting directly if using Classic Designer):
     ```text
     Please complete Stage 3 human validation for @{triggerOutputs()?['body/AssessmentID']} (@{triggerOutputs()?['body/OfficialModelName']}):

     1. Open the workbook using the link above.
     2. Verify cited public sources, adverse events, Criterion Risk Profiles (C1-C8), and Risk Rationales.
     3. Complete ALL human-only fields in Excel BEFORE clicking Approve:
        - Public-Evidence Assessment: Review status (T6:T41) and Reviewer comments (U6:U41)
        - Criterion Summary: Last Reviewed (T14:T21)
        - Assessment Metadata: Reviewers (C18), Assessment Completion Date (C20), and Target Reassessment Date (C21, if authorised)
     4. Close Excel Online before clicking Approve so Flow 4A does not hit a file lock.

     Pre-Review Advisories (@{outputs('Run_03_ReadControlWarnings')?['body/result/advisoryCount']}):
     @{outputs('Compose_AdvisoryMarkdown')}
     ```
5. **Control — `Condition`**, rename to **`Condition_Stage3Outcome`**:
   - Left box: `fx` → `outputs('Start_and_wait_for_an_approval')?['body/outcome']`
   - Operator: **`is equal to`**
   - Right box: `Approve`
   - **Inside `If yes` (All Reviewers Approved):**
     - **SharePoint — `Update item`**, rename to **`Update_Item_ApprovedForPub`**:
       - `Id`: `fx` → `triggerOutputs()?['body/ID']`
       - `WorkflowStatus Value`: `09 - Approved for Publication` *(triggers Flow 4A!)*
       - `ReviewerDecisionNotes`: `fx` → `string(outputs('Start_and_wait_for_an_approval')?['body/responses'])`
   - **Inside `If no` (Rejected by a Reviewer):**
     - **SharePoint — `Update item`**, rename to **`Update_Item_Stage3Rejected`**:
       - `Id`: `fx` → `triggerOutputs()?['body/ID']`
       - `WorkflowStatus Value`: `08 - Rework Required`
       - `ReviewerDecisionNotes`: `fx` → `string(outputs('Start_and_wait_for_an_approval')?['body/responses'])`
     - **Microsoft Teams — `Post message in a chat or channel`** to `fx` → `triggerOutputs()?['body/LeadAssessor/Email']` sharing the rejection comments (`string(outputs('Start_and_wait_for_an_approval')?['body/responses'])`) for Stage 1 or Stage 2B (`Copilot in Excel`) rework.

---

### Step 1.4 — Add `Scope_Catch` & Save Flow 3
1. Outside `Scope_Try`, add **Control — `Scope`** named **`Scope_Catch`**.
2. Click `...` → **Configure run after** → uncheck `is successful`, check **`has failed`** and **`is timed out`** → **Done**.
3. Inside `Scope_Catch`, update List 1 `WorkflowStatus = 08 - Rework Required`, write the Flow Run URL to `ReviewerDecisionNotes`, and notify `LeadAssessor/Email` in Teams (same pattern as Flows 1 and 2).
4. Click **Save** → **Flow checker** → confirm **0 Errors**.

---

## Part 2 — Build Flow 4A: `FM-Flow4A-TwoList-Publish-and-PDF`

### Step 2.1 — Create Flow 4A, Set Trigger Condition & Initialize Variable
1. Go to **+ Create** → **Automated cloud flow**.
2. **Flow name:** `FM-Flow4A-TwoList-Publish-and-PDF`
3. Trigger: **SharePoint — `When an item is created or modified`** → **Create**.
   - **Site Address:** `<SITE_URL>`
   - **List Name:** `FM_Assessment_Intake_Runs`
4. Click `...` → **Settings** → **Trigger Conditions** → **+ Add**:
   ```text
   @equals(triggerOutputs()?['body/WorkflowStatus/Value'], '09 - Approved for Publication')
   ```
   Click **Done**.
5. Directly below the trigger (**outside** `Scope_Try`), add **Variable — `Initialize variable`**, rename to **`Init_vPublishedCatId`**:
   - **Name:** `vPublishedCatId`
   - **Type:** `Integer`
   - **Value:** `0`

---

### Step 2.2 — Add `Scope_Try` & Enforce Stage 4 Publication Gate (`04_ReadPublicationSnapshot.osts`)
1. Click **+ New step** → **Control — `Scope`**, rename to **`Scope_Try`**.
2. Inside `Scope_Try`, add **Excel Online (Business) — `Run script from SharePoint library`**, rename to **`Run_04_ReadPublicationSnapshot`**:
   - **Site Address:** `<SITE_URL>`
   - **Document Library:** `FM_Assessments_Lib`
   - **File:** `fx` → `triggerOutputs()?['body/WorkbookFileId']`
   - **Script:** `/FM_Assessments_Lib/OfficeScripts/04_ReadPublicationSnapshot.osts`
   - **Settings → Retry Policy:** `Exponential`, **Count:** `4`, **Interval:** `PT15S` → **Done**.
3. Add **Control — `Condition`**, rename to **`Condition_ReadyToPublish`**:
   - Left box: `fx` → `outputs('Run_04_ReadPublicationSnapshot')?['body/result/readyToPublish']`
   - Operator: **`is equal to`**
   - Right box: `fx` → `true`

#### Inside `If no` (False — Publication Gate Blocked):
1. **SharePoint — `Update item`**, rename to **`Update_Item_Stage4Blocked`**:
   - `Id`: `fx` → `triggerOutputs()?['body/ID']`
   - `WorkflowStatus Value`: `08 - Rework Required`
   - `ReviewerDecisionNotes`: `fx` → `concat('Stage 4 publication gate blocked: ', join(outputs('Run_04_ReadPublicationSnapshot')?['body/result/blockers'], ' | '))`
2. **Microsoft Teams — `Post message in a chat or channel`** to `fx` → `triggerOutputs()?['body/LeadAssessor/Email']` listing the exact `blockers` (`join(outputs('Run_04_ReadPublicationSnapshot')?['body/result/blockers'], ' | ')`).
3. **Control — `Terminate`** (`Status = Succeeded`).

---

### Step 2.3 — Supersede Prior Versions in List 2 (Inside `If yes` Branch)
1. Inside `If yes` (True), add **SharePoint — `Get items`**, rename to **`Get_Prior_Catalogue_Rows`**:
   - **Site Address:** `<SITE_URL>`
   - **List Name:** `FM_Published_Catalogue`
   - **Filter Query:** *(Click **Show advanced options** → paste this exact OData filter, escaping single quotes inside model names)*:
     ```text
     OfficialModelName eq '@{replace(outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/OfficialModelName'], '''', '''''')}' and ModelVersionSnapshot eq '@{replace(outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/ModelVersionSnapshot'], '''', '''''')}' and IsLatestForModel eq 1
     ```
2. Add **Control — `Apply to each`**, rename to **`Loop_SupersedePriorRows`**:
   - **Select an output from previous steps:** `fx` → `outputs('Get_Prior_Catalogue_Rows')?['body/value']`
   - Inside the loop, add **SharePoint — `Update item`**, rename to **`Update_Prior_Catalogue_Superseded`**:
     - **Site Address:** `<SITE_URL>`
     - **List Name:** `FM_Published_Catalogue`
     - **Id:** `fx` → `item()?['ID']`
     - **IsLatestForModel:** `fx` → `false` *(No)*
     - **CatalogueStatus Value:** `Superseded`
     *(Fill any required List 2 fields shown in the Update item form using `item()?['<InternalColumnName>']`, e.g. `item()?['AssessmentID']`, etc.)*

---

### Step 2.4 — Create New Published Entry in List 2 (`Create_Catalogue_Item`)
*(Below `Loop_SupersedePriorRows`, still inside `If yes`)*

1. Add **SharePoint — `Create item`**, rename to **`Create_Catalogue_Item`**:
   - **Site Address:** `<SITE_URL>`
   - **List Name:** `FM_Published_Catalogue`
   - Map every field using the **Expression (`fx`)** tab:

| List 2 Column | Value / `fx` Expression |
| :--- | :--- |
| `AssessmentID` | `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/AssessmentID']` |
| `OfficialModelName` | `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/OfficialModelName']` |
| `ModelVersionSnapshot` | `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/ModelVersionSnapshot']` |
| `ModelReleaseDate` | `if(empty(outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/ModelReleaseDate']), null, outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/ModelReleaseDate'])` |
| `Developer` | `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/Developer']` |
| `ModelAvailabilityType Value` | *(Enter custom value)* `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/ModelAvailabilityType']` |
| `AssessmentJurisdiction` | `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/AssessmentJurisdiction']` |
| `AssessmentLevel Value` | *(Enter custom value)* `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/AssessmentLevel']` |
| `DeliveryRoute Value` | *(Enter custom value)* `if(empty(outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/DeliveryRoute']), null, outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/DeliveryRoute'])` |
| `ServiceProviderDistributor` | `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/ServiceProviderDistributor']` |
| `ServiceName` | `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/ServiceName']` |
| `C1_Profile Value` .. `C8_Profile Value` | *(Enter custom value for each)* `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/C1_Profile']` .. `.../C8_Profile` |
| `AssessmentSummary` | `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/AssessmentSummary']` |
| `MaterialRiskAreas` | `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/MaterialRiskAreas']` |
| `MaterialEvidenceLimitations` | `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/MaterialEvidenceLimitations']` |
| `RecommendedRestrictions` | `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/RecommendedRestrictions']` |
| `DownstreamRequirements` | `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/DownstreamRequirements']` |
| `ReassessmentTriggers` | `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/ReassessmentTriggers']` |
| `LeadAssessor` | `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/LeadAssessor']` |
| `Reviewers` | `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/Reviewers']` |
| `AssessmentCompletionDate` | `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/AssessmentCompletionDate']` |
| `TargetReassessmentDate` | `if(empty(outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/TargetReassessmentDate']), null, outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/TargetReassessmentDate'])` |
| `PublishedDate` | `utcNow('yyyy-MM-dd')` |
| `CatalogueStatus Value` | `Published` |
| `IsLatestForModel` | `true` *(Yes)* |
| `SourceWorkbookURL` | `triggerOutputs()?['body/WorkbookURL']` |
| `IntakeRunItemID` | `triggerOutputs()?['body/ID']` |

2. Add **Variable — `Set variable`**, rename to **`Set_vPublishedCatId`**:
   - **Name:** `vPublishedCatId`
   - **Value:** `fx` → `outputs('Create_Catalogue_Item')?['body/ID']`

---

### Step 2.5 — Stamp Workbook (`04b_StampPublicationRecord.osts`), Export PDF & Finalize
1. **Excel Online (Business) — `Run script from SharePoint library`**, rename to **`Run_04b_StampPublicationRecord`**:
   - **Site Address:** `<SITE_URL>`
   - **Document Library:** `FM_Assessments_Lib`
   - **File:** `fx` → `triggerOutputs()?['body/WorkbookFileId']`
   - **Script:** `/FM_Assessments_Lib/OfficeScripts/04b_StampPublicationRecord.osts`
   - **publishedCatalogueItemId:** `fx` → `variables('vPublishedCatId')`
   - **syncStatus:** `fx` → `concat('Synced to FM_Published_Catalogue (ID ', string(variables('vPublishedCatId')), ')')`
   - **Settings → Retry Policy:** `Exponential`, **Count:** `4`, **Interval:** `PT15S` → **Done**.
2. **SharePoint — `Get file content`**, rename to **`Get_Workbook_Content`**:
   - **Site Address:** `<SITE_URL>`
   - **File Identifier:** `fx` → `triggerOutputs()?['body/WorkbookFileId']`
3. **OneDrive for Business — `Create file`**, rename to **`Create_OneDrive_Temp`**:
   - **Folder Path:** `/` *(root or `/TempPDF`)*
   - **File Name:** `fx` `triggerOutputs()?['body/AssessmentID']` + `_temp.xlsx`
   - **File Content:** `fx` → `body('Get_Workbook_Content')`
4. **OneDrive for Business — `Convert file`**, rename to **`Convert_OneDrive_PDF`**:
   - **File:** `fx` → `outputs('Create_OneDrive_Temp')?['body/Id']`
   - **Target type:** `PDF`
5. **SharePoint — `Create file`**, rename to **`Create_PDF_In_SharePoint`**:
   - **Site Address:** `<SITE_URL>`
   - **Folder Path:** `/FM_Assessments_Lib/PublishedPDF`
   - **File Name:** `fx` `triggerOutputs()?['body/AssessmentID']` + `_Published_` + `fx` `utcNow('yyyyMMdd')` + `.pdf`
   - **File Content:** `fx` → `body('Convert_OneDrive_PDF')`
6. **OneDrive for Business — `Delete file`**, rename to **`Delete_OneDrive_Temp`**:
   - **File:** `fx` → `outputs('Create_OneDrive_Temp')?['body/Id']`
7. **SharePoint — `Update item`**, rename to **`Update_List2_PDFArchiveURL`**:
   - **Site Address:** `<SITE_URL>`
   - **List Name:** `FM_Published_Catalogue`
   - **Id:** `fx` → `variables('vPublishedCatId')`
   - **PDFArchiveURL:** `<SITE_URL>` + `fx` `outputs('Create_PDF_In_SharePoint')?['body/Path']`
8. **SharePoint — `Update item`**, rename to **`Update_List1_Published`**:
   - **Site Address:** `<SITE_URL>`
   - **List Name:** `FM_Assessment_Intake_Runs`
   - **Id:** `fx` → `triggerOutputs()?['body/ID']`
   - **WorkflowStatus Value:** `10 - Published`
   - **AssessmentStatus Value:** `Completed`
   - **PublishedCatalogueItemID:** `fx` → `variables('vPublishedCatId')`

### Step 2.6 — Add `Scope_Catch` & Save Flow 4A
1. Outside `Scope_Try`, add **`Scope_Catch`** (`has failed`, `is timed out`) to set `WorkflowStatus = 08 - Rework Required`, log the Flow Run URL in `ReviewerDecisionNotes`, and notify `LeadAssessor/Email` in Teams.
2. Click **Save** → **Flow checker** → verify **0 Errors**.

---

## Part 3 — Build Flow 4B: `FM-Flow4B-Daily-Reassessment-Monitor` (KEEP TURNED OFF!)

> **Watch out:** Build and **Save** Flow 4B now, then immediately **Turn OFF** Flow 4B from its flow details page! Do **NOT** turn Flow 4B on until your 1-model smoke test (Guide 06) and pilot runs pass—otherwise a daily schedule could generate unexpected test reassessment rows.

### Step 3.1 — Create the Scheduled Cloud Flow
1. Go to **+ Create** → **Scheduled cloud flow**.
2. **Flow name:** `FM-Flow4B-Daily-Reassessment-Monitor`
3. **Starting:** Tomorrow's date at `08:00 AM`
4. **Repeat every:** `1` **`Day`** → click **Create**.
5. Click the **Recurrence** trigger → **Show advanced options** (or **Parameters**):
   - **Time zone:** `(UTC+08:00) Kuala Lumpur, Singapore` (`Singapore Standard Time`)
   - **At these hours:** `8`
   - **At these minutes:** `0`

### Step 3.2 — Query Due Models & Check for Active Reassessments
1. **SharePoint — `Get items`**, rename to **`Get_Due_Catalogue_Models`**:
   - **Site Address:** `<SITE_URL>`
   - **List Name:** `FM_Published_Catalogue`
   - **Filter Query:**
     ```text
     CatalogueStatus eq 'Published' and IsLatestForModel eq 1 and TargetReassessmentDate le '@{addDays(utcNow(), 14, 'yyyy-MM-dd')}'
     ```
2. **Control — `Apply to each`**, rename to **`Loop_DueModels`**:
   - **Select an output from previous steps:** `fx` → `outputs('Get_Due_Catalogue_Models')?['body/value']`
   - **Settings → Concurrency Control:** **ON**, **Degree of Parallelism:** **`1`** → **Done**.
   - Inside `Loop_DueModels`:
     1. **SharePoint — `Get items`**, rename to **`Check_Existing_Reassessment`**:
        - **Site Address:** `<SITE_URL>`
        - **List Name:** `FM_Assessment_Intake_Runs`
        - **Filter Query:**
          ```text
          PreviousCatalogueItemID eq @{item()?['ID']} and WorkflowStatus ne '10 - Published'
          ```
     2. **Control — `Condition`**, rename to **`Condition_NoActiveReassessment`**:
        - Left: `fx` → `length(outputs('Check_Existing_Reassessment')?['body/value'])` | **`is equal to`** | Right: `0`
        - **Inside `If yes`:**
          - **Microsoft Teams — `Post message in a chat or channel`** to `<GOVERNANCE_CHANNEL>` (or `item()?['LeadAssessor']`) summarizing `OfficialModelName`, `ModelVersionSnapshot`, `TargetReassessmentDate`, and `AssessmentID`.
          - *(Optional auto-intake)* **SharePoint — `Create item`** in `FM_Assessment_Intake_Runs`:
            - `AssessmentID`: `fx` → `concat(item()?['AssessmentID'], '-R', utcNow('yyyyMM'))`
            - `OfficialModelName`: `fx` → `item()?['OfficialModelName']`
            - `ModelVersionSnapshot`: `fx` → `item()?['ModelVersionSnapshot']`
            - `Developer`: `fx` → `item()?['Developer']`
            - `ModelAvailabilityType Value`: `fx` → `item()?['ModelAvailabilityType/Value']`
            - `AssessmentJurisdiction`: `fx` → `item()?['AssessmentJurisdiction']`
            - `WorkflowStatus Value`: `11 - Reassessment Due`
            - `AssessmentStatus Value`: `Reassessment Required`
            - `PreviousCatalogueItemID`: `fx` → `item()?['ID']`
            *(Note: Because `WorkflowStatus` is `11 - Reassessment Due`, Flow 1 does NOT auto-start until an assessor assigns `LeadAssessor`/`DesignatedReviewers` and changes `WorkflowStatus` to `01 - Submitted`.)*

### Step 3.3 — Save & Turn OFF Flow 4B
1. Click **Save** → **Flow checker** → verify **0 Errors**.
2. Click the back arrow (`←`) to go to Flow 4B's details page.
3. Click **Turn off** in the top toolbar and confirm the status badge says **Off**.

**Next:** Proceed to [06_END_TO_END_TEST_AND_TROUBLESHOOTING.md](./06_END_TO_END_TEST_AND_TROUBLESHOOTING.md).
