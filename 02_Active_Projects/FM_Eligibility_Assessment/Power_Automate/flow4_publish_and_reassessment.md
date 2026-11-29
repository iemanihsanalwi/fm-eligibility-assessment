# Power Automate Spec: Flow 4A (Two-List Publication Sync & PDF Archive) & Flow 4B (Daily Reassessment Monitor)

---

## Flow 4A — Two-List Publication Sync & PDF Archive

### Trigger & Guardrails
- **Flow Name:** `FM-Flow4A-TwoList-Publish-and-PDF`
- **Trigger:** SharePoint — *When an item is created or modified* on List 1 (`FM_Assessment_Intake_Runs`)
- **Trigger Condition:**
  ```text
  @equals(triggerOutputs()?['body/WorkflowStatus/Value'], '09 - Approved for Publication')
  ```

### Step-by-Step Actions inside `Scope_Try`

#### 1. Enforce Strict Stage 4 Publication Gate (`04_ReadPublicationSnapshot.osts`)
- **Excel Online (Business) — Run script from SharePoint library:**
  - File: `@{triggerOutputs()?['body/WorkbookFileId']}`
  - Script: `/FM_Assessments_Lib/OfficeScripts/04_ReadPublicationSnapshot.osts`
  - **Retry Policy:** `Exponential`, Count = `4`, Interval = `PT15S`.
- **Condition (`@equals(outputs('Run_04_ReadPublicationSnapshot')?['body/result/readyToPublish'], true)`):**
  - **If `false`:**
    - *SharePoint — Update item* (`FM_Assessment_Intake_Runs`, `Id = @{triggerOutputs()?['body/ID']}`):
      - `WorkflowStatus` = `"08 - Rework Required"`
      - `ReviewerDecisionNotes` = `@{concat('Stage 4 publication gate blocked: ', join(outputs('Run_04_ReadPublicationSnapshot')?['body/result/blockers'], ' | '))}`
    - *Microsoft Teams — Post message* to `LeadAssessor` and `DesignatedReviewers` listing exact `blockers` (e.g., blank `Reviewers`, blank `Assessment Completion Date`, unreviewed rows, or missing `Risk Rationale`).
    - *Terminate* (`Status = Succeeded`).

#### 2. Supersede Prior Published Versions in List 2 (`FM_Published_Catalogue`)
- **SharePoint — Get items** on List 2 (`FM_Published_Catalogue`):
  - Filter Query (OData):
    ```text
    OfficialModelName eq '@{replace(outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/OfficialModelName'], '''', '''''')}' and ModelVersionSnapshot eq '@{replace(outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload/ModelVersionSnapshot'], '''', '''''')}' and IsLatestForModel eq 1
    ```
- **Apply to each** over `@{outputs('Get_Prior_Catalogue_Rows')?['body/value']}`:
  - *SharePoint — Update item* (`FM_Published_Catalogue`, `Id = @{item()?['ID']}`):
    - `IsLatestForModel` = `false`
    - `CatalogueStatus` = `"Superseded"`

#### 3. Create New Published Entry in List 2 (`FM_Published_Catalogue`)
- **SharePoint — Create item** in List 2 (`FM_Published_Catalogue`) mapping `outputs('Run_04_ReadPublicationSnapshot')?['body/result/cataloguePayload']`:
  - `AssessmentID`, `OfficialModelName`, `ModelVersionSnapshot`, `ModelReleaseDate`, `Developer`, `ModelAvailabilityType`, `AssessmentJurisdiction`, `AssessmentLevel`, `DeliveryRoute`, `ServiceProviderDistributor`, `ServiceName`
  - `C1_Profile` through `C8_Profile` *(eight separate profiles; zero overall score)*
  - `AssessmentSummary`, `MaterialRiskAreas`, `MaterialEvidenceLimitations`, `RecommendedRestrictions`, `DownstreamRequirements`, `ReassessmentTriggers`
  - `LeadAssessor`, `Reviewers`, `AssessmentCompletionDate`, `TargetReassessmentDate`
  - `PublishedDate` = `@{utcNow('yyyy-MM-dd')}`
  - `CatalogueStatus` = `"Published"`
  - `IsLatestForModel` = `true`
  - `SourceWorkbookURL` = `@{triggerOutputs()?['body/WorkbookURL']}`
  - `IntakeRunItemID` = `@{triggerOutputs()?['body/ID']}`
- Capture `vPublishedCatId = @{outputs('Create_Catalogue_Item')?['body/ID']}`.

#### 4. Stamp Workbook Record Before PDF Export (`04b_StampPublicationRecord.osts`)
- **Excel Online (Business) — Run script from SharePoint library:**
  - File: `@{triggerOutputs()?['body/WorkbookFileId']}`
  - Script: `/FM_Assessments_Lib/OfficeScripts/04b_StampPublicationRecord.osts`
  - Parameters:
    - `publishedCatalogueItemId`: `@{variables('vPublishedCatId')}`
    - `syncStatus`: `Synced to FM_Published_Catalogue (ID @{variables('vPublishedCatId')})`
  - **Retry Policy:** `Exponential`, Count = `4`, Interval = `PT15S`.

#### 5. Export Read-Only PDF Snapshot & Finalize List 1 / List 2 Links
1. **SharePoint — Get file content** using `@{triggerOutputs()?['body/WorkbookFileId']}`.
2. **OneDrive for Business — Create file** (temporary staging) → **Convert file (`PDF`)** → **SharePoint — Create file** at `/FM_Assessments_Lib/PublishedPDF/@{triggerOutputs()?['body/AssessmentID']}_Published_@{utcNow('yyyyMMdd')}.pdf` → delete temporary OneDrive file.
3. **SharePoint — Update item** on List 2 (`FM_Published_Catalogue`, `Id = @{variables('vPublishedCatId')}`):
   - `PDFArchiveURL` = `https://<tenant>.sharepoint.com/sites/<site>@{outputs('Create_PDF_In_SharePoint')?['body/Path']}`
4. **SharePoint — Update item** on List 1 (`FM_Assessment_Intake_Runs`, `Id = @{triggerOutputs()?['body/ID']}`):
   - `WorkflowStatus` = `"10 - Published"`
   - `AssessmentStatus` = `"Completed"`
   - `PublishedCatalogueItemID` = `@{variables('vPublishedCatId')}`

---

## Flow 4B — Scheduled Reassessment Monitor (Daily)

### Trigger
- **Flow Name:** `FM-Flow4B-Daily-Reassessment-Monitor`
- **Trigger:** Recurrence — Frequency = `Day`, Interval = `1`, Time zone = `Singapore Standard Time` (UTC+08:00 / MYT), At hours = `8`, At minutes = `0`.

### Step-by-Step Actions
1. **SharePoint — Get items** on **List 2 (`FM_Published_Catalogue`)**:
   - Filter Query (OData):
     ```text
     CatalogueStatus eq 'Published' and IsLatestForModel eq 1 and TargetReassessmentDate le '@{addDays(utcNow(), 14, 'yyyy-MM-dd')}'
     ```
2. **Apply to each** over `@{outputs('Get_Due_Catalogue_Models')?['body/value']}` (`Concurrency = 1`):
   - **SharePoint — Get items** on **List 1 (`FM_Assessment_Intake_Runs`)** to check if an active reassessment already exists:
     ```text
     PreviousCatalogueItemID eq @{item()?['ID']} and WorkflowStatus ne '10 - Published'
     ```
   - **Condition (`@equals(length(outputs('Check_Existing_Reassessment')?['body/value']), 0)`):**
     - **If `true` (no active reassessment yet):**
       - Post Teams Adaptive Card to Governance Leads / `LeadAssessor` summarizing `OfficialModelName`, `ModelVersionSnapshot`, `TargetReassessmentDate`, and `AssessmentID`, with option to launch reassessment (or optionally auto-create a new row in List 1 `FM_Assessment_Intake_Runs` with `AssessmentID = @{concat(item()?['AssessmentID'], '-R', utcNow('yyyyMM'))}`, `WorkflowStatus = "11 - Reassessment Due"`, `AssessmentStatus = "Reassessment Required"`, and `PreviousCatalogueItemID = @{item()?['ID']}`).
