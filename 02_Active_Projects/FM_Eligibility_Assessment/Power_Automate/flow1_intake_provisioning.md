# Power Automate Spec: Flow 1 — Intake Validation, Provisioning & Boundary Approval

## Overview
- **Flow Name:** `FM-Flow1-Intake-and-Provisioning`
- **Trigger:** SharePoint — *When an item is created or modified* on List 1 (`FM_Assessment_Intake_Runs`)
- **Trigger Condition (Settings → Trigger Conditions):**
  ```text
  @equals(triggerOutputs()?['body/WorkflowStatus/Value'], '01 - Submitted')
  ```
  *(Prevents infinite self-trigger loops when Flow 1 updates `WorkflowStatus`.)*

---

## Error Handling Architecture (`Scope` Pattern)
Wrap Steps 1–5 inside `Scope_Try`. Add a parallel `Scope_Catch` configured with **Run after = `has failed`, `is timed out`** on `Scope_Try` to update List 1 `WorkflowStatus = "08 - Rework Required"`, write the error details to `ReviewerDecisionNotes`, and notify `LeadAssessor` in Microsoft Teams with the Flow Run URL.

---

## Step-by-Step Actions inside `Scope_Try`

### 1. Validate Mandatory Intake & Conditional Route Fields (`Condition_ValidateIntake`)
Check required List 1 fields and conditional route fields (`RouteSpecificAssessment = "Yes"`):
```text
@and(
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
- **If `false`:**
  - *SharePoint — Update item* (`FM_Assessment_Intake_Runs`, `Id = @{triggerOutputs()?['body/ID']}`):
    - `WorkflowStatus` = `"08 - Rework Required"`
    - `ReviewerDecisionNotes` = `"Flow 1 intake validation failed: complete all mandatory identity fields and (if RouteSpecificAssessment = Yes) DeliveryRoute, ServiceProviderDistributor, ServiceName, and RouteSpecificLimitation."`
  - *Microsoft Teams — Post message in a chat or channel* to `@{triggerOutputs()?['body/LeadAssessor/Email']}` alerting them to fix the intake row and reset `WorkflowStatus` to `01 - Submitted`.
  - *Terminate* (`Status = Succeeded`).

### 2. Provision Per-Assessment Workbook in `FM_Assessments_Lib`
1. **SharePoint — Create new folder:**
   - Library: `FM_Assessments_Lib`
   - Folder Path: `/Assessments/@{triggerOutputs()?['body/AssessmentID']}`
2. **SharePoint — Copy file:**
   - Source File: `/FM_Assessments_Lib/_Master/FM_Public_Evidence_Risk_Assessment_Master_v3_BLANK.xlsx`
   - Destination Folder: `/FM_Assessments_Lib/Assessments/@{triggerOutputs()?['body/AssessmentID']}`
   - If another file is already there: **Copy with a new name** (or **Replace** on controlled re-provision).
   - Capture outputs:
     - `WorkbookFileId` = `@{outputs('Copy_file')?['body/Id']}` *(or Graph driveItem ID from `Get file metadata` if required by Excel Online connector)*
     - `WorkbookURL` = `https://<tenant>.sharepoint.com/sites/<site>@{outputs('Copy_file')?['body/Path']}`

### 3. Delay & Populate Metadata (`01_PopulateMetadata.osts`)
1. **Delay:** `Count = 5`, `Unit = Second` (`PT5S` — ensures SharePoint file indexing settles before Excel Online opens the workbook).
2. **Compose (`Compose_MetadataJson`):**
   ```json
   {
     "AssessmentID": "@{triggerOutputs()?['body/AssessmentID']}",
     "OfficialModelName": "@{triggerOutputs()?['body/OfficialModelName']}",
     "ModelVersionSnapshot": "@{triggerOutputs()?['body/ModelVersionSnapshot']}",
     "ModelReleaseDate": "@{coalesce(formatDateTime(triggerOutputs()?['body/ModelReleaseDate'], 'yyyy-MM-dd'), '')}",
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
3. **Excel Online (Business) — Run script from SharePoint library:**
   - Location / Document Library: `FM_Assessments_Lib`
   - File: `@{outputs('Copy_file')?['body/Id']}` *(bound to `WorkbookFileId`)*
   - Script: `/FM_Assessments_Lib/OfficeScripts/01_PopulateMetadata.osts`
   - Parameter `metadataJson`: `@{string(outputs('Compose_MetadataJson'))}`
   - **Retry Policy:** Type = `Exponential`, Count = `4`, Interval = `PT10S`, Minimum Interval = `PT5S`, Maximum Interval = `PT1M`.

### 4. Save Workbook References & Request Stage 0 Boundary Approval
1. **SharePoint — Update item** (`FM_Assessment_Intake_Runs`, `Id = @{triggerOutputs()?['body/ID']}`):
   - `WorkbookURL` = `@{outputs('Copy_file')?['body/{Link}']}`
   - `WorkbookFileId` = `@{outputs('Copy_file')?['body/Id']}`
   - `AssessmentStatus` = `"In Progress"`
2. **Approvals — Start and wait for an approval:**
   - Approval type: `Approve/Reject - First to respond`
   - Title: `Stage 0 Boundary Approval: @{triggerOutputs()?['body/AssessmentID']} — @{triggerOutputs()?['body/OfficialModelName']}`
   - Assigned to: `@{triggerOutputs()?['body/LeadAssessor/Email']}`
   - Item link: `@{outputs('Copy_file')?['body/{Link}']}`
   - Details: Model, Version (`ModelVersionSnapshot`), Developer (`Developer`), Jurisdiction (`AssessmentJurisdiction`), `RouteSpecificAssessment`, and explicit note that approval authorizes public-evidence research only (not model endorsement).

### 5. Handle Boundary Approval Outcome
- **Condition:** `@equals(outputs('Start_and_wait_for_an_approval')?['body/outcome'], 'Approve')`
  - **If `true`:**
    - *SharePoint — Update item* (`FM_Assessment_Intake_Runs`):
      - `WorkflowStatus` = `"02 - Boundary Approved"`
    - *SharePoint — Update item* (`FM_Assessment_Intake_Runs`):
      - `WorkflowStatus` = `"03 - Research Queued"` *(triggers Flow 2)*
  - **If `false` (Rejected):**
    - *SharePoint — Update item* (`FM_Assessment_Intake_Runs`):
      - `WorkflowStatus` = `"08 - Rework Required"`
      - `ReviewerDecisionNotes` = `@{concat('Stage 0 Boundary Rejected: ', outputs('Start_and_wait_for_an_approval')?['body/responses']?[0]?['comments'])}`
