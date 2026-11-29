# SharePoint Online Two-List Setup Guide

## 1. Architecture Overview
Separating mutable assessment orchestration from the published governance catalogue prevents unvalidated drafts, retries, and rework loops from appearing in consumer views or Power BI dashboards:

- **List 1 — `FM_Assessment_Intake_Runs`** (*Mutable*): Intake records, `WorkflowStatus` orchestration state, `WorkbookFileId`, warning counts, reviewer rework notes, and reassessment history (each reassessment gets a new row).
- **List 2 — `FM_Published_Catalogue`** (*Read-Only for consumers*): Written **only** by Power Automate Flow 4A after Stage 3 human sign-off and `04_ReadPublicationSnapshot.osts` gate pass. Displays 8 separate criterion profiles (`C1_Profile`–`C8_Profile`) with **no overall model score**.
- **Document Library — `FM_Assessments_Lib`**: Houses `/_Master`, `/Assessments`, `/AuditJSON`, `/PublishedPDF`, and `/OfficeScripts`.

---

## 2. Option A: Automated Provisioning via PnP.PowerShell (Recommended)

```powershell
# 1. Install PnP.PowerShell if needed
Install-Module PnP.PowerShell -Scope CurrentUser

# 2. Run idempotent provisioner
cd "c:\Users\ieman\Desktop\FM-Eligibility Assessment\sharepoint"
.\provision_sharepoint.ps1 -SiteUrl "https://<tenant>.sharepoint.com/sites/<AIGovernanceSite>"
```

After running:
1. Uncomment and update the `Set-PnPListPermission` / `Set-PnPListItemPermission` lines in `provision_sharepoint.ps1` with your organization's Entra ID / SharePoint group names, or apply the Permission Matrix in Section 4 via the SharePoint UI.

---

## 3. Option B: Manual SharePoint UI Fallback (If Corporate IT Blocks PnP App Registration)

1. **Create Lists using Exact URL-Safe Internal Names First**:
   - Create a blank list named `FM_Assessment_Intake_Runs` (then rename Display Title to `FM Assessment Intake & Runs` in *List settings → List name, description and navigation*).
   - Create a blank list named `FM_Published_Catalogue` (then rename Display Title to `FM Published Catalogue`).
   - Create a Document Library named `FM_Assessments_Lib` (then rename Display Title to `FM Assessments Document Library`).
2. **Create Columns with Exact Internal Names**:
   - **Critical SharePoint rule**: SharePoint permanently sets a column's *Internal Name* at creation time. Always enter the exact `internal_name` from `sharepoint/sharepoint_schema.json` (e.g., `AssessmentID`, `ModelVersionSnapshot`, `ServiceProviderDistributor`, `WorkbookFileId`) when creating the column, **then** edit the column to give it the human-friendly `display_name`.
   - Enable **Enforce unique values** and **Index** on `AssessmentID` in both lists, and index `WorkflowStatus`, `OfficialModelName`, `Developer`, `AssessmentJurisdiction`, `PublishedDate`, `TargetReassessmentDate`, `CatalogueStatus`, and `IsLatestForModel` as specified in `sharepoint_schema.json`.
3. **Create Library Folders**:
   - Inside `FM_Assessments_Lib`, create the 5 root folders: `_Master`, `Assessments`, `AuditJSON`, `PublishedPDF`, `OfficeScripts`.

---

## 4. Permission Matrix

| Resource | Assessors | Designated Reviewers | Catalogue Consumers & Power BI | Power Automate Service Account | Governance Admins |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **`FM_Assessment_Intake_Runs` (List 1)** | Contribute | Read / Edit (via Teams & Views) | No access (or Read) | **Contribute** | Full Control |
| **`FM_Published_Catalogue` (List 2)** | **Read** | **Read** | **Read** | **Contribute** (Flow 4A only) | Full Control |
| **`FM_Assessments_Lib/_Master`** | **Read** | **Read** | No access | **Read** | Full Control |
| **`FM_Assessments_Lib/Assessments`** | Contribute | Contribute | No access | **Contribute** | Full Control |
| **`FM_Assessments_Lib/AuditJSON`** | **Read** | **Read** | No access | **Contribute** (append-only) | Full Control |
| **`FM_Assessments_Lib/PublishedPDF`** | **Read** | **Read** | **Read** | **Contribute** | Full Control |
| **`FM_Assessments_Lib/OfficeScripts`** | **Read** | **Read** | No access | **Read** | Full Control |

---

## 5. Power BI Connection Guidance

1. Connect Power BI Desktop using **SharePoint Online List (v2.0)** to your site URL.
2. Select **ONLY** `FM_Published_Catalogue` (List 2) — never connect executive dashboards to `FM_Assessment_Intake_Runs` (List 1).
3. Filter by `IsLatestForModel = true` and `CatalogueStatus = "Published"` for current model posture; unfilter `IsLatestForModel` when viewing historical reassessment trends.
4. Display `C1_Profile` through `C8_Profile` as eight separate dimensions; **do not** compute any aggregate numerical risk score or overall model rating in DAX.
