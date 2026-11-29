# 01 — SharePoint Online Browser Setup (Library, Lists, Columns & Permissions)

In this guide, you will build the entire SharePoint Online backbone inside your web browser—zero PowerShell required:
1. One Document Library (`FM_Assessments_Lib`) with 5 folders + the blank master workbook
2. **List 1** (`FM_Assessment_Intake_Runs`) — 29 columns (where Assessors submit models and flows track workflow status)
3. **List 2** (`FM_Published_Catalogue`) — 35 columns (read-only published catalogue for consumers & Power BI)
4. Indexed columns and locked-down permissions

---

## Part 1 — Create the Document Library (`FM_Assessments_Lib`) & Upload the Blank Workbook

### Step 1.1 — Create the Library Using Its Exact Internal Name
1. Open your SharePoint site (`<SITE_URL>`) in your browser.
2. Click the gear icon ⚙️ (top right) → **Site contents**.
3. Click **+ New** → **Document library**.
4. In the **Name** box, type **exactly**:
   ```text
   FM_Assessments_Lib
   ```
   *(No spaces! Keep **Show in site navigation** checked.)*
5. Click **Create**.
6. *(Optional display rename)* Click the gear icon ⚙️ → **Library settings** → **More library settings** → **List name, description and navigation** → change **Name** to `FM Assessments Document Library` → click **Save**.
   *(The URL path remains `/FM_Assessments_Lib/`, which is what Power Automate needs.)*

### Step 1.2 — Create the 5 Required Root Folders
Open `FM_Assessments_Lib` (from the left navigation or Site contents) and click **+ New** → **Folder** five times to create these **exact** five folder names at the root of the library:

| Folder Name (Exact Spelling) | Purpose |
| :--- | :--- |
| `_Master` | Holds the blank Master v3 workbook (read-only for assessors) |
| `Assessments` | Flow 1 creates one subfolder here per model: `/Assessments/<AssessmentID>/` |
| `AuditJSON` | Flow 2 saves immutable raw Copilot Studio JSON files here: `/AuditJSON/<AssessmentID>/` |
| `PublishedPDF` | Flow 4A saves final signed-off PDF snapshots here |
| `OfficeScripts` | Stores all 6 `.osts` scripts and `criterion_questions_lookup.json` |

### Step 1.3 — Upload the Blank Master Workbook into `/_Master/`
1. Click into the **`_Master`** folder inside `FM_Assessments_Lib`.
2. Click **Upload** → **Files** (or drag and drop from your laptop).
3. Select this exact file from the repo:
   ```text
   03_Resources_Templates\Master_Template\FM_Public_Evidence_Risk_Assessment_Master_v3_BLANK.xlsx
   ```
4. Wait until the upload finishes and verify the filename inside `/_Master/` is **exact**:
   `FM_Public_Evidence_Risk_Assessment_Master_v3_BLANK.xlsx`

> **Watch out:** Upload `FM_Public_Evidence_Risk_Assessment_Master_v3_BLANK.xlsx` (the **BLANK** file), **NOT** `FM_Public_Evidence_Risk_Assessment_Master_v3.xlsx` and **NOT** the file inside `02_Active_Projects/.../Workbook/`. Flow 1 copies `_BLANK.xlsx` by its exact filename for every new assessment.

---

## Part 2 — CRITICAL BEGINNER WARNING: SharePoint Internal Column Names

Read this carefully before creating a single column in List 1 or List 2!

1. **SharePoint locks a column's Internal Name permanently the moment you click Save.**
   - If you type `Workflow Status` (with a space) when creating a column, SharePoint permanently saves its internal name as `Workflow_x0020_Status`.
   - Even if you later rename the column to `WorkflowStatus`, the internal name **stays** `Workflow_x0020_Status` forever—and every Power Automate expression (`triggerOutputs()?['body/WorkflowStatus/Value']`) will **fail**!
   - **THE GOLDEN RULE:** When creating **every** column, type the **Exact Name to Type FIRST (no spaces)** column from the tables below, click **Save**, and **only AFTER saving** edit the column if you want a prettier display name with spaces.
2. **Do NOT rename the built-in `Title` column to `AssessmentID`.**
   - Every SharePoint list starts with a required `Title` column (`internal_name = Title`). Leave `Title` alone and **make `Title` optional** (instructions below), then create `AssessmentID` as a brand-new column.
3. **Multiple lines of text (`Note`) columns MUST be Plain text.**
   - In **More options**, leave **Use enhanced rich text (Rich text with pictures, tables, and hyperlinks)** turned **OFF**. Otherwise SharePoint wraps your text in HTML `<div>` tags.
4. **Date columns MUST have Include Time = OFF.**
   - In **More options**, verify **Include Time** is **No / OFF** (`DateOnly`).
5. **Choice columns:**
   - Check the **Default value** column carefully. For `DeliveryRoute` (in both lists), set Default value to **None / blank** (not the first choice!). SharePoint sometimes auto-selects the first choice as default—clear it if there is no default listed.

---

## Part 3 — Create List 1: `FM_Assessment_Intake_Runs` (29 Columns)

### Step 3.1 — Create the List
1. Go to `<SITE_URL>` → ⚙️ **Site contents** → **+ New** → **List** → **Blank list**.
2. In **Name**, type **exactly**:
   ```text
   FM_Assessment_Intake_Runs
   ```
3. Click **Create**.
4. *(Optional display rename)* Click ⚙️ → **List settings** → **List name, description and navigation** → change **Name** to `FM Assessment Intake & Runs` and **Description** to `List 1 (Mutable): Active assessment intake, orchestration state, retries, and reassessment run history.` → click **Save**.

### Step 3.2 — Make the Built-in `Title` Column Optional (And Hide It from Forms)
1. In **List settings**, scroll to the **Columns** section and click **`Title`**.
2. Set **Require that this column contains information:** = **No**.
3. Click **OK**.
4. *(Optional, keeps the New Item form clean)* Back in **List settings** → **Advanced settings** → **Allow management of content types?** = **Yes** → **OK** → under **Content Types** click **Item** → click **Title** → select **Hidden (Will not appear in forms)** → **OK**.

### Step 3.3 — Add All 29 Columns to List 1
You can add columns using **+ Add column** in the modern list view (or **Create column** inside **List settings**).

> **Watch out:** Creating **Person or Group** (`User`) and **Unique / Indexed** settings is cleaner in **List settings → Create column**, because modern **+ Add column** sometimes hides **Enforce unique values** or **Allow multiple selections**. You can use **List settings → Create column** for all 29 columns if you prefer one consistent screen!

Create all 29 columns in order using the exact values below:

| Step # | Column Type to Pick in UI | Exact Name to Type FIRST (no spaces) | Choice Values / Settings | Required / Unique / Indexed? | Optional Display Name Rename AFTER Creation |
| :---: | :--- | :--- | :--- | :--- | :--- |
| 1 | Single line of text | `AssessmentID` | Max 255 chars | **Required: Yes**, **Unique: Yes**, **Indexed: Yes** | `Assessment ID` |
| 2 | Single line of text | `OfficialModelName` | Max 255 chars | **Required: Yes**, **Indexed: Yes** | `Official Model Name` |
| 3 | Single line of text | `ModelVersionSnapshot` | Max 255 chars | **Required: Yes** | `Model Version / Snapshot / Family` |
| 4 | Date and time | `ModelReleaseDate` | **Include Time: No** (DateOnly) | Required: No | `Model Release Date` |
| 5 | Single line of text | `Developer` | Max 255 chars | **Required: Yes**, **Indexed: Yes** | `Developer` |
| 6 | Choice | `ModelAvailabilityType` | Choices (1 per line):<br>`Proprietary`<br>`Open-weight`<br>`Open-source`<br>`Other`<br>Default: *(None)* | **Required: Yes** | `Model Availability Type` |
| 7 | Single line of text | `AssessmentJurisdiction` | Max 255 chars | **Required: Yes** | `Assessment Jurisdiction` |
| 8 | Choice | `RouteSpecificAssessment` | Choices:<br>`Yes`<br>`No`<br>**Default value:** `No` | **Required: Yes** | `Route-Specific Assessment?` |
| 9 | Choice | `DeliveryRoute` | Choices:<br>`Developer API`<br>`Managed Cloud Service`<br>`Downloadable Weights`<br>`Self-hosted`<br>`Enterprise Application`<br>`Other`<br>**Default value:** *(None / blank)* | Required: No | `Delivery Route` |
| 10 | Single line of text | `ServiceProviderDistributor` | Max 255 chars | Required: No | `Service Provider / Distributor` |
| 11 | Single line of text | `ServiceName` | Max 255 chars | Required: No | `Service Name` |
| 12 | Single line of text | `PublicServiceTier` | Max 255 chars | Required: No | `Public Service Tier` |
| 13 | Multiple lines of text | `PublicConfigOptions` | **Plain text** (Enhanced rich text: OFF) | Required: No | `Publicly Documented Configuration Options` |
| 14 | Multiple lines of text | `RouteSpecificLimitation` | **Plain text** (Enhanced rich text: OFF) | Required: No | `Route-Specific Scope / Limitation` |
| 15 | Person or Group | `LeadAssessor` | Allow multiple selections: **No**; Allow selection of: **People Only** | **Required: Yes** | `Lead Assessor` |
| 16 | Person or Group | `DesignatedReviewers` | Allow multiple selections: **Yes**; Allow selection of: **People Only** | **Required: Yes** | `Designated Reviewers` |
| 17 | Date and time | `AssessmentStartDate` | **Include Time: No** (DateOnly) | **Required: Yes** | `Assessment Start Date` |
| 18 | Date and time | `TargetReassessmentDate` | **Include Time: No** (DateOnly) | Required: No | `Target Reassessment Date` |
| 19 | Choice | `AssessmentStatus` | Choices:<br>`Not Started`<br>`In Progress`<br>`Under Review`<br>`Completed`<br>`Reassessment Required`<br>`Archived`<br>**Default value:** `Not Started` | **Required: Yes** | `Assessment Status` |
| 20 | Choice | `WorkflowStatus` | Choices:<br>`01 - Submitted`<br>`02 - Boundary Approved`<br>`03 - Research Queued`<br>`04 - Research In Progress`<br>`05 - Populating Workbook`<br>`06 - QA Check`<br>`07 - In Human Review`<br>`08 - Rework Required`<br>`09 - Approved for Publication`<br>`10 - Published`<br>`11 - Reassessment Due`<br>**Default value:** `01 - Submitted` | **Required: Yes**, **Indexed: Yes** | `Workflow Status` |
| 21 | Hyperlink | `WorkbookURL` | Format as: **Hyperlink** (not Picture) | Required: No | `Workbook URL` |
| 22 | Single line of text | `WorkbookFileId` | Max 255 chars | Required: No | `Workbook File ID` |
| 23 | Hyperlink | `JSONArchiveURL` | Format as: **Hyperlink** | Required: No | `JSON Audit Archive URL` |
| 24 | Single line of text | `ResearchRunID` | Max 255 chars | Required: No | `Research Run ID` |
| 25 | Number | `OpenBlockerCount` | Decimal places: `0` (or Automatic) | Required: No | `Open Blocker Count` |
| 26 | Number | `PreReviewAdvisoryCount` | Decimal places: `0` (or Automatic) | Required: No | `Pre-Review Advisory Count` |
| 27 | Multiple lines of text | `ReviewerDecisionNotes` | **Plain text** (Enhanced rich text: OFF) | Required: No | `Reviewer Decision Notes` |
| 28 | Number | `PublishedCatalogueItemID` | Decimal places: `0` (or Automatic) | Required: No | `Published Catalogue Item ID` |
| 29 | Number | `PreviousCatalogueItemID` | Decimal places: `0` (or Automatic) | Required: No, **Indexed: Yes** | `Previous Catalogue Item ID` |

> **Watch out:** Notice the capitalization difference in step 22 vs step 24: `WorkbookFileId` ends in lowercase `d` (`Id`), whereas `AssessmentID`, `ResearchRunID`, `PublishedCatalogueItemID`, and `PreviousCatalogueItemID` end in uppercase `ID`. Match the exact casing!

---

## Part 4 — Create List 2: `FM_Published_Catalogue` (35 Columns)

### Step 4.1 — Create the List
1. Go to `<SITE_URL>` → ⚙️ **Site contents** → **+ New** → **List** → **Blank list**.
2. In **Name**, type **exactly**:
   ```text
   FM_Published_Catalogue
   ```
3. Click **Create**.
4. *(Optional display rename)* Click ⚙️ → **List settings** → **List name, description and navigation** → change **Name** to `FM Published Catalogue` and **Description** to `List 2 (Read-Only for consumers & Power BI): Official Foundation Model Catalogue written ONLY by Flow 4A upon Stage 3 human sign-off. No overall score column.` → click **Save**.
5. Make the built-in **`Title`** column **optional** (and optionally hide it from the Item content type), just like Step 3.2 above.

### Step 4.2 — Add All 35 Columns to List 2

> **Watch out:**
> - List 2 has **NO overall model risk score or rating column**. Do not add one.
> - On List 2, `LeadAssessor` (Step 26) and `Reviewers` (Step 27) are **Single line of text** (`Text`), **NOT** Person columns—because `04_ReadPublicationSnapshot.osts` reads their display names as plain strings from Excel (`C17` and `C18`).
> - Steps 12–19 (`C1_Profile` through `C8_Profile`) all use the **exact same 6 Choice values**. Copy-paste them carefully.

**Shared 6 Choices for `C1_Profile` through `C8_Profile` (1 per line, no default):**
```text
Low observed risk
Moderate observed risk
High observed risk
Critical observed risk
Indeterminate
Assessment incomplete
```

Create all 35 columns in order:

| Step # | Column Type to Pick in UI | Exact Name to Type FIRST (no spaces) | Choice Values / Settings | Required / Unique / Indexed? | Optional Display Name Rename AFTER Creation |
| :---: | :--- | :--- | :--- | :--- | :--- |
| 1 | Single line of text | `AssessmentID` | Max 255 chars | **Required: Yes**, **Unique: Yes**, **Indexed: Yes** | `Assessment ID` |
| 2 | Single line of text | `OfficialModelName` | Max 255 chars | **Required: Yes**, **Indexed: Yes** | `Official Model Name` |
| 3 | Single line of text | `ModelVersionSnapshot` | Max 255 chars | **Required: Yes** | `Model Version / Snapshot / Family` |
| 4 | Date and time | `ModelReleaseDate` | **Include Time: No** (DateOnly) | Required: No | `Model Release Date` |
| 5 | Single line of text | `Developer` | Max 255 chars | **Required: Yes**, **Indexed: Yes** | `Developer` |
| 6 | Choice | `ModelAvailabilityType` | Choices:<br>`Proprietary`<br>`Open-weight`<br>`Open-source`<br>`Other`<br>Default: *(None)* | **Required: Yes** | `Model Availability Type` |
| 7 | Single line of text | `AssessmentJurisdiction` | Max 255 chars | **Required: Yes**, **Indexed: Yes** | `Assessment Jurisdiction` |
| 8 | Choice | `AssessmentLevel` | Choices:<br>`Model-level`<br>`Model + service-route`<br>Default: *(None)* | **Required: Yes** | `Assessment Level` |
| 9 | Choice | `DeliveryRoute` | Choices:<br>`Developer API`<br>`Managed Cloud Service`<br>`Downloadable Weights`<br>`Self-hosted`<br>`Enterprise Application`<br>`Other`<br>**Default value:** *(None / blank)* | Required: No | `Delivery Route` |
| 10 | Single line of text | `ServiceProviderDistributor` | Max 255 chars | Required: No | `Service Provider / Distributor` |
| 11 | Single line of text | `ServiceName` | Max 255 chars | Required: No | `Service Name` |
| 12 | Choice | `C1_Profile` | *(Use the Shared 6 Choices above)*; Default: *(None)* | **Required: Yes** | `C1 Risk Profile` |
| 13 | Choice | `C2_Profile` | *(Use the Shared 6 Choices above)*; Default: *(None)* | **Required: Yes** | `C2 Risk Profile` |
| 14 | Choice | `C3_Profile` | *(Use the Shared 6 Choices above)*; Default: *(None)* | **Required: Yes** | `C3 Risk Profile` |
| 15 | Choice | `C4_Profile` | *(Use the Shared 6 Choices above)*; Default: *(None)* | **Required: Yes** | `C4 Risk Profile` |
| 16 | Choice | `C5_Profile` | *(Use the Shared 6 Choices above)*; Default: *(None)* | **Required: Yes** | `C5 Risk Profile` |
| 17 | Choice | `C6_Profile` | *(Use the Shared 6 Choices above)*; Default: *(None)* | **Required: Yes** | `C6 Risk Profile` |
| 18 | Choice | `C7_Profile` | *(Use the Shared 6 Choices above)*; Default: *(None)* | **Required: Yes** | `C7 Risk Profile` |
| 19 | Choice | `C8_Profile` | *(Use the Shared 6 Choices above)*; Default: *(None)* | **Required: Yes** | `C8 Risk Profile` |
| 20 | Multiple lines of text | `AssessmentSummary` | **Plain text** (Enhanced rich text: OFF) | **Required: Yes** | `Assessment Summary` |
| 21 | Multiple lines of text | `MaterialRiskAreas` | **Plain text** (Enhanced rich text: OFF) | **Required: Yes** | `Material Risk Areas` |
| 22 | Multiple lines of text | `MaterialEvidenceLimitations` | **Plain text** (Enhanced rich text: OFF) | **Required: Yes** | `Material Evidence Limitations` |
| 23 | Multiple lines of text | `RecommendedRestrictions` | **Plain text** (Enhanced rich text: OFF) | **Required: Yes** | `Recommended Restrictions / Considerations` |
| 24 | Multiple lines of text | `DownstreamRequirements` | **Plain text** (Enhanced rich text: OFF) | **Required: Yes** | `Downstream Verification Requirements` |
| 25 | Multiple lines of text | `ReassessmentTriggers` | **Plain text** (Enhanced rich text: OFF) | **Required: Yes** | `Reassessment Triggers` |
| 26 | Single line of text | `LeadAssessor` | Max 255 chars | **Required: Yes** | `Lead Assessor` |
| 27 | Single line of text | `Reviewers` | Max 255 chars | **Required: Yes** | `Reviewers` |
| 28 | Date and time | `AssessmentCompletionDate` | **Include Time: No** (DateOnly) | **Required: Yes** | `Assessment Completion Date` |
| 29 | Date and time | `PublishedDate` | **Include Time: No** (DateOnly) | **Required: Yes**, **Indexed: Yes** | `Published Date` |
| 30 | Date and time | `TargetReassessmentDate` | **Include Time: No** (DateOnly) | Required: No, **Indexed: Yes** | `Target Reassessment Date` |
| 31 | Choice | `CatalogueStatus` | Choices:<br>`Published`<br>`Superseded`<br>`Archived`<br>**Default value:** `Published` | **Required: Yes**, **Indexed: Yes** | `Catalogue Status` |
| 32 | Yes/No | `IsLatestForModel` | **Default value:** `Yes` (`1`) | **Required: Yes**, **Indexed: Yes** | `Is Latest For Model` |
| 33 | Hyperlink | `PDFArchiveURL` | Format as: **Hyperlink** | Required: No | `PDF Archive URL` |
| 34 | Hyperlink | `SourceWorkbookURL` | Format as: **Hyperlink** | **Required: Yes** | `Source Workbook URL` |
| 35 | Number | `IntakeRunItemID` | Decimal places: `0` (or Automatic) | **Required: Yes** | `Intake Run Item ID` |

---

## Part 5 — Configure Indexed Columns in SharePoint UI

Power Automate OData filter queries (`Get items`) and large SharePoint lists require indexes on filtered columns.

1. Open **List 1 (`FM Assessment Intake & Runs`)** → click ⚙️ → **List settings**.
2. Under **Columns**, click **Indexed columns**.
3. Click **Create a new index**, pick the column from **Primary column**, and click **Create**. Repeat for all **5** List 1 indexed columns:
   - `AssessmentID`
   - `OfficialModelName`
   - `Developer`
   - `WorkflowStatus`
   - `PreviousCatalogueItemID`
4. Open **List 2 (`FM Published Catalogue`)** → click ⚙️ → **List settings** → **Indexed columns**.
5. Create indexes for all **8** List 2 indexed columns:
   - `AssessmentID`
   - `OfficialModelName`
   - `Developer`
   - `AssessmentJurisdiction`
   - `PublishedDate`
   - `TargetReassessmentDate`
   - `CatalogueStatus`
   - `IsLatestForModel`

> **Watch out:** When you created `AssessmentID` with **Enforce unique values = Yes**, SharePoint automatically prompted to index it. If it already appears in **Indexed columns**, skip adding it a second time.

---

## Part 6 — Lock Down Permissions (Browser Clicks)

Follow the governance permission matrix so regular Assessors and Power BI consumers can **never** edit `FM_Published_Catalogue` or overwrite the blank `_Master` template.

### Step 6.1 — Lock Down List 2 (`FM_Published_Catalogue`)
1. Open **List 2 (`FM Published Catalogue`)** → click ⚙️ → **List settings** → **Permissions for this list**.
2. Click **Stop Inheriting Permissions** in the top ribbon → click **OK**.
3. Select the checkboxes next to your **Assessors**, **Reviewers**, and **Members** groups → click **Edit User Permissions** → change to **Read** → click **OK**.
4. Verify your **Power Automate Flow Owner / Service Account** (the account whose connections will run Flow 4A) and **Governance Admins / Site Owners** still have **Contribute** or **Full Control**.
5. *(If you have a Catalogue Consumers / Power BI Readers group)* Click **Grant Permissions** → enter the group → click **Show options** → select **Read** → uncheck *Send an email invitation* → click **Share**.

### Step 6.2 — Lock Down Protected Library Folders (`_Master`, `AuditJSON`, `OfficeScripts`, `PublishedPDF`)
Repeat these exact steps for **`_Master`**, **`AuditJSON`**, **`OfficeScripts`**, and **`PublishedPDF`** inside `FM_Assessments_Lib`:
1. Open `FM_Assessments_Lib`.
2. Hover over the folder (start with **`_Master`**) → click the three dots (`...`) → **Manage access**.
3. In the Manage access panel, click the three dots (`...`) at top-right → **Advanced settings**.
4. Click **Stop Inheriting Permissions** in the ribbon → click **OK**.
5. Set permissions to match this table:

| Folder in `FM_Assessments_Lib` | Assessors & Reviewers | Consumers / Power BI | Power Automate Account & Governance Admins |
| :--- | :--- | :--- | :--- |
| **`_Master`** | **Read** | *(Remove access)* | **Read** (for PA) / **Full Control** (for Admins) |
| **`Assessments`** *(leave inheriting)* | **Contribute** | *(Remove access)* | **Contribute** / **Full Control** |
| **`AuditJSON`** | **Read** | *(Remove access)* | **Contribute** / **Full Control** |
| **`PublishedPDF`** | **Read** | **Read** | **Contribute** / **Full Control** |
| **`OfficeScripts`** | **Read** | *(Remove access)* | **Read** (for PA) / **Full Control** (for Admins) |

---

## Part 7 — Self-Check Verification (Do Before Leaving Guide 01)

Verify every internal name in 2 minutes using your browser's address bar:

1. Open **List 1** → ⚙️ → **List settings**.
2. Click **Assessment ID**. Look at the browser URL bar at the end:
   - It MUST end with `&Field=AssessmentID` (NOT `Field=Assessment_x0020_ID`).
3. Go back to **List settings** and check these critical columns:
   - `WorkflowStatus` → URL ends with `&Field=WorkflowStatus`
   - `RouteSpecificAssessment` → URL ends with `&Field=RouteSpecificAssessment`
   - `WorkbookFileId` → URL ends with `&Field=WorkbookFileId`
   - `DesignatedReviewers` → URL ends with `&Field=DesignatedReviewers`
4. Repeat on **List 2** and verify:
   - `C1_Profile` through `C8_Profile` → URL ends with `&Field=C1_Profile` .. `&Field=C8_Profile`
   - `IsLatestForModel` → URL ends with `&Field=IsLatestForModel`
   - `CatalogueStatus` → URL ends with `&Field=CatalogueStatus`
5. If ANY column shows `_x0020_` in the URL, **delete that column right now and re-create it** using the exact no-space name first. Fixing it now takes 30 seconds; debugging it later in Power Automate takes hours.

**Next:** Proceed to [02_EXCEL_AND_OFFICE_SCRIPTS_SETUP.md](./02_EXCEL_AND_OFFICE_SCRIPTS_SETUP.md).
