# 00 — Start Here: Pre-Flight Checklist & Overview

Welcome to the **browser-only A–Z deployment guide** for the **FM Public-Evidence Risk Assessment** pipeline.

You do **not** need PowerShell, Python, CLI tools, or Tenant/Global Admin access on your corporate laptop. Every single step in Guides `01` through `06` runs inside your web browser (**SharePoint Online**, **Excel Online**, **Copilot Studio**, **Power Automate**, and **Microsoft Teams**).

---

## 1. How All the Pieces Connect (Plain-English Map)

```text
+-----------------------------------------------------------------------------+
| 1. SHAREPOINT LIST 1: FM_Assessment_Intake_Runs (Mutable Intake & Status)   |
|    Assessor adds a new Foundation Model row -> WorkflowStatus = 01 - Submitted |
+--------------------------------------+--------------------------------------+
                                       |
                                       v
+-----------------------------------------------------------------------------+
| 2. POWER AUTOMATE FLOW 1 (FM-Flow1-Intake-and-Provisioning)                 |
|    - Validates required intake fields                                       |
|    - Copies Master_v3_BLANK.xlsx -> /FM_Assessments_Lib/Assessments/<ID>/    |
|    - Runs Office Script 01_PopulateMetadata.osts                            |
|    - Sends Stage 0 Boundary Approval to Lead Assessor in Microsoft Teams    |
+--------------------------------------+--------------------------------------+
                                       | (Approved -> 03 - Research Queued)
                                       v
+-----------------------------------------------------------------------------+
| 3. POWER AUTOMATE FLOW 2 (FM-Flow2-Research-and-Populate)                   |
|    - Reads criterion_questions_lookup.json (C1-C8, 36 questions)            |
|    - Calls Copilot Studio "RunCriterionResearch" (Web Search ON, 2 at once) |
|    - Saves raw JSON files -> /FM_Assessments_Lib/AuditJSON/<ID>/            |
|    - Calls Copilot Studio "SynthesizeModelSummary" (Web Search OFF)         |
|    - Runs 02_PopulateWorkbook.osts (1 at a time) + 02b_PopulateModelSummary |
+--------------------------------------+--------------------------------------+
                                       | (Done -> 06 - QA Check)
                                       v
+-----------------------------------------------------------------------------+
| 4. POWER AUTOMATE FLOW 3 (FM-Flow3-QA-Gate-and-Human-Review)                |
|    - Runs 03_ReadControlWarnings.osts to check for hard blockers            |
|    - If blockers exist -> 08 - Rework Required + Teams alert to Assessor    |
|    - If 0 blockers -> 07 - In Human Review + Teams Approval to Reviewers    |
|    - Reviewers inspect Excel Online, sign off cells T6:T41, C18, C20, C21   |
+--------------------------------------+--------------------------------------+
                                       | (Approved -> 09 - Approved for Publication)
                                       v
+-----------------------------------------------------------------------------+
| 5. POWER AUTOMATE FLOW 4A (FM-Flow4A-TwoList-Publish-and-PDF)               |
|    - Runs 04_ReadPublicationSnapshot.osts (strict final gate)               |
|    - Supersedes old versions & writes row to List 2: FM_Published_Catalogue |
|    - Runs 04b_StampPublicationRecord.osts & exports PDF -> /PublishedPDF/   |
|    - Sets List 1 to 10 - Published (Power BI reads ONLY List 2!)            |
+-----------------------------------------------------------------------------+
| 6. FLOW 4B (FM-Flow4B-Daily-Reassessment-Monitor) — KEEP OFF UNTIL TESTED!  |
+-----------------------------------------------------------------------------+
```

---

## 2. Pre-Flight Corporate Access Check (Do This FIRST!)

Before creating a single SharePoint list or Power Automate flow, spend **10 minutes** verifying that your corporate Microsoft 365 tenant policies allow all five capabilities below. In regulated banking and financial environments, **Office Scripts** and **Copilot Studio Web Search** are the two features most commonly restricted by IT.

Test each item in your browser right now. If any check is blocked, send the copy-paste **IT Ticket / Access Request** template to your M365/IT Service Desk before proceeding.

---

### Check (a) — SharePoint Online: Create Lists, Libraries & Manage Permissions

1. Open your browser and navigate to your target SharePoint Governance Site URL (for example, `https://<tenant>.sharepoint.com/sites/<AIGovernanceSite>`).
2. Click the **Home** tab (or **Site contents** via the gear icon ⚙️ in the top-right → **Site contents**).
3. Click **+ New** at the top-left of Site contents.
   - Verify you see both **List** and **Document library** in the dropdown.
4. Click the gear icon ⚙️ → **Site permissions** → **Advanced permissions settings** (or open any existing list → ⚙️ → **List settings** → **Permissions for this list**).
   - Verify you have **Site Owner** or **Full Control** (you must see **Stop Inheriting Permissions** in the ribbon).

> **IT Ticket / Access Request Template (if blocked):**
> "Please grant my account (`<your-email>`) **Site Owner (Full Control)** permissions on the SharePoint Online site `<SITE_URL>` so I can create governance lists, document libraries, indexed columns, and apply read-only folder/list permissions for the FM Public-Evidence Risk Assessment workspace."

---

### Check (b) — Excel Online: `Automate` Tab & SharePoint Office Scripts

1. Upload any temporary test `.xlsx` file (or `03_Resources_Templates/Master_Template/FM_Public_Evidence_Risk_Assessment_Master_v3_BLANK.xlsx`) to any folder you can access on your SharePoint site (e.g. `Shared Documents`).
2. Click the file to open it in **Excel Online** (in your browser — do **not** click "Open in Desktop App").
3. Look at the top ribbon tabs (`File`, `Home`, `Insert`, `Page Layout`, `Formulas`, `Data`, `Review`, `View`, **`Automate`**).
   - Verify the **Automate** tab is visible.
4. Click **Automate** → **New Script**.
   - In the right-hand **Code Editor** pane, verify you can click **Save script**.
5. Click the three dots (`...`) next to the script name (or **Save as** / **Script access** in the Code Editor) and verify you can save or move a script to **a SharePoint site/library** (not only your personal OneDrive).

> **IT Ticket / Access Request Template (if blocked):**
> "Please enable **Office Scripts** (`Allow users to automate tasks using Office Scripts`) and **SharePoint script sharing** (`Allow users to share Office Scripts` / `Share scripts to SharePoint`) in the Microsoft 365 Admin Center for my account (`<your-email>`) and our Power Automate service account so Excel Online scripts can run from our SharePoint Governance site."

---

### Check (c) — Power Automate: Required Connectors & DLP Policy Compatibility

1. Open [https://make.powerautomate.com](https://make.powerautomate.com) in your browser and select the corporate **Environment** you will deploy into (top-right **Environment** picker).
2. In the left navigation, click **+ Create** → **Instant cloud flow** → **Skip** (this is just a quick 2-minute DLP test flow — you will delete it after testing).
3. Verify you can add one action from **each** of these 6 connectors into the **same** flow without seeing a red **"Blocked by Data Loss Prevention (DLP) policy"** banner:
   - **SharePoint** (`When an item is created or modified`, `Update item`, `Create file`)
   - **Excel Online (Business)** — search specifically for **`Run script from SharePoint library`** (if you only see `Run script` and not `Run script from SharePoint library`, check your connector version or SharePoint script sharing setting)
   - **Approvals** (`Start and wait for an approval`)
   - **Microsoft Teams** (`Post message in a chat or channel`)
   - **OneDrive for Business** (`Create file`, `Convert file`, `Delete file` — used by Flow 4A for PDF export)
   - **Microsoft Copilot Studio** (`Execute Copilot`)
4. Click **Save** on the test flow (or **Flow checker**) to confirm no DLP policy conflict error appears between `SharePoint`, `Excel Online (Business)`, `OneDrive for Business`, `Teams`, `Approvals`, and `Microsoft Copilot Studio`.
5. Delete the temporary test flow when done.

> **IT Ticket / Access Request Template (if blocked):**
> "Please review our Power Platform DLP policy in Environment `<ENVIRONMENT_NAME>` to allow the **SharePoint**, **Excel Online (Business)**, **Approvals**, **Microsoft Teams**, **OneDrive for Business**, and **Microsoft Copilot Studio** connectors to operate together in the same Business data group for the FM Public-Evidence Risk Assessment workflows."

---

### Check (d) — Copilot Studio: Custom Agent Creation & Public Web Search Toggle

1. Open [https://copilotstudio.microsoft.com](https://copilotstudio.microsoft.com) in your browser and confirm the top-right **Environment** matches the exact Power Automate environment from Check (c).
2. Click **Agents** (left menu) → **+ New agent** (or **Create**).
   - Verify you have permission to create and **Publish** a custom agent in this environment.
3. Inside a test agent's **Settings** / **Generative AI** / **Knowledge** panel:
   - Verify you can toggle **Web Search** (public Bing grounding) **ON**.
   - Verify you can leave internal enterprise connectors (**SharePoint**, **OneDrive**, **Teams**, **Outlook**) **OFF** (or confirm they are not forced ON by tenant policy).
4. Delete the temporary test agent when done.

> **IT Ticket / Access Request Template (if blocked):**
> "Please grant my account (`<your-email>`) **Environment Maker** (and Copilot Studio author/publish permissions) in Power Platform Environment `<ENVIRONMENT_NAME>`, and allow **Web Search / Public Bing Grounding** for custom Copilot Studio agents evaluating public foundation model documentation."

---

### Check (e) — Microsoft Purview Sensitivity Labels (If Your Tenant Auto-Labels Excel Files)

1. Open the blank workbook you uploaded in Check (b) inside **Excel Online**.
2. Look at the bottom status bar or top title bar for a **Sensitivity** badge (e.g., *Internal*, *Confidential*, *Restricted*).
3. If a sensitivity label is applied automatically, verify you can still run your test Office Script from Check (b) and edit cells in Excel Online without an encryption or "Protected view / cannot edit via script" error.

> **IT Ticket / Access Request Template (if blocked):**
> "Our SharePoint site `<SITE_URL>` applies a Microsoft Purview Sensitivity Label (`<LABEL_NAME>`) that blocks Excel Online Office Scripts from modifying `.xlsx` workbooks in Power Automate. Please exclude the `FM_Assessments_Lib` library from encryption-enforcing labels or authorize our Power Automate service account to edit labeled workbooks."

---

## 3. Fill In Your Environment Details Before Starting

Write these down in Notepad so you can copy-paste them smoothly throughout Guides `01`–`06`:

| Placeholder Used in Guides | Your Actual Value (Fill In) | Notes |
| :--- | :--- | :--- |
| `<SITE_URL>` | `https://<tenant>.sharepoint.com/sites/<AIGovernanceSite>` | Target SharePoint site (no trailing `/`) |
| `<ENVIRONMENT_NAME>` | *(e.g. AI Governance Prod)* | Must be identical in Power Automate & Copilot Studio |
| `<LEAD_ASSESSOR_EMAIL>` | *(e.g. jane.doe@company.com)* | Used for Stage 0 test & fallback alerts |
| `<REVIEWER_EMAILS>` | *(e.g. reviewer1@company.com)* | Must be valid M365 users in your tenant |
| `<GOVERNANCE_CHANNEL>` | *(Teams Team + Channel name)* | Optional for Flow 4B reassessment alerts |

---

## 4. Master Implementation Checklist

Work through each guide strictly in order. Do not skip ahead—later flows depend on exact SharePoint internal column names and exact Office Script filenames from earlier guides.

- [ ] **Guide 00 (This file):** Pre-Flight Corporate Access Checks `(a)` through `(e)` passed (~10–15 min)
- [ ] **[01_SHAREPOINT_BROWSER_SETUP.md](./01_SHAREPOINT_BROWSER_SETUP.md):** Create `FM_Assessments_Lib` + 5 folders, upload `Master_v3_BLANK.xlsx`, create List 1 (`FM_Assessment_Intake_Runs`, 29 columns) & List 2 (`FM_Published_Catalogue`, 35 columns) with exact internal names, configure all Indexed Columns, apply Permission Matrix, and verify URL `Field=` names (~45–60 min)
- [ ] **[02_EXCEL_AND_OFFICE_SCRIPTS_SETUP.md](./02_EXCEL_AND_OFFICE_SCRIPTS_SETUP.md):** Create/upload all 6 `.osts` Office Scripts into `FM_Assessments_Lib/OfficeScripts/`, run quick smoke tests on `01_PopulateMetadata.osts` and `03_ReadControlWarnings.osts` on a temporary workbook copy, then delete the test copy (~25–35 min)
- [ ] **[03_COPILOT_STUDIO_AGENT_SETUP.md](./03_COPILOT_STUDIO_AGENT_SETUP.md):** Create `FM Public-Evidence Governance Research Agent`, disable internal grounding, configure `RunCriterionResearch` (Web Search ON, 19 inputs) & `SynthesizeModelSummary` (Web Search OFF, 2 inputs), test `C1` JSON output in Test Pane, and **Publish** (~30–45 min)
- [ ] **[04_POWER_AUTOMATE_FLOWS_1_AND_2.md](./04_POWER_AUTOMATE_FLOWS_1_AND_2.md):** Upload `criterion_questions_lookup.json`, build `FM-Flow1-Intake-and-Provisioning` and `FM-Flow2-Research-and-Populate` with exact Trigger Conditions, Concurrency (`2` for Loop 2A, `1` for Loop 2B), Exponential Retries, and Try/Catch scopes (~60–75 min)
- [ ] **[05_POWER_AUTOMATE_FLOWS_3_AND_4.md](./05_POWER_AUTOMATE_FLOWS_3_AND_4.md):** Build `FM-Flow3-QA-Gate-and-Human-Review`, `FM-Flow4A-TwoList-Publish-and-PDF`, and `FM-Flow4B-Daily-Reassessment-Monitor` (**leave Flow 4B turned OFF**) (~45–60 min)
- [ ] **[06_END_TO_END_TEST_AND_TROUBLESHOOTING.md](./06_END_TO_END_TEST_AND_TROUBLESHOOTING.md):** Run the full **1-Model Smoke Test** from List 1 intake through Teams Stage 0, Copilot research, Excel Online human review, Teams Stage 3 sign-off, List 2 publication, and PDF archive; clean up test data (~30–45 min)
