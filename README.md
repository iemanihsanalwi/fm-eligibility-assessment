# FM Public-Evidence Risk Assessment

![Platform](https://img.shields.io/badge/Platform-Microsoft%20365-0078D4?logo=microsoft&logoColor=white)
![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)
![JSON Schema](https://img.shields.io/badge/JSON%20Schema-Draft--07-000000?logo=json&logoColor=white)
![License](https://img.shields.io/badge/License-MIT-green.svg)
![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)

Regulated enterprises—such as financial institutions—need a rigorous, auditable pipeline to evaluate Foundation Models against public evidence without leaking unvalidated drafts into executive views or collapsing multi-dimensional risks into misleading aggregate scores. **FM Public-Evidence Risk Assessment** solves this by orchestrating Copilot Studio public-web research, deterministic Excel Online Office Scripts, a two-list SharePoint Online governance architecture, and Power Automate Teams approval gates into one reproducible workflow. This repository houses the deployment runbook, schemas, Master v3 workbook templates, PowerShell provisioner, and Python contract test suite.

---

## ✨ Feature Highlights (What It Does)

- 🔍 **Public-Evidence-Only AI Research (Copilot Studio)** — Evaluates a specified foundation model, version, and jurisdiction across 8 governance criteria (`C1`–`C8`, 36 structured questions) using public web grounding only, enforcing source-access attribution, mandatory limitation statements, onboarding deferrals (`ONB-001`–`ONB-027`), and prohibiting aggregate risk scores or approval language.
- 🏛️ **Two-List SharePoint Governance Architecture** — Separates mutable assessment orchestration (`FM_Assessment_Intake_Runs`) from the read-only, Power BI-ready published catalogue (`FM_Published_Catalogue`), backed by `FM_Assessments_Lib` for master templates, immutable raw audit JSON, and published PDF snapshots.
- ⚙️ **Deterministic Excel Workbook Automation (Office Scripts)** — Six TypeScript Office Scripts (`.osts` / `.ts`) handle intake metadata population, URL-deduplicated evidence/question writing, model summary synthesis, automated QA blocker checks, and publication stamping while protecting formula and human-review cells.
- 🔄 **Human-in-the-Loop Orchestration (Power Automate + Teams)** — Four cloud flows coordinate intake provisioning (Flow 1), controlled-concurrency research and population (Flow 2), automated QA gates with Teams reviewer approvals/rework (Flow 3), and catalogue publication plus scheduled reassessment monitoring (Flows 4A/4B).
- ✅ **Cross-Artifact Contract Validation (Python)** — Automated contract testing verifies Draft-07 JSON schemas against synthetic payloads, enum parity against the Master v3 workbook, SharePoint internal column references across Power Automate specs and Office Scripts, and zero formula errors across all 14 protected worksheets.

---

## 🛠️ Tech Stack (Built With)

| Layer | Technologies & Libraries |
| :--- | :--- |
| **Microsoft 365 & Orchestration** | SharePoint Online, Power Automate, Microsoft Copilot Studio, Microsoft Teams (Approvals), Excel Online, Power BI Desktop |
| **Automation & Provisioning** | Office Scripts (TypeScript — `.osts` & `.ts`), PowerShell 7+, `PnP.PowerShell` |
| **Data Contracts & Testing** | JSON Schema (Draft-07), Python 3.10+ (`openpyxl`, `jsonschema`; optional `pywin32` on Windows for Excel COM workbook builders) |

### Repository Structure

```text
FM-Eligibility Assessment/
├── 01_Governance_Admin/
│   └── 2026-11-29_FMEligibility_Deployment_Runbook_v1.0.md
├── 02_Active_Projects/
│   └── FM_Eligibility_Assessment/
│       ├── Copilot_Studio/     # System instructions, actions, bindings spec, question lookup JSON
│       ├── Office_Scripts/     # 6 .osts deployment scripts & editable .ts source counterparts
│       ├── Power_Automate/     # Flow 1–4 specifications, WDL expressions & retry policies
│       ├── SharePoint/         # PnP.PowerShell provisioner, sharepoint_schema.json, setup guide
│       ├── Tests/              # validate_all_contracts.py cross-artifact test suite
│       └── Workbook/           # Working FM_Public_Evidence_Risk_Assessment.xlsx
├── 03_Resources_Templates/
│   ├── Build_Context/          # Master v3 builders, contract extractor, verify_v3.py
│   ├── Master_Template/        # Master_v3.xlsx and Master_v3_BLANK.xlsx templates
│   └── Schemas/                # Canonical Draft-07 JSON Schemas
└── 04_Archive/                 # Dated backups & pre-restructure snapshots
```

---

## 🚀 Getting Started (Prerequisites & Installation)

### Prerequisites

- **Microsoft 365 Licensing & Admin Settings:** M365 E3/E5 (or Business Standard/Premium) with SharePoint Online Site Collection Admin (or List/Library Create) permissions, Office Scripts enabled (`Allow users to automate tasks using Office Scripts` and `Allow SharePoint script sharing`), Power Automate standard connectors + Copilot Studio (`Execute Copilot`), and a Copilot Studio environment.
- **PowerShell:** PowerShell 7+ with the `PnP.PowerShell` module for automated SharePoint provisioning (manual UI fallback steps are documented in [sharepoint_setup_guide.md](02_Active_Projects/FM_Eligibility_Assessment/SharePoint/sharepoint_setup_guide.md)).
- **Python:** Python 3.10+ (tested on Python 3.13.1) for running contract validation. Windows + Microsoft Excel Desktop + `pywin32` are only required if regenerating the Master v3 `.xlsx` templates via `03_Resources_Templates/Build_Context/`.

### Installation

1. **Clone the repository:**

   ```bash
   git clone https://github.com/iemanihsanalwi/fm-eligibility-assessment.git
   cd fm-eligibility-assessment
   ```

2. **Install Python dependencies:**

   ```bash
   pip install openpyxl jsonschema

   # Optional (Windows only, for rebuilding Master v3 workbooks via Excel COM):
   pip install pywin32
   ```

3. **Install PnP.PowerShell (for SharePoint provisioning):**

   ```powershell
   Install-Module PnP.PowerShell -Scope CurrentUser
   ```

4. **Configure local paths & tenant URL:**
   - **Python scripts:** `BASE` is defined at the top of [validate_all_contracts.py](02_Active_Projects/FM_Eligibility_Assessment/Tests/validate_all_contracts.py) and the scripts in `03_Resources_Templates/Build_Context/`. Update `BASE` to match your local clone directory if cloned to a different path.
   - **SharePoint site:** Pass your target governance site URL via the `-SiteUrl` parameter when running `provision_sharepoint.ps1` (no `.env` file is required).

---

## 📖 Usage & Examples

### Step-by-Step Deployment Workflow

1. **Validate all local contracts before deployment:**

   ```bash
   python 02_Active_Projects/FM_Eligibility_Assessment/Tests/validate_all_contracts.py
   ```

2. **Provision SharePoint lists and document library:**

   ```powershell
   cd "02_Active_Projects/FM_Eligibility_Assessment/SharePoint"
   .\provision_sharepoint.ps1 -SiteUrl "https://<tenant>.sharepoint.com/sites/<AIGovernanceSite>"
   ```

3. **Follow the full deployment checklist:**
   Follow [2026-11-29_FMEligibility_Deployment_Runbook_v1.0.md](01_Governance_Admin/2026-11-29_FMEligibility_Deployment_Runbook_v1.0.md) to:
   - Upload `FM_Public_Evidence_Risk_Assessment_Master_v3_BLANK.xlsx`, all 6 `.osts` scripts, and `criterion_questions_lookup.json` to `FM_Assessments_Lib`.
   - Configure the `FM Public-Evidence Governance Research Agent` in Copilot Studio (Web Search **ON** only for `RunCriterionResearch`; internal connectors **OFF**).
   - Build Power Automate Flows 1–4 and connect Power BI Desktop exclusively to `FM_Published_Catalogue`.
   - Execute the **3-Model End-to-End Pilot** before enabling Flow 4B (`FM-Flow4B-Daily-Reassessment-Monitor`).

### Example: Validating a Criterion Payload Against the Draft-07 Schema (Python)

```python
import json
import jsonschema

with open(
    "03_Resources_Templates/Schemas/schema_criterion_research_output.json",
    encoding="utf-8",
) as f:
    criterion_schema = json.load(f)

# Verify the schema itself is valid Draft-07
jsonschema.Draft7Validator.check_schema(criterion_schema)

# Example validation of a payload returned by Copilot Studio (RunCriterionResearch)
sample_payload = {
    "assessment_id": "FM-PEA-2026-001",
    "criterion_code": "C1",
    "research_date": "2026-11-29",
    "source_cutoff_date": "2026-11-29",
    "assessor": "Copilot Studio Research Agent",
    "evidence_register": [],
    "questions": [],
    "adverse_events": [],
    "criterion_summary": {},
}

validator = jsonschema.Draft7Validator(criterion_schema)
errors = sorted(validator.iter_errors(sample_payload), key=lambda e: e.path)
print(f"Validation errors: {len(errors)}")
```

### Example: `MetadataInput` Payload for `01_PopulateMetadata.osts` (Flow 1)

```json
{
  "AssessmentID": "FM-PEA-2026-001",
  "OfficialModelName": "Example Frontier Model",
  "ModelVersionSnapshot": "frontier-v2.0",
  "ModelReleaseDate": "2026-09-15",
  "Developer": "Example AI Labs",
  "ModelAvailabilityType": "Commercial API",
  "AssessmentJurisdiction": "MALAYSIA",
  "LeadAssessor": "AI Governance Team",
  "AssessmentStartDate": "2026-11-29",
  "AssessmentStatus": "In Progress",
  "RouteSpecificAssessment": "No",
  "SharePointIntakeItemID": 1,
  "WorkflowStatus": "03 - Research Queued"
}
```

---

## 🧪 Development & Contributing

### Running Tests & Workbook Checks

Run the full cross-artifact contract validation suite from the repository root:

```bash
python 02_Active_Projects/FM_Eligibility_Assessment/Tests/validate_all_contracts.py
```

To inspect the Master v3 template structure and protection checks:

```bash
python 03_Resources_Templates/Build_Context/verify_v3.py
```

### Contribution Guidelines

1. Preserve the 4-folder functional taxonomy (`01_Governance_Admin/`, `02_Active_Projects/`, `03_Resources_Templates/`, `04_Archive/`).
2. Name new governance or specification documents using `YYYY-MM-DD_Project_DocType_vX.Y` (avoiding bare `FINAL` suffixes).
3. Keep `.ts` and `.osts` script pairs, JSON schemas, and SharePoint column names synchronized across `Power_Automate/` and `SharePoint/`.
4. Open an issue to discuss major changes, or submit a Pull Request after confirming `validate_all_contracts.py` reports **Total failures: 0**.

---

## 📄 License & Credits

- **License:** Distributed under the **MIT License** *(note: no `LICENSE` file is committed in the repository yet—add a `LICENSE` file or substitute an internal organizational license before public distribution)*.
- **Maintainer:** [@iemanihsanalwi](https://github.com/iemanihsanalwi) and project contributors.
