import json
import os
import zipfile
import openpyxl
from openpyxl.utils import get_column_letter

BASE = r"c:\Users\ieman\Desktop\FM-Eligibility Assessment"
V3_WB = os.path.join(BASE, "03_Resources_Templates", "Master_Template", "FM_Public_Evidence_Risk_Assessment_Master_v3.xlsx")
SRC_WB = os.path.join(BASE, "04_Archive", "2026", "November", "2026-11-29_FMEvidenceRiskAssessment_Workbook_Backup_v1.0.xlsx")
CONTRACT_JSON = os.path.join(BASE, "03_Resources_Templates", "Build_Context", "workbook_contract.json")

with open(CONTRACT_JSON, encoding="utf-8") as f:
    contract = json.load(f)

wb_f = openpyxl.load_workbook(V3_WB, data_only=False)
wb_v = openpyxl.load_workbook(V3_WB, data_only=True)
wb_src = openpyxl.load_workbook(SRC_WB, data_only=False)

failures = []

def check(cond, msg):
    if not cond:
        failures.append(msg)
        print("FAIL:", msg)
    else:
        print("OK:  ", msg)

# 1. Exact 14 sheets in exact order
check(list(wb_f.sheetnames) == contract["sheets"], f"14 sheets in exact order ({len(wb_f.sheetnames)})")

# 2. 5 intact tables
tables_v3 = []
for s in wb_f.sheetnames:
    for t in wb_f[s].tables.values():
        tables_v3.append((t.name, s, t.ref))
exp_tables = [(t["name"], t["sheet"], t["ref"]) for t in contract["tables"]]
check(tables_v3 == exp_tables, f"5 tables intact: {tables_v3}")

# 3. 54 Defined Names (53 original + WorkflowStatus)
dn_keys = set(wb_f.defined_names.keys())
orig_keys = set(contract["defined_names"].keys())
check(dn_keys == orig_keys | {"WorkflowStatus"} and len(dn_keys) == 54,
      f"Defined names count = {len(dn_keys)} (expected 54 = 53 + WorkflowStatus)")
check("Lists and Definitions" in wb_f.defined_names["WorkflowStatus"].attr_text and "$B$223:$B$233" in wb_f.defined_names["WorkflowStatus"].attr_text,
      f"WorkflowStatus refers_to: {wb_f.defined_names['WorkflowStatus'].attr_text}")

# 4. 7 untouched sheets 100% identical in values/formulas
untouched = [
    "Risk Profile Guidance",
    "Public-Evidence Assessment",
    "Criterion Summary",
    "Evidence Register",
    "Known Adverse Events",
    "Onboarding Evidence Requirement",
    "Template Creation Prompt",
]
for sname in untouched:
    w1, w2 = wb_f[sname], wb_src[sname]
    diffs = []
    for r in range(1, max(w1.max_row, w2.max_row) + 1):
        for c in range(1, max(w1.max_column, w2.max_column) + 1):
            v1 = w1.cell(r, c).value
            v2 = w2.cell(r, c).value
            s1 = v1.text if hasattr(v1, "text") else v1
            s2 = v2.text if hasattr(v2, "text") else v2
            if s1 != s2:
                diffs.append((f"{get_column_letter(c)}{r}", s1, s2))
    check(len(diffs) == 0, f"Untouched sheet {sname}: 0 cell diffs (found {len(diffs)})")

# 5. Exact formulas preserved
for sname, coords in contract["exact_formulas"].items():
    ws = wb_f[sname]
    for coord, exp_f in coords.items():
        val = ws[coord].value
        got = f"ARRAYFORMULA:{val.text}" if hasattr(val, "text") else str(val)
        check(got == exp_f, f"Formula intact {sname}!{coord}")

# 6. Zero formula errors & zero Calibri fonts across all 14 sheets
ERR_SET = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}
formula_errors = []
calibri_cells = []
for sname in wb_f.sheetnames:
    ws_f, ws_v = wb_f[sname], wb_v[sname]
    for r in range(1, ws_f.max_row + 1):
        for c in range(1, ws_f.max_column + 1):
            vu = ws_f.cell(r, c).value
            cv = ws_v.cell(r, c).value
            if isinstance(cv, str) and cv in ERR_SET:
                formula_errors.append(f"{sname}!{get_column_letter(c)}{r}={cv}")
            if vu is not None and ws_f.cell(r, c).font and ws_f.cell(r, c).font.name:
                if "calibri" in ws_f.cell(r, c).font.name.lower():
                    calibri_cells.append(f"{sname}!{get_column_letter(c)}{r}")
check(len(formula_errors) == 0, f"Zero formula errors across all 14 sheets ({formula_errors[:5]})")
check(len(calibri_cells) == 0, f"Zero Calibri fonts ({calibri_cells[:5]})")

# 7. Read Me 14 hyperlinks valid
ws_rm = wb_f["Read Me"]
nav_vals = [ws_rm.cell(5 + i, 2).value for i in range(14)]
nav_links = [ws_rm.cell(5 + i, 2).hyperlink.location if ws_rm.cell(5 + i, 2).hyperlink else None for i in range(14)]
check(nav_vals == contract["sheets"], f"Read Me B5:B18 lists all 14 sheets in tab order")
check(nav_links == [f"'{s}'!A1" for s in contract["sheets"]], f"Read Me B5:B18 all 14 hyperlinks valid")

# 8. Zero drawings on Assessment Workflow Map
with zipfile.ZipFile(V3_WB) as z:
    s2_rels = "xl/worksheets/_rels/sheet2.xml.rels"
    has_draw = s2_rels in z.namelist() and "drawing" in z.read(s2_rels).decode("utf-8", "ignore")
    check(not has_draw, "Zero drawings on Assessment Workflow Map")
    for p in ["xl/comments1.xml", "xl/metadata.xml", "docMetadata/LabelInfo.xml"]:
        check(p in z.namelist(), f"Preserved {p}")

# 9. Assessment Metadata C49:C55 intact & C50 DV = WorkflowStatus
ws_meta = wb_f["Assessment Metadata"]
expected_d = [
    (49, "SharePoint Intake Item ID"),
    (50, "Workflow Status"),
    (51, "Research Agent Run ID"),
    (52, "Office Script Populate Status"),
    (53, "JSON Audit Archive Link"),
    (54, "Catalogue Sync Status"),
    (55, "Published Catalogue Item ID"),
]
for r, lbl in expected_d:
    check(ws_meta.cell(r, 2).value == lbl and ws_meta.cell(r, 3).protection.locked is False,
          f"Metadata B{r}=={lbl!r}, C{r} unlocked")
dvs_c50 = [dv for dv in ws_meta.data_validations.dataValidation if "C50" in str(dv.sqref)]
check(len(dvs_c50) == 1 and "WorkflowStatus" in str(dvs_c50[0].formula1),
      f"Metadata C50 DV = WorkflowStatus ({[d.formula1 for d in dvs_c50]})")

# 10. Zero unwrapped strings > 40 chars on edited sheets
edited_sheets = [
    "Lists and Definitions",
    "Assessment Metadata",
    "Assessment Workflow Map",
    "Read Me",
    "Reusable Research Prompt",
    "Copilot in Excel Prompt",
    ".Rules",
]
unwrapped = []
for sname in edited_sheets:
    ws = wb_f[sname]
    for r in range(2, ws.max_row + 1):  # skip Row 1 title banner
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            v = cell.value
            if isinstance(v, str) and not v.startswith("=") and len(v) > 40 and not cell.alignment.wrap_text:
                unwrapped.append(f"{sname}!{get_column_letter(c)}{r}(len={len(v)})")
check(len(unwrapped) == 0, f"Zero unwrapped strings >40 chars on edited sheets (found {len(unwrapped)}: {unwrapped[:5]})")

print(f"\nVERIFY V3 FAILURES: {len(failures)}")
if failures:
    raise SystemExit(1)
