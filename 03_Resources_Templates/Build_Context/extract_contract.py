import json
import os
import re
import shutil
import openpyxl
from openpyxl.utils import get_column_letter, range_boundaries

BASE = r"c:\Users\ieman\Desktop\FM-Eligibility Assessment"
SRC_WB = os.path.join(BASE, "02_Active_Projects", "FM_Eligibility_Assessment", "Workbook", "FM_Public_Evidence_Risk_Assessment.xlsx")
BACKUP_WB = os.path.join(BASE, "04_Archive", "2026", "November", "2026-11-29_FMEvidenceRiskAssessment_Workbook_Backup_v1.0.xlsx")
OUT_JSON = os.path.join(BASE, "03_Resources_Templates", "Build_Context", "workbook_contract.json")

SUPERSEDED_V2_NAMES = {
    "ListWorkflowStatus",
    "MetadataWorkflowStatus",
    "MetadataOrchestrationRef",
}


def cell_formula_str(val):
    if val is None:
        return None
    if hasattr(val, "text"):
        return f"ARRAYFORMULA:{val.text}"
    return str(val) if isinstance(val, str) and val.startswith("=") else None


def resolve_lists_range(wb, refers_to: str):
    if not refers_to:
        return None
    # Match 'Lists and Definitions'!$B$5:$B$9 or similar
    m = re.match(r"^'Lists and Definitions'!(.+)$", refers_to.strip())
    if not m:
        return None
    coord_part = m.group(1).replace("$", "")
    ws = wb["Lists and Definitions"]
    min_c, min_r, max_c, max_r = range_boundaries(coord_part)
    vals = []
    for r in range(min_r, max_r + 1):
        for c in range(min_c, max_c + 1):
            v = ws.cell(r, c).value
            if v is not None and str(v).strip() != "":
                vals.append(str(v).strip())
    return vals


def main():
    dirs = [
        "_backup",
        "03_Resources_Templates", "Build_Context",
        "03_Resources_Templates", "Master_Template",
        "02_Active_Projects", "FM_Eligibility_Assessment", "SharePoint",
        "03_Resources_Templates", "Schemas",
        "02_Active_Projects", "FM_Eligibility_Assessment", "Office_Scripts",
        "copilot_studio",
        "02_Active_Projects", "FM_Eligibility_Assessment", "Power_Automate",
        "tests",
    ]
    for d in dirs:
        os.makedirs(os.path.join(BASE, d), exist_ok=True)

    shutil.copy2(SRC_WB, BACKUP_WB)

    wb = openpyxl.load_workbook(SRC_WB, data_only=False)
    wb_v = openpyxl.load_workbook(SRC_WB, data_only=True)

    sheets = list(wb.sheetnames)

    # Extract all 5 Excel Tables
    tables = []
    for sname in sheets:
        ws = wb[sname]
        for tbl in ws.tables.values():
            min_c, min_r, max_c, max_r = range_boundaries(tbl.ref)
            cols = {}
            data_row = min_r + 1
            for c in range(min_c, max_c + 1):
                col_ltr = get_column_letter(c)
                hdr = ws.cell(min_r, c).value
                dval = ws.cell(data_row, c).value if data_row <= max_r else None
                cols[col_ltr] = {
                    "header": str(hdr) if hdr is not None else "",
                    "is_formula_in_row1": bool(
                        hasattr(dval, "text")
                        or (isinstance(dval, str) and dval.startswith("="))
                    ),
                }
            tables.append(
                {
                    "name": tbl.name,
                    "sheet": sname,
                    "ref": tbl.ref,
                    "header_row": min_r,
                    "first_data_row": data_row,
                    "last_data_row": max_r,
                    "columns": cols,
                }
            )

    # Extract Defined Names (53 core + record 3 superseded v2 names separately)
    defined_names = {}
    superseded_v2_names = {}
    for dn_name in sorted(wb.defined_names.keys()):
        dn = wb.defined_names[dn_name]
        entry = {
            "name": dn_name,
            "refers_to": dn.attr_text,
        }
        resolved = resolve_lists_range(wb, dn.attr_text)
        if resolved is not None:
            entry["values"] = resolved
        if dn_name in SUPERSEDED_V2_NAMES:
            superseded_v2_names[dn_name] = entry
        else:
            defined_names[dn_name] = entry

    # Extract 36 questions grouped C1..C8
    ws_pea = wb["Public-Evidence Assessment"]
    questions_by_criterion = {f"C{i}": [] for i in range(1, 9)}
    for r in range(6, 42):
        crit = str(ws_pea.cell(r, 2).value or "").strip()
        qid = str(ws_pea.cell(r, 3).value or "").strip()
        code = qid.split("-")[0] if "-" in qid else crit.split(".")[0]
        questions_by_criterion[code].append(
            {
                "row": r,
                "question_id": qid,
                "criterion": crit,
                "public_evidence_question": str(ws_pea.cell(r, 4).value or ""),
                "why_risk_relevant": str(ws_pea.cell(r, 5).value or ""),
                "expected_public_sources": str(ws_pea.cell(r, 6).value or ""),
                "finding_significance": str(ws_pea.cell(r, 22).value or ""),
            }
        )

    # Extract 27 Onboarding Requirements (ONB-001..ONB-027)
    ws_onb = wb["Onboarding Evidence Requirement"]
    onboarding_requirements = []
    for r in range(6, 33):
        rid = str(ws_onb.cell(r, 1).value or "").strip()
        if rid:
            onboarding_requirements.append(
                {
                    "row": r,
                    "requirement_id": rid,
                    "requirement_domain": str(ws_onb.cell(r, 2).value or ""),
                    "requirement": str(ws_onb.cell(r, 3).value or ""),
                    "assessment_stage": str(ws_onb.cell(r, 5).value or ""),
                    "responsible_function": str(ws_onb.cell(r, 7).value or ""),
                }
            )

    # Exact formulas requested
    formula_targets = {
        "Assessment Metadata": ["C23", "B37", "C43", "C44", "C45"],
        "Public-Evidence Assessment": ["A6", "W6", "X6", "Y6"],
        "Criterion Summary": [
            "C14", "D14", "E14", "F14", "G14", "H14", "I14", "U14",
            "B30", "B31", "B32", "A36",
        ],
        "Known Adverse Events": ["T6"],
        "Reusable Research Prompt": [f"B{r}" for r in [7, 10, 11, 12, 13, 14, 15, 16, 17]],
        "Copilot in Excel Prompt": ["B8", "B9", "B13"],
    }
    exact_formulas = {}
    for sname, coords in formula_targets.items():
        ws = wb[sname]
        exact_formulas[sname] = {}
        for coord in coords:
            val = ws[coord].value
            fstr = cell_formula_str(val)
            if fstr is None:
                raise RuntimeError(f"Expected formula at {sname}!{coord}, got {val!r}")
            exact_formulas[sname][coord] = fstr

    # Also verify 0 errors in cached values
    err_tokens = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}
    read_errors = []
    for sname in sheets:
        wsv = wb_v[sname]
        for r in range(1, wsv.max_row + 1):
            for c in range(1, wsv.max_column + 1):
                cv = wsv.cell(r, c).value
                if isinstance(cv, str) and cv in err_tokens:
                    read_errors.append(f"{sname}!{get_column_letter(c)}{r}={cv}")

    contract = {
        "source_workbook": "FM_Public_Evidence_Risk_Assessment.xlsx",
        "backup_workbook": "_backup/FM_Public_Evidence_Risk_Assessment_BACKUP.xlsx",
        "sheets": sheets,
        "tables": tables,
        "defined_names": defined_names,
        "superseded_v2_names": superseded_v2_names,
        "questions_by_criterion": questions_by_criterion,
        "onboarding_requirements": onboarding_requirements,
        "exact_formulas": exact_formulas,
    }
    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(contract, f, indent=2, ensure_ascii=False)

    total_q = sum(len(v) for v in questions_by_criterion.values())
    print(f"Sheets: {len(sheets)}")
    print(f"Tables: {len(tables)} -> {[t['name'] for t in tables]}")
    print(f"Core Defined Names: {len(defined_names)} (superseded v2 names recorded: {len(superseded_v2_names)})")
    print(f"Questions: {total_q} across {len(questions_by_criterion)} criteria")
    print(f"Onboarding IDs: {len(onboarding_requirements)}")
    print(f"Read errors: {len(read_errors)}")
    assert len(sheets) == 14
    assert len(tables) == 5
    assert len(defined_names) == 53
    assert total_q == 36
    assert len(onboarding_requirements) == 27
    assert len(read_errors) == 0


if __name__ == "__main__":
    main()
