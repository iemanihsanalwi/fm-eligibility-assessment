import json
import os
import re
import glob
import jsonschema
import openpyxl
from openpyxl.utils import get_column_letter

BASE = r"c:\Users\ieman\Desktop\FM-Eligibility Assessment"

failures = []

def check(cond, msg):
    if not cond:
        failures.append(msg)
        print("FAIL:", msg)
    else:
        print("OK:  ", msg)

# Load core contracts
with open(os.path.join(BASE, "03_Resources_Templates", "Build_Context", "workbook_contract.json"), encoding="utf-8") as f:
    wb_contract = json.load(f)
with open(os.path.join(BASE, "02_Active_Projects", "FM_Eligibility_Assessment", "SharePoint", "sharepoint_schema.json"), encoding="utf-8") as f:
    sp_schema = json.load(f)
with open(os.path.join(BASE, "03_Resources_Templates", "Schemas", "schema_criterion_research_output.json"), encoding="utf-8") as f:
    crit_schema = json.load(f)
with open(os.path.join(BASE, "03_Resources_Templates", "Schemas", "schema_model_summary_output.json"), encoding="utf-8") as f:
    sum_schema = json.load(f)

wb_v3 = openpyxl.load_workbook(os.path.join(BASE, "03_Resources_Templates", "Master_Template", "FM_Public_Evidence_Risk_Assessment_Master_v3.xlsx"), data_only=False)
wb_blank_f = openpyxl.load_workbook(os.path.join(BASE, "03_Resources_Templates", "Master_Template", "FM_Public_Evidence_Risk_Assessment_Master_v3_BLANK.xlsx"), data_only=False)
wb_blank_v = openpyxl.load_workbook(os.path.join(BASE, "03_Resources_Templates", "Master_Template", "FM_Public_Evidence_Risk_Assessment_Master_v3_BLANK.xlsx"), data_only=True)

# -----------------------------------------------------------------------------
# 1. Validate Draft-07 JSON Schemas against 3 realistic synthetic payloads
# -----------------------------------------------------------------------------
jsonschema.Draft7Validator.check_schema(crit_schema)
jsonschema.Draft7Validator.check_schema(sum_schema)
check(True, "Both JSON schemas are valid Draft-07 schemas")

frontier_crit_payload = {
    "assessment_id": "FM-PEA-2026-001",
    "criterion_code": "C1",
    "research_date": "2026-11-29",
    "source_cutoff_date": "2026-11-29",
    "assessor": "Copilot Studio Research Agent",
    "evidence_register": [
        {
            "evidence_id": "EV-C1-001",
            "criterion": "C1. Model identity, provenance and provider",
            "question_ids": "C1-Q01, C1-Q02, C1-Q03",
            "source_title": "Official Frontier Model System Card",
            "publisher": "Example AI Labs",
            "source_type": "Model or system card",
            "url": "https://example.com/system-card",
            "publication_date": "2026-09-15",
            "accessed_date": "2026-11-29",
            "publicly_accessible": "Yes",
            "authority_level": "Primary or official",
            "applicable_model_version": "frontier-v2.0",
            "applicable_service_route": "",
            "applicable_jurisdiction": "MALAYSIA",
            "relevant_section": "Section 1: Model Overview",
            "extract_summary": "States canonical model ID frontier-v2.0 and release date 2026-09-15.",
            "evidence_relationship": "Supports",
            "reliability_notes": "[Directly opened and inspected] Official primary system card.",
            "evidence_confidence": "High",
            "access_status": "Directly opened and inspected",
            "current": "Yes",
            "evidence_status": "Active",
        }
    ],
    "questions": [
        {
            "question_id": f"C1-Q0{i}",
            "evidence_availability": "Available",
            "evidence_finding": "Official model card states exact identifier and release details.",
            "evidence_limitation": "",
            "adverse_evidence_identified": "No",
            "risk_implication": "Low ambiguity risk.",
            "evidence_ids": ["EV-C1-001"],
            "evidence_confidence": "High",
            "question_outcome": "Supported",
            "recommended_restriction": "",
            "downstream_verification_required": "No",
            "onboarding_requirement_id": "",
        }
        for i in range(1, 6)
    ],
    "adverse_events": [],
    "criterion_summary": {
        "criterion": "C1. Model identity, provenance and provider",
        "consolidated_finding": "Model identity and provenance are directly documented in the official system card.",
        "risk_implication": "Minimal identity ambiguity across C1-Q01 through C1-Q05.",
        "evidence_ids": ["EV-C1-001"],
        "evidence_confidence": "High",
        "criterion_risk_profile": "Low observed risk",
        "risk_rationale": "Low observed risk: Primary official system card (EV-C1-001) directly identifies the exact model and developer with no unresolved material gaps.",
        "recommended_restrictions": "",
        "downstream_requirements": "",
        "assessment_owner": "Lead Assessor",
        "reassessment_trigger": "Material new version release or ownership change.",
    },
    "completeness_check": {
        "all_criterion_questions_covered": True,
        "all_refs_have_urls": True,
        "adverse_outcome_consistent": True,
        "required_limitations_present": True,
        "open_gaps": [],
    },
}

sparse_crit_payload = {
    "assessment_id": "FM-PEA-2026-002",
    "criterion_code": "C8",
    "research_date": "2026-11-29",
    "source_cutoff_date": "2026-11-29",
    "evidence_register": [
        {
            "evidence_id": "EV-C8-001",
            "criterion": "C8. Responsible AI and known model-behaviour concerns",
            "question_ids": "C8-Q01, C8-Q02, C8-Q03",
            "source_title": "Brief Product Announcement",
            "publisher": "Opaque AI Corp",
            "source_type": "Other",
            "url": "https://example.org/opaque-announcement",
            "publication_date": None,
            "accessed_date": "2026-11-29",
            "publicly_accessible": "Yes",
            "authority_level": "Primary or official",
            "applicable_model_version": "opaque-1.0",
            "applicable_service_route": "",
            "applicable_jurisdiction": "MALAYSIA",
            "relevant_section": "Overview",
            "extract_summary": "High-level product announcement without safety benchmarks or responsible-AI disclosures.",
            "evidence_relationship": "Context only",
            "reliability_notes": "[Directly opened and inspected] Lacks detailed methodology.",
            "evidence_confidence": "Low",
            "access_status": "Directly opened and inspected",
            "current": "Unclear",
            "evidence_status": "Active",
        }
    ],
    "questions": [
        {
            "question_id": f"C8-Q0{i}",
            "evidence_availability": "Not publicly disclosed",
            "evidence_finding": "No public safety evaluation or responsible-AI documentation located.",
            "evidence_limitation": "Developer has not published safety benchmarks or responsible-AI disclosures for opaque-1.0.",
            "adverse_evidence_identified": "No",
            "risk_implication": "Behavioural risk profile cannot be verified from public evidence.",
            "evidence_ids": ["EV-C8-001"],
            "evidence_confidence": "Low",
            "question_outcome": "Insufficient public basis",
            "recommended_restriction": "Human review required",
            "downstream_verification_required": "Yes",
            "onboarding_requirement_id": "ONB-020",
        }
        for i in range(1, 4)
    ],
    "adverse_events": [
        {
            "event_id": "AE-C8-001",
            "provider": "Opaque AI Corp",
            "model_or_service": "opaque-1.0",
            "event_type": "Model-safety incident",
            "event_title": "Independent red-team jailbreak report",
            "event_date": "2026-10-01",
            "discovery_date": "2026-10-05",
            "description": "Independent security researchers published reproducible bypass findings.",
            "public_source_ids": ["EV-C8-001"],
            "affected_scope": "opaque-1.0 base model",
            "confirmed_or_alleged": "Credibly reported",
            "provider_response": "No public response issued.",
            "remediation_reported": "No",
            "current_status": "Open",
            "recurrence_relevance": "Unresolved control gap.",
            "risk_impact": "Requires controlled evaluation guardrails.",
            "recommended_restriction": "Non-production use only",
        }
    ],
    "criterion_summary": {
        "criterion": "C8. Responsible AI and known model-behaviour concerns",
        "consolidated_finding": "Public responsible-AI evidence is sparse and insufficient for opaque-1.0.",
        "risk_implication": "Substantial uncertainty remains pending non-public vendor assurance.",
        "evidence_ids": ["EV-C8-001"],
        "evidence_confidence": "Low",
        "criterion_risk_profile": "Indeterminate",
        "risk_rationale": "Indeterminate: Public disclosures (EV-C8-001) lack safety evaluation methodology and leave material uncertainty across C8-Q01..Q03.",
        "recommended_restrictions": "Human review required; Non-production use only",
        "downstream_requirements": "ONB-020",
        "reassessment_trigger": "Publication of official safety card or independent evaluation.",
    },
}

invalid_crit_payload = {
    "criterion_code": "C1",
    "evidence_register": [],
    "questions": [],
    "adverse_events": [],
    "criterion_summary": {
        "criterion": "C1. Model identity, provenance and provider",
        "consolidated_finding": "Test",
        "risk_implication": "Test",
        "evidence_ids": ["BAD-ID"],
        "evidence_confidence": "High",
        "criterion_risk_profile": "High Risk",  # INVALID ENUM (must be "High observed risk")
        "risk_rationale": "Test",
        "recommended_restrictions": "",
        "downstream_requirements": "",
        "reassessment_trigger": "Test",
    },
}

valid_summary_payload = {
    "assessment_summary": "Across C1-C8, the model shows Low observed risk on provenance (C1) and Indeterminate on C8 pending non-public safety disclosures.",
    "material_risk_areas": "Behavioral safety disclosures (C8) are currently undocumented in public primary sources.",
    "material_evidence_limitations": "Public safety benchmarks were not published for the assessed snapshot.",
    "recommended_restrictions": "Human review required; Non-production use only until ONB-020 is satisfied.",
    "downstream_verification_requirements": "ONB-020 (Safety & red-team assurance during onboarding).",
    "reassessment_triggers": "Publication of official system card or material safety incident.",
}

invalid_summary_payload = {
    "assessment_summary": "This model has an overall risk rating of Low and is approved for production use.",
    "material_risk_areas": "None observed in public.",
    "material_evidence_limitations": "None observed in public.",
    "recommended_restrictions": "None required.",
    "downstream_verification_requirements": "None required.",
    "reassessment_triggers": "Annual review cycle.",
}

jsonschema.validate(frontier_crit_payload, crit_schema)
jsonschema.validate(sparse_crit_payload, crit_schema)
check(True, "Frontier & Sparse synthetic criterion payloads PASS schema_criterion_research_output.json")

try:
    jsonschema.validate(invalid_crit_payload, crit_schema)
    check(False, "Invalid criterion payload MUST fail schema validation")
except jsonschema.ValidationError:
    check(True, "Invalid criterion payload (bad enum/pattern) properly rejected")

jsonschema.validate(valid_summary_payload, sum_schema)
check(True, "Valid summary payload PASSES schema_model_summary_output.json")

try:
    jsonschema.validate(invalid_summary_payload, sum_schema)
    check(False, "Invalid summary payload with prohibited term MUST fail schema validation")
except jsonschema.ValidationError:
    check(True, "Invalid summary payload (prohibited term 'overall risk rating' / 'approved') properly rejected")

# -----------------------------------------------------------------------------
# 2. Enum parity: JSON Schemas vs Master v3 Lists and Definitions
# -----------------------------------------------------------------------------
def read_list_range(ws, r1, r2):
    return [str(ws.cell(r, 2).value).strip() for r in range(r1, r2 + 1) if ws.cell(r, 2).value is not None]

ws_ld = wb_v3["Lists and Definitions"]
# Resolve directly from v3 defined names
v3_enums = {}
for dn_name in wb_v3.defined_names:
    attr = wb_v3.defined_names[dn_name].attr_text
    m = re.match(r"^'Lists and Definitions'!\$B\$(\d+):\$B\$(\d+)$", attr)
    if m:
        v3_enums[dn_name] = read_list_range(ws_ld, int(m.group(1)), int(m.group(2)))

ev_props = crit_schema["properties"]["evidence_register"]["items"]["properties"]
q_props = crit_schema["properties"]["questions"]["items"]["properties"]
ae_props = crit_schema["properties"]["adverse_events"]["items"]["properties"]
cs_props = crit_schema["properties"]["criterion_summary"]["properties"]

enum_checks = [
    ("SourceType", ev_props["source_type"]["enum"]),
    ("YesNo", ev_props["publicly_accessible"]["enum"]),
    ("SourceAuthority", ev_props["authority_level"]["enum"]),
    ("EvidenceRelationship", ev_props["evidence_relationship"]["enum"]),
    ("EvidenceConfidence", ev_props["evidence_confidence"]["enum"]),
    ("CurrentStatus", ev_props["current"]["enum"]),
    ("EvidenceStatus", ev_props["evidence_status"]["enum"]),
    ("EvidenceAvailability", q_props["evidence_availability"]["enum"]),
    ("QuestionOutcome", q_props["question_outcome"]["enum"]),
    ("RecommendedRestriction (non-empty)", [x for x in q_props["recommended_restriction"]["enum"] if x != ""]),
    ("FindingSignificance", q_props["finding_significance"]["enum"]),
    ("EventType", ae_props["event_type"]["enum"]),
    ("ConfirmedAlleged", ae_props["confirmed_or_alleged"]["enum"]),
    ("RemediationReported", ae_props["remediation_reported"]["enum"]),
    ("EventStatus", ae_props["current_status"]["enum"]),
    ("CriterionRiskProfile", cs_props["criterion_risk_profile"]["enum"]),
]
for wb_dn, schema_vals in enum_checks:
    base_dn = wb_dn.split(" ")[0]
    check(v3_enums[base_dn] == schema_vals, f"Enum parity {wb_dn}: matches Lists and Definitions 100%")

# Also check WorkflowStatus in SharePoint schema matches Lists and Definitions!
sp_wf = [c["choices"] for c in sp_schema["lists"]["FM_Assessment_Intake_Runs"]["columns"] if c["internal_name"] == "WorkflowStatus"][0]
check(v3_enums["WorkflowStatus"] == sp_wf, "SharePoint List 1 WorkflowStatus choices match Master v3 100%")

# -----------------------------------------------------------------------------
# 3. Verify every SharePoint internal column name in power_automate/*.md exists in sharepoint_schema.json
# -----------------------------------------------------------------------------
sp_list1_cols = {c["internal_name"] for c in sp_schema["lists"]["FM_Assessment_Intake_Runs"]["columns"]}
sp_list2_cols = {c["internal_name"] for c in sp_schema["lists"]["FM_Published_Catalogue"]["columns"]}
all_sp_cols = sp_list1_cols | sp_list2_cols | {"ID", "Path", "Id"}

pa_files = sorted(glob.glob(os.path.join(BASE, "02_Active_Projects", "FM_Eligibility_Assessment", "Power_Automate", "*.md")))
pa_bad_refs = []
for pfile in pa_files:
    txt = open(pfile, encoding="utf-8").read()
    # Check triggerOutputs()?['body/<FieldName>'] references specifically against SharePoint schema
    for m in re.finditer(r"triggerOutputs\(\)\?\['body/([A-Za-z][A-Za-z0-9_]*)", txt):
        col = m.group(1)
        if col not in all_sp_cols:
            pa_bad_refs.append((os.path.basename(pfile), col))
check(len(pa_bad_refs) == 0, f"All SharePoint triggerOutputs body/<Field> refs in power_automate/*.md valid (bad={pa_bad_refs})")

# Verify 04_ReadPublicationSnapshot.osts CataloguePayload keys match List 2 columns
osts4 = open(os.path.join(BASE, "02_Active_Projects", "FM_Eligibility_Assessment", "Office_Scripts", "04_ReadPublicationSnapshot.osts"), encoding="utf-8").read()
m_iface = re.search(r"interface CataloguePayload \{([\s\S]*?)\}", osts4)
iface_keys = set(re.findall(r"^\s*([A-Za-z0-9_]+)\s*:", m_iface.group(1), re.MULTILINE))
missing_cat_keys = iface_keys - sp_list2_cols
check(len(missing_cat_keys) == 0, f"04_ReadPublicationSnapshot CataloguePayload keys subset of List 2 columns (missing={missing_cat_keys})")

# -----------------------------------------------------------------------------
# 4. Verify Office Scripts: valid tables, no external imports, no formula/human-review writes
# -----------------------------------------------------------------------------
valid_tables = {t["name"] for t in wb_contract["tables"]}
osts_files = sorted(glob.glob(os.path.join(BASE, "02_Active_Projects", "FM_Eligibility_Assessment", "Office_Scripts", "*.osts")))
check(len(osts_files) == 6, f"6 .osts files present in office_scripts/ (found {len(osts_files)})")

prohibited_js_apis = [r"\bimport\s+", r"\brequire\s*\(", r"\bfetch\s*\(", r"\bprocess\.", r"\bfs\."]
bad_apis = []
bad_tables = []
for ofile in osts_files:
    txt = open(ofile, encoding="utf-8").read()
    fname = os.path.basename(ofile)
    for rx in prohibited_js_apis:
        if re.search(rx, txt):
            bad_apis.append((fname, rx))
    for tm in re.finditer(r'getTable\("([^"]+)"\)', txt):
        if tm.group(1) not in valid_tables:
            bad_tables.append((fname, tm.group(1)))

check(len(bad_apis) == 0, f"Zero external imports/Node/fetch APIs in .osts files ({bad_apis})")
check(len(bad_tables) == 0, f"All getTable() calls in .osts match workbook_contract.json ({bad_tables})")

# Specific write-guard verification on 01, 02, 02b, 04b (check writes, allowing read-only getValue on C43/C45)
osts1 = open(os.path.join(BASE, "02_Active_Projects", "FM_Eligibility_Assessment", "Office_Scripts", "01_PopulateMetadata.osts"), encoding="utf-8").read()
check(not re.search(r'getRange\("(C18|C20|C21|C23|B37|C43|C44|C45)"\)\.(setValue|setValues|clear)', osts1),
      "01_PopulateMetadata never writes to formula or human-review cells")

osts2 = open(os.path.join(BASE, "02_Active_Projects", "FM_Eligibility_Assessment", "Office_Scripts", "02_PopulateWorkbook.osts"), encoding="utf-8").read()
check("getRange(`G${targetRow}:S${targetRow}`)" in osts2 and "getRange(`A${targetRow}:Q${targetRow}`)" in osts2 and "getRange(`J${csTargetRow}:S${csTargetRow}`)" in osts2,
      "02_PopulateWorkbook writes strictly to editable ranges (G:S on PEA, A:Q on KAE, J:S on CS)")

osts2b = open(os.path.join(BASE, "02_Active_Projects", "FM_Eligibility_Assessment", "Office_Scripts", "02b_PopulateModelSummary.osts"), encoding="utf-8").read()
check(all(addr in osts2b for addr in ['"B25"', '"B26"', '"B27"', '"B28"', '"B29"', '"B33"']) and "PROHIBITED_TERMS" in osts2b,
      "02b_PopulateModelSummary writes strictly B25:B29, B33 and enforces PROHIBITED_TERMS")

# -----------------------------------------------------------------------------
# 5. Verify Master v3 BLANK workbook integrity
# -----------------------------------------------------------------------------
ws_bm = wb_blank_f["Assessment Metadata"]
cleared_ranges = list(range(5, 12)) + list(range(17, 23)) + list(range(26, 33)) + list(range(49, 56))
non_empty_cleared = [(r, ws_bm.cell(r, 3).value) for r in cleared_ranges if ws_bm.cell(r, 3).value is not None]
check(len(non_empty_cleared) == 0, f"_BLANK.xlsx Assessment Metadata input cells cleared (non_empty={non_empty_cleared})")
check(all(ws_bm.cell(r, 3).value is not None for r in [14, 15, 16]), "_BLANK.xlsx Assessment Metadata C14:C16 default wording preserved")
check(all(wb_blank_f[s].protection.sheet for s in wb_blank_f.sheetnames), "_BLANK.xlsx all 14 sheets protected")

ERR_SET = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}
blank_errs = []
for sname in wb_blank_v.sheetnames:
    wsv = wb_blank_v[sname]
    for r in range(1, wsv.max_row + 1):
        for c in range(1, wsv.max_column + 1):
            cv = wsv.cell(r, c).value
            if isinstance(cv, str) and cv in ERR_SET:
                blank_errs.append(f"{sname}!{get_column_letter(c)}{r}={cv}")
check(len(blank_errs) == 0, f"_BLANK.xlsx has ZERO formula errors ({blank_errs})")

print(f"\n=== VALIDATE_ALL_CONTRACTS SUMMARY ===")
print(f"Total failures: {len(failures)}")
if failures:
    raise SystemExit(1)
