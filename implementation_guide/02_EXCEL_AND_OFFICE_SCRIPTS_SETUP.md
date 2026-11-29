# 02 — Excel Online & Office Scripts Setup

In this guide, you will:
1. Create a **temporary test copy** of the blank Master v3 workbook (never test directly on `/_Master/`).
2. Put all **6 Office Scripts (`.osts`)** into `/FM_Assessments_Lib/OfficeScripts/` and compile-check them inside **Excel Online**.
3. Run a quick browser smoke test on `01_PopulateMetadata.osts` and `03_ReadControlWarnings.osts`, then delete the temporary test copy.

> **Watch out:** Inside `02_Active_Projects/FM_Eligibility_Assessment/Office_Scripts/`, you will see both `.osts` files and `.ts` files. **Use ONLY the 6 `.osts` files listed below.** The `.ts` files are older reference drafts with different function parameter names—using `.ts` instead of `.osts` will break Power Automate!

---

## Part 1 — Create a Temporary Test Workbook & Open It in Excel Online

1. Open SharePoint in your browser (`<SITE_URL>`) → `FM_Assessments_Lib` → **`Assessments`**.
2. Click **+ New** → **Folder** → name it **`TEST-001`** → click **Create**.
3. Go back to `FM_Assessments_Lib` → **`_Master`**.
4. Hover over `FM_Public_Evidence_Risk_Assessment_Master_v3_BLANK.xlsx` → click the three dots (`...`) → **Copy to**.
5. In the right-hand **Copy to** panel:
   - Choose **Current library** (`FM_Assessments_Lib`) → **`Assessments`** → **`TEST-001`** → click **Copy here**.
6. Open `FM_Assessments_Lib/Assessments/TEST-001/`, click the copied `.xlsx` file so it opens in **Excel Online** in your browser.
7. Look at the top ribbon and click the **Automate** tab.

---

## Part 2 — Save All 6 `.osts` Scripts into `/FM_Assessments_Lib/OfficeScripts/`

You have **two ways** to get the 6 scripts into `/FM_Assessments_Lib/OfficeScripts/` using only your browser:

- **Method A (Fastest — Upload `.osts` files directly):**
  1. In another browser tab, open `FM_Assessments_Lib` → **`OfficeScripts`**.
  2. Click **Upload** → **Files** and upload all 6 `.osts` files from `02_Active_Projects\FM_Eligibility_Assessment\Office_Scripts\`:
     - `01_PopulateMetadata.osts`
     - `02_PopulateWorkbook.osts`
     - `02b_PopulateModelSummary.osts`
     - `03_ReadControlWarnings.osts`
     - `04_ReadPublicationSnapshot.osts`
     - `04b_StampPublicationRecord.osts`
  3. Switch back to your **Excel Online** tab (`TEST-001`), click **Automate** → **All scripts** (or **View scripts**) → **Add from SharePoint** (or **SharePoint** tab) → browse to `FM_Assessments_Lib/OfficeScripts/`, open each script in the **Code Editor**, and verify there are **zero red squiggly TypeScript errors**.

- **Method B (Pure Copy-Paste inside Excel Online — use if `.osts` upload is blocked or scripts don't appear in SharePoint):**
  For **each** of the 6 scripts below:
  1. In Excel Online, click **Automate** → **New Script** (opens the **Code Editor** pane on the right).
  2. Click the default script title at the top of the Code Editor (e.g., *Script 1*) and rename it to the **exact filename without `.osts`** or with `.osts` as Excel Online requires (see note below).
  3. Select all sample code in the editor, delete it, and paste the **exact code** from the matching section below.
  4. Click **Save script**.
  5. Click the three dots (`...`) next to the script name (or **Script access / Move to SharePoint / Save a copy**) and save/move it into **`FM_Assessments_Lib` → `OfficeScripts`**.

> **Watch out:** Why MUST the scripts live inside `/FM_Assessments_Lib/OfficeScripts/`?
> By default, Excel Online saves new scripts to your personal OneDrive (`/Documents/Office Scripts/`). If a script stays in your personal OneDrive, Power Automate's **Run script from SharePoint library** action cannot find it—and if you leave the company, every flow breaks. Always verify all 6 `.osts` files appear inside `FM_Assessments_Lib/OfficeScripts/` in SharePoint!

---

### Script 1 of 6: `01_PopulateMetadata.osts`

```typescript
/**
 * 01_PopulateMetadata.osts
 * Stage 0 (Power Automate Flow 1): Writes intake metadata into Assessment Metadata.
 * Never overwrites human-review fields (C18, C20, C21) or formula cells (C23, B37, C43:C45).
 */

interface MetadataInput {
  AssessmentID?: string;
  OfficialModelName?: string;
  ModelVersionSnapshot?: string;
  ModelReleaseDate?: string | null;
  Developer?: string;
  ModelAvailabilityType?: string;
  AssessmentJurisdiction?: string;
  LeadAssessor?: string;
  AssessmentStartDate?: string | null;
  AssessmentStatus?: string;
  RouteSpecificAssessment?: string;
  DeliveryRoute?: string;
  ServiceProviderDistributor?: string;
  ServiceName?: string;
  PublicServiceTier?: string;
  PublicConfigOptions?: string;
  RouteSpecificLimitation?: string;
  SharePointIntakeItemID?: string | number;
  WorkflowStatus?: string;
}

interface PopulateMetadataResult {
  ok: boolean;
  completenessCheck: string;
  routeCheck: string;
  errors: string[];
}

function isoToExcelSerial(isoDate: string | null | undefined): number | null {
  if (!isoDate) return null;
  const s = isoDate.trim();
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
  if (!m) return null;
  const year = parseInt(m[1], 10);
  const month = parseInt(m[2], 10);
  const day = parseInt(m[3], 10);
  const utcMs = Date.UTC(year, month - 1, day);
  const excelEpochMs = Date.UTC(1899, 11, 30);
  return Math.round((utcMs - excelEpochMs) / 86400000);
}

function writeDateCell(ws: ExcelScript.Worksheet, addr: string, isoVal: string | null | undefined, errors: string[]): void {
  const cell = ws.getRange(addr);
  if (!isoVal || isoVal.trim() === "") {
    cell.setValue("");
    return;
  }
  const serial = isoToExcelSerial(isoVal);
  if (serial === null) {
    errors.push(`Invalid ISO date for ${addr}: ${isoVal}`);
    return;
  }
  cell.setValue(serial);
  cell.setNumberFormat("dd-mmm-yyyy");
}

function main(workbook: ExcelScript.Workbook, metadataJson: string): PopulateMetadataResult {
  const errors: string[] = [];
  let payload: MetadataInput;
  try {
    payload = JSON.parse(metadataJson) as MetadataInput;
  } catch (e) {
    return {
      ok: false,
      completenessCheck: "ERROR",
      routeCheck: "ERROR",
      errors: [`Invalid metadataJson: ${String(e)}`],
    };
  }

  const ws = workbook.getWorksheet("Assessment Metadata");
  if (!ws) {
    return { ok: false, completenessCheck: "ERROR", routeCheck: "ERROR", errors: ["Worksheet 'Assessment Metadata' not found."] };
  }

  // Core Identity & Assessment Definition (C5:C11, C17, C19, C22, C26)
  if (payload.AssessmentID !== undefined) ws.getRange("C5").setValue(payload.AssessmentID);
  if (payload.OfficialModelName !== undefined) ws.getRange("C6").setValue(payload.OfficialModelName);
  if (payload.ModelVersionSnapshot !== undefined) ws.getRange("C7").setValue(payload.ModelVersionSnapshot);
  writeDateCell(ws, "C8", payload.ModelReleaseDate, errors);
  if (payload.Developer !== undefined) ws.getRange("C9").setValue(payload.Developer);
  if (payload.ModelAvailabilityType !== undefined) ws.getRange("C10").setValue(payload.ModelAvailabilityType);
  if (payload.AssessmentJurisdiction !== undefined) ws.getRange("C11").setValue(payload.AssessmentJurisdiction);

  if (payload.LeadAssessor !== undefined) ws.getRange("C17").setValue(payload.LeadAssessor);
  writeDateCell(ws, "C19", payload.AssessmentStartDate, errors);
  ws.getRange("C22").setValue(payload.AssessmentStatus && payload.AssessmentStatus.trim() !== "" ? payload.AssessmentStatus : "In Progress");

  const routeFlag = payload.RouteSpecificAssessment === "Yes" ? "Yes" : "No";
  ws.getRange("C26").setValue(routeFlag);

  if (routeFlag === "Yes") {
    ws.getRange("C27").setValue(payload.DeliveryRoute ?? "");
    ws.getRange("C28").setValue(payload.ServiceProviderDistributor ?? "");
    ws.getRange("C29").setValue(payload.ServiceName ?? "");
    ws.getRange("C30").setValue(payload.PublicServiceTier ?? "");
    ws.getRange("C31").setValue(payload.PublicConfigOptions ?? "");
    ws.getRange("C32").setValue(payload.RouteSpecificLimitation ?? "");
  } else {
    ws.getRange("C27:C32").clear(ExcelScript.ClearApplyTo.contents);
  }

  // Section D Orchestration Tracking (C49, C50)
  if (payload.SharePointIntakeItemID !== undefined) {
    ws.getRange("C49").setValue(String(payload.SharePointIntakeItemID));
  }
  ws.getRange("C50").setValue(payload.WorkflowStatus && payload.WorkflowStatus.trim() !== "" ? payload.WorkflowStatus : "01 - Submitted");

  workbook.getApplication().calculate(ExcelScript.CalculationType.full);

  const completenessCheck = String(ws.getRange("C43").getValue() ?? "");
  const routeCheck = String(ws.getRange("C45").getValue() ?? "");

  return {
    ok: errors.length === 0 && completenessCheck === "OK",
    completenessCheck,
    routeCheck,
    errors,
  };
}
```

---

### Script 2 of 6: `02_PopulateWorkbook.osts`

```typescript
/**
 * 02_PopulateWorkbook.osts
 * Stage 2 (Power Automate Flow 2 - Loop 2B, sequential concurrency = 1):
 * Idempotently writes validated criterion JSON into tblEvidenceRegister, tblPublicEvidenceAssessment,
 * tblKnownAdverseEvents, and tblCriterionSummary. Never touches formula columns or human-review columns.
 */

interface EvidenceItem {
  evidence_id: string;
  criterion: string;
  question_ids: string;
  source_title: string;
  publisher: string;
  source_type: string;
  url: string;
  publication_date: string | null;
  accessed_date: string;
  sighted_by?: string;
  publicly_accessible: string;
  authority_level: string;
  applicable_model_version: string;
  applicable_service_route: string;
  applicable_jurisdiction: string;
  relevant_section: string;
  extract_summary: string;
  evidence_relationship: string;
  reliability_notes: string;
  evidence_confidence: string;
  access_status?: string;
  archived_ref?: string;
  current: string;
  superseded_by?: string;
  evidence_status: string;
}

interface QuestionItem {
  question_id: string;
  evidence_availability: string;
  evidence_finding: string;
  evidence_limitation: string;
  adverse_evidence_identified: string;
  risk_implication: string;
  evidence_ids: string[];
  evidence_confidence: string;
  question_outcome: string;
  recommended_restriction: string;
  downstream_verification_required: string;
  onboarding_requirement_id: string;
  assessor?: string;
  assessment_date?: string | null;
  finding_significance?: string;
}

interface AdverseEventItem {
  event_id: string;
  provider: string;
  model_or_service: string;
  event_type: string;
  event_title: string;
  event_date: string | null;
  discovery_date: string | null;
  description: string;
  public_source_ids: string[];
  affected_scope: string;
  confirmed_or_alleged: string;
  provider_response: string;
  remediation_reported: string;
  current_status: string;
  recurrence_relevance: string;
  risk_impact: string;
  recommended_restriction: string;
}

interface CriterionSummaryItem {
  criterion: string;
  consolidated_finding: string;
  risk_implication: string;
  evidence_ids: string[];
  evidence_confidence: string;
  criterion_risk_profile: string;
  risk_rationale: string;
  recommended_restrictions: string;
  downstream_requirements: string;
  assessment_owner?: string;
  reassessment_trigger: string;
}

interface CriterionPayload {
  assessment_id?: string;
  criterion_code: string;
  research_date?: string;
  source_cutoff_date?: string;
  assessor?: string;
  evidence_register: EvidenceItem[];
  questions: QuestionItem[];
  adverse_events: AdverseEventItem[];
  criterion_summary: CriterionSummaryItem;
}

interface PopulateWorkbookResult {
  ok: boolean;
  criterionCode: string;
  evidenceAdded: number;
  evidenceRemapped: number;
  questionsUpdated: number;
  eventsAdded: number;
  errors: string[];
}

function normalizeUrl(url: string | null | undefined): string {
  if (!url) return "";
  return url.trim().toLowerCase().replace(/\/+$/, "");
}

function isoToExcelSerial(isoDate: string | null | undefined): number | string {
  if (!isoDate) return "";
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(isoDate.trim());
  if (!m) return "";
  const utcMs = Date.UTC(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10));
  const excelEpochMs = Date.UTC(1899, 11, 30);
  return Math.round((utcMs - excelEpochMs) / 86400000);
}

function remapIds(ids: string[], idMap: Map<string, string>): string {
  const seen = new Set<string>();
  const out: string[] = [];
  for (const id of ids) {
    const clean = id.trim();
    if (!clean) continue;
    const mapped = idMap.get(clean) ?? clean;
    if (!seen.has(mapped)) {
      seen.add(mapped);
      out.push(mapped);
    }
  }
  return out.join(", ");
}

function main(
  workbook: ExcelScript.Workbook,
  criterionJson: string,
  runId: string,
  jsonArchiveUrl: string
): PopulateWorkbookResult {
  const errors: string[] = [];
  let payload: CriterionPayload;
  try {
    payload = JSON.parse(criterionJson) as CriterionPayload;
  } catch (e) {
    return {
      ok: false,
      criterionCode: "",
      evidenceAdded: 0,
      evidenceRemapped: 0,
      questionsUpdated: 0,
      eventsAdded: 0,
      errors: [`Invalid criterionJson: ${String(e)}`],
    };
  }

  const wsMeta = workbook.getWorksheet("Assessment Metadata");
  const wsEv = workbook.getWorksheet("Evidence Register");
  const wsPea = workbook.getWorksheet("Public-Evidence Assessment");
  const wsKae = workbook.getWorksheet("Known Adverse Events");
  const wsCs = workbook.getWorksheet("Criterion Summary");

  if (!wsMeta || !wsEv || !wsPea || !wsKae || !wsCs) {
    return {
      ok: false,
      criterionCode: payload.criterion_code ?? "",
      evidenceAdded: 0,
      evidenceRemapped: 0,
      questionsUpdated: 0,
      eventsAdded: 0,
      errors: ["One or more required worksheets are missing."],
    };
  }

  // ---------------------------------------------------------------------------
  // 1. tblEvidenceRegister (deduplicate by URL or Evidence ID; remap in memory)
  // ---------------------------------------------------------------------------
  const tblEv = workbook.getTable("tblEvidenceRegister");
  const evBody = tblEv.getRangeBetweenHeaderAndTotal();
  const evVals = evBody.getValues();

  const existingByUrl = new Map<string, string>();
  const existingEvIds = new Set<string>();
  let hasPlaceholderBlankRow = false;

  if (evVals.length === 1 && String(evVals[0][0] ?? "").trim() === "" && String(evVals[0][3] ?? "").trim() === "") {
    hasPlaceholderBlankRow = true;
  } else {
    for (let i = 0; i < evVals.length; i++) {
      const rowId = String(evVals[i][0] ?? "").trim();
      const rowUrl = normalizeUrl(String(evVals[i][6] ?? ""));
      if (rowId) existingEvIds.add(rowId);
      if (rowUrl && rowId) existingByUrl.set(rowUrl, rowId);
    }
  }

  const idRemap = new Map<string, string>();
  let evidenceAdded = 0;
  let evidenceRemapped = 0;
  const rowsToAddEv: (string | number | boolean)[][] = [];

  for (const ev of payload.evidence_register ?? []) {
    const incomingId = ev.evidence_id.trim();
    const normUrl = normalizeUrl(ev.url);

    if (normUrl && existingByUrl.has(normUrl)) {
      const canonicalId = existingByUrl.get(normUrl)!;
      if (canonicalId !== incomingId) {
        idRemap.set(incomingId, canonicalId);
        evidenceRemapped++;
      }
      continue;
    }
    if (existingEvIds.has(incomingId)) {
      idRemap.set(incomingId, incomingId);
      continue;
    }

    const relNotes = ev.access_status && !ev.reliability_notes.startsWith(`[${ev.access_status}]`)
      ? `[${ev.access_status}] ${ev.reliability_notes}`
      : ev.reliability_notes;

    const row: (string | number | boolean)[] = [
      incomingId,
      ev.criterion,
      ev.question_ids,
      ev.source_title,
      ev.publisher,
      ev.source_type,
      ev.url,
      isoToExcelSerial(ev.publication_date),
      isoToExcelSerial(ev.accessed_date),
      ev.sighted_by ?? "Copilot Studio Research Agent",
      ev.publicly_accessible,
      ev.authority_level,
      ev.applicable_model_version,
      ev.applicable_service_route ?? "",
      ev.applicable_jurisdiction,
      ev.relevant_section,
      ev.extract_summary,
      ev.evidence_relationship,
      relNotes,
      ev.evidence_confidence,
      ev.archived_ref ?? "",
      ev.current,
      ev.superseded_by ?? "",
      ev.evidence_status,
    ];
    rowsToAddEv.push(row);
    existingEvIds.add(incomingId);
    if (normUrl) existingByUrl.set(normUrl, incomingId);
    idRemap.set(incomingId, incomingId);
    evidenceAdded++;
  }

  if (rowsToAddEv.length > 0) {
    if (hasPlaceholderBlankRow) {
      evBody.getRow(0).setValues([rowsToAddEv[0]]);
      for (let i = 1; i < rowsToAddEv.length; i++) {
        tblEv.addRow(-1, rowsToAddEv[i]);
      }
    } else {
      for (const r of rowsToAddEv) {
        tblEv.addRow(-1, r);
      }
    }
  }
  // Ensure date columns H & I formatted dd-mmm-yyyy
  const evFinalBody = tblEv.getRangeBetweenHeaderAndTotal();
  if (evFinalBody.getRowCount() > 0) {
    evFinalBody.getColumn(7).setNumberFormat("dd-mmm-yyyy");
    evFinalBody.getColumn(8).setNumberFormat("dd-mmm-yyyy");
  }

  // ---------------------------------------------------------------------------
  // 2. tblPublicEvidenceAssessment (match by Col C Question ID; write ONLY G:S & optional V)
  // ---------------------------------------------------------------------------
  const tblPea = workbook.getTable("tblPublicEvidenceAssessment");
  const peaBody = tblPea.getRangeBetweenHeaderAndTotal();
  const peaStartRow = peaBody.getRowIndex() + 1; // 1-based worksheet row (6)
  const peaColC = peaBody.getColumn(2).getValues();
  const questionRowMap = new Map<string, number>();
  for (let i = 0; i < peaColC.length; i++) {
    const qid = String(peaColC[i][0] ?? "").trim();
    if (qid) questionRowMap.set(qid, peaStartRow + i);
  }

  let questionsUpdated = 0;
  const defaultAssessor = payload.assessor ?? "Copilot Studio Research Agent";
  const defaultDateSerial = isoToExcelSerial(payload.research_date);

  for (const q of payload.questions ?? []) {
    const targetRow = questionRowMap.get(q.question_id.trim());
    if (!targetRow) {
      errors.push(`Question ID not found in tblPublicEvidenceAssessment: ${q.question_id}`);
      continue;
    }
    const mappedEvIds = remapIds(q.evidence_ids ?? [], idRemap);
    const assessDateVal = q.assessment_date ? isoToExcelSerial(q.assessment_date) : defaultDateSerial;

    // Write ONLY G..S (cols 7..19, 1-based). Never touch A, B:F, T, U, W:Y!
    const gsValues: (string | number | boolean)[][] = [[
      q.evidence_availability,
      q.evidence_finding,
      q.evidence_limitation ?? "",
      q.adverse_evidence_identified,
      q.risk_implication,
      mappedEvIds,
      q.evidence_confidence,
      q.question_outcome,
      q.recommended_restriction ?? "",
      q.downstream_verification_required,
      q.onboarding_requirement_id ?? "",
      q.assessor ?? defaultAssessor,
      assessDateVal,
    ]];
    wsPea.getRange(`G${targetRow}:S${targetRow}`).setValues(gsValues);
    wsPea.getRange(`S${targetRow}`).setNumberFormat("dd-mmm-yyyy");

    if (q.finding_significance && q.finding_significance.trim() !== "") {
      wsPea.getRange(`V${targetRow}`).setValue(q.finding_significance);
    }
    questionsUpdated++;
  }

  // ---------------------------------------------------------------------------
  // 3. tblKnownAdverseEvents (deduplicate by Event ID or Event title; write ONLY A:Q)
  // ---------------------------------------------------------------------------
  const tblKae = workbook.getTable("tblKnownAdverseEvents");
  const kaeBody = tblKae.getRangeBetweenHeaderAndTotal();
  const kaeStartRow = kaeBody.getRowIndex() + 1; // 6
  const kaeVals = kaeBody.getValues();

  const existingKaeIds = new Set<string>();
  const existingKaeTitles = new Set<string>();
  let kaePlaceholderBlank = false;
  if (kaeVals.length === 1 && String(kaeVals[0][0] ?? "").trim() === "" && String(kaeVals[0][4] ?? "").trim() === "") {
    kaePlaceholderBlank = true;
  } else {
    for (let i = 0; i < kaeVals.length; i++) {
      const eid = String(kaeVals[i][0] ?? "").trim();
      const ttl = String(kaeVals[i][4] ?? "").trim().toLowerCase();
      if (eid) existingKaeIds.add(eid);
      if (ttl) existingKaeTitles.add(ttl);
    }
  }

  let eventsAdded = 0;
  for (const ae of payload.adverse_events ?? []) {
    const eid = ae.event_id.trim();
    const normTitle = ae.event_title.trim().toLowerCase();
    if (existingKaeIds.has(eid) || existingKaeTitles.has(normTitle)) {
      continue;
    }
    const mappedSrcIds = remapIds(ae.public_source_ids ?? [], idRemap);
    const aqRow: (string | number | boolean)[][] = [[
      eid,
      ae.provider,
      ae.model_or_service,
      ae.event_type,
      ae.event_title,
      isoToExcelSerial(ae.event_date),
      isoToExcelSerial(ae.discovery_date),
      ae.description,
      mappedSrcIds,
      ae.affected_scope,
      ae.confirmed_or_alleged,
      ae.provider_response ?? "",
      ae.remediation_reported,
      ae.current_status,
      ae.recurrence_relevance,
      ae.risk_impact,
      ae.recommended_restriction ?? "",
    ]];

    let targetRow: number;
    if (kaePlaceholderBlank && eventsAdded === 0) {
      targetRow = kaeStartRow;
      kaePlaceholderBlank = false;
    } else {
      tblKae.addRow(-1);
      targetRow = kaeStartRow + tblKae.getRangeBetweenHeaderAndTotal().getRowCount() - 1;
    }
    // Write ONLY A:Q (preserve formula in T; leave R, S blank for human review)
    wsKae.getRange(`A${targetRow}:Q${targetRow}`).setValues(aqRow);
    wsKae.getRange(`F${targetRow}:G${targetRow}`).setNumberFormat("dd-mmm-yyyy");
    existingKaeIds.add(eid);
    existingKaeTitles.add(normTitle);
    eventsAdded++;
  }

  // ---------------------------------------------------------------------------
  // 4. tblCriterionSummary (match by criterion prefix C1..C8; write ONLY J:S)
  // ---------------------------------------------------------------------------
  const tblCs = workbook.getTable("tblCriterionSummary");
  const csBody = tblCs.getRangeBetweenHeaderAndTotal();
  const csStartRow = csBody.getRowIndex() + 1; // 14
  const csColA = csBody.getColumn(0).getValues();
  const prefix = `${payload.criterion_code.trim()}.`;
  let csTargetRow = -1;
  for (let i = 0; i < csColA.length; i++) {
    if (String(csColA[i][0] ?? "").trim().startsWith(prefix)) {
      csTargetRow = csStartRow + i;
      break;
    }
  }
  if (csTargetRow === -1) {
    errors.push(`Criterion row not found in tblCriterionSummary for prefix ${prefix}`);
  } else {
    const cs = payload.criterion_summary;
    const mappedCsIds = remapIds(cs.evidence_ids ?? [], idRemap);
    const leadAssessor = String(wsMeta.getRange("C17").getValue() ?? "").trim();
    const jsValues: (string | number | boolean)[][] = [[
      cs.consolidated_finding,
      cs.risk_implication,
      mappedCsIds,
      cs.evidence_confidence,
      cs.criterion_risk_profile,
      cs.risk_rationale,
      cs.recommended_restrictions ?? "",
      cs.downstream_requirements ?? "",
      cs.assessment_owner && cs.assessment_owner.trim() !== "" ? cs.assessment_owner : leadAssessor,
      cs.reassessment_trigger,
    ]];
    // Write ONLY J:S (preserve C:I formulas, T Last Reviewed, U Control Warning)
    wsCs.getRange(`J${csTargetRow}:S${csTargetRow}`).setValues(jsValues);
  }

  // ---------------------------------------------------------------------------
  // 5. Update Assessment Metadata Section D tracking (C50, C51, C53)
  // ---------------------------------------------------------------------------
  wsMeta.getRange("C50").setValue("05 - Populating Workbook");
  if (runId && runId.trim() !== "") wsMeta.getRange("C51").setValue(runId.trim());
  if (jsonArchiveUrl && jsonArchiveUrl.trim() !== "") wsMeta.getRange("C53").setValue(jsonArchiveUrl.trim());

  workbook.getApplication().calculate(ExcelScript.CalculationType.full);

  return {
    ok: errors.length === 0,
    criterionCode: payload.criterion_code,
    evidenceAdded,
    evidenceRemapped,
    questionsUpdated,
    eventsAdded,
    errors,
  };
}
```

---

### Script 3 of 6: `02b_PopulateModelSummary.osts`

```typescript
/**
 * 02b_PopulateModelSummary.osts
 * Stage 2 (Power Automate Flow 2, after Loop 2B):
 * Validates against prohibited terms, writes Model Assessment Summary cells B25:B29 and B33
 * on Criterion Summary, and verifies B30:B32 formulas remain intact.
 */

interface ModelSummaryInput {
  assessment_summary: string;
  material_risk_areas: string;
  material_evidence_limitations: string;
  recommended_restrictions: string;
  downstream_verification_requirements: string;
  reassessment_triggers: string;
}

interface ModelSummaryResult {
  ok: boolean;
  cellsWritten: string[];
  errors: string[];
}

const PROHIBITED_TERMS: RegExp[] = [
  /\boverall risk rating\b/i,
  /\boverall score\b/i,
  /\baggregate risk\b/i,
  /\bapproved\b/i,
  /\bendorsed\b/i,
  /\bcleared\b/i,
  /\bwhitelisted\b/i,
];

function main(workbook: ExcelScript.Workbook, summaryJson: string): ModelSummaryResult {
  const errors: string[] = [];
  let payload: ModelSummaryInput;
  try {
    payload = JSON.parse(summaryJson) as ModelSummaryInput;
  } catch (e) {
    return { ok: false, cellsWritten: [], errors: [`Invalid summaryJson: ${String(e)}`] };
  }

  const wsCs = workbook.getWorksheet("Criterion Summary");
  if (!wsCs) {
    return { ok: false, cellsWritten: [], errors: ["Worksheet 'Criterion Summary' not found."] };
  }

  const fieldTargets: Array<[string, string]> = [
    ["B25", payload.assessment_summary ?? ""],
    ["B26", payload.material_risk_areas ?? ""],
    ["B27", payload.material_evidence_limitations ?? ""],
    ["B28", payload.recommended_restrictions ?? ""],
    ["B29", payload.downstream_verification_requirements ?? ""],
    ["B33", payload.reassessment_triggers ?? ""],
  ];

  // 1. Check prohibited terms across all 6 fields before writing
  for (const [addr, text] of fieldTargets) {
    for (const rx of PROHIBITED_TERMS) {
      if (rx.test(text)) {
        errors.push(`Prohibited term matched in ${addr}: ${rx.source}`);
      }
    }
  }
  if (errors.length > 0) {
    return { ok: false, cellsWritten: [], errors };
  }

  // 2. Verify B30:B32 formulas remain intact
  for (const formulaAddr of ["B30", "B31", "B32"]) {
    const f = wsCs.getRange(formulaAddr).getFormula();
    if (!f || !f.startsWith("=")) {
      errors.push(`Expected formula missing at Criterion Summary!${formulaAddr}`);
    }
  }
  if (errors.length > 0) {
    return { ok: false, cellsWritten: [], errors };
  }

  // 3. Write ONLY B25:B29 and B33
  const cellsWritten: string[] = [];
  for (const [addr, text] of fieldTargets) {
    wsCs.getRange(addr).setValue(text);
    cellsWritten.push(`Criterion Summary!${addr}`);
  }

  workbook.getApplication().calculate(ExcelScript.CalculationType.full);

  return {
    ok: true,
    cellsWritten,
    errors: [],
  };
}
```

---

### Script 4 of 6: `03_ReadControlWarnings.osts`

```typescript
/**
 * 03_ReadControlWarnings.osts
 * Stage 2 QA Gate (Power Automate Flow 3):
 * Forces full calculation, validates split comma-separated Evidence IDs and Onboarding IDs,
 * separates Stage 2 Hard Blockers from expected Pre-Review Advisories, and writes status to Assessment Metadata!C52.
 */

interface WarningItem {
  sheet: string;
  rowId: string;
  message: string;
}

interface ControlWarningsResult {
  passStage2Gate: boolean;
  totalQuestions: number;
  hardBlockerCount: number;
  advisoryCount: number;
  hardBlockers: WarningItem[];
  preReviewAdvisories: WarningItem[];
  summaryStatusText: string;
}

function splitTokens(raw: string): string[] {
  return raw
    .split(",")
    .map((s) => s.trim())
    .filter((s) => s.length > 0);
}

function main(workbook: ExcelScript.Workbook): ControlWarningsResult {
  workbook.getApplication().calculate(ExcelScript.CalculationType.full);

  const wsMeta = workbook.getWorksheet("Assessment Metadata");
  const wsPea = workbook.getWorksheet("Public-Evidence Assessment");
  const wsCs = workbook.getWorksheet("Criterion Summary");
  const wsKae = workbook.getWorksheet("Known Adverse Events");
  const tblEv = workbook.getTable("tblEvidenceRegister");
  const tblOnb = workbook.getTable("tblOnboardingRequirements");

  const hardBlockers: WarningItem[] = [];
  const preReviewAdvisories: WarningItem[] = [];

  // Build valid Evidence ID and Onboarding Requirement ID sets
  const validEvIds = new Set<string>();
  for (const row of tblEv.getRangeBetweenHeaderAndTotal().getColumn(0).getValues()) {
    const id = String(row[0] ?? "").trim();
    if (id) validEvIds.add(id);
  }
  const validOnbIds = new Set<string>();
  for (const row of tblOnb.getRangeBetweenHeaderAndTotal().getColumn(0).getValues()) {
    const id = String(row[0] ?? "").trim();
    if (id) validOnbIds.add(id);
  }

  // 1. Metadata controls (C43:C45)
  const c43 = String(wsMeta.getRange("C43").getValue() ?? "").trim();
  const c44 = String(wsMeta.getRange("C44").getValue() ?? "").trim();
  const c45 = String(wsMeta.getRange("C45").getValue() ?? "").trim();
  if (c43 && c43 !== "OK") {
    hardBlockers.push({ sheet: "Assessment Metadata", rowId: "C43", message: c43 });
  }
  if (c45 && c45 !== "OK" && c45 !== "Not applicable") {
    hardBlockers.push({ sheet: "Assessment Metadata", rowId: "C45", message: c45 });
  }
  if (c44 && c44 !== "Current") {
    preReviewAdvisories.push({ sheet: "Assessment Metadata", rowId: "C44", message: c44 });
  }

  // 2. Public-Evidence Assessment (rows 6..41)
  const peaVals = wsPea.getRange("C6:Y41").getValues(); // col C=0 .. Y=22
  let totalQuestions = 0;
  for (let i = 0; i < peaVals.length; i++) {
    const qid = String(peaVals[i][0] ?? "").trim();
    if (!qid) continue;
    totalQuestions++;

    const evIdsRaw = String(peaVals[i][9] ?? "").trim();   // L
    const outcome = String(peaVals[i][11] ?? "").trim();   // N
    const onbIdsRaw = String(peaVals[i][14] ?? "").trim(); // Q
    const revStatus = String(peaVals[i][17] ?? "").trim(); // T
    const warnRaw = String(peaVals[i][22] ?? "").trim();   // Y

    for (const tok of splitTokens(evIdsRaw)) {
      if (!validEvIds.has(tok)) {
        hardBlockers.push({ sheet: "Public-Evidence Assessment", rowId: qid, message: `Invalid Evidence ID '${tok}'` });
      }
    }
    for (const tok of splitTokens(onbIdsRaw)) {
      if (!validOnbIds.has(tok)) {
        hardBlockers.push({ sheet: "Public-Evidence Assessment", rowId: qid, message: `Invalid Onboarding ID '${tok}'` });
      }
    }

    if (outcome === "Not assessed") {
      hardBlockers.push({ sheet: "Public-Evidence Assessment", rowId: qid, message: "Question outcome is Not assessed." });
    }

    if (warnRaw) {
      const parts = warnRaw.split(";").map((p) => p.trim()).filter((p) => p.length > 0);
      for (const part of parts) {
        if (part.startsWith("Manually verify comma-separated")) {
          // Already verified token-by-token above
          continue;
        }
        if (part === "Incomplete review" && outcome !== "Not assessed" && revStatus === "Not reviewed") {
          preReviewAdvisories.push({ sheet: "Public-Evidence Assessment", rowId: qid, message: part });
        } else {
          hardBlockers.push({ sheet: "Public-Evidence Assessment", rowId: qid, message: part });
        }
      }
    }
  }

  if (totalQuestions !== 36) {
    hardBlockers.push({ sheet: "Public-Evidence Assessment", rowId: "COUNT", message: `Expected 36 questions, found ${totalQuestions}` });
  }

  // 3. Known Adverse Events (split Source IDs in Col I)
  const kaeRows = workbook.getTable("tblKnownAdverseEvents").getRangeBetweenHeaderAndTotal().getValues();
  for (let i = 0; i < kaeRows.length; i++) {
    const eid = String(kaeRows[i][0] ?? "").trim();
    const srcRaw = String(kaeRows[i][8] ?? "").trim(); // I
    if (!eid && !srcRaw) continue;
    for (const tok of splitTokens(srcRaw)) {
      if (!validEvIds.has(tok)) {
        hardBlockers.push({ sheet: "Known Adverse Events", rowId: eid || `Row${i + 6}`, message: `Invalid Evidence ID '${tok}'` });
      }
    }
  }

  // 4. Criterion Summary (rows 14..21)
  const csVals = wsCs.getRange("A14:U21").getValues(); // A=0 .. U=20
  let csHardWarningFound = false;
  for (let i = 0; i < csVals.length; i++) {
    const crit = String(csVals[i][0] ?? "").trim();
    const evIdsRaw = String(csVals[i][11] ?? "").trim(); // L
    const profile = String(csVals[i][13] ?? "").trim();  // N
    const onbRaw = String(csVals[i][16] ?? "").trim();   // Q
    const warnRaw = String(csVals[i][20] ?? "").trim();  // U

    for (const tok of splitTokens(evIdsRaw)) {
      if (!validEvIds.has(tok)) {
        hardBlockers.push({ sheet: "Criterion Summary", rowId: crit, message: `Invalid Evidence ID '${tok}'` });
        csHardWarningFound = true;
      }
    }
    for (const tok of splitTokens(onbRaw)) {
      if (!validOnbIds.has(tok)) {
        hardBlockers.push({ sheet: "Criterion Summary", rowId: crit, message: `Invalid Onboarding ID '${tok}'` });
        csHardWarningFound = true;
      }
    }
    if (profile === "Assessment incomplete" || profile === "") {
      hardBlockers.push({ sheet: "Criterion Summary", rowId: crit, message: "Criterion Risk Profile is Assessment incomplete." });
      csHardWarningFound = true;
    }

    if (warnRaw) {
      const parts = warnRaw.split(";").map((p) => p.trim()).filter((p) => p.length > 0);
      for (const part of parts) {
        if (part.startsWith("Manually verify comma-separated")) continue;
        if (part === "Adverse evidence requires review") {
          preReviewAdvisories.push({ sheet: "Criterion Summary", rowId: crit, message: part });
        } else {
          hardBlockers.push({ sheet: "Criterion Summary", rowId: crit, message: part });
          csHardWarningFound = true;
        }
      }
    }
  }

  // 5. Summary Control Warnings (A36)
  const a36 = String(wsCs.getRange("A36").getValue() ?? "").trim();
  if (a36) {
    const parts = a36.split(";").map((p) => p.trim()).filter((p) => p.length > 0);
    for (const part of parts) {
      if (
        part === "Assessment Completion Date missing" ||
        part === "Reassessment Date missing" ||
        (part === "Criterion control warnings remain" && !csHardWarningFound)
      ) {
        preReviewAdvisories.push({ sheet: "Criterion Summary", rowId: "A36", message: part });
      } else {
        hardBlockers.push({ sheet: "Criterion Summary", rowId: "A36", message: part });
      }
    }
  }

  const passStage2Gate = hardBlockers.length === 0 && totalQuestions === 36;
  const summaryStatusText = passStage2Gate
    ? `PASS (0 blockers; ${preReviewAdvisories.length} pre-review advisories)`
    : `FAIL (${hardBlockers.length} hard blockers; ${preReviewAdvisories.length} advisories)`;

  wsMeta.getRange("C52").setValue(summaryStatusText);
  if (passStage2Gate) {
    wsMeta.getRange("C50").setValue("06 - QA Check");
  }

  return {
    passStage2Gate,
    totalQuestions,
    hardBlockerCount: hardBlockers.length,
    advisoryCount: preReviewAdvisories.length,
    hardBlockers,
    preReviewAdvisories,
    summaryStatusText,
  };
}
```

---

### Script 5 of 6: `04_ReadPublicationSnapshot.osts`

```typescript
/**
 * 04_ReadPublicationSnapshot.osts
 * Stage 4 Publication Gate (Power Automate Flow 4A):
 * Verifies final human sign-off, 36-question completion, 8 criterion profiles & rationales,
 * Model Assessment Summary completeness, and split-ID validity; returns payload for FM_Published_Catalogue.
 */

interface CataloguePayload {
  AssessmentID: string;
  OfficialModelName: string;
  ModelVersionSnapshot: string;
  ModelReleaseDate: string | null;
  Developer: string;
  ModelAvailabilityType: string;
  AssessmentJurisdiction: string;
  AssessmentLevel: string;
  DeliveryRoute: string;
  ServiceProviderDistributor: string;
  ServiceName: string;
  C1_Profile: string;
  C2_Profile: string;
  C3_Profile: string;
  C4_Profile: string;
  C5_Profile: string;
  C6_Profile: string;
  C7_Profile: string;
  C8_Profile: string;
  AssessmentSummary: string;
  MaterialRiskAreas: string;
  MaterialEvidenceLimitations: string;
  RecommendedRestrictions: string;
  DownstreamRequirements: string;
  ReassessmentTriggers: string;
  LeadAssessor: string;
  Reviewers: string;
  AssessmentCompletionDate: string | null;
  TargetReassessmentDate: string | null;
  CatalogueStatus: string;
  IsLatestForModel: boolean;
  IntakeRunItemID: number;
}

interface PublicationSnapshotResult {
  readyToPublish: boolean;
  blockers: string[];
  cataloguePayload: CataloguePayload | null;
}

function excelSerialToIso(val: string | number | boolean): string | null {
  if (typeof val === "number" && val > 1000) {
    const excelEpochMs = Date.UTC(1899, 11, 30);
    const dt = new Date(excelEpochMs + Math.round(val) * 86400000);
    const yyyy = dt.getUTCFullYear();
    const mm = String(dt.getUTCMonth() + 1).padStart(2, "0");
    const dd = String(dt.getUTCDate()).padStart(2, "0");
    return `${yyyy}-${mm}-${dd}`;
  }
  const s = String(val ?? "").trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  return null;
}

function splitTokens(raw: string): string[] {
  return raw.split(",").map((s) => s.trim()).filter((s) => s.length > 0);
}

function main(workbook: ExcelScript.Workbook): PublicationSnapshotResult {
  workbook.getApplication().calculate(ExcelScript.CalculationType.full);

  const wsMeta = workbook.getWorksheet("Assessment Metadata");
  const wsPea = workbook.getWorksheet("Public-Evidence Assessment");
  const wsCs = workbook.getWorksheet("Criterion Summary");
  const tblEv = workbook.getTable("tblEvidenceRegister");
  const tblOnb = workbook.getTable("tblOnboardingRequirements");

  const blockers: string[] = [];

  // Build valid ID sets for split-ID validation
  const validEvIds = new Set<string>();
  for (const row of tblEv.getRangeBetweenHeaderAndTotal().getColumn(0).getValues()) {
    const id = String(row[0] ?? "").trim();
    if (id) validEvIds.add(id);
  }
  const validOnbIds = new Set<string>();
  for (const row of tblOnb.getRangeBetweenHeaderAndTotal().getColumn(0).getValues()) {
    const id = String(row[0] ?? "").trim();
    if (id) validOnbIds.add(id);
  }

  // 1. Human sign-off fields on Assessment Metadata
  const reviewers = String(wsMeta.getRange("C18").getValue() ?? "").trim();
  const completionRaw = wsMeta.getRange("C20").getValue();
  const completionIso = excelSerialToIso(completionRaw);
  if (!reviewers) blockers.push("Assessment Metadata!C18 (Reviewers) is blank.");
  if (!completionIso) blockers.push("Assessment Metadata!C20 (Assessment Completion Date) is missing or invalid.");

  // 2. Question reconciliation & human review completion
  const csCounts = wsCs.getRange("C14:C21").getValues();
  let totalQ = 0;
  for (const row of csCounts) {
    totalQ += Number(row[0] ?? 0);
  }
  if (totalQ !== 36) blockers.push(`Criterion Summary question counts sum to ${totalQ}, expected 36.`);

  const peaVals = wsPea.getRange("C6:Y41").getValues();
  for (let i = 0; i < peaVals.length; i++) {
    const qid = String(peaVals[i][0] ?? "").trim();
    if (!qid) continue;
    const evRaw = String(peaVals[i][9] ?? "").trim();
    const outcome = String(peaVals[i][11] ?? "").trim();
    const onbRaw = String(peaVals[i][14] ?? "").trim();
    const revStatus = String(peaVals[i][17] ?? "").trim();

    if (outcome === "Not assessed") blockers.push(`${qid}: Question outcome is Not assessed.`);
    if (revStatus === "Not reviewed" || revStatus === "Rework required" || revStatus === "") {
      blockers.push(`${qid}: Review status is '${revStatus || "blank"}'.`);
    }
    for (const tok of splitTokens(evRaw)) {
      if (!validEvIds.has(tok)) blockers.push(`${qid}: Invalid Evidence ID '${tok}'.`);
    }
    for (const tok of splitTokens(onbRaw)) {
      if (!validOnbIds.has(tok)) blockers.push(`${qid}: Invalid Onboarding ID '${tok}'.`);
    }
  }

  // 3. Criterion Summary profiles, rationales & split IDs
  const csRows = wsCs.getRange("A14:T21").getValues();
  const profiles: string[] = [];
  for (let i = 0; i < csRows.length; i++) {
    const crit = String(csRows[i][0] ?? "").trim();
    const evRaw = String(csRows[i][11] ?? "").trim();
    const profile = String(csRows[i][13] ?? "").trim();
    const rationale = String(csRows[i][14] ?? "").trim();
    const onbRaw = String(csRows[i][16] ?? "").trim();

    if (!profile || profile === "Assessment incomplete") {
      blockers.push(`${crit}: Criterion Risk Profile is '${profile || "blank"}'.`);
    }
    if (!rationale) {
      blockers.push(`${crit}: Mandatory Risk Rationale (Col O) is blank.`);
    }
    for (const tok of splitTokens(evRaw)) {
      if (!validEvIds.has(tok)) blockers.push(`${crit}: Invalid Evidence ID '${tok}'.`);
    }
    for (const tok of splitTokens(onbRaw)) {
      if (!validOnbIds.has(tok)) blockers.push(`${crit}: Invalid Onboarding ID '${tok}'.`);
    }
    profiles.push(profile);
  }

  // 4. Model Assessment Summary required fields
  const b25 = String(wsCs.getRange("B25").getValue() ?? "").trim();
  const b26 = String(wsCs.getRange("B26").getValue() ?? "").trim();
  const b27 = String(wsCs.getRange("B27").getValue() ?? "").trim();
  const b28 = String(wsCs.getRange("B28").getValue() ?? "").trim();
  const b29 = String(wsCs.getRange("B29").getValue() ?? "").trim();
  const b33 = String(wsCs.getRange("B33").getValue() ?? "").trim();

  if (!b25) blockers.push("Criterion Summary!B25 (Assessment Summary) is blank.");
  if (!b26) blockers.push("Criterion Summary!B26 (Material Risk Areas) is blank.");
  if (!b27) blockers.push("Criterion Summary!B27 (Material Evidence Limitations) is blank.");
  if (!b28) blockers.push("Criterion Summary!B28 (Recommended Restrictions / Considerations) is blank.");
  if (!b29) blockers.push("Criterion Summary!B29 (Downstream Verification Requirements) is blank.");
  if (!b33) blockers.push("Criterion Summary!B33 (Reassessment Triggers) is blank.");

  if (blockers.length > 0) {
    return { readyToPublish: false, blockers, cataloguePayload: null };
  }

  const intakeIdRaw = Number(wsMeta.getRange("C49").getValue() ?? 0);
  const cataloguePayload: CataloguePayload = {
    AssessmentID: String(wsMeta.getRange("C5").getValue() ?? "").trim(),
    OfficialModelName: String(wsMeta.getRange("C6").getValue() ?? "").trim(),
    ModelVersionSnapshot: String(wsMeta.getRange("C7").getValue() ?? "").trim(),
    ModelReleaseDate: excelSerialToIso(wsMeta.getRange("C8").getValue()),
    Developer: String(wsMeta.getRange("C9").getValue() ?? "").trim(),
    ModelAvailabilityType: String(wsMeta.getRange("C10").getValue() ?? "").trim(),
    AssessmentJurisdiction: String(wsMeta.getRange("C11").getValue() ?? "").trim(),
    AssessmentLevel: String(wsMeta.getRange("C23").getValue() ?? "").trim(),
    DeliveryRoute: String(wsMeta.getRange("C27").getValue() ?? "").trim(),
    ServiceProviderDistributor: String(wsMeta.getRange("C28").getValue() ?? "").trim(),
    ServiceName: String(wsMeta.getRange("C29").getValue() ?? "").trim(),
    C1_Profile: profiles[0],
    C2_Profile: profiles[1],
    C3_Profile: profiles[2],
    C4_Profile: profiles[3],
    C5_Profile: profiles[4],
    C6_Profile: profiles[5],
    C7_Profile: profiles[6],
    C8_Profile: profiles[7],
    AssessmentSummary: b25,
    MaterialRiskAreas: b26,
    MaterialEvidenceLimitations: b27,
    RecommendedRestrictions: b28,
    DownstreamRequirements: b29,
    ReassessmentTriggers: b33,
    LeadAssessor: String(wsMeta.getRange("C17").getValue() ?? "").trim(),
    Reviewers: reviewers,
    AssessmentCompletionDate: completionIso,
    TargetReassessmentDate: excelSerialToIso(wsMeta.getRange("C21").getValue()),
    CatalogueStatus: "Published",
    IsLatestForModel: true,
    IntakeRunItemID: isNaN(intakeIdRaw) ? 0 : intakeIdRaw,
  };

  return {
    readyToPublish: true,
    blockers: [],
    cataloguePayload,
  };
}
```

---

### Script 6 of 6: `04b_StampPublicationRecord.osts`

```typescript
/**
 * 04b_StampPublicationRecord.osts
 * Stage 4 (Power Automate Flow 4A, immediately after creating List 2 item and before PDF export):
 * Stamps published status, sync state, and List 2 Catalogue Item ID into Assessment Metadata.
 */

interface StampResult {
  ok: boolean;
  workflowStatus: string;
  catalogueSyncStatus: string;
  publishedCatalogueItemId: number;
}

function main(
  workbook: ExcelScript.Workbook,
  publishedCatalogueItemId: number,
  syncStatus: string
): StampResult {
  const wsMeta = workbook.getWorksheet("Assessment Metadata");
  if (!wsMeta) {
    return {
      ok: false,
      workflowStatus: "",
      catalogueSyncStatus: "",
      publishedCatalogueItemId: 0,
    };
  }

  wsMeta.getRange("C50").setValue("10 - Published");
  wsMeta.getRange("C54").setValue(syncStatus && syncStatus.trim() !== "" ? syncStatus : "Synced to FM_Published_Catalogue");
  wsMeta.getRange("C55").setValue(publishedCatalogueItemId);

  const curStatus = String(wsMeta.getRange("C22").getValue() ?? "").trim();
  if (curStatus !== "Completed") {
    wsMeta.getRange("C22").setValue("Completed");
  }

  workbook.getApplication().calculate(ExcelScript.CalculationType.full);

  return {
    ok: true,
    workflowStatus: "10 - Published",
    catalogueSyncStatus: String(wsMeta.getRange("C54").getValue() ?? ""),
    publishedCatalogueItemId,
  };
}
```

---

## Part 3 — Quick Smoke Test Inside Excel Online

Test `01_PopulateMetadata.osts` and `03_ReadControlWarnings.osts` right now on your temporary `TEST-001` workbook to prove Office Scripts can edit cells and recalculate protected formulas.

### Test 1 — Run `01_PopulateMetadata.osts`
1. In your open `TEST-001` Excel Online tab, click **Automate** → select **`01_PopulateMetadata.osts`** → click **Run**.
2. A **Parameters** input box named **`metadataJson`** appears. Paste this exact single-line JSON string:
   ```json
   {"AssessmentID":"TEST-001","OfficialModelName":"Example Smoke Model","ModelVersionSnapshot":"smoke-v1.0","ModelReleaseDate":"2026-09-15","Developer":"Example AI Labs","ModelAvailabilityType":"Proprietary","AssessmentJurisdiction":"MALAYSIA","LeadAssessor":"Test Assessor","AssessmentStartDate":"2026-11-29","AssessmentStatus":"In Progress","RouteSpecificAssessment":"No","SharePointIntakeItemID":"999","WorkflowStatus":"01 - Submitted"}
   ```
3. Click **Run**.
4. **Expected Output (bottom Output log in Code Editor):**
   ```json
   {
     "ok": true,
     "completenessCheck": "OK",
     "routeCheck": "Not applicable",
     "errors": []
   }
   ```
5. Switch to the **`Assessment Metadata`** worksheet tab and confirm:
   - `C5` = `TEST-001`
   - `C6` = `Example Smoke Model`
   - `C19` = `29-Nov-2026`
   - `C43` = `OK`
   - `C49` = `999`
   - `C50` = `01 - Submitted`

### Test 2 — Run `03_ReadControlWarnings.osts`
1. In the **Automate** pane, open **`03_ReadControlWarnings.osts`** and click **Run** (it takes zero input parameters).
2. **Expected Output:**
   - `passStage2Gate`: `false` *(expected, because all 36 questions are still `Not assessed` on a blank workbook)*
   - `totalQuestions`: `36`
   - `hardBlockerCount`: greater than `0`
   - `summaryStatusText`: starts with `"FAIL (... hard blockers; ... advisories)"`
3. Check **`Assessment Metadata` cell `C52`** — it should now display that same `"FAIL (...)"` text.

### Clean Up the Temporary Test Copy
1. **Close** the `TEST-001` Excel Online browser tab (very important—never leave test workbooks open).
2. In SharePoint (`FM_Assessments_Lib/Assessments/`), select the **`TEST-001`** folder and click **Delete**.

**Next:** Proceed to [03_COPILOT_STUDIO_AGENT_SETUP.md](./03_COPILOT_STUDIO_AGENT_SETUP.md).
