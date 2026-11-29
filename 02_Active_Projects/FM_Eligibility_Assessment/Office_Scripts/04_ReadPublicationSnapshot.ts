/**
 * 04_ReadPublicationSnapshot.osts
 * Stage 4 Publication Gate (Flow 4): Verifies human sign-off (Reviewers C18, Completion Date C20),
 * 36-question reconciliation, all 8 approved Criterion Risk Profiles (none 'Assessment incomplete')
 * with mandatory Risk Rationale, and zero 'Rework required' items or unresolved control warnings.
 * Updates Assessment Metadata!C54 (Catalogue Sync Status) when passed and returns the snapshot.
 */

interface CriterionProfilesMap {
  C1: string;
  C2: string;
  C3: string;
  C4: string;
  C5: string;
  C6: string;
  C7: string;
  C8: string;
}

interface PublicationSnapshotResult {
  readyToPublish: boolean;
  blockers: string[];
  assessmentId: string;
  modelName: string;
  version: string;
  completionDate: string;
  targetReassessmentDate: string;
  profiles: CriterionProfilesMap;
}

const APPROVED_SUBSTANTIVE_PROFILES: string[] = [
  "Low observed risk",
  "Moderate observed risk",
  "High observed risk",
  "Critical observed risk",
  "Indeterminate"
];

function main(workbook: ExcelScript.Workbook): PublicationSnapshotResult {
  workbook.getApplication().calculate(ExcelScript.CalculationType.full);

  const blockers: string[] = [];

  const metaSheet = workbook.getWorksheet("Assessment Metadata");
  if (!metaSheet) {
    throw new Error("04_ReadPublicationSnapshot: Worksheet 'Assessment Metadata' not found.");
  }

  const tblQuestions = workbook.getTable("tblPublicEvidenceAssessment");
  if (!tblQuestions) {
    throw new Error("04_ReadPublicationSnapshot: Table 'tblPublicEvidenceAssessment' not found.");
  }

  const tblSummary = workbook.getTable("tblCriterionSummary");
  if (!tblSummary) {
    throw new Error("04_ReadPublicationSnapshot: Table 'tblCriterionSummary' not found.");
  }

  const tblEvents = workbook.getTable("tblKnownAdverseEvents");

  // 1. Read core identity & human sign-off metadata
  const assessmentId = cleanText(metaSheet.getRange("C5").getText());
  const modelName = cleanText(metaSheet.getRange("C6").getText());
  const version = cleanText(metaSheet.getRange("C7").getText());
  const reviewers = cleanText(metaSheet.getRange("C18").getText());

  const completionDateVal = metaSheet.getRange("C20").getValue();
  const completionDateText = cleanText(metaSheet.getRange("C20").getText());
  const completionDateIso = excelCellToIsoString(completionDateVal, completionDateText);

  const targetReassessVal = metaSheet.getRange("C21").getValue();
  const targetReassessText = cleanText(metaSheet.getRange("C21").getText());
  const targetReassessmentDateIso = excelCellToIsoString(
    targetReassessVal,
    targetReassessText
  );

  if (!assessmentId) {
    blockers.push("Assessment Metadata!C5 (Assessment ID) is blank.");
  }
  if (!modelName) {
    blockers.push("Assessment Metadata!C6 (Official Model Name) is blank.");
  }
  if (!version) {
    blockers.push("Assessment Metadata!C7 (Model Version / Snapshot / Family) is blank.");
  }
  if (!reviewers) {
    blockers.push("Assessment Metadata!C18 (Reviewers) must be populated by human sign-off.");
  }
  if (!completionDateIso) {
    blockers.push(
      "Assessment Metadata!C20 (Assessment Completion Date) must be populated with a valid date."
    );
  }

  // Check metadata formula warnings C43 and C45
  const c43 = cleanText(metaSheet.getRange("C43").getText());
  const c45 = cleanText(metaSheet.getRange("C45").getText());
  if (c43.toUpperCase().includes("INCOMPLETE")) {
    blockers.push(`Assessment Metadata!C43 warning: ${c43}`);
  }
  if (c45.toUpperCase().includes("INCOMPLETE")) {
    blockers.push(`Assessment Metadata!C45 warning: ${c45}`);
  }

  // 2. Inspect tblPublicEvidenceAssessment (36 questions, Review status, Control warnings)
  const qBody = tblQuestions.getRangeBetweenHeaderAndTotal();
  const qTexts = qBody.getTexts();

  if (qTexts.length !== 36) {
    blockers.push(
      `tblPublicEvidenceAssessment contains ${qTexts.length} rows; expected exactly 36.`
    );
  }

  let notApplicableQuestions = 0;
  const reworkQuestionIds: string[] = [];
  const unreviewedQuestionIds: string[] = [];
  const questionWarningIds: string[] = [];

  for (let r = 0; r < qTexts.length; r++) {
    const qId = cleanText(qTexts[r][2]) || `Row ${r + 6}`;
    const outcome = cleanText(qTexts[r][13]); // Col N: Question outcome
    const reviewStatus = cleanText(qTexts[r][19]); // Col T: Review status
    const controlWarning = cleanText(qTexts[r][24]); // Col Y: Control warning

    if (outcome === "Not applicable") {
      notApplicableQuestions += 1;
    }
    if (reviewStatus === "Rework required") {
      reworkQuestionIds.push(qId);
    } else if (reviewStatus === "" || reviewStatus === "Not reviewed") {
      unreviewedQuestionIds.push(qId);
    }

    if (controlWarning !== "" && !isBenignWarning(controlWarning)) {
      questionWarningIds.push(`${qId} (${controlWarning})`);
    }
  }

  if (reworkQuestionIds.length > 0) {
    blockers.push(
      `Review status is 'Rework required' on question(s): ${reworkQuestionIds.join(", ")}.`
    );
  }
  if (unreviewedQuestionIds.length > 0) {
    blockers.push(
      `Review status is still 'Not reviewed' on ${unreviewedQuestionIds.length} question(s): ${unreviewedQuestionIds.slice(0, 8).join(", ")}${unreviewedQuestionIds.length > 8 ? "..." : ""}.`
    );
  }
  if (questionWarningIds.length > 0) {
    blockers.push(
      `Unresolved question Control warning(s): ${questionWarningIds.slice(0, 5).join("; ")}${questionWarningIds.length > 5 ? "..." : ""}.`
    );
  }

  // 3. Inspect tblCriterionSummary (8 criteria C1..C8, count reconciliation, profiles, Risk Rationale)
  const profiles: CriterionProfilesMap = {
    C1: "",
    C2: "",
    C3: "",
    C4: "",
    C5: "",
    C6: "",
    C7: "",
    C8: ""
  };

  const csBody = tblSummary.getRangeBetweenHeaderAndTotal();
  const csValues = csBody.getValues();
  const csTexts = csBody.getTexts();

  let templateTotalQuestions = 0;
  let summaryDispositionedDToH = 0;
  let summaryNotAssessed = 0;

  for (let r = 0; r < csValues.length; r++) {
    const critFull = cleanText(csTexts[r][0]); // Col A: Criterion
    const codeMatch = /^(C[1-8])\b/i.exec(critFull);
    const critKey = codeMatch
      ? (codeMatch[1].toUpperCase() as keyof CriterionProfilesMap)
      : undefined;

    templateTotalQuestions += toNum(csValues[r][2]); // Col C: Total
    for (let c = 3; c <= 7; c++) {
      summaryDispositionedDToH += toNum(csValues[r][c]); // Cols D:H
    }
    summaryNotAssessed += toNum(csValues[r][8]); // Col I: Not assessed

    const consolidatedFinding = cleanText(csTexts[r][9]); // Col J
    const profile = cleanText(csTexts[r][13]); // Col N: Criterion Risk Profile
    const rationale = cleanText(csTexts[r][14]); // Col O: Risk Rationale
    const critWarning = cleanText(csTexts[r][20]); // Col U: Control Warning

    if (critKey) {
      profiles[critKey] = profile;
    }

    const label = critKey || `Row ${r + 14}`;
    if (!profile || profile === "Assessment incomplete") {
      blockers.push(`${label} Criterion Risk Profile is '${profile || "blank"}' (incomplete).`);
    } else if (!APPROVED_SUBSTANTIVE_PROFILES.includes(profile)) {
      blockers.push(`${label} Criterion Risk Profile '${profile}' is not an approved value.`);
    }

    if (!rationale) {
      blockers.push(`${label} is missing mandatory Risk Rationale.`);
    }
    if (!consolidatedFinding) {
      blockers.push(`${label} is missing Consolidated Public-Evidence Finding.`);
    }
    if (critWarning !== "" && !isBenignWarning(critWarning)) {
      blockers.push(`${label} Control Warning: ${critWarning}`);
    }
  }

  // Verify all 8 profile slots C1..C8 were found
  const profileKeys: (keyof CriterionProfilesMap)[] = [
    "C1", "C2", "C3", "C4", "C5", "C6", "C7", "C8"
  ];
  for (const k of profileKeys) {
    if (!profiles[k]) {
      blockers.push(`Criterion ${k} missing from tblCriterionSummary.`);
    }
  }

  // Reconcile all 36 questions
  const reconciledTotal = summaryDispositionedDToH + notApplicableQuestions;
  if (templateTotalQuestions !== 36 || summaryNotAssessed > 0 || reconciledTotal !== 36) {
    blockers.push(
      `Question counts do not reconcile to 36 (reconciled=${reconciledTotal}/36, Not assessed=${summaryNotAssessed}).`
    );
  }

  // Check Known Adverse Events Source ID check (Col T, index 19) if rows exist
  if (tblEvents) {
    const aeBody = tblEvents.getRangeBetweenHeaderAndTotal();
    if (aeBody) {
      const aeTexts = aeBody.getTexts();
      for (let r = 0; r < aeTexts.length; r++) {
        if (isBlankSlice(aeTexts[r], 0, 16)) continue;
        const aeId = cleanText(aeTexts[r][0]) || `Row ${r + 6}`;
        const srcCheck = cleanText(aeTexts[r][19]);
        if (srcCheck !== "" && !isBenignSourceCheck(srcCheck)) {
          blockers.push(`Known Adverse Events ${aeId} Source ID check: ${srcCheck}`);
        }
      }
    }
  }

  const readyToPublish = blockers.length === 0;

  // 4. Update Assessment Metadata!C54 (Catalogue Sync Status) if gate passed
  if (readyToPublish) {
    const todayIso = new Date().toISOString().slice(0, 10);
    metaSheet
      .getRange("C54")
      .setValue(`Ready for Catalogue Sync (${todayIso})`);
  }

  return {
    readyToPublish: readyToPublish,
    blockers: blockers,
    assessmentId: assessmentId,
    modelName: modelName,
    version: version,
    completionDate: completionDateIso,
    targetReassessmentDate: targetReassessmentDateIso,
    profiles: profiles
  };
}

function cleanText(val: unknown): string {
  if (val === null || val === undefined) {
    return "";
  }
  return String(val).trim();
}

function toNum(val: unknown): number {
  if (typeof val === "number" && !isNaN(val)) {
    return val;
  }
  const n = Number(cleanText(val));
  return isNaN(n) ? 0 : n;
}

function isBenignWarning(text: string): boolean {
  const norm = text.toLowerCase().trim();
  return (
    norm === "" ||
    norm === "ok" ||
    norm === "none" ||
    norm === "pass" ||
    norm === "valid" ||
    norm === "no warnings"
  );
}

function isBenignSourceCheck(text: string): boolean {
  const norm = text.toLowerCase().trim();
  return (
    norm === "" ||
    norm === "ok" ||
    norm === "valid" ||
    norm === "matched" ||
    norm === "verified" ||
    norm === "pass" ||
    norm === "not required"
  );
}

function isBlankSlice(row: string[], startCol: number, endCol: number): boolean {
  for (let c = startCol; c <= endCol && c < row.length; c++) {
    if (cleanText(row[c]) !== "") return false;
  }
  return true;
}

/**
 * Converts an Excel date serial (or formatted date text) into ISO YYYY-MM-DD.
 * Treats 0 / 1899-12-31 (unpopulated formula link default) as blank.
 */
function excelCellToIsoString(rawVal: unknown, formattedText: string): string {
  if (typeof rawVal === "number") {
    if (rawVal <= 1) {
      return "";
    }
    const excelEpochMs = Date.UTC(1899, 11, 30);
    const utcMs = excelEpochMs + Math.round(rawVal) * 86400000;
    const dt = new Date(utcMs);
    return dt.toISOString().slice(0, 10);
  }

  const s = cleanText(formattedText);
  if (!s || s === "0" || s === "1899-12-31" || s === "31-Dec-1899") {
    return "";
  }
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
    return s;
  }
  const parsed = Date.parse(s);
  if (!isNaN(parsed)) {
    const dt = new Date(parsed);
    const yyyy = dt.getFullYear();
    const mm = String(dt.getMonth() + 1).padStart(2, "0");
    const dd = String(dt.getDate()).padStart(2, "0");
    return `${yyyy}-${mm}-${dd}`;
  }
  return s;
}
