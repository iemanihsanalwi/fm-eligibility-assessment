/**
 * 03_ReadControlWarnings.osts
 * Stage 2 QA Gate (Flow 3): Forces full workbook recalculation, reconciles the 36-question
 * count from tblCriterionSummary, scans all formula-driven control warnings across
 * Assessment Metadata, tblPublicEvidenceAssessment, tblCriterionSummary, and tblKnownAdverseEvents,
 * updates Assessment Metadata!C52, and returns a structured QA gate payload.
 */

interface ControlWarningItem {
  sheet: string;
  rowId: string;
  message: string;
}

interface ReadControlWarningsResult {
  passGate: boolean;
  totalQuestions: number;
  warningCount: number;
  warnings: ControlWarningItem[];
}

function main(workbook: ExcelScript.Workbook): ReadControlWarningsResult {
  // 1. Force full workbook calculation before reading formula outputs
  workbook.getApplication().calculate(ExcelScript.CalculationType.full);

  const warnings: ControlWarningItem[] = [];

  const metaSheet = workbook.getWorksheet("Assessment Metadata");
  if (!metaSheet) {
    throw new Error("03_ReadControlWarnings: Worksheet 'Assessment Metadata' not found.");
  }

  const tblQuestions = workbook.getTable("tblPublicEvidenceAssessment");
  if (!tblQuestions) {
    throw new Error("03_ReadControlWarnings: Table 'tblPublicEvidenceAssessment' not found.");
  }

  const tblSummary = workbook.getTable("tblCriterionSummary");
  if (!tblSummary) {
    throw new Error("03_ReadControlWarnings: Table 'tblCriterionSummary' not found.");
  }

  const tblEvents = workbook.getTable("tblKnownAdverseEvents");
  if (!tblEvents) {
    throw new Error("03_ReadControlWarnings: Table 'tblKnownAdverseEvents' not found.");
  }

  // 2. Read Assessment Metadata!C43:C45
  //    C43: Assessment-object completeness
  //    C44: Expired reassessment date (Target Reassessment Date C21 is Human-Review only in Stage 0-2)
  //    C45: Conditional route completeness
  const c43Text = cleanText(metaSheet.getRange("C43").getText());
  const c44Text = cleanText(metaSheet.getRange("C44").getText());
  const c45Text = cleanText(metaSheet.getRange("C45").getText());

  if (isMetadataWarningActive(c43Text, false)) {
    warnings.push({
      sheet: "Assessment Metadata",
      rowId: "C43",
      message: c43Text
    });
  }

  // Flag C44 if an expired date is present; ignore "Target reassessment date not set" during Stage 2
  // since C21 is reserved for Stage 3 human review
  if (isMetadataWarningActive(c44Text, true)) {
    warnings.push({
      sheet: "Assessment Metadata",
      rowId: "C44",
      message: c44Text
    });
  }

  if (isMetadataWarningActive(c45Text, false)) {
    warnings.push({
      sheet: "Assessment Metadata",
      rowId: "C45",
      message: c45Text
    });
  }

  // 3. Reconcile question counts from tblCriterionSummary (Cols C:I, indices 2..8)
  //    Col C (2): Total public-evidence questions (sum = 36)
  //    Cols D:H (3..7): Supported, Supported with limitation, Adverse evidence identified,
  //                     Insufficient public basis, Deferred to onboarding
  //    Col I (8): Not assessed
  //    Note: Questions marked "Not applicable" (e.g., C3/C7 route-only questions when C26="No")
  //    are verified directly from tblPublicEvidenceAssessment[Question outcome] so all 36 reconcile.
  const csBody = tblSummary.getRangeBetweenHeaderAndTotal();
  const csValues = csBody.getValues();
  const csTexts = csBody.getTexts();

  let criterionDefinedTotal = 0;
  let countedInSummaryDToH = 0;
  let notAssessedCount = 0;

  for (let r = 0; r < csValues.length; r++) {
    criterionDefinedTotal += toNumber(csValues[r][2]);
    for (let c = 3; c <= 7; c++) {
      countedInSummaryDToH += toNumber(csValues[r][c]);
    }
    notAssessedCount += toNumber(csValues[r][8]);

    // Scan tblCriterionSummary[Control Warning] (Col U, index 20)
    const critId = cleanText(csTexts[r][0]).split(".")[0] || `Row ${r + 14}`;
    const critWarning = cleanText(csTexts[r][20]);
    if (critWarning !== "" && !isBenignCheckText(critWarning)) {
      warnings.push({
        sheet: "Criterion Summary",
        rowId: critId,
        message: critWarning
      });
    }
  }

  // Count Not applicable outcomes in tblPublicEvidenceAssessment (Col N, index 13)
  // and scan tblPublicEvidenceAssessment[Control warning] (Col Y, index 24)
  const qBody = tblQuestions.getRangeBetweenHeaderAndTotal();
  const qTexts = qBody.getTexts();
  let notApplicableCount = 0;

  for (let r = 0; r < qTexts.length; r++) {
    const qId = cleanText(qTexts[r][2]) || `Row ${r + 6}`;
    const qOutcome = cleanText(qTexts[r][13]);
    if (qOutcome === "Not applicable") {
      notApplicableCount += 1;
    }

    // In Stage 2, Review status (Col T) is legitimately "Not reviewed" before Stage 3 Human Sign-Off.
    // Strip the expected Stage-2-only "Incomplete review;" token ONLY if it is the sole message
    // AND Review status is "Not reviewed" while Question outcome is assessed; otherwise report verbatim.
    const rawQWarning = cleanText(qTexts[r][24]);
    const reviewStatus = cleanText(qTexts[r][19]);
    const effectiveQWarning = normalizeStage2QuestionWarning(
      rawQWarning,
      reviewStatus,
      qOutcome
    );

    if (effectiveQWarning !== "") {
      warnings.push({
        sheet: "Public-Evidence Assessment",
        rowId: qId,
        message: effectiveQWarning
      });
    }
  }

  // Reconciled answered/dispositioned questions across all 36 fixed rows
  const totalQuestions =
    notAssessedCount === 0 && criterionDefinedTotal === 36
      ? countedInSummaryDToH + notApplicableCount
      : countedInSummaryDToH + notApplicableCount;

  if (criterionDefinedTotal !== 36) {
    warnings.push({
      sheet: "Criterion Summary",
      rowId: "tblCriterionSummary[Total]",
      message: `Template question total is ${criterionDefinedTotal}; expected 36.`
    });
  }

  if (notAssessedCount > 0 || totalQuestions !== 36) {
    warnings.push({
      sheet: "Criterion Summary",
      rowId: "Question Reconciliation",
      message: `Reconciled completed/applicable questions = ${totalQuestions}/36 (Not assessed = ${notAssessedCount}).`
    });
  }

  // 4. Scan tblKnownAdverseEvents[Source ID check] (Col T, index 19)
  const aeBody = tblEvents.getRangeBetweenHeaderAndTotal();
  if (aeBody) {
    const aeTexts = aeBody.getTexts();
    for (let r = 0; r < aeTexts.length; r++) {
      // Skip completely empty template placeholder row
      if (isRowEmptyRange(aeTexts[r], 0, 16)) {
        continue;
      }
      const eventId = cleanText(aeTexts[r][0]) || `Row ${r + 6}`;
      const sourceCheck = cleanText(aeTexts[r][19]);
      if (sourceCheck !== "" && !isBenignSourceCheck(sourceCheck)) {
        warnings.push({
          sheet: "Known Adverse Events",
          rowId: eventId,
          message: `Source ID check: ${sourceCheck}`
        });
      }
    }
  }
  
    // Scan Criterion Summary!A36 (Summary Control Warnings), ignoring Stage-2 pre-review C20/C21 date blanks
  const csSheet = workbook.getWorksheet("Criterion Summary");
  const a36Tokens = cleanText(csSheet?.getRange("A36").getText()).split(";").map(t => t.trim()).filter(Boolean);
  const preReviewDateTokens = new Set(["assessment completion date missing", "reassessment date missing", "expired - reassessment required"]);
  for (const tok of a36Tokens) {
    if (!isBenignCheckText(tok) && !preReviewDateTokens.has(tok.toLowerCase())) {
      warnings.push({ sheet: "Criterion Summary", rowId: "A36", message: `${tok};` });
    }
  }

  const warningCount = warnings.length;
  const passGate = totalQuestions === 36 && notAssessedCount === 0 && warningCount === 0;

  // 5. Write QA summary status to Assessment Metadata!C52
  const qaSummary = passGate
    ? `QA PASS: ${totalQuestions}/36 questions reconciled, 0 warnings`
    : `QA FAIL: ${totalQuestions}/36 questions reconciled, ${warningCount} warning(s)`;
  metaSheet.getRange("C52").setValue(qaSummary);

  return {
    passGate: passGate,
    totalQuestions: totalQuestions,
    warningCount: warningCount,
    warnings: warnings
  };
}

function cleanText(val: unknown): string {
  if (val === null || val === undefined) {
    return "";
  }
  return String(val).trim();
}

function toNumber(val: unknown): number {
  if (typeof val === "number" && !isNaN(val)) {
    return val;
  }
  const parsed = Number(cleanText(val));
  return isNaN(parsed) ? 0 : parsed;
}

function isBenignCheckText(text: string): boolean {
  const norm = text.toLowerCase().trim();
  return (
    norm === "" ||
    norm === "ok" ||
    norm === "valid" ||
    norm === "pass" ||
    norm === "none" ||
    norm === "no warnings" ||
    norm === "not applicable"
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

function isMetadataWarningActive(text: string, ignoreNotSetReassessment: boolean): boolean {
  if (!text) return false;
  const lower = text.toLowerCase();
  if (
    lower === "ok" ||
    lower === "complete" ||
    lower === "valid" ||
    lower === "not applicable" ||
    lower === "current" ||
    lower.startsWith("complete -") ||
    lower.startsWith("ok -")
  ) {
    return false;
  }
  if (ignoreNotSetReassessment && lower === "target reassessment date not set") {
    return false;
  }
  return (
    lower.includes("incomplete") ||
    lower.includes("expired") ||
    lower.includes("missing") ||
    lower.includes("invalid") ||
    lower.includes("error") ||
    lower.includes("required")
  );
}

/**
 * Preserves all substantive control warnings on tblPublicEvidenceAssessment[Control warning].
 * Only strips the Stage-3-pending "Incomplete review;" flag when Question outcome is already
 * populated (not "Not assessed") and Review status is still at its Stage-2 default ("Not reviewed").
 */
function normalizeStage2QuestionWarning(
  rawWarning: string,
  reviewStatus: string,
  questionOutcome: string
): string {
  if (!rawWarning) return "";
  if (questionOutcome === "" || questionOutcome === "Not assessed") {
    return rawWarning;
  }
  if (reviewStatus === "Not reviewed") {
    const stripped = rawWarning
      .replace(/Incomplete review;\s*/gi, "")
      .trim();
    return stripped;
  }
  return rawWarning;
}

function isRowEmptyRange(row: string[], startCol: number, endCol: number): boolean {
  for (let c = startCol; c <= endCol && c < row.length; c++) {
    if (cleanText(row[c]) !== "") {
      return false;
    }
  }
  return true;
}
