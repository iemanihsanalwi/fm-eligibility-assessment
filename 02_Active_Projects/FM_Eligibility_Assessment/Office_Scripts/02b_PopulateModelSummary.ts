/**
 * 02b_PopulateModelSummary.osts
 * Stage 2 Post-C8 Synthesis Writer (Flow 2):
 * Writes ONLY to top-left cells of merged B:U ranges on 'Criterion Summary':
 *   B25 (Assessment Summary)
 *   B26 (Material Risk Areas)
 *   B27 (Material Evidence Limitations)
 *   B28 (Recommended Restrictions / Considerations)
 *   B29 (Downstream Verification Requirements)
 *   B33 (Reassessment Triggers)
 * NEVER overwrites formula cells B30:B32 or A36.
 */

interface GovernanceGuardrailCheck {
  all_eight_criteria_described_separately?: boolean;
  zero_prohibited_terms_verified?: boolean;
  prohibited_terms_rule_list?: string[];
  high_critical_risk_areas_addressed?: boolean;
  indeterminate_limitations_addressed?: boolean;
  catalogue_inventory_principle_preserved?: boolean;
}

interface ModelSummaryPayload {
  assessment_summary?: string | null;
  material_risk_areas?: string | null;
  material_evidence_limitations?: string | null;
  recommended_restrictions?: string | null;
  downstream_verification_requirements?: string | null;
  reassessment_triggers?: string | null;
  allow_blank_optional_fields?: boolean;
  governance_guardrail_check?: GovernanceGuardrailCheck;
}

interface PopulateModelSummaryResult {
  ok: boolean;
  summaryWarningsRaw: string;
  blockingWarnings: string[];
  expectedPreReviewWarnings: string[];
}

const PROHIBITED_TERMS: RegExp[] = [
  /\boverall\s+risk\s+rating\b/i,
  /\boverall\s+score\b/i,
  /\bapproved\b/i,
  /\bendorsed\b/i,
  /\bcleared\b/i,
  /\bwhitelisted\b/i
];

function main(
  workbook: ExcelScript.Workbook,
  summaryJson: string
): PopulateModelSummaryResult {
  const blockingWarnings: string[] = [];
  const expectedPreReviewWarnings: string[] = [];

  if (!summaryJson || summaryJson.trim().length === 0) {
    throw new Error("02b_PopulateModelSummary: 'summaryJson' parameter is empty or null.");
  }

  let data: ModelSummaryPayload;
  try {
    data = JSON.parse(summaryJson) as ModelSummaryPayload;
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    throw new Error(`02b_PopulateModelSummary: Invalid JSON in 'summaryJson' — ${msg}`);
  }

  const csSheet = workbook.getWorksheet("Criterion Summary");
  if (!csSheet) {
    throw new Error("02b_PopulateModelSummary: Worksheet 'Criterion Summary' not found.");
  }

  // 1. Pre-check that formula links B30:B32 and A36 are intact BEFORE making edits
  verifyFormulaCellsIntact(csSheet, blockingWarnings);

  // 2. Inspect N14:N21 Criterion Risk Profiles to enforce conditional mandatory rules on B26 & B27
  const profileRangeValues = csSheet.getRange("N14:N21").getTexts();
  let hasHighOrCritical = false;
  let hasIndeterminate = false;

  for (let r = 0; r < profileRangeValues.length; r++) {
    const p = cleanStr(profileRangeValues[r][0]);
    if (p === "High observed risk" || p === "Critical observed risk") {
      hasHighOrCritical = true;
    }
    if (p === "Indeterminate") {
      hasIndeterminate = true;
    }
  }

  const allowBlankOptional = data.allow_blank_optional_fields === true;

  const fieldMap: Array<{
    key: keyof ModelSummaryPayload;
    cellAddress: string;
    label: string;
    alwaysMandatory: boolean;
    conditionallyMandatory: boolean;
  }> = [
    {
      key: "assessment_summary",
      cellAddress: "B25",
      label: "Assessment Summary (B25)",
      alwaysMandatory: true,
      conditionallyMandatory: true
    },
    {
      key: "material_risk_areas",
      cellAddress: "B26",
      label: "Material Risk Areas (B26)",
      alwaysMandatory: false,
      conditionallyMandatory: hasHighOrCritical
    },
    {
      key: "material_evidence_limitations",
      cellAddress: "B27",
      label: "Material Evidence Limitations (B27)",
      alwaysMandatory: false,
      conditionallyMandatory: hasIndeterminate
    },
    {
      key: "recommended_restrictions",
      cellAddress: "B28",
      label: "Recommended Restrictions / Considerations (B28)",
      alwaysMandatory: false,
      conditionallyMandatory: false
    },
    {
      key: "downstream_verification_requirements",
      cellAddress: "B29",
      label: "Downstream Verification Requirements (B29)",
      alwaysMandatory: false,
      conditionallyMandatory: false
    },
    {
      key: "reassessment_triggers",
      cellAddress: "B33",
      label: "Reassessment Triggers (B33)",
      alwaysMandatory: true,
      conditionallyMandatory: true
    }
  ];

  // 3. Enforce governance prohibited-term guardrail & write ONLY to top-left cell of merged B:U ranges
  for (const field of fieldMap) {
    const rawVal = data[field.key];
    const textVal = stripProvisional(cleanStr(rawVal));

    if (textVal.length > 0) {
      for (const regex of PROHIBITED_TERMS) {
        if (regex.test(textVal)) {
          blockingWarnings.push(
            `Governance guardrail violation in ${field.label}: contains prohibited term matching ${regex.source}.`
          );
        }
      }
      // Write strictly to top-left cell (B25, B26, B27, B28, B29, or B33)
      csSheet.getRange(field.cellAddress).setValue(textVal);
    } else {
      // Null or empty in JSON: NEVER overwrite existing workbook content unless explicitly blank-permitted AND non-mandatory
      if (field.alwaysMandatory || field.conditionallyMandatory) {
        blockingWarnings.push(
          `Mandatory summary field ${field.label} was null/empty in JSON and was not overwritten.`
        );
      } else if (allowBlankOptional && rawVal === "") {
        csSheet.getRange(field.cellAddress).setValue("");
      }
    }
  }

  // 4. Re-validate that B30:B32 and A36 still contain formulas before returning
  verifyFormulaCellsIntact(csSheet, blockingWarnings);

  // 5. Force full calculation and parse A36 Summary Control Warnings
  workbook.getApplication().calculate(ExcelScript.CalculationType.full);

  const summaryWarningsRaw = cleanStr(csSheet.getRange("A36").getText());
  const parsedA36 = classifySummaryWarningsA36(summaryWarningsRaw);

  for (const exp of parsedA36.expectedPreReview) {
    if (!expectedPreReviewWarnings.includes(exp)) {
      expectedPreReviewWarnings.push(exp);
    }
  }
  for (const blk of parsedA36.blocking) {
    if (!blockingWarnings.includes(blk)) {
      blockingWarnings.push(blk);
    }
  }

  // Update Assessment Metadata!C52 with Model Summary populate status
  const metaSheet = workbook.getWorksheet("Assessment Metadata");
  if (metaSheet) {
    const statusMsg =
      blockingWarnings.length === 0
        ? `OK [ModelSummary]: Populated B25:B29,B33 (${expectedPreReviewWarnings.length} expected pre-review date warning(s))`
        : `ERROR [ModelSummary]: ${blockingWarnings.join(" | ").slice(0, 220)}`;
    metaSheet.getRange("C52").setValue(statusMsg);
  }

  return {
    ok: blockingWarnings.length === 0,
    summaryWarningsRaw: summaryWarningsRaw,
    blockingWarnings: blockingWarnings,
    expectedPreReviewWarnings: expectedPreReviewWarnings
  };
}

/**
 * Confirms Criterion Summary!B30:B32 and A36 retain their live workbook formulas.
 */
function verifyFormulaCellsIntact(
  csSheet: ExcelScript.Worksheet,
  blockingWarnings: string[]
): void {
  const protectedFormulaCells: Array<{ addr: string; desc: string }> = [
    { addr: "B30", desc: "Assessment Owner link (='Assessment Metadata'!$C$17)" },
    { addr: "B31", desc: "Assessment Completion Date link (='Assessment Metadata'!$C$20)" },
    { addr: "B32", desc: "Reassessment Date link (='Assessment Metadata'!$C$21)" },
    { addr: "A36", desc: "Summary Control Warnings formula" }
  ];

  for (const item of protectedFormulaCells) {
    const f = cleanStr(csSheet.getRange(item.addr).getFormula());
    if (!f.startsWith("=")) {
      const msg = `Formula integrity check failed on Criterion Summary!${item.addr} (${item.desc}): formula missing ('${f}').`;
      if (!blockingWarnings.includes(msg)) {
        blockingWarnings.push(msg);
      }
    }
  }
}

/**
 * Splits semicolon-delimited tokens in Criterion Summary!A36 into Stage-2 expected pre-review
 * date warnings vs. hard blocking warnings.
 */
function classifySummaryWarningsA36(rawA36: string): {
  blocking: string[];
  expectedPreReview: string[];
} {
  const blocking: string[] = [];
  const expectedPreReview: string[] = [];

  if (!rawA36) {
    return { blocking, expectedPreReview };
  }

  const tokens = rawA36
    .split(";")
    .map((t) => t.trim())
    .filter((t) => t.length > 0);

  for (const token of tokens) {
    const lower = token.toLowerCase();
    if (
      lower === "ok" ||
      lower === "none" ||
      lower === "no warnings" ||
      lower === "valid"
    ) {
      continue;
    }

    // Stage 2 pre-review expected warnings when C20 and C21 are intentionally blank prior to Stage 3 human sign-off
    if (
      lower === "assessment completion date missing" ||
      lower === "reassessment date missing" ||
      lower === "expired - reassessment required"
    ) {
      expectedPreReview.push(`${token};`);
    } else {
      blocking.push(`${token};`);
    }
  }

  return { blocking, expectedPreReview };
}

function cleanStr(val: unknown): string {
  if (val === null || val === undefined) {
    return "";
  }
  return String(val).trim();
}

function stripProvisional(text: string): string {
  if (!text) return "";
  return text
    .replace(/\bPROVISIONAL\s*[:\-–—]?\s*/gi, "")
    .replace(/\s{2,}/g, " ")
    .trim();
}
