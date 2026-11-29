/**
 * 02_PopulateWorkbook.osts
 * Stage 2 (Flow 2B): Idempotent, deterministic population of a single criterion JSON payload
 * across tblEvidenceRegister, tblPublicEvidenceAssessment, tblKnownAdverseEvents,
 * tblCriterionSummary, and Assessment Metadata!C50:C53.
 * Preserves ALL workbook formulas and Stage 3 human-reviewer columns.
 */

interface EvidenceItem {
  ref_id: string;
  evidence_id?: string;
  criterion: string;
  question_ids: string;
  source_title: string;
  publisher: string;
  source_type: string;
  url: string;
  publication_date: string;
  accessed_date: string;
  sighted_by?: string;
  publicly_accessible: string;
  authority_level: string;
  applicable_model_version: string;
  applicable_service_route: string;
  applicable_jurisdiction: string;
  relevant_section: string;
  evidence_summary: string;
  evidence_relationship: string;
  reliability_notes: string;
  evidence_confidence: string;
  access_status: string;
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
  ref_ids: string[];
  evidence_confidence: string;
  question_outcome: string;
  recommended_restriction: string;
  downstream_verification_required: string;
  onboarding_requirement_id: string;
  finding_significance?: string;
}

interface AdverseEventItem {
  event_id?: string;
  provider: string;
  model_or_service: string;
  event_type: string;
  event_title: string;
  event_date: string;
  discovery_date: string;
  description: string;
  ref_ids: string[];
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
  ref_ids: string[];
  evidence_confidence: string;
  criterion_risk_profile: string;
  risk_rationale: string;
  recommended_restrictions: string;
  downstream_requirements: string;
  assessment_owner?: string;
  reassessment_trigger: string;
}

interface CriterionPayload {
  assessment_id: string;
  criterion_code: string;
  research_date: string;
  source_cutoff_date: string;
  assessor?: string;
  evidence_register: EvidenceItem[];
  questions: QuestionItem[];
  adverse_events: AdverseEventItem[];
  criterion_summary: CriterionSummaryItem;
}

interface PopulateWorkbookResult {
  ok: boolean;
  evidenceAdded: number;
  questionsUpdated: number;
  eventsAdded: number;
  errors: string[];
}

function main(
  workbook: ExcelScript.Workbook,
  criterionJson: string,
  runId: string,
  jsonArchiveUrl: string
): PopulateWorkbookResult {
  const errors: string[] = [];
  let evidenceAdded = 0;
  let questionsUpdated = 0;
  let eventsAdded = 0;

  if (!criterionJson || criterionJson.trim().length === 0) {
    return {
      ok: false,
      evidenceAdded: 0,
      questionsUpdated: 0,
      eventsAdded: 0,
      errors: ["02_PopulateWorkbook: 'criterionJson' parameter is empty or null."]
    };
  }

  let payload: CriterionPayload;
  try {
    payload = JSON.parse(criterionJson) as CriterionPayload;
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    return {
      ok: false,
      evidenceAdded: 0,
      questionsUpdated: 0,
      eventsAdded: 0,
      errors: [`02_PopulateWorkbook: Failed to parse 'criterionJson' — ${msg}`]
    };
  }

  // Locate required sheets and tables
  const metaSheet = workbook.getWorksheet("Assessment Metadata");
  if (!metaSheet) {
    errors.push("Missing worksheet 'Assessment Metadata'.");
  }

  const tblEvidence = getTableSafe(workbook, "Evidence Register", "tblEvidenceRegister", errors);
  const tblQuestions = getTableSafe(
    workbook,
    "Public-Evidence Assessment",
    "tblPublicEvidenceAssessment",
    errors
  );
  const tblEvents = getTableSafe(
    workbook,
    "Known Adverse Events",
    "tblKnownAdverseEvents",
    errors
  );
  const tblSummary = getTableSafe(
    workbook,
    "Criterion Summary",
    "tblCriterionSummary",
    errors
  );

  if (!metaSheet || !tblEvidence || !tblQuestions || !tblEvents || !tblSummary) {
    return {
      ok: false,
      evidenceAdded: 0,
      questionsUpdated: 0,
      eventsAdded: 0,
      errors: errors
    };
  }

  // Verify Assessment ID alignment with Assessment Metadata!C5
  const workbookAssessmentId = cleanText(metaSheet.getRange("C5").getText());
  const payloadAssessmentId = cleanText(payload.assessment_id);
  if (
    workbookAssessmentId &&
    payloadAssessmentId &&
    workbookAssessmentId !== payloadAssessmentId
  ) {
    errors.push(
      `Assessment ID mismatch: Workbook C5='${workbookAssessmentId}' vs Payload='${payloadAssessmentId}'.`
    );
    updateTrackingMetadata(metaSheet, runId, jsonArchiveUrl, payload.criterion_code, errors);
    return {
      ok: false,
      evidenceAdded: 0,
      questionsUpdated: 0,
      eventsAdded: 0,
      errors: errors
    };
  }

  const leadAssessor = cleanText(metaSheet.getRange("C17").getText());
  const assessorLabel =
    cleanText(payload.assessor) ||
    (leadAssessor
      ? `Copilot Studio Research Agent (for ${leadAssessor})`
      : "Copilot Studio Research Agent");

  const assessmentDateSerial = parseDateToSerialSafe(
    payload.research_date,
    "research_date",
    errors
  );

  const criterionPrefix = normalizeCriterionPrefix(payload.criterion_code);
  if (!criterionPrefix) {
    errors.push(`Invalid criterion_code '${payload.criterion_code}'. Expected C1..C8.`);
    updateTrackingMetadata(metaSheet, runId, jsonArchiveUrl, payload.criterion_code, errors);
    return {
      ok: false,
      evidenceAdded: 0,
      questionsUpdated: 0,
      eventsAdded: 0,
      errors: errors
    };
  }

  // =========================================================================
  // 1. POPULATE & DEDUPLICATE tblEvidenceRegister (Cols A:X, 24 cols)
  // =========================================================================
  const refToEvIdMap = new Map<string, string>();
  const existingEvByUrl = new Map<string, { evId: string; rowIdx: number }>();
  const existingEvIds = new Set<string>();
  let maxEvNumber = 0;

  let evBody = tblEvidence.getRangeBetweenHeaderAndTotal();
  let evValues = evBody ? evBody.getValues() : [];

  // Check if initial template row is completely blank; track for removal after first insert or beforehand
  let hasInitialBlankEvRow = false;
  if (evValues.length === 1 && isRowBlankCols(evValues[0], 0, 23)) {
    hasInitialBlankEvRow = true;
  } else {
    for (let r = 0; r < evValues.length; r++) {
      const row = evValues[r];
      const evId = cleanText(row[0]);
      const urlNorm = normalizeUrl(cleanText(row[6]));
      if (evId) {
        existingEvIds.add(evId.toUpperCase());
        const numMatch = /^EV-(\d+)$/i.exec(evId);
        if (numMatch) {
          const n = parseInt(numMatch[1], 10);
          if (n > maxEvNumber) maxEvNumber = n;
        }
      }
      if (urlNorm && evId) {
        existingEvByUrl.set(urlNorm, { evId: evId, rowIdx: r });
      }
    }
  }

  const incomingEvidence = Array.isArray(payload.evidence_register)
    ? payload.evidence_register
    : [];

  for (const item of incomingEvidence) {
    const refId = cleanText(item.ref_id);
    const explicitEvId = cleanText(item.evidence_id);
    const urlRaw = cleanText(item.url);
    const urlNorm = normalizeUrl(urlRaw);

    // Deduplicate by URL first, then by explicit Evidence ID if supplied
    if (urlNorm && existingEvByUrl.has(urlNorm)) {
      const existing = existingEvByUrl.get(urlNorm)!;
      if (refId) {
        refToEvIdMap.set(refId, existing.evId);
      }
      // Merge Criterion (Col B, idx 1) and Question IDs (Col C, idx 2) idempotently on retry/shared URL
      if (!hasInitialBlankEvRow && evBody) {
        const curCrit = cleanText(evValues[existing.rowIdx][1]);
        const curQIds = cleanText(evValues[existing.rowIdx][2]);
        const mergedCrit = mergeCommaTokens(curCrit, cleanText(item.criterion));
        const mergedQIds = mergeCommaTokens(curQIds, cleanText(item.question_ids));
        if (mergedCrit !== curCrit) {
          evBody.getCell(existing.rowIdx, 1).setValue(mergedCrit);
          evValues[existing.rowIdx][1] = mergedCrit;
        }
        if (mergedQIds !== curQIds) {
          evBody.getCell(existing.rowIdx, 2).setValue(mergedQIds);
          evValues[existing.rowIdx][2] = mergedQIds;
        }
      }
      continue;
    }

    if (explicitEvId && existingEvIds.has(explicitEvId.toUpperCase())) {
      if (refId) {
        refToEvIdMap.set(refId, explicitEvId);
      }
      continue;
    }

    // Assign next sequential EV-xxx ID
    maxEvNumber += 1;
    const assignedEvId =
      explicitEvId && /^EV-\d+$/i.test(explicitEvId)
        ? explicitEvId.toUpperCase()
        : `EV-${pad3(maxEvNumber)}`;

    existingEvIds.add(assignedEvId.toUpperCase());
    if (refId) {
      refToEvIdMap.set(refId, assignedEvId);
    }

    const pubDateVal = item.publication_date
      ? parseDateToSerialSafe(
          item.publication_date,
          `evidence_register[${refId}].publication_date`,
          errors
        )
      : "";
    const accDateVal = item.accessed_date
      ? parseDateToSerialSafe(
          item.accessed_date,
          `evidence_register[${refId}].accessed_date`,
          errors
        )
      : assessmentDateSerial;

    // Prefix Reliability notes with access_status label per workbook .Rules / Step 2.4
    const accessLabel = cleanText(item.access_status);
    const rawRelNotes = cleanText(item.reliability_notes);
    const reliabilityNotes =
      accessLabel && !rawRelNotes.toLowerCase().startsWith(accessLabel.toLowerCase())
        ? rawRelNotes
          ? `${accessLabel}. ${rawRelNotes}`
          : accessLabel
        : rawRelNotes;

    const archiveRef = refId
      ? `${payload.criterion_code}:${refId}${runId ? ` (${runId})` : ""}`
      : cleanText(runId);

    const normalizedConfidence = normalizeConfidence(cleanText(item.evidence_confidence));

    const newEvRow: (string | number)[] = [
      assignedEvId, // A: Evidence ID
      cleanText(item.criterion) || payload.criterion_code, // B: Criterion or criteria
      cleanText(item.question_ids), // C: Question ID or IDs
      cleanText(item.source_title), // D: Source title
      cleanText(item.publisher), // E: Publisher or issuing body
      cleanText(item.source_type), // F: Source type
      urlRaw, // G: URL
      pubDateVal === null ? "" : pubDateVal, // H: Publication or effective date
      accDateVal === null ? "" : accDateVal, // I: Accessed or sighted date
      cleanText(item.sighted_by) || "Copilot Studio Research Agent", // J: Sighted by
      cleanText(item.publicly_accessible) || "Yes", // K: Publicly accessible?
      cleanText(item.authority_level), // L: Authority level
      cleanText(item.applicable_model_version), // M: Applicable model or version
      cleanText(item.applicable_service_route), // N: Applicable service route / tier
      cleanText(item.applicable_jurisdiction), // O: Applicable jurisdiction
      cleanText(item.relevant_section), // P: Relevant section or page
      cleanText(item.evidence_summary), // Q: Extract or evidence summary
      cleanText(item.evidence_relationship), // R: Evidence relationship
      reliabilityNotes, // S: Reliability notes
      normalizedConfidence, // T: Evidence confidence
      archiveRef, // U: Archived copy or file reference
      cleanText(item.current) || "Yes", // V: Current?
      cleanText(item.superseded_by), // W: Superseded by
      cleanText(item.evidence_status) || "Active" // X: Evidence status
    ];

    tblEvidence.addRow(-1, newEvRow);
    evidenceAdded += 1;

    // Remove initial blank placeholder row immediately after first real row is added
    if (hasInitialBlankEvRow) {
      tblEvidence.deleteRowsAt(0, 1);
      hasInitialBlankEvRow = false;
    }

    // Format date cells (Col H = idx 7, Col I = idx 8) on newly added row
    evBody = tblEvidence.getRangeBetweenHeaderAndTotal();
    const addedRowIdx = tblEvidence.getRowCount() - 1;
    if (evBody && addedRowIdx >= 0) {
      if (typeof pubDateVal === "number") {
        evBody.getCell(addedRowIdx, 7).setNumberFormat("dd-mmm-yyyy");
      }
      if (typeof accDateVal === "number") {
        evBody.getCell(addedRowIdx, 8).setNumberFormat("dd-mmm-yyyy");
      }
      if (urlNorm) {
        existingEvByUrl.set(urlNorm, { evId: assignedEvId, rowIdx: addedRowIdx });
      }
      evValues = evBody.getValues();
    }
  }

  // If no evidence was added and tblEvidenceRegister still has a single completely blank row, remove it safely if table allows
  if (hasInitialBlankEvRow && tblEvidence.getRowCount() > 1) {
    tblEvidence.deleteRowsAt(0, 1);
  }

  // =========================================================================
  // 2. UPDATE tblPublicEvidenceAssessment BY QUESTION ID (Cols G:S and V ONLY)
  //    NEVER touch Formula Cols (A, W, X, Y), Fixed Template Cols (B:F),
  //    or Human Reviewer Cols (T: Review status, U: Reviewer comments).
  // =========================================================================
  const qBody = tblQuestions.getRangeBetweenHeaderAndTotal();
  const qValues = qBody.getValues();
  const qRowMap = new Map<string, number>();

  for (let r = 0; r < qValues.length; r++) {
    const qId = cleanText(qValues[r][2]).toUpperCase(); // Col C = Question ID (index 2)
    if (qId) {
      qRowMap.set(qId, r);
    }
  }

  const incomingQuestions = Array.isArray(payload.questions) ? payload.questions : [];
  for (const q of incomingQuestions) {
    const qId = cleanText(q.question_id).toUpperCase();
    if (!qId) {
      errors.push("Encountered question entry with blank question_id.");
      continue;
    }
    const targetRow = qRowMap.get(qId);
    if (targetRow === undefined) {
      errors.push(`Question ID '${qId}' not found in tblPublicEvidenceAssessment.`);
      continue;
    }

    const mappedEvIds = resolveEvidenceIds(q.ref_ids, refToEvIdMap, existingEvIds, qId, errors);
    const qConfidence = normalizeConfidence(cleanText(q.evidence_confidence));

    // Write G:S (indices 6..18) cell-by-cell
    const editableGS: (string | number)[] = [
      cleanText(q.evidence_availability), // G (6): Evidence availability
      stripProvisional(cleanText(q.evidence_finding)), // H (7): Evidence finding
      stripProvisional(cleanText(q.evidence_limitation)), // I (8): Evidence Limitation
      cleanText(q.adverse_evidence_identified), // J (9): Adverse evidence identified?
      stripProvisional(cleanText(q.risk_implication)), // K (10): Risk Implication
      mappedEvIds, // L (11): Evidence IDs
      qConfidence, // M (12): Evidence confidence
      cleanText(q.question_outcome), // N (13): Question outcome
      cleanText(q.recommended_restriction), // O (14): Recommended Restriction / Consideration
      cleanText(q.downstream_verification_required), // P (15): Downstream verification required?
      cleanText(q.onboarding_requirement_id), // Q (16): Onboarding requirement ID
      assessorLabel, // R (17): Assessor
      assessmentDateSerial !== null ? assessmentDateSerial : "" // S (18): Assessment date
    ];

    for (let offset = 0; offset < editableGS.length; offset++) {
      const colIndex = 6 + offset;
      const cell = qBody.getCell(targetRow, colIndex);
      cell.setValue(editableGS[offset]);
      if (colIndex === 18 && typeof editableGS[offset] === "number") {
        cell.setNumberFormat("dd-mmm-yyyy");
      }
    }

    // Cols T (19) and U (20) are strictly skipped (Human Reviewer columns)

    // Col V (21): Finding Significance — update only if explicitly supplied in JSON; otherwise preserve template default
    const sigOverride = cleanText(q.finding_significance);
    if (sigOverride) {
      qBody.getCell(targetRow, 21).setValue(sigOverride);
    }

    questionsUpdated += 1;
  }

  // =========================================================================
  // 3. APPEND DEDUPLICATED ROWS TO tblKnownAdverseEvents (Cols A:Q ONLY)
  //    Leave R:S (Reviewer, Last reviewed) blank; preserve formula in T (Source ID check).
  // =========================================================================
  let aeBody = tblEvents.getRangeBetweenHeaderAndTotal();
  let aeValues = aeBody ? aeBody.getValues() : [];

  // Capture formula in Col T (index 19) from row 0 if needed
  let colTFormula = "";
  if (aeBody && aeValues.length > 0) {
    colTFormula = cleanText(aeBody.getCell(0, 19).getFormula());
  }

  let hasInitialBlankAeRow =
    aeValues.length === 1 && isRowBlankCols(aeValues[0], 0, 16);

  const existingAeKeys = new Set<string>();
  const existingAeIds = new Set<string>();
  let maxAeNumber = 0;

  if (!hasInitialBlankAeRow) {
    for (let r = 0; r < aeValues.length; r++) {
      const evId = cleanText(aeValues[r][0]);
      if (evId) {
        existingAeIds.add(evId.toUpperCase());
        const m = /^(?:AE|EVT)-(\d+)$/i.exec(evId);
        if (m) {
          const n = parseInt(m[1], 10);
          if (n > maxAeNumber) maxAeNumber = n;
        }
      }
      const compositeKey = buildAdverseEventKey(
        cleanText(aeValues[r][1]),
        cleanText(aeValues[r][2]),
        cleanText(aeValues[r][4])
      );
      if (compositeKey) {
        existingAeKeys.add(compositeKey);
      }
    }
  }

  const incomingEvents = Array.isArray(payload.adverse_events)
    ? payload.adverse_events
    : [];

  for (const ae of incomingEvents) {
    const explicitAeId = cleanText(ae.event_id);
    const dedupKey = buildAdverseEventKey(
      cleanText(ae.provider),
      cleanText(ae.model_or_service),
      cleanText(ae.event_title)
    );

    if (
      (explicitAeId && existingAeIds.has(explicitAeId.toUpperCase())) ||
      (dedupKey && existingAeKeys.has(dedupKey))
    ) {
      continue;
    }

    maxAeNumber += 1;
    const assignedAeId = explicitAeId || `AE-${pad3(maxAeNumber)}`;
    existingAeIds.add(assignedAeId.toUpperCase());
    if (dedupKey) existingAeKeys.add(dedupKey);

    const eventDateSerial = ae.event_date
      ? parseDateToSerialSafe(
          ae.event_date,
          `adverse_events[${assignedAeId}].event_date`,
          errors
        )
      : null;
    const discDateSerial = ae.discovery_date
      ? parseDateToSerialSafe(
          ae.discovery_date,
          `adverse_events[${assignedAeId}].discovery_date`,
          errors
        )
      : null;

    const aeEvIds = resolveEvidenceIds(
      ae.ref_ids,
      refToEvIdMap,
      existingEvIds,
      assignedAeId,
      errors
    );

    let targetAeRowIdx: number;

    if (hasInitialBlankAeRow && aeBody) {
      // Populate the initial empty template row in place (Cols A:Q only) so T6 formula is untouched
      targetAeRowIdx = 0;
      hasInitialBlankAeRow = false;
    } else {
      // Append a blank row so Excel auto-fills calculated column T, then write A:Q ONLY
      const blankRow: string[] = new Array(20).fill("");
      tblEvents.addRow(-1, blankRow);
      aeBody = tblEvents.getRangeBetweenHeaderAndTotal();
      targetAeRowIdx = tblEvents.getRowCount() - 1;

      // Ensure Col T retains its table formula if Excel did not auto-propagate
      const tCell = aeBody.getCell(targetAeRowIdx, 19);
      if (!cleanText(tCell.getFormula()) && colTFormula.startsWith("=")) {
        // Copy formula via R1C1 from row 0 so relative references adjust cleanly
        const r1c1 = aeBody.getCell(0, 19).getFormulaR1C1();
        if (r1c1) {
          tCell.setFormulaR1C1(r1c1);
        }
      }
    }

    aeBody = tblEvents.getRangeBetweenHeaderAndTotal();
    const editableAQ: (string | number)[] = [
      assignedAeId, // A (0): Event ID
      cleanText(ae.provider), // B (1): Provider
      cleanText(ae.model_or_service), // C (2): Model or service affected
      cleanText(ae.event_type), // D (3): Event type
      cleanText(ae.event_title), // E (4): Event title
      eventDateSerial !== null ? eventDateSerial : "", // F (5): Event date
      discDateSerial !== null ? discDateSerial : "", // G (6): Discovery or publication date
      stripProvisional(cleanText(ae.description)), // H (7): Description
      aeEvIds, // I (8): Public source IDs
      cleanText(ae.affected_scope), // J (9): Affected scope
      cleanText(ae.confirmed_or_alleged), // K (10): Confirmed or alleged?
      stripProvisional(cleanText(ae.provider_response)), // L (11): Provider response
      cleanText(ae.remediation_reported), // M (12): Remediation publicly reported?
      cleanText(ae.current_status), // N (13): Current status
      stripProvisional(cleanText(ae.recurrence_relevance)), // O (14): Recurrence or systemic relevance
      stripProvisional(cleanText(ae.risk_impact)), // P (15): Risk Impact
      cleanText(ae.recommended_restriction) // Q (16): Recommended Restriction / Consideration
    ];

    for (let colIdx = 0; colIdx <= 16; colIdx++) {
      const cell = aeBody.getCell(targetAeRowIdx, colIdx);
      cell.setValue(editableAQ[colIdx]);
      if ((colIdx === 5 || colIdx === 6) && typeof editableAQ[colIdx] === "number") {
        cell.setNumberFormat("dd-mmm-yyyy");
      }
    }

    // Cols R (17) and S (18) left untouched/blank for Human Reviewer; Col T (19) formula preserved
    eventsAdded += 1;
  }

  // =========================================================================
  // 4. UPDATE tblCriterionSummary MATCHING CRITERION PREFIX (Cols J:S ONLY)
  //    NEVER touch A:B (Fixed), C:I (Count formulas), T (Last Reviewed), U (Control Warning).
  // =========================================================================
  if (payload.criterion_summary) {
    const cs = payload.criterion_summary;
    const csBody = tblSummary.getRangeBetweenHeaderAndTotal();
    const csValues = csBody.getValues();
    let matchedCsRow = -1;

    for (let r = 0; r < csValues.length; r++) {
      const rowCritLabel = cleanText(csValues[r][0]);
      if (rowCritLabel.toUpperCase().startsWith(criterionPrefix)) {
        matchedCsRow = r;
        break;
      }
    }

    if (matchedCsRow === -1) {
      errors.push(
        `Criterion row starting with '${criterionPrefix}' not found in tblCriterionSummary.`
      );
    } else {
      const csEvIds = resolveEvidenceIds(
        cs.ref_ids,
        refToEvIdMap,
        existingEvIds,
        `${payload.criterion_code} Summary`,
        errors
      );
      const csConfidence = normalizeConfidence(cleanText(cs.evidence_confidence));
      const ownerVal = cleanText(cs.assessment_owner) || leadAssessor || assessorLabel;

      // Columns J..S correspond to 0-based indices 9..18
      const editableJS: string[] = [
        stripProvisional(cleanText(cs.consolidated_finding)), // J (9): Consolidated Public-Evidence Finding
        stripProvisional(cleanText(cs.risk_implication)), // K (10): Risk Implication
        csEvIds, // L (11): Evidence IDs relied upon
        csConfidence, // M (12): Evidence confidence
        cleanText(cs.criterion_risk_profile), // N (13): Criterion Risk Profile
        stripProvisional(cleanText(cs.risk_rationale)), // O (14): Risk Rationale
        stripProvisional(cleanText(cs.recommended_restrictions)), // P (15): Recommended Restrictions / Considerations
        stripProvisional(cleanText(cs.downstream_requirements)), // Q (16): Downstream Requirements
        ownerVal, // R (17): Assessment Owner
        stripProvisional(cleanText(cs.reassessment_trigger)) // S (18): Reassessment Trigger
      ];

      for (let offset = 0; offset < editableJS.length; offset++) {
        csBody.getCell(matchedCsRow, 9 + offset).setValue(editableJS[offset]);
      }
    }
  } else {
    errors.push("Missing 'criterion_summary' object in payload.");
  }

  // =========================================================================
  // 5. UPDATE Assessment Metadata!C50:C53
  //    C50: Workflow Status
  //    C51: Research Agent Run ID
  //    C52: Office Script Populate Status
  //    C53: JSON Audit Archive Link
  // =========================================================================
  updateTrackingMetadata(
    metaSheet,
    runId,
    jsonArchiveUrl,
    payload.criterion_code,
    errors,
    evidenceAdded,
    questionsUpdated,
    eventsAdded
  );

  workbook.getApplication().calculate(ExcelScript.CalculationType.full);

  return {
    ok: errors.length === 0,
    evidenceAdded: evidenceAdded,
    questionsUpdated: questionsUpdated,
    eventsAdded: eventsAdded,
    errors: errors
  };
}

/**
 * Safely retrieves an Excel Table by name (searching workbook first, then target sheet).
 */
function getTableSafe(
  workbook: ExcelScript.Workbook,
  sheetName: string,
  tableName: string,
  errors: string[]
): ExcelScript.Table | undefined {
  const directTable = workbook.getTable(tableName);
  if (directTable) {
    return directTable;
  }
  const sheet = workbook.getWorksheet(sheetName);
  if (!sheet) {
    errors.push(`Worksheet '${sheetName}' not found.`);
    return undefined;
  }
  const sheetTable = sheet.getTable(tableName);
  if (!sheetTable) {
    errors.push(`Table '${tableName}' not found on worksheet '${sheetName}'.`);
    return undefined;
  }
  return sheetTable;
}

/**
 * Updates Assessment Metadata!C50:C53 with deterministic orchestration audit state.
 */
function updateTrackingMetadata(
  metaSheet: ExcelScript.Worksheet,
  runId: string,
  jsonArchiveUrl: string,
  criterionCode: string,
  errors: string[],
  evAdded: number = 0,
  qUpdated: number = 0,
  aeAdded: number = 0
): void {
  metaSheet.getRange("C50").setValue("05 - Populating Workbook");
  if (cleanText(runId)) {
    metaSheet.getRange("C51").setValue(cleanText(runId));
  }

  const populateStatus =
    errors.length === 0
      ? `OK [${cleanText(criterionCode)}]: +${evAdded} EV, ${qUpdated} Q updated, +${aeAdded} AE`
      : `ERROR [${cleanText(criterionCode)}]: ${errors.join(" | ").slice(0, 220)}`;
  metaSheet.getRange("C52").setValue(populateStatus);

  if (cleanText(jsonArchiveUrl)) {
    const existingLinks = cleanText(metaSheet.getRange("C53").getText());
    const archiveFolderOrLink = extractArchiveBaseOrAppend(existingLinks, cleanText(jsonArchiveUrl));
    metaSheet.getRange("C53").setValue(archiveFolderOrLink);
  }
}

function extractArchiveBaseOrAppend(existing: string, incoming: string): string {
  if (!existing) return incoming;
  if (existing.includes(incoming)) return existing;
  // Keep folder link concise if multiple criteria run sequentially
  const lastSlash = incoming.lastIndexOf("/");
  if (lastSlash > 8) {
    const folderUrl = incoming.substring(0, lastSlash + 1);
    if (existing === folderUrl) return folderUrl;
    if (existing.startsWith(folderUrl) || incoming.startsWith(existing)) {
      return folderUrl;
    }
  }
  const combined = `${existing}; ${incoming}`;
  return combined.length <= 1024 ? combined : incoming;
}

function cleanText(val: unknown): string {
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

function normalizeConfidence(val: string): string {
  if (val.toLowerCase() === "medium") {
    return "Moderate";
  }
  return val;
}

function normalizeCriterionPrefix(code: string): string | null {
  const m = /^(C[1-8])\b/i.exec(cleanText(code));
  return m ? `${m[1].toUpperCase()}.` : null;
}

function normalizeUrl(url: string): string {
  if (!url) return "";
  return url
    .trim()
    .toLowerCase()
    .replace(/#.*$/, "")
    .replace(/\/+$/, "");
}

function buildAdverseEventKey(provider: string, model: string, title: string): string {
  const p = provider.toLowerCase().trim();
  const m = model.toLowerCase().trim();
  const t = title.toLowerCase().trim();
  if (!t) return "";
  return `${p}|${m}|${t}`;
}

function isRowBlankCols(
  row: (string | number | boolean)[],
  startCol: number,
  endCol: number
): boolean {
  for (let c = startCol; c <= endCol && c < row.length; c++) {
    if (cleanText(row[c]) !== "") {
      return false;
    }
  }
  return true;
}

function mergeCommaTokens(existingStr: string, newStr: string): string {
  const set = new Set<string>();
  const ordered: string[] = [];
  for (const part of `${existingStr},${newStr}`.split(",")) {
    const t = part.trim();
    if (t && !set.has(t.toUpperCase())) {
      set.add(t.toUpperCase());
      ordered.push(t);
    }
  }
  return ordered.join(", ");
}

function resolveEvidenceIds(
  refIds: string[] | undefined,
  refToEvIdMap: Map<string, string>,
  existingEvIds: Set<string>,
  contextLabel: string,
  errors: string[]
): string {
  if (!Array.isArray(refIds) || refIds.length === 0) {
    return "";
  }
  const resolved: string[] = [];
  const seen = new Set<string>();

  for (const rawRef of refIds) {
    const token = cleanText(rawRef);
    if (!token) continue;

    let evId = refToEvIdMap.get(token);
    if (!evId && existingEvIds.has(token.toUpperCase())) {
      evId = token.toUpperCase();
    }

    if (!evId) {
      errors.push(
        `Unresolved evidence reference '${token}' in ${contextLabel} (not found in evidence_register).`
      );
      continue;
    }
    if (!seen.has(evId)) {
      seen.add(evId);
      resolved.push(evId);
    }
  }
  return resolved.join(", ");
}

function pad3(num: number): string {
  return num < 10 ? `00${num}` : num < 100 ? `0${num}` : String(num);
}

/**
 * Parses ISO YYYY-MM-DD (or dd-mmm-yyyy fallback) into an Excel date serial number.
 */
function parseDateToSerialSafe(
  dateStr: string,
  fieldLabel: string,
  errors: string[]
): number | null {
  const s = cleanText(dateStr);
  if (!s || s.toLowerCase() === "undated") {
    return null;
  }

  const isoMatch = /^(\d{4})-(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01])$/.exec(s);
  if (isoMatch) {
    const y = Number(isoMatch[1]);
    const m = Number(isoMatch[2]);
    const d = Number(isoMatch[3]);
    const utcMs = Date.UTC(y, m - 1, d);
    const dt = new Date(utcMs);
    if (
      dt.getUTCFullYear() === y &&
      dt.getUTCMonth() === m - 1 &&
      dt.getUTCDate() === d
    ) {
      const epochMs = Date.UTC(1899, 11, 30);
      return Math.round((utcMs - epochMs) / 86400000);
    }
  }

  // Fallback support for dd-mmm-yyyy if passed
  const dmyMatch = /^(\d{1,2})-([A-Za-z]{3})-(\d{4})$/.exec(s);
  if (dmyMatch) {
    const months: { [k: string]: number } = {
      jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5,
      jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11
    };
    const day = Number(dmyMatch[1]);
    const mon = months[dmyMatch[2].toLowerCase()];
    const yr = Number(dmyMatch[3]);
    if (mon !== undefined) {
      const utcMs = Date.UTC(yr, mon, day);
      const epochMs = Date.UTC(1899, 11, 30);
      return Math.round((utcMs - epochMs) / 86400000);
    }
  }

  errors.push(`Invalid date '${s}' in ${fieldLabel}; expected ISO YYYY-MM-DD.`);
  return null;
}
