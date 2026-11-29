/**
 * 01_PopulateMetadata.osts
 * Stage 0 (Flow 1): Populates Assessment Metadata from SharePoint Intake JSON.
 * Never touches Human-Review cells (C18, C20, C21) or Formula Controls (C23, B37, C43:C45).
 */

interface MetadataPayload {
  assessmentId?: string;
  assessment_id?: string;
  officialModelName?: string;
  official_model_name?: string;
  modelVersion?: string;
  model_version?: string;
  versionSnapshotFamily?: string;
  modelReleaseDate?: string;
  model_release_date?: string;
  developer?: string;
  modelAvailabilityType?: string;
  model_availability_type?: string;
  assessmentJurisdiction?: string;
  assessment_jurisdiction?: string;
  leadAssessor?: string;
  lead_assessor?: string;
  assessmentStartDate?: string;
  assessment_start_date?: string;
  assessmentStatus?: string;
  assessment_status?: string;
  routeSpecificAssessment?: string | boolean;
  route_specific_assessment?: string | boolean;
  deliveryRoute?: string;
  delivery_route?: string;
  serviceProvider?: string;
  service_provider?: string;
  serviceName?: string;
  service_name?: string;
  publicServiceTier?: string;
  public_service_tier?: string;
  publicConfigOptions?: string;
  public_config_options?: string;
  routeScopeLimitation?: string;
  route_scope_limitation?: string;
  sharePointItemId?: string | number;
  sharepoint_item_id?: string | number;
  workflowStatus?: string;
  workflow_status?: string;
}

interface MetadataResult {
  ok: boolean;
  completenessCheck: string;
  routeCheck: string;
}

const VALID_AVAILABILITY_TYPES: string[] = [
  "Proprietary",
  "Open-weight",
  "Open-source",
  "Other"
];

const VALID_ASSESSMENT_STATUSES: string[] = [
  "Not Started",
  "In Progress",
  "Under Review",
  "Completed",
  "Reassessment Required",
  "Archived"
];

const VALID_DELIVERY_ROUTES: string[] = [
  "Developer API",
  "Managed Cloud Service",
  "Downloadable Weights",
  "Self-hosted",
  "Enterprise Application",
  "Other"
];

const VALID_WORKFLOW_STATUSES: string[] = [
  "01 - Submitted",
  "02 - Boundary Approval Pending",
  "03 - Research Queued",
  "04 - Research In Progress",
  "05 - Populating Workbook",
  "06 - QA Check",
  "07 - In Human Review",
  "08 - Rework Required",
  "09 - Approved for Publication",
  "10 - Published",
  "11 - Reassessment Due"
];

function main(
  workbook: ExcelScript.Workbook,
  metadataJson: string
): MetadataResult {
  if (!metadataJson || metadataJson.trim().length === 0) {
    throw new Error("01_PopulateMetadata: 'metadataJson' parameter is empty or null.");
  }

  let data: MetadataPayload;
  try {
    data = JSON.parse(metadataJson) as MetadataPayload;
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    throw new Error(`01_PopulateMetadata: Invalid JSON in 'metadataJson' — ${msg}`);
  }

  const metaSheet = workbook.getWorksheet("Assessment Metadata");
  if (!metaSheet) {
    throw new Error("01_PopulateMetadata: Worksheet 'Assessment Metadata' not found in workbook.");
  }

  // Normalize camelCase / snake_case inputs
  const assessmentId = cleanStr(data.assessmentId ?? data.assessment_id);
  const officialModelName = cleanStr(data.officialModelName ?? data.official_model_name);
  const modelVersion = cleanStr(
    data.modelVersion ?? data.versionSnapshotFamily ?? data.model_version
  );
  const modelReleaseDate = cleanStr(data.modelReleaseDate ?? data.model_release_date);
  const developer = cleanStr(data.developer);
  const availabilityType = cleanStr(
    data.modelAvailabilityType ?? data.model_availability_type
  );
  const jurisdiction = cleanStr(
    data.assessmentJurisdiction ?? data.assessment_jurisdiction
  );
  const leadAssessor = cleanStr(data.leadAssessor ?? data.lead_assessor);
  const startDate = cleanStr(data.assessmentStartDate ?? data.assessment_start_date);
  const assessmentStatus =
    cleanStr(data.assessmentStatus ?? data.assessment_status) || "In Progress";

  const rawRouteFlag = data.routeSpecificAssessment ?? data.route_specific_assessment;
  const routeSpecific = normalizeYesNo(rawRouteFlag, "No");

  const sharePointItemId = cleanStr(
    data.sharePointItemId !== undefined && data.sharePointItemId !== null
      ? String(data.sharePointItemId)
      : data.sharepoint_item_id !== undefined && data.sharepoint_item_id !== null
      ? String(data.sharepoint_item_id)
      : ""
  );
  const workflowStatus =
    cleanStr(data.workflowStatus ?? data.workflow_status) || "01 - Submitted";

  // Validate required intake fields
  const missingFields: string[] = [];
  if (!assessmentId) missingFields.push("assessmentId (C5)");
  if (!officialModelName) missingFields.push("officialModelName (C6)");
  if (!modelVersion) missingFields.push("modelVersion (C7)");
  if (!developer) missingFields.push("developer (C9)");
  if (!availabilityType) missingFields.push("modelAvailabilityType (C10)");
  if (!jurisdiction) missingFields.push("assessmentJurisdiction (C11)");
  if (!leadAssessor) missingFields.push("leadAssessor (C17)");
  if (!startDate) missingFields.push("assessmentStartDate (C19)");

  if (missingFields.length > 0) {
    throw new Error(
      `01_PopulateMetadata: Missing mandatory intake fields: ${missingFields.join(", ")}.`
    );
  }

  // Validate controlled list values
  if (!VALID_AVAILABILITY_TYPES.includes(availabilityType)) {
    throw new Error(
      `01_PopulateMetadata: Invalid Model Availability Type '${availabilityType}'. Allowed: ${VALID_AVAILABILITY_TYPES.join(", ")}.`
    );
  }
  if (!VALID_ASSESSMENT_STATUSES.includes(assessmentStatus)) {
    throw new Error(
      `01_PopulateMetadata: Invalid Assessment Status '${assessmentStatus}'. Allowed: ${VALID_ASSESSMENT_STATUSES.join(", ")}.`
    );
  }
  if (!VALID_WORKFLOW_STATUSES.includes(workflowStatus)) {
    throw new Error(
      `01_PopulateMetadata: Invalid Workflow Status '${workflowStatus}'. Allowed: ${VALID_WORKFLOW_STATUSES.join(", ")}.`
    );
  }

  // Write Section A: Model Identity (C5:C11)
  metaSheet.getRange("C5").setValue(assessmentId);
  metaSheet.getRange("C6").setValue(officialModelName);
  metaSheet.getRange("C7").setValue(modelVersion);
  writeIsoDateOrClear(metaSheet.getRange("C8"), modelReleaseDate, "Model Release Date (C8)");
  metaSheet.getRange("C9").setValue(developer);
  metaSheet.getRange("C10").setValue(availabilityType);
  metaSheet.getRange("C11").setValue(jurisdiction);

  // Write Section B: Editable Assessment Definition inputs ONLY (C17, C19, C22)
  // NEVER overwrite C18 (Reviewers), C20 (Completion Date), C21 (Target Reassessment Date), or C23 (Formula)
  metaSheet.getRange("C17").setValue(leadAssessor);
  writeIsoDateOrClear(metaSheet.getRange("C19"), startDate, "Assessment Start Date (C19)");
  metaSheet.getRange("C22").setValue(assessmentStatus);

  // Write Section C: Conditional Service Route Context (C26 and C27:C32)
  metaSheet.getRange("C26").setValue(routeSpecific);

  if (routeSpecific === "Yes") {
    const deliveryRoute = cleanStr(data.deliveryRoute ?? data.delivery_route);
    const serviceProvider = cleanStr(data.serviceProvider ?? data.service_provider);
    const serviceName = cleanStr(data.serviceName ?? data.service_name);
    const publicServiceTier = cleanStr(data.publicServiceTier ?? data.public_service_tier);
    const publicConfigOptions = cleanStr(
      data.publicConfigOptions ?? data.public_config_options
    );
    const routeScopeLimitation = cleanStr(
      data.routeScopeLimitation ?? data.route_scope_limitation
    );

    if (deliveryRoute && !VALID_DELIVERY_ROUTES.includes(deliveryRoute)) {
      throw new Error(
        `01_PopulateMetadata: Invalid Delivery Route '${deliveryRoute}'. Allowed: ${VALID_DELIVERY_ROUTES.join(", ")}.`
      );
    }

    metaSheet.getRange("C27:C32").setValues([
      [deliveryRoute],
      [serviceProvider],
      [serviceName],
      [publicServiceTier],
      [publicConfigOptions],
      [routeScopeLimitation]
    ]);
  } else {
    // Route-Specific Assessment? = No -> leave C27:C32 blank
    metaSheet.getRange("C27:C32").clear(ExcelScript.ClearApplyTo.contents);
  }

  // Write Section D: Automation Tracking (C49:C50 per exact schema)
  // C49 = SharePoint Intake Item ID, C50 = Workflow Status
  metaSheet.getRange("C49").setValue(sharePointItemId);
  metaSheet.getRange("C50").setValue(workflowStatus);

  // Recalculate workbook so formula controls C23, B37, C43:C45 update
  workbook.getApplication().calculate(ExcelScript.CalculationType.full);

  const completenessCheck = cleanStr(String(metaSheet.getRange("C43").getText() ?? ""));
  const routeCheck = cleanStr(String(metaSheet.getRange("C45").getText() ?? ""));

  const isComplete =
    !completenessCheck.toUpperCase().includes("INCOMPLETE") &&
    !routeCheck.toUpperCase().includes("INCOMPLETE");

  return {
    ok: isComplete,
    completenessCheck: completenessCheck,
    routeCheck: routeCheck
  };
}

/**
 * Trims strings safely and removes markdown artifacts.
 */
function cleanStr(val: unknown): string {
  if (val === null || val === undefined) {
    return "";
  }
  return String(val).trim();
}

/**
 * Normalizes boolean or string route flags to strict "Yes" | "No".
 */
function normalizeYesNo(val: unknown, fallback: "Yes" | "No"): "Yes" | "No" {
  if (typeof val === "boolean") {
    return val ? "Yes" : "No";
  }
  const s = cleanStr(val).toLowerCase();
  if (s === "yes" || s === "true" || s === "1") {
    return "Yes";
  }
  if (s === "no" || s === "false" || s === "0") {
    return "No";
  }
  return fallback;
}

/**
 * Converts an ISO YYYY-MM-DD string to an Excel UTC serial number and formats as dd-mmm-yyyy.
 * Clears cell contents if the date string is blank.
 */
function writeIsoDateOrClear(
  cell: ExcelScript.Range,
  isoDate: string,
  fieldLabel: string
): void {
  if (!isoDate) {
    cell.clear(ExcelScript.ClearApplyTo.contents);
    return;
  }
  const serial = isoToExcelSerial(isoDate, fieldLabel);
  cell.setValue(serial);
  cell.setNumberFormat("dd-mmm-yyyy");
}

/**
 * Converts strict ISO YYYY-MM-DD into an exact Excel 1900-date-system serial number.
 */
function isoToExcelSerial(isoDate: string, fieldLabel: string): number {
  const match = /^(\d{4})-(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01])$/.exec(isoDate.trim());
  if (!match) {
    throw new Error(
      `01_PopulateMetadata: Invalid ISO date '${isoDate}' in ${fieldLabel}. Expected YYYY-MM-DD.`
    );
  }
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);

  const utcMs = Date.UTC(year, month - 1, day);
  const checkDate = new Date(utcMs);
  if (
    checkDate.getUTCFullYear() !== year ||
    checkDate.getUTCMonth() !== month - 1 ||
    checkDate.getUTCDate() !== day
  ) {
    throw new Error(
      `01_PopulateMetadata: Non-existent calendar date '${isoDate}' in ${fieldLabel}.`
    );
  }

  // Excel epoch 1899-12-30 UTC (accounts for Excel's 1900 leap-year offset for dates >= 1900-03-01)
  const excelEpochMs = Date.UTC(1899, 11, 30);
  return Math.round((utcMs - excelEpochMs) / 86400000);
}
