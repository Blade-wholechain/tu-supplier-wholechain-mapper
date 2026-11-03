import ExcelJS from "exceljs";

export const OUTPUT_FILE_NAME = "Wholechain_events.xlsx";
export const OUTPUT_CSV_FILE_NAME = "Wholechain_events.csv";
export const OUTPUT_SHEET_NAME = "TU Supplier to Wholechain event";

export type OutputFormat = "xlsx" | "csv";
export const CONSIGNEE_CODES = ["TU", "TUM", "ITAIL"] as const;
export type ConsigneeCode = (typeof CONSIGNEE_CODES)[number];

export const CONSIGNEE_SHIP_TO: Record<ConsigneeCode, string> = {
  TU: "101-XXXX-XXXX",
  TUM: "102-XXXX-XXXX",
  ITAIL: "103-XXXX-XXXX",
};

export const OUTPUT_COLUMNS = [
  "SupplyChainStep",
  "Type",
  "EventTime",
  "EventTimeZone",
  "Id",
  "InvoiceNumber",
  "ProductInstance-LotSerial",
  "ProductInstance-ProductId",
  "ProductInstance-Quantity",
  "ProductInstance-Type",
  "PurchaseOrder",
  "Location-Id",
  "ShipFromLocation-Id",
  "ShipToLocation-Id",
  "location-name",
  "location-tradepartnerconnectiontype",
  "location-tradepartnerid",
  "location-tradepartnername",
  "location-latitude",
  "location-longitude",
  "location-addressline1",
  "location-country",
  "shipfromlocation-latitude",
  "shipfromlocation-longitude",
  "shipfromlocation-name",
  "shipfromlocation-tradepartnerid",
  "shipfromlocation-tradepartnername",
  "shipfromlocation-tradepartnerconnectiontype",
  "shipfromlocation-addressline1",
  "shipfromlocation-country",
  "shiptolocation-latitude",
  "shiptolocation-longitude",
  "shiptolocation-name",
  "shiptolocation-tradepartnerconnectiontype",
  "shiptolocation-tradepartnerid",
  "shiptolocation-tradepartnername",
  "shiptolocation-addressline1",
  "shiptolocation-country",
  "custom-faoNumber",
  "custom-oceanArea",
  "custom-fishingVesselName",
  "custom-fishingVesselFlag",
  "custom-tripStartDate",
  "custom-tripEndDate",
  "custom-vesselImoNumber",
  "custom-vesselRegistrationNumber",
  "custom-gearType",
] as const;

export const FAO_TEMPLATE_FILE_NAME = "fao-zone-reference-template.csv";
export const FAO_TEMPLATE_COLUMNS = ["fao-zone", "latitude", "longitude"] as const;

// Technical headers on row 6 of the TU Big Supplier Sheet.
const FISHING_VESSEL_FIELD = "Fish_Vessel_Name";
const FISHING_VESSEL_IMO_FIELD = "FV_IMO_no";
const FISHING_VESSEL_FLAG_FIELD = "Fish_Vessel_Origin_by_fishing_vessel_flag";
const FISHING_VESSEL_REGISTRATION_FIELD = "FV_Registration_no";
const CARRIER_VESSEL_FIELD = "Carrier_Name";
const CARRIER_VESSEL_IMO_FIELD = "Carrier_IMO_no";
const SUPPLIER_NAME_FIELD = "Name_of_Supplier";
const FAO_ZONE_FIELD = "HA_FAOZone_no";
const CATCH_AREA_FIELD = "HA_Catching_area";
const GEAR_TYPE_FIELD = "Catch_Method";
const AT_SEA_COORDINATES_FIELD = "COORDINATES_AT_SEA_TRANSHIPMENT";
const OFFLOADING_PORT_FIELD = "OriginLdPort_TRANSAREA";
const SUPPLIER_CONNECTION_TYPE = "SUPPLIER";
const COLD_STORAGE_LOCATION_NAME = "Cold Storage";

type SpeciesQuantityColumn = {
  productId: string;
  fallbackField?: string;
};

const SPECIES_QUANTITY_COLUMNS: Record<string, SpeciesQuantityColumn> = {
  QDID_skipjack: { productId: "Skipjack", fallbackField: "CC_noSkipjack" },
  QDID_Yellowfin: { productId: "Yellowfin", fallbackField: "CC_noYellowfin" },
  QDID_Big_eye: { productId: "Big Eye", fallbackField: "CC_noBig_eye" },
  QDID_ALB: { productId: "ALB", fallbackField: "CC_noALB" },
  QDID_Bonito: { productId: "Bonito" },
};

const REQUIRED_SUPPLIER_HEADERS = [
  "Invoice_no",
  "PO_Number",
  "Lot_no",
  "Fish_Vessel_Name",
  "Carrier_Name",
  "Plant",
  "Consignee",
] as const;

// Leading columns that identify the supplier sheet among other worksheets.
// Display labels ("Invoice no.") and technical names ("Invoice_no") both match.
const SHEET_IDENTITY_COLUMNS = [
  "month",
  "consignee",
  "plant",
  "invoice_no",
  "invoice_quantity_mt",
  "po_number",
] as const;

const EVENT_TIME_ZONE = "+7:00";

type CheckboxColumns = {
  ready: number;
  uploaded: number;
};

type SupplierSheet = {
  rows: CellValue[][];
  headerRowIndex: number;
  dataStartIndex: number;
  checkboxes: CheckboxColumns;
};

type CellValue = string | number | boolean | Date | null | undefined;

type SimpleDate = {
  year: number;
  month: number;
  day: number;
};

type ProductLine = {
  productId: string;
  quantity: number;
};

type SourceRowEntry = {
  excelRowNumber: number;
  vesselIndex: number;
  row: CellValue[];
};

type VesselContribution = {
  sourceRowNumber: number;
  lot: CellValue;
  quantity: number;
  row: CellValue[];
};

type PoSpeciesSummary = {
  productId: string;
  totalQuantity: number;
  vesselContributions: VesselContribution[];
};

type PoGroup = {
  poNumber: string;
  invoiceNumber: CellValue;
  carrierName: CellValue;
  plant: CellValue;
  consignee: ConsigneeCode;
  memberRows: SourceRowEntry[];
  jointLot: string;
  speciesSummaries: Map<string, PoSpeciesSummary>;
};

type GeneratedEventRow = {
  cells: CellValue[];
};

type LocationDetails = {
  name: CellValue;
  connectionType: CellValue;
  tradePartnerId: CellValue;
  tradePartnerName: CellValue;
  latitude: CellValue;
  longitude: CellValue;
  addressLine1: CellValue;
  country: CellValue;
};

export type OffloadingPortChoice = {
  addressLine1: string;
  country: string;
};

export type PendingAtSeaCoordinate = {
  id: string;
  source: string;
  options: string[];
  rows: number[];
};

type RowLocations = {
  fishingVessel: LocationDetails;
  fishingVesselLocationId: CellValue;
  carrier: LocationDetails;
  carrierLocationId: CellValue;
};

type FaoCoordinate = {
  latitude: CellValue;
  longitude: CellValue;
};

export type FaoZoneIndex = {
  zones: Map<string, FaoCoordinate>;
  warnings: string[];
};

type EventDefinition = {
  step: string;
  eventType: string;
  dateField: string;
  eventTime: string;
  locationField?: string;
  shipFromField?: string;
  shipToField?: string;
  idAlias?: string;
};

export type ConversionResult = {
  workbook: ExcelJS.Workbook;
  rows: CellValue[][];
  outputFileName: string;
  outputCsvFileName: string;
  consignee: ConsigneeCode;
  sourceRows: number;
  outputRows: number;
};

export type ConversionBundle = {
  sourceRows: number;
  outputRows: number;
  skippedRows: number;
  warnings: string[];
  pendingPorts: string[];
  pendingCoordinates: PendingAtSeaCoordinate[];
  outputs: Partial<Record<ConsigneeCode, ConversionResult>>;
};

export function outputFileNameFor(consignee: ConsigneeCode, format: OutputFormat): string {
  return format === "csv"
    ? `Wholechain_events_${consignee}.csv`
    : `Wholechain_events_${consignee}.xlsx`;
}

const VESSEL_EVENT_DEFINITIONS: EventDefinition[] = [
  {
    step: "Catching",
    eventType: "Commission",
    dateField: "Period_Of_Catch_End_Date",
    eventTime: "13:00:00",
    locationField: "Fish_Vessel_Name",
    idAlias: "catching",
  },
  {
    step: "Shipping to transhipment",
    eventType: "Ship",
    dateField: "TRANSHIPMENTPERIOD_Start",
    eventTime: "14:00:00",
    shipFromField: "Fish_Vessel_Name",
    shipToField: "Carrier_Name",
    idAlias: "transhipment_movement",
  },
  {
    step: "Receiving at transhipment",
    eventType: "Receive",
    dateField: "TRANSHIPMENTPERIOD_End",
    eventTime: "15:00:00",
    shipFromField: "Fish_Vessel_Name",
    shipToField: "Carrier_Name",
    idAlias: "transhipment_movement",
  },
];

const PO_SHIP_TO_PLANT_DEFINITION: EventDefinition = {
  step: "Shipping to landing",
  eventType: "Ship",
  dateField: "Unload_Start_Date",
  eventTime: "17:00:00",
  shipFromField: "Carrier_Name",
  idAlias: "landing_movement",
};

const VESSEL_EVENT_ID_ABBREV: Record<string, string> = {
  Catching: "Com",
  "Shipping to transhipment": "ShipTranship",
  "Receiving at transhipment": "RecTranship",
};

const SPECIES_PRODUCT_ORDER = Object.values(SPECIES_QUANTITY_COLUMNS).map(
  (config) => config.productId,
);

function formatEventId(poNumber: string, abbrev: string, index: number): string {
  return `${poNumber} - ${abbrev}${index}`;
}

export function faoZoneTemplateCsv(): string {
  const header = FAO_TEMPLATE_COLUMNS.join(",");
  return `${header}\r\n,,\r\n,,\r\n,,\r\n`;
}

export function downloadFaoZoneTemplate(): void {
  const blob = new Blob([faoZoneTemplateCsv()], { type: "text/csv;charset=utf-8" });
  downloadBlob(blob, FAO_TEMPLATE_FILE_NAME);
}

export async function readFaoZoneReference(file: File): Promise<FaoZoneIndex> {
  const isCsv = file.name.toLowerCase().endsWith(".csv") || file.type.includes("csv");
  const table = isCsv ? parseCsv(await file.text()) : await worksheetToTable(file);
  return indexFaoZones(table);
}

export async function convertSupplierWorkbook(
  file: File,
  faoReferenceFile: File,
  portChoices: Readonly<Record<string, OffloadingPortChoice>> = {},
  coordinateChoices: Readonly<Record<string, string>> = {},
): Promise<ConversionBundle> {
  const arrayBuffer = await file.arrayBuffer();
  const inputWorkbook = new ExcelJS.Workbook();
  await inputWorkbook.xlsx.load(arrayBuffer);

  const faoZones = await readFaoZoneReference(faoReferenceFile);
  const supplierSheet = findSupplierSheet(inputWorkbook);
  const { outputs: rowOutputs, sourceRows, skippedRows, warnings, pendingPorts, pendingCoordinates } =
    generateEvents(supplierSheet, faoZones, portChoices, coordinateChoices);
  const outputs: ConversionBundle["outputs"] = {};
  let outputRows = 0;

  for (const consignee of CONSIGNEE_CODES) {
    const rows = rowOutputs[consignee];
    if (!rows || rows.length <= 1) {
      continue;
    }

    outputs[consignee] = {
      workbook: buildOutputWorkbook(rows),
      rows,
      outputFileName: outputFileNameFor(consignee, "xlsx"),
      outputCsvFileName: outputFileNameFor(consignee, "csv"),
      consignee,
      sourceRows,
      outputRows: rows.length - 1,
    };
    outputRows += rows.length - 1;
  }

  if (outputRows === 0 && sourceRows > 0) {
    throw new Error(
      `No events were generated from ${sourceRows} supplier row(s). Each row needs at least one non-zero species quantity in QDID_skipjack, QDID_Yellowfin, QDID_Big_eye, QDID_ALB, or QDID_Bonito (or the matching CC_no* columns), plus catch, transhipment, and unload start dates.`,
    );
  }

  if (outputRows === 0) {
    throw new Error(
      skippedRows > 0
        ? `No supplier rows were processed. ${skippedRows} row(s) were skipped because "Uploaded To Wholechain" was checked, or "Ready For Wholechain Upload" was not.`
        : "The supplier sheet did not contain any data rows.",
    );
  }

  return {
    sourceRows,
    outputRows,
    skippedRows,
    warnings,
    pendingPorts,
    pendingCoordinates,
    outputs,
  };
}

export async function downloadWorkbook(
  workbook: ExcelJS.Workbook,
  fileName = OUTPUT_FILE_NAME,
): Promise<void> {
  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  downloadBlob(blob, fileName);
}

export async function downloadConversionResult(
  result: ConversionResult,
  format: OutputFormat = "xlsx",
): Promise<void> {
  if (format === "csv") {
    downloadCsv(result.rows, result.outputCsvFileName);
    return;
  }

  await downloadWorkbook(result.workbook, result.outputFileName);
}

function downloadCsv(rows: CellValue[][], fileName: string): void {
  const csv = rowsToCsv(rows);
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
  downloadBlob(blob, fileName);
}

function rowsToCsv(rows: CellValue[][]): string {
  return rows.map((row) => row.map(formatCsvCell).join(",")).join("\r\n");
}

function formatCsvCell(value: CellValue): string {
  if (value === null || value === undefined) {
    return "";
  }

  const text =
    value instanceof Date
      ? value.toISOString()
      : typeof value === "boolean"
        ? value
          ? "TRUE"
          : "FALSE"
        : String(value);

  if (/[",\r\n]/.test(text)) {
    return `"${text.replaceAll('"', '""')}"`;
  }

  return text;
}

function downloadBlob(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
}

function findSupplierSheet(workbook: ExcelJS.Workbook): SupplierSheet {
  if (workbook.worksheets.length === 0) {
    throw new Error("The uploaded workbook does not contain any sheets.");
  }

  for (const worksheet of workbook.worksheets) {
    const sheetRows = worksheetToRows(worksheet);
    const identityIndex = sheetRows.findIndex(rowMatchesSheetIdentity);
    if (identityIndex === -1) {
      continue;
    }

    const headerRowIndex = resolveDataHeaderRowIndex(sheetRows, identityIndex);
    const dataStartIndex = Math.max(identityIndex, headerRowIndex) + 1;
    const checkboxes = findCheckboxColumns(sheetRows, identityIndex, headerRowIndex);

    return {
      rows: sheetRows,
      headerRowIndex,
      dataStartIndex,
      checkboxes,
    };
  }

  throw new Error(
    "Could not find a worksheet whose header starts with Month, Consignee, Plant, Invoice no., Invoice Quantity (MT), and PO Number.",
  );
}

function worksheetToRows(worksheet: ExcelJS.Worksheet): CellValue[][] {
  const rows: CellValue[][] = [];
  let maxColumn = worksheet.columnCount;

  worksheet.eachRow({ includeEmpty: true }, (row) => {
    row.eachCell({ includeEmpty: true }, (_cell, columnNumber) => {
      maxColumn = Math.max(maxColumn, columnNumber);
    });
  });

  const rowCount = Math.max(worksheet.rowCount, worksheet.actualRowCount ?? 0);
  for (let rowNumber = 1; rowNumber <= rowCount; rowNumber += 1) {
    const row = worksheet.getRow(rowNumber);
    const values: CellValue[] = [];

    for (let columnNumber = 1; columnNumber <= maxColumn; columnNumber += 1) {
      values.push(normalizeWorkbookValue(row.getCell(columnNumber).value));
    }

    rows.push(values);
  }

  return rows;
}

function normalizeWorkbookValue(value: ExcelJS.CellValue): CellValue {
  if (value === null || value === undefined) {
    return null;
  }

  if (
    value instanceof Date ||
    typeof value === "string" ||
    typeof value === "number" ||
    typeof value === "boolean"
  ) {
    return value;
  }

  const valueObject = value as unknown as Record<string, unknown>;
  if ("result" in valueObject) {
    return normalizeWorkbookValue(valueObject.result as ExcelJS.CellValue);
  }

  if (typeof valueObject.text === "string") {
    return valueObject.text;
  }

  if (Array.isArray(valueObject.richText)) {
    return valueObject.richText
      .map((part) => (typeof part?.text === "string" ? part.text : ""))
      .join("");
  }

  return null;
}

function generateEvents(
  supplierSheet: SupplierSheet,
  faoZones: FaoZoneIndex,
  portChoices: Readonly<Record<string, OffloadingPortChoice>>,
  coordinateChoices: Readonly<Record<string, string>>,
): {
  outputs: Partial<Record<ConsigneeCode, CellValue[][]>>;
  sourceRows: number;
  skippedRows: number;
  warnings: string[];
  pendingPorts: string[];
  pendingCoordinates: PendingAtSeaCoordinate[];
} {
  const { rows: sheetRows, headerRowIndex, dataStartIndex, checkboxes } = supplierSheet;
  const headers = buildHeaderIndex(sheetRows[headerRowIndex] ?? []);

  const missing = REQUIRED_SUPPLIER_HEADERS.filter((field) => !(field in headers));
  if (missing.length > 0) {
    throw new Error(
      `Missing required supplier-sheet columns on row ${headerRowIndex + 1}: ${missing.join(", ")}`,
    );
  }

  let skippedRows = 0;
  const checkboxColumnIndexes = [checkboxes.ready, checkboxes.uploaded];
  const sourceRows = sheetRows
    .slice(dataStartIndex)
    .map((row, offset) => ({
      excelRowNumber: dataStartIndex + offset + 1,
      vesselIndex: 0,
      row,
    }))
    .filter(({ row }) => rowHasSupplierData(row, checkboxColumnIndexes))
    .filter(({ row }) => {
      if (isRowReadyForWholechain(row, checkboxes)) {
        return true;
      }

      skippedRows += 1;
      return false;
    });

  const poGroups = buildPoGroups(sourceRows, headers);
  const warnings = [...faoZones.warnings];
  noteMissingLocationColumns(headers, warnings);
  const locationsByRow = new Map<number, RowLocations>();
  const faoMisses = new Map<string, number[]>();
  const unresolvedPorts = new Set<string>();
  const pendingCoordinates = new Map<string, PendingAtSeaCoordinate>();

  for (const entry of sourceRows) {
    locationsByRow.set(
      entry.excelRowNumber,
      resolveRowLocations(
        entry.row,
        headers,
        entry.excelRowNumber,
        faoZones,
        faoMisses,
        warnings,
        portChoices,
        unresolvedPorts,
        coordinateChoices,
        pendingCoordinates,
      ),
    );
  }

  for (const pending of pendingCoordinates.values()) {
    const rowLabel =
      pending.rows.length === 1
        ? `Supplier row ${pending.rows[0]}`
        : `Supplier rows ${pending.rows.join(", ")}`;
    warnings.push(
      `${rowLabel} has more than one at-sea transshipment coordinate ("${pending.source}"). Please select one of these coordinates for this transshipment. We can only accept one.`,
    );
  }

  for (const [zone, rowNumbers] of faoMisses) {
    warnings.push(
      `FAO zone ${zone} was not found in the FAO zone reference file (supplier rows ${rowNumbers.join(", ")}). Fishing vessel latitude and longitude were left blank.`,
    );
  }

  const buckets = Object.fromEntries(
    CONSIGNEE_CODES.map((consignee) => [consignee, [[...OUTPUT_COLUMNS]]]),
  ) as Record<ConsigneeCode, CellValue[][]>;

  const appendGeneratedRows = (poGroup: PoGroup, generatedRows: GeneratedEventRow[]) => {
    for (const generatedRow of generatedRows) {
      buckets[poGroup.consignee].push(generatedRow.cells);
    }
  };

  // Stage-major output: vessel events, then transform, then PO-level ship to plant.
  for (const eventDef of VESSEL_EVENT_DEFINITIONS) {
    for (const poGroup of poGroups) {
      for (const memberRow of poGroup.memberRows) {
        appendGeneratedRows(
          poGroup,
          makeVesselEventRows(
            eventDef,
            memberRow,
            poGroup,
            headers,
            locationsByRow.get(memberRow.excelRowNumber) ?? emptyRowLocations(),
          ),
        );
      }
    }
  }

  const carrierLocationIds = new Map<string, CellValue>();
  for (const poGroup of poGroups) {
    carrierLocationIds.set(poGroup.poNumber, poCarrierLocationId(poGroup, locationsByRow, warnings));
  }

  for (const poGroup of poGroups) {
    const carrierLocation = lastCarrierLocation(poGroup, locationsByRow);
    const carrierLocationId = carrierLocationIds.get(poGroup.poNumber) ?? null;
    for (const species of poGroup.speciesSummaries.values()) {
      appendGeneratedRows(
        poGroup,
        makeTransformRows(poGroup, species, headers, carrierLocation, carrierLocationId),
      );
    }
  }

  for (const poGroup of poGroups) {
    const origins = shipment2Origins(poGroup, locationsByRow, warnings);
    for (const species of poGroup.speciesSummaries.values()) {
      origins.forEach((origin, originIndex) => {
        appendGeneratedRows(
          poGroup,
          makePoShipToPlantRows(
            poGroup,
            species,
            headers,
            origin,
            originIndex,
            carrierLocationIds.get(poGroup.poNumber) ?? null,
          ),
        );
      });
    }
  }

  const outputs: Partial<Record<ConsigneeCode, CellValue[][]>> = {};
  for (const consignee of CONSIGNEE_CODES) {
    if (buckets[consignee].length > 1) {
      outputs[consignee] = buckets[consignee];
    }
  }

  return {
    outputs,
    sourceRows: sourceRows.length,
    skippedRows,
    warnings,
    pendingPorts: [...unresolvedPorts],
    pendingCoordinates: [...pendingCoordinates.values()],
  };
}

function buildPoGroups(sourceRows: SourceRowEntry[], headers: Record<string, number>): PoGroup[] {
  const groupMap = new Map<string, PoGroup>();

  for (const entry of sourceRows) {
    const poValue = cellValue(entry.row, headers, "PO_Number");
    if (poValue === null || poValue === undefined || poValue === "") {
      throw new Error(`Missing PO_Number on supplier sheet row ${entry.excelRowNumber}.`);
    }

    const poNumber = String(poValue);
    const carrierName = cellValue(entry.row, headers, "Carrier_Name");
    const plant = cellValue(entry.row, headers, "Plant");
    const consignee = parseConsignee(cellValue(entry.row, headers, "Consignee"), entry.excelRowNumber);
    const invoiceNumber = cellValue(entry.row, headers, "Invoice_no");

    let group = groupMap.get(poNumber);
    if (!group) {
      if (plant === null || plant === undefined || plant === "") {
        throw new Error(`Missing Plant for PO ${poNumber} on row ${entry.excelRowNumber}.`);
      }

      group = {
        poNumber,
        invoiceNumber,
        carrierName,
        plant,
        consignee,
        memberRows: [],
        jointLot: "",
        speciesSummaries: new Map(),
      };
      groupMap.set(poNumber, group);
    }

    if (String(group.carrierName ?? "") !== String(carrierName ?? "")) {
      throw new Error(
        `PO ${poNumber} has mixed carrier vessels (${group.carrierName} vs ${carrierName}) on row ${entry.excelRowNumber}.`,
      );
    }

    if (String(group.plant ?? "") !== String(plant ?? "")) {
      throw new Error(
        `PO ${poNumber} has mixed plant values (${group.plant} vs ${plant}) on row ${entry.excelRowNumber}.`,
      );
    }

    if (group.consignee !== consignee) {
      throw new Error(
        `PO ${poNumber} has mixed Consignee values (${group.consignee} vs ${consignee}) on row ${entry.excelRowNumber}.`,
      );
    }

    group.memberRows.push({
      ...entry,
      vesselIndex: group.memberRows.length + 1,
    });
  }

  const poGroups = [...groupMap.values()];
  for (const group of poGroups) {
    const lots = group.memberRows
      .map((entry) => cellValue(entry.row, headers, "Lot_no"))
      .filter((lot) => lot !== null && lot !== undefined && lot !== "")
      .map((lot) => String(lot));

    group.jointLot = generateJointLot(group.poNumber, lots);
    group.speciesSummaries = summarizePoSpecies(group, headers);
  }

  return poGroups;
}

function parseConsignee(value: CellValue, excelRowNumber: number): ConsigneeCode {
  const text = String(value ?? "").trim().toUpperCase();
  if ((CONSIGNEE_CODES as readonly string[]).includes(text)) {
    return text as ConsigneeCode;
  }

  throw new Error(
    `Unsupported Consignee "${String(value ?? "")}" on supplier sheet row ${excelRowNumber}. Expected ${CONSIGNEE_CODES.join(", ")}.`,
  );
}

function formatIndividualLot(poNumber: string, lot: CellValue): string {
  return `${poNumber} - ${String(lot ?? "")}`;
}

function generateJointLot(poNumber: string, lots: string[]): string {
  if (lots.length === 0) {
    return poNumber;
  }

  const prefixed = lots.map((lot) => `(${formatIndividualLot(poNumber, lot)})`);
  return `${poNumber} - ${prefixed.join("/")}`;
}

function summarizePoSpecies(
  poGroup: PoGroup,
  headers: Record<string, number>,
): Map<string, PoSpeciesSummary> {
  const summaries = new Map<string, PoSpeciesSummary>();

  for (const { excelRowNumber, row } of poGroup.memberRows) {
    const productLines = extractProductLines(row, headers);
    const lot = cellValue(row, headers, "Lot_no");

    for (const product of productLines) {
      let summary = summaries.get(product.productId);
      if (!summary) {
        summary = {
          productId: product.productId,
          totalQuantity: 0,
          vesselContributions: [],
        };
        summaries.set(product.productId, summary);
      }

      summary.totalQuantity += product.quantity;
      summary.vesselContributions.push({
        sourceRowNumber: excelRowNumber,
        lot,
        quantity: product.quantity,
        row,
      });
    }
  }

  return summaries;
}

function transformEventIndex(poGroup: PoGroup, productId: string): number {
  const present = SPECIES_PRODUCT_ORDER.filter((id) => poGroup.speciesSummaries.has(id));
  return present.indexOf(productId) + 1;
}

function makeVesselEventRows(
  eventDef: EventDefinition,
  memberRow: SourceRowEntry,
  poGroup: PoGroup,
  headers: Record<string, number>,
  locations: RowLocations,
): GeneratedEventRow[] {
  const productLines = extractProductLines(memberRow.row, headers);
  if (productLines.length === 0) {
    return [];
  }

  const eventDate = getEventDate(memberRow.row, headers, eventDef.dateField);
  if (eventDate === null) {
    return [];
  }

  const invoice = cellValue(memberRow.row, headers, "Invoice_no");
  const lot = formatIndividualLot(poGroup.poNumber, cellValue(memberRow.row, headers, "Lot_no"));
  const eventTime = formatEventTime(eventDate, eventDef.eventTime);
  const locationId =
    eventDef.locationField === FISHING_VESSEL_FIELD
      ? locations.fishingVesselLocationId
      : eventDef.locationField
        ? cellValue(memberRow.row, headers, eventDef.locationField)
        : null;
  const shipFrom =
    eventDef.shipFromField === FISHING_VESSEL_FIELD
      ? locations.fishingVesselLocationId
      : eventDef.shipFromField
        ? cellValue(memberRow.row, headers, eventDef.shipFromField)
        : null;
  const shipTo =
    eventDef.shipToField === CARRIER_VESSEL_FIELD
      ? locations.carrierLocationId
      : eventDef.shipToField
        ? cellValue(memberRow.row, headers, eventDef.shipToField)
        : null;
  const abbrev = VESSEL_EVENT_ID_ABBREV[eventDef.step] ?? eventDef.eventType;
  const eventId = formatEventId(poGroup.poNumber, abbrev, memberRow.vesselIndex);

  const isCommission = eventDef.eventType === "Commission";
  const eventLocations = isCommission
    ? {
        location: locations.fishingVessel,
        shipFrom: emptyLocation(),
        shipTo: emptyLocation(),
      }
    : {
        location: emptyLocation(),
        shipFrom: locations.fishingVessel,
        shipTo: locations.carrier,
      };

  return productLines.map((product) => ({
    cells: buildEventRow({
      step: eventDef.step,
      type: eventDef.eventType,
      eventTime,
      eventId,
      invoice,
      lot,
      productId: product.productId,
      quantity: product.quantity,
      productInstanceType: null,
      po: null,
      locationId,
      shipFrom,
      shipTo,
      locations: eventLocations,
      customFields: isCommission
        ? commissionCustomFields(memberRow.row, headers)
        : emptyCommissionCustomFields(),
    }),
  }));
}

function makeTransformRows(
  poGroup: PoGroup,
  species: PoSpeciesSummary,
  headers: Record<string, number>,
  carrierLocation: LocationDetails,
  carrierLocationId: CellValue,
): GeneratedEventRow[] {
  const referenceRow = poGroup.memberRows[0]?.row;
  if (!referenceRow) {
    return [];
  }

  const shipToPlantDef = PO_SHIP_TO_PLANT_DEFINITION;
  const eventDate = getEventDate(referenceRow, headers, shipToPlantDef.dateField);
  if (eventDate === null) {
    return [];
  }

  const eventTime = formatEventTimeHoursBefore(eventDate, shipToPlantDef.eventTime, 1);
  const eventId = formatEventId(
    poGroup.poNumber,
    "Transform",
    transformEventIndex(poGroup, species.productId),
  );
  const rows: GeneratedEventRow[] = species.vesselContributions.map((contribution) => ({
    cells: buildEventRow({
      step: "Transform on carrier",
      type: "Transform",
      eventTime,
      eventId,
      invoice: poGroup.invoiceNumber,
      lot: formatIndividualLot(poGroup.poNumber, contribution.lot),
      productId: species.productId,
      quantity: contribution.quantity,
      productInstanceType: "input",
      po: null,
      locationId: carrierLocationId,
      shipFrom: null,
      shipTo: null,
      locations: {
        location: carrierLocation,
        shipFrom: emptyLocation(),
        shipTo: emptyLocation(),
      },
    }),
  }));

  rows.push({
    cells: buildEventRow({
      step: "Transform on carrier",
      type: "Transform",
      eventTime,
      eventId,
      invoice: poGroup.invoiceNumber,
      lot: poGroup.jointLot,
      productId: species.productId,
      quantity: species.totalQuantity,
      productInstanceType: "output",
      po: null,
      locationId: carrierLocationId,
      shipFrom: null,
      shipTo: null,
      locations: {
        location: carrierLocation,
        shipFrom: emptyLocation(),
        shipTo: emptyLocation(),
      },
    }),
  });

  return rows;
}

function makePoShipToPlantRows(
  poGroup: PoGroup,
  species: PoSpeciesSummary,
  headers: Record<string, number>,
  origin: Shipment2Origin,
  originIndex: number,
  carrierLocationId: CellValue,
): GeneratedEventRow[] {
  const referenceRow = poGroup.memberRows[0]?.row;
  if (!referenceRow) {
    return [];
  }

  const eventDate = getEventDate(referenceRow, headers, PO_SHIP_TO_PLANT_DEFINITION.dateField);
  if (eventDate === null) {
    return [];
  }

  const quantity = species.vesselContributions
    .filter((contribution) => origin.sourceRowNumbers.has(contribution.sourceRowNumber))
    .reduce((total, contribution) => total + contribution.quantity, 0);
  if (quantity === 0) {
    return [];
  }

  const eventId = formatEventId(poGroup.poNumber, "ShipPlant", originIndex + 1);

  return [
    {
      cells: buildEventRow({
        step: PO_SHIP_TO_PLANT_DEFINITION.step,
        type: PO_SHIP_TO_PLANT_DEFINITION.eventType,
        eventTime: formatEventTime(eventDate, PO_SHIP_TO_PLANT_DEFINITION.eventTime),
        eventId,
        invoice: poGroup.invoiceNumber,
        lot: poGroup.jointLot,
        productId: species.productId,
        quantity,
        productInstanceType: null,
        po: poGroup.poNumber,
        locationId: null,
        shipFrom: carrierLocationId,
        shipTo: CONSIGNEE_SHIP_TO[poGroup.consignee],
        locations: {
          location: emptyLocation(),
          shipFrom: origin.shipFrom,
          // Final-destination trade partner, name, and coordinates stay blank.
          // ShipToLocation-Id is the logical plant location: 101, 102, or 103 followed by -XXXX-XXXX.
          shipTo: emptyLocation(),
        },
      }),
    },
  ];
}

function buildEventRow(params: {
  step: string;
  type: string;
  eventTime: string;
  eventId: string;
  invoice: CellValue;
  lot: CellValue;
  productId: string;
  quantity: number;
  productInstanceType: CellValue;
  po: CellValue;
  locationId: CellValue;
  shipFrom: CellValue;
  shipTo: CellValue;
  locations: {
    location: LocationDetails;
    shipFrom: LocationDetails;
    shipTo: LocationDetails;
  };
  customFields?: CellValue[];
}): CellValue[] {
  return [
    params.step,
    params.type,
    params.eventTime,
    EVENT_TIME_ZONE,
    params.eventId,
    params.invoice,
    params.lot,
    params.productId,
    Number.isInteger(params.quantity) ? params.quantity : Number(params.quantity),
    params.productInstanceType,
    params.po,
    params.locationId,
    params.shipFrom,
    params.shipTo,
    ...locationCells(params.locations.location),
    ...shipFromCells(params.locations.shipFrom),
    ...shipToCells(params.locations.shipTo),
    ...(params.customFields ?? emptyCommissionCustomFields()),
  ];
}

function emptyCommissionCustomFields(): CellValue[] {
  return [
    null,
    null,
    null,
    null,
    null,
    null,
    null,
    null,
    null,
  ];
}

function commissionCustomFields(row: CellValue[], headers: Record<string, number>): CellValue[] {
  const tripStart = dateFromParts(row, headers, "Start_catch");
  const tripEnd = dateFromParts(row, headers, "End_catch");

  return [
    freeText(row, headers, FAO_ZONE_FIELD),
    freeText(row, headers, CATCH_AREA_FIELD),
    freeText(row, headers, FISHING_VESSEL_FIELD),
    freeText(row, headers, FISHING_VESSEL_FLAG_FIELD),
    tripStart ? formatDate(tripStart) : null,
    tripEnd ? formatDate(tripEnd) : null,
    freeText(row, headers, FISHING_VESSEL_IMO_FIELD),
    freeText(row, headers, FISHING_VESSEL_REGISTRATION_FIELD),
    freeText(row, headers, GEAR_TYPE_FIELD),
  ];
}

function freeText(row: CellValue[], headers: Record<string, number>, field: string): CellValue {
  if (!(field in headers)) {
    return null;
  }

  return businessText(cellValue(row, headers, field));
}

function locationCells(details: LocationDetails): CellValue[] {
  return [
    details.name,
    details.connectionType,
    details.tradePartnerId,
    details.tradePartnerName,
    details.latitude,
    details.longitude,
    details.addressLine1,
    details.country,
  ];
}

function shipFromCells(details: LocationDetails): CellValue[] {
  return [
    details.latitude,
    details.longitude,
    details.name,
    details.tradePartnerId,
    details.tradePartnerName,
    details.connectionType,
    details.addressLine1,
    details.country,
  ];
}

function shipToCells(details: LocationDetails): CellValue[] {
  return [
    details.latitude,
    details.longitude,
    details.name,
    details.connectionType,
    details.tradePartnerId,
    details.tradePartnerName,
    details.addressLine1,
    details.country,
  ];
}

function emptyLocation(): LocationDetails {
  return {
    name: null,
    connectionType: null,
    tradePartnerId: null,
    tradePartnerName: null,
    latitude: null,
    longitude: null,
    addressLine1: null,
    country: null,
  };
}

function emptyEventLocations(): {
  location: LocationDetails;
  shipFrom: LocationDetails;
  shipTo: LocationDetails;
} {
  return {
    location: emptyLocation(),
    shipFrom: emptyLocation(),
    shipTo: emptyLocation(),
  };
}

function emptyRowLocations(): RowLocations {
  return {
    fishingVessel: emptyLocation(),
    fishingVesselLocationId: null,
    carrier: emptyLocation(),
    carrierLocationId: null,
  };
}

function vesselEndpoint(
  prefix: "FV" | "CV",
  name: CellValue,
  imo: CellValue,
  latitude: CellValue,
  longitude: CellValue,
): LocationDetails {
  const vesselName = businessText(name);
  const imoText = businessText(imo);
  return {
    name: vesselName,
    connectionType: SUPPLIER_CONNECTION_TYPE,
    tradePartnerId: vesselName && imoText ? `${prefix}-${vesselName}-${imoText}` : null,
    tradePartnerName: vesselName,
    latitude,
    longitude,
    addressLine1: null,
    country: null,
  };
}

function noteMissingLocationColumns(headers: Record<string, number>, warnings: string[]): void {
  if (!(FAO_ZONE_FIELD in headers)) {
    warnings.push(
      `The supplier sheet has no ${FAO_ZONE_FIELD} column under Harvest Area. Fishing vessel latitude and longitude were left blank.`,
    );
  }

  if (!(AT_SEA_COORDINATES_FIELD in headers)) {
    warnings.push(
      `The supplier sheet has no ${AT_SEA_COORDINATES_FIELD} column. Carrier vessel latitude and longitude were left blank.`,
    );
  }

  if (!(FISHING_VESSEL_IMO_FIELD in headers)) {
    warnings.push(
      `The supplier sheet has no ${FISHING_VESSEL_IMO_FIELD} column. Fishing vessel location ids were left blank.`,
    );
  }

  if (!(CARRIER_VESSEL_IMO_FIELD in headers)) {
    warnings.push(
      `The supplier sheet has no ${CARRIER_VESSEL_IMO_FIELD} column. Carrier vessel location ids were left blank.`,
    );
  }

  if (!(OFFLOADING_PORT_FIELD in headers)) {
    warnings.push(
      `The supplier sheet has no ${OFFLOADING_PORT_FIELD} column. Offloading port address and country were left blank when at-sea coordinates are missing.`,
    );
  }
}

function resolveRowLocations(
  row: CellValue[],
  headers: Record<string, number>,
  excelRowNumber: number,
  faoZones: FaoZoneIndex,
  faoMisses: Map<string, number[]>,
  warnings: string[],
  portChoices: Readonly<Record<string, OffloadingPortChoice>>,
  unresolvedPorts: Set<string>,
  coordinateChoices: Readonly<Record<string, string>>,
  pendingCoordinates: Map<string, PendingAtSeaCoordinate>,
): RowLocations {
  const fishingName = cellValue(row, headers, FISHING_VESSEL_FIELD);
  const fishingImo = cellValue(row, headers, FISHING_VESSEL_IMO_FIELD);
  const carrierName = cellValue(row, headers, CARRIER_VESSEL_FIELD);
  const carrierImo = cellValue(row, headers, CARRIER_VESSEL_IMO_FIELD);
  const faoLookup = lookupFaoCoordinates(row, headers, excelRowNumber, faoZones, faoMisses);
  const atSea = readAtSeaCoordinates(
    row,
    headers,
    excelRowNumber,
    warnings,
    coordinateChoices,
    pendingCoordinates,
  );
  const carrier = vesselEndpoint("CV", carrierName, carrierImo, atSea.latitude, atSea.longitude);
  if (isColdStorageCarrier(carrierName)) {
    const supplierName = businessText(cellValue(row, headers, SUPPLIER_NAME_FIELD));
    carrier.name = COLD_STORAGE_LOCATION_NAME;
    carrier.tradePartnerId = supplierName;
    carrier.tradePartnerName = supplierName;
    carrier.latitude = null;
    carrier.longitude = null;
    carrier.addressLine1 = null;
    carrier.country = null;
    if (!supplierName) {
      warnings.push(
        `Supplier row ${excelRowNumber} uses carrier ${businessText(carrierName)} but has no supplier name. Trade partner id and name were left blank.`,
      );
    }
  } else if (atSea.missing) {
    const port = offloadingPortParts(cellValue(row, headers, OFFLOADING_PORT_FIELD), portChoices);
    carrier.addressLine1 = port.addressLine1;
    carrier.country = port.country;
    if (port.unresolved) {
      unresolvedPorts.add(port.unresolved);
    }
  }

  return {
    fishingVessel: vesselEndpoint("FV", fishingName, fishingImo, faoLookup.latitude, faoLookup.longitude),
    fishingVesselLocationId: vesselLocationId(
      "FV",
      FISHING_VESSEL_FIELD,
      FISHING_VESSEL_IMO_FIELD,
      "fishing vessel",
      row,
      headers,
      excelRowNumber,
      warnings,
    ),
    carrier,
    carrierLocationId: vesselLocationId(
      "CV",
      CARRIER_VESSEL_FIELD,
      CARRIER_VESSEL_IMO_FIELD,
      "carrier vessel",
      row,
      headers,
      excelRowNumber,
      warnings,
    ),
  };
}

function vesselLocationId(
  prefix: "FV" | "CV",
  nameField: string,
  imoField: string,
  vesselLabel: string,
  row: CellValue[],
  headers: Record<string, number>,
  excelRowNumber: number,
  warnings: string[],
): CellValue {
  const vesselName = nameField in headers ? businessText(cellValue(row, headers, nameField)) : null;
  const imo = imoField in headers ? businessText(cellValue(row, headers, imoField)) : null;

  if (prefix === "CV" && isColdStorageCarrier(vesselName)) {
    return vesselName;
  }

  if (imoField in headers && !imo) {
    warnings.push(
      `Supplier row ${excelRowNumber} is missing the ${vesselLabel} IMO number (${imoField}). The ${vesselLabel} location id and trade partner id were left blank.`,
    );
  }

  if (prefix === "FV") {
    return imo ? `FV_IMO_${imo}` : null;
  }

  if (!vesselName || !imo) {
    return null;
  }

  return `CV_${vesselName}_IMO_${imo}`;
}

function poCarrierLocationId(
  poGroup: PoGroup,
  locationsByRow: Map<number, RowLocations>,
  warnings: string[],
): CellValue {
  let chosen: CellValue = null;

  for (const entry of poGroup.memberRows) {
    const locationId = locationsByRow.get(entry.excelRowNumber)?.carrierLocationId ?? null;
    if (!locationId) {
      continue;
    }

    if (!chosen) {
      chosen = locationId;
      continue;
    }

    if (chosen !== locationId) {
      warnings.push(
        `${poGroup.poNumber} has different carrier location ids (${chosen} vs ${locationId}). Transform and shipment 2 use ${chosen}.`,
      );
      break;
    }
  }

  return chosen;
}

function isColdStorageCarrier(name: CellValue): boolean {
  const text = businessText(name)?.toLowerCase();
  return text === "cold storage" || text === "ex cold storage";
}

function businessText(value: CellValue): string | null {
  const present = presentValue(value);
  if (present === null || present === undefined || present instanceof Date || typeof present === "boolean") {
    return null;
  }

  return String(present).trim();
}

function lookupFaoCoordinates(
  row: CellValue[],
  headers: Record<string, number>,
  excelRowNumber: number,
  faoZones: FaoZoneIndex,
  faoMisses: Map<string, number[]>,
): FaoCoordinate {
  if (!(FAO_ZONE_FIELD in headers)) {
    return { latitude: null, longitude: null };
  }

  const rawZone = cellValue(row, headers, FAO_ZONE_FIELD);
  const zoneKey = faoZoneKey(rawZone);
  if (zoneKey === null) {
    return { latitude: null, longitude: null };
  }

  const match = faoZones.zones.get(zoneKey);
  if (!match) {
    const rows = faoMisses.get(zoneKey) ?? [];
    rows.push(excelRowNumber);
    faoMisses.set(zoneKey, rows);
    return { latitude: null, longitude: null };
  }

  return match;
}

const AT_SEA_FORMAT_EXAMPLES = "S14.32' W119.05', 35.01S & 38.41E, or 20.11'S / 067.19'E";

function readAtSeaCoordinates(
  row: CellValue[],
  headers: Record<string, number>,
  excelRowNumber: number,
  warnings: string[],
  coordinateChoices: Readonly<Record<string, string>>,
  pendingCoordinates: Map<string, PendingAtSeaCoordinate>,
): FaoCoordinate & { missing: boolean } {
  if (!(AT_SEA_COORDINATES_FIELD in headers)) {
    return { latitude: null, longitude: null, missing: true };
  }

  const raw = cellValue(row, headers, AT_SEA_COORDINATES_FIELD);
  const parsed = parseAtSeaCoordinates(raw, coordinateChoices[String(excelRowNumber)]);
  if (parsed.status === "blank") {
    return { latitude: null, longitude: null, missing: true };
  }

  if (parsed.status === "invalid") {
    warnings.push(
      `Coordinates of At-Sea Transshipment on supplier row ${excelRowNumber} could not be read ("${parsed.text}"). We can't read it because it is not in the correct format. Please make sure it is ${AT_SEA_FORMAT_EXAMPLES}.`,
    );
    return { latitude: null, longitude: null, missing: false };
  }

  if (parsed.status === "multiple") {
    const id = String(excelRowNumber);
    pendingCoordinates.set(id, {
      id,
      source: parsed.text,
      options: parsed.options,
      rows: [excelRowNumber],
    });
    return { latitude: null, longitude: null, missing: false };
  }

  return {
    latitude: parsed.latitude,
    longitude: parsed.longitude,
    missing: false,
  };
}

function offloadingPortParts(
  value: CellValue,
  portChoices: Readonly<Record<string, OffloadingPortChoice>>,
): { addressLine1: CellValue; country: CellValue; unresolved: string | null } {
  if (isBlankBusinessValue(value)) {
    return { addressLine1: null, country: null, unresolved: null };
  }

  const text = String(value).trim();
  const commaIndex = text.indexOf(",");
  if (commaIndex === -1) {
    const choice = portChoices[text];
    if (!choice) {
      return { addressLine1: null, country: null, unresolved: text };
    }

    return {
      addressLine1: presentValue(choice.addressLine1),
      country: presentValue(choice.country),
      unresolved: null,
    };
  }

  return {
    addressLine1: presentValue(text.slice(0, commaIndex)),
    country: presentValue(text.slice(commaIndex + 1)),
    unresolved: null,
  };
}

function hasCoordinates(location: LocationDetails): boolean {
  return (
    (location.latitude !== null && location.latitude !== undefined && location.latitude !== "") ||
    (location.longitude !== null && location.longitude !== undefined && location.longitude !== "")
  );
}

function hasPortAddress(location: LocationDetails): boolean {
  return (
    (location.addressLine1 !== null && location.addressLine1 !== undefined && location.addressLine1 !== "") ||
    (location.country !== null && location.country !== undefined && location.country !== "")
  );
}

function lastCarrierLocation(
  poGroup: PoGroup,
  locationsByRow: Map<number, RowLocations>,
): LocationDetails {
  let latestCoordinates = emptyLocation();
  let latestPort = emptyLocation();
  let latestColdStorage = emptyLocation();
  let foundCoordinates = false;

  for (const entry of poGroup.memberRows) {
    const carrier = locationsByRow.get(entry.excelRowNumber)?.carrier;
    if (!carrier) {
      continue;
    }

    if (hasCoordinates(carrier)) {
      latestCoordinates = { ...carrier };
      foundCoordinates = true;
    } else if (hasPortAddress(carrier)) {
      latestPort = { ...carrier };
    } else if (carrier.name === COLD_STORAGE_LOCATION_NAME) {
      latestColdStorage = { ...carrier };
    }
  }

  if (foundCoordinates) {
    return latestCoordinates;
  }

  return hasPortAddress(latestPort) ? latestPort : latestColdStorage;
}

type Shipment2Origin = {
  shipFrom: LocationDetails;
  sourceRowNumbers: Set<number>;
};

function shipment2Origins(
  poGroup: PoGroup,
  locationsByRow: Map<number, RowLocations>,
  warnings: string[],
): Shipment2Origin[] {
  const origins: Shipment2Origin[] = [];
  const originsByCoordinate = new Map<string, Shipment2Origin>();
  const distinctPlaces = new Set<string>();
  let mixedSuppliers = false;

  for (const entry of poGroup.memberRows) {
    const carrier = locationsByRow.get(entry.excelRowNumber)?.carrier ?? emptyLocation();
    const placeKey = [
      carrier.latitude ?? "",
      carrier.longitude ?? "",
      carrier.addressLine1 ?? "",
      carrier.country ?? "",
    ].join("\n");
    distinctPlaces.add(placeKey);
    const hasCoordinate = hasCoordinates(carrier);
    const coordinateKey = hasCoordinate ? `${entry.excelRowNumber}\n${placeKey}` : placeKey;
    let origin = originsByCoordinate.get(coordinateKey);

    if (!origin) {
      origin = {
        shipFrom: { ...carrier },
        sourceRowNumbers: new Set(),
      };
      originsByCoordinate.set(coordinateKey, origin);
      origins.push(origin);
    } else if (String(origin.shipFrom.tradePartnerId ?? "") !== String(carrier.tradePartnerId ?? "")) {
      origin.shipFrom.tradePartnerId = null;
      origin.shipFrom.tradePartnerName = null;
      mixedSuppliers = true;
    }

    origin.sourceRowNumbers.add(entry.excelRowNumber);
  }

  if (mixedSuppliers) {
    warnings.push(
      `${poGroup.poNumber} has different carrier trade partner ids. Shipment 2 ship-from trade partner fields were left blank.`,
    );
  }

  if (distinctPlaces.size > 1) {
    warnings.push(
      `${poGroup.poNumber} has different at-sea transshipment coordinates across fishing vessels. Each coordinate was used for shipment 2 because the vessels can transfer to the carrier at different places.`,
    );
  }

  return origins;
}

function presentValue(value: CellValue): CellValue {
  if (isBlankBusinessValue(value)) {
    return null;
  }

  return typeof value === "string" ? value.trim() : value;
}

function isBlankBusinessValue(value: CellValue): boolean {
  if (value === null || value === undefined) {
    return true;
  }

  if (typeof value === "number" || typeof value === "boolean" || value instanceof Date) {
    return false;
  }

  const text = value.trim().toLowerCase();
  return (
    text === "" ||
    text === "-" ||
    text === "–" ||
    text === "—" ||
    text === "n/a" ||
    text === "na" ||
    text === "#n/a" ||
    text === "null" ||
    text === "none"
  );
}

function faoZoneKey(value: CellValue): string | null {
  if (isBlankBusinessValue(value)) {
    return null;
  }

  if (typeof value === "number" && Number.isFinite(value)) {
    return Number.isInteger(value) ? String(value) : String(value);
  }

  const text = String(value).trim();
  if (/^[+-]?\d+\.0+$/.test(text)) {
    return String(Number(text));
  }

  return text.toLowerCase();
}

function parseAtSeaCoordinates(
  value: CellValue,
  selectedCoordinate?: string,
):
  | { status: "blank" }
  | { status: "invalid"; text: string }
  | { status: "multiple"; text: string; options: string[] }
  | { status: "ok"; latitude: string; longitude: string } {
  if (isBlankBusinessValue(value)) {
    return { status: "blank" };
  }

  if (typeof value !== "string") {
    return { status: "invalid", text: String(value) };
  }

  const text = value.trim().replace(/[′’']/g, "'");
  const parts = text
    .split(/[,\n\r]+/)
    .map((part) => part.trim())
    .filter((part) => part !== "");
  if (parts.length === 0) {
    return { status: "blank" };
  }

  const parsed = parts.map((part) => ({ part, coordinate: parseSingleAtSeaCoordinate(part) }));
  if (parsed.some((item) => item.coordinate === null)) {
    return { status: "invalid", text };
  }

  const first = parsed[0]?.coordinate;
  if (!first) {
    return { status: "invalid", text };
  }

  if (parsed.every((item) => item.coordinate && sameCoordinate(item.coordinate, first))) {
    return { status: "ok", ...first };
  }

  const options = parsed.map((item) => item.part);
  const selected = selectedCoordinate?.trim();
  const chosen = parsed.find((item) => item.part === selected)?.coordinate;
  if (chosen) {
    return { status: "ok", ...chosen };
  }

  return { status: "multiple", text, options };
}

function sameCoordinate(
  left: { latitude: string; longitude: string },
  right: { latitude: string; longitude: string },
): boolean {
  return left.latitude === right.latitude && left.longitude === right.longitude;
}

function parseSingleAtSeaCoordinate(text: string): { latitude: string; longitude: string } | null {
  const prefixed = text.match(/^([NSns])\s*(\d+(?:\.\d+)?)\s*'?\s+([EWew])\s*(\d+(?:\.\d+)?)\s*'?$/);
  if (prefixed) {
    return acceptedCoordinate(signedDegrees(prefixed[2], prefixed[1]), signedDegrees(prefixed[4], prefixed[3]));
  }

  const ampersand = text.match(/^(\d+(?:\.\d+)?)\s*([NSns])\s*&\s*(\d+(?:\.\d+)?)\s*([EWew])$/);
  if (ampersand) {
    return acceptedCoordinate(
      signedDegrees(ampersand[1], ampersand[2]),
      signedDegrees(ampersand[3], ampersand[4]),
    );
  }

  const slash = text.match(
    /^(\d+(?:\.\d+)?)\s*'\s*([NSns])\s*\/\s*(\d+(?:\.\d+)?)\s*'\s*([EWew])$/,
  );
  if (slash) {
    return acceptedCoordinate(signedDegrees(slash[1], slash[2]), signedDegrees(slash[3], slash[4]));
  }

  return null;
}

function acceptedCoordinate(
  latitude: string,
  longitude: string,
): { latitude: string; longitude: string } | null {
  if (!isLatitude(latitude) || !isLongitude(longitude)) {
    return null;
  }

  return { latitude, longitude };
}

function signedDegrees(numeric: string, hemisphere: string): string {
  const negative = hemisphere.toLowerCase() === "s" || hemisphere.toLowerCase() === "w";
  const [whole, fraction] = numeric.split(".");
  const normalizedWhole = String(Number(whole));
  const normalized = fraction === undefined ? normalizedWhole : `${normalizedWhole}.${fraction}`;
  return `${negative ? "-" : ""}${normalized}`;
}

function isLatitude(token: string): boolean {
  const value = Number(token);
  return Number.isFinite(value) && Math.abs(value) <= 90;
}

function isLongitude(token: string): boolean {
  const value = Number(token);
  return Number.isFinite(value) && Math.abs(value) <= 180;
}

function indexFaoZones(table: CellValue[][]): FaoZoneIndex {
  const headerIndex = table.findIndex((row) => {
    const names = new Set(row.map(canonicalFaoHeader));
    return FAO_TEMPLATE_COLUMNS.every((column) => names.has(column));
  });

  if (headerIndex === -1) {
    throw new Error(
      "The FAO zone reference file must include columns fao-zone, latitude, and longitude.",
    );
  }

  const header = table[headerIndex] ?? [];
  const columns = {
    zone: header.findIndex((value) => canonicalFaoHeader(value) === "fao-zone"),
    latitude: header.findIndex((value) => canonicalFaoHeader(value) === "latitude"),
    longitude: header.findIndex((value) => canonicalFaoHeader(value) === "longitude"),
  };
  const zones = new Map<string, FaoCoordinate>();
  const warnings: string[] = [];
  const duplicates = new Set<string>();

  for (const row of table.slice(headerIndex + 1)) {
    const zoneKey = faoZoneKey(row[columns.zone]);
    if (zoneKey === null) {
      continue;
    }

    if (zones.has(zoneKey)) {
      duplicates.add(zoneKey);
    }

    zones.set(zoneKey, {
      latitude: referenceCoordinate(row[columns.latitude], zoneKey, "latitude", warnings),
      longitude: referenceCoordinate(row[columns.longitude], zoneKey, "longitude", warnings),
    });
  }

  for (const zone of duplicates) {
    warnings.push(
      `FAO zone ${zone} appears more than once in the reference file. The last latitude and longitude were used.`,
    );
  }

  return { zones, warnings };
}

function referenceCoordinate(
  value: CellValue,
  zoneKey: string,
  label: "latitude" | "longitude",
  warnings: string[],
): CellValue {
  if (isBlankBusinessValue(value)) {
    warnings.push(
      `FAO zone ${zoneKey} is listed in the reference file without ${label}. That fishing vessel coordinate was left blank.`,
    );
    return null;
  }

  if (typeof value === "number" && Number.isFinite(value)) {
    return value;
  }

  const text = String(value).trim();
  if (!/^[+-]?\d+(?:\.\d+)?$/.test(text)) {
    warnings.push(
      `FAO zone ${zoneKey} has a ${label} that is not a number ("${text}"). That fishing vessel coordinate was left blank.`,
    );
    return null;
  }

  return text;
}

async function worksheetToTable(file: File): Promise<CellValue[][]> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await file.arrayBuffer());
  const worksheet = workbook.worksheets[0];
  if (!worksheet) {
    throw new Error("The FAO zone reference workbook does not contain any sheets.");
  }

  return worksheetToRows(worksheet);
}

function parseCsv(text: string): CellValue[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = "";
  let inQuotes = false;
  const source = text.replace(/^\uFEFF/, "");

  for (let index = 0; index < source.length; index += 1) {
    const char = source[index];
    if (inQuotes) {
      if (char === '"') {
        if (source[index + 1] === '"') {
          cell += '"';
          index += 1;
        } else {
          inQuotes = false;
        }
      } else {
        cell += char;
      }
      continue;
    }

    if (char === '"') {
      inQuotes = true;
    } else if (char === ",") {
      row.push(cell);
      cell = "";
    } else if (char === "\n") {
      row.push(cell);
      rows.push(row);
      row = [];
      cell = "";
    } else if (char !== "\r") {
      cell += char;
    }
  }

  if (cell.length > 0 || row.length > 0) {
    row.push(cell);
    rows.push(row);
  }

  return rows;
}

function canonicalFaoHeader(value: CellValue): string {
  return String(value ?? "")
    .trim()
    .toLowerCase()
    .replace(/[().]/g, "")
    .replace(/[\s_]+/g, "-");
}

function rowMatchesSheetIdentity(row: CellValue[]): boolean {
  return SHEET_IDENTITY_COLUMNS.every(
    (expected, index) => canonicalHeader(row[index]) === expected,
  );
}

// Excel row 6 holds the technical names (Invoice_no, Lot_no, Fish_Vessel_Name, Carrier_Name).
const TECHNICAL_HEADER_ROW_INDEX = 5;

function resolveDataHeaderRowIndex(sheetRows: CellValue[][], identityIndex: number): number {
  const candidates = new Set<number>();

  for (let index = TECHNICAL_HEADER_ROW_INDEX - 2; index <= TECHNICAL_HEADER_ROW_INDEX + 2; index += 1) {
    if (index >= 0 && index < sheetRows.length) {
      candidates.add(index);
    }
  }

  for (const index of [identityIndex - 1, identityIndex, identityIndex + 1]) {
    if (index >= 0 && index < sheetRows.length) {
      candidates.add(index);
    }
  }

  let bestIndex = identityIndex;
  let bestScore = -1;

  for (const rowIndex of candidates) {
    const score = requiredHeaderScore(sheetRows[rowIndex] ?? []);
    const betterScore = score > bestScore;
    const sameScoreOnRow6 =
      score === bestScore && score > 0 && rowIndex === TECHNICAL_HEADER_ROW_INDEX;
    if (betterScore || sameScoreOnRow6) {
      bestIndex = rowIndex;
      bestScore = score;
    }
  }

  return bestIndex;
}

function requiredHeaderScore(row: CellValue[]): number {
  const headers = buildHeaderIndex(row);
  return REQUIRED_SUPPLIER_HEADERS.filter((field) => field in headers).length;
}

function findCheckboxColumns(
  sheetRows: CellValue[][],
  identityIndex: number,
  headerRowIndex: number,
): CheckboxColumns {
  let ready: number | undefined;
  let uploaded: number | undefined;
  const start = Math.max(0, Math.min(identityIndex, headerRowIndex) - 1);
  const end = Math.min(sheetRows.length - 1, Math.max(identityIndex, headerRowIndex));

  for (let rowIndex = start; rowIndex <= end; rowIndex += 1) {
    for (const [column, value] of (sheetRows[rowIndex] ?? []).entries()) {
      const name = canonicalHeader(value);
      if (!mentionsWholechain(name)) {
        continue;
      }

      if (name.includes("uploaded") && uploaded === undefined) {
        uploaded = column;
      } else if (name.includes("ready") && ready === undefined) {
        ready = column;
      }
    }
  }

  if (ready === undefined || uploaded === undefined) {
    throw new Error(
      'The supplier sheet is missing the "Ready For Wholechain Upload" or "Uploaded To Wholechain" checkbox column.',
    );
  }

  return { ready, uploaded };
}

function mentionsWholechain(name: string): boolean {
  return name.includes("wholechain") || name.includes("whole_chain");
}

function rowHasSupplierData(row: CellValue[], ignoredColumns: number[]): boolean {
  return row.some((value, index) => {
    if (ignoredColumns.includes(index)) {
      return false;
    }

    return value !== null && value !== undefined && value !== "";
  });
}

function isRowReadyForWholechain(row: CellValue[], checkboxes: CheckboxColumns): boolean {
  const uploaded = isChecked(row[checkboxes.uploaded]);
  const ready = isChecked(row[checkboxes.ready]);
  return ready && !uploaded;
}

function isChecked(value: CellValue): boolean {
  if (value === true) {
    return true;
  }

  if (value === false || value === null || value === undefined || value === "") {
    return false;
  }

  if (typeof value === "number") {
    return value === 1;
  }

  const text = String(value).trim().toLowerCase();
  return ["true", "yes", "y", "x", "1", "checked", "✓", "✔", "☑", "√"].includes(text);
}

function canonicalHeader(value: CellValue): string {
  if (value === null || value === undefined) {
    return "";
  }

  return String(value)
    .trim()
    .toLowerCase()
    .replace(/[().]/g, "")
    .replace(/[\s_]+/g, "_")
    .replace(/^_|_$/g, "");
}

function buildHeaderIndex(headerRow: CellValue[]): Record<string, number> {
  const headers: Record<string, number> = {};

  headerRow.forEach((value, index) => {
    const name = normalizeHeader(value);
    if (name && !(name in headers)) {
      headers[name] = index;
    }
  });

  return headers;
}

function normalizeHeader(value: CellValue): string {
  if (value === null || value === undefined) {
    return "";
  }

  return String(value).trim().replaceAll(" ", "_").replaceAll(".", "_");
}

function cellValue(row: CellValue[], headers: Record<string, number>, field: string): CellValue {
  const index = headers[field];
  if (index === undefined || index >= row.length) {
    return null;
  }

  const value = row[index];
  if (field === "Lot_no" && value instanceof Date) {
    return `${value.getMonth() + 1}/${value.getDate()}`;
  }

  return value;
}

function extractProductLines(row: CellValue[], headers: Record<string, number>): ProductLine[] {
  return Object.entries(SPECIES_QUANTITY_COLUMNS).flatMap(([quantityField, config]) => {
    const quantity =
      toQuantity(cellValue(row, headers, quantityField)) ??
      (config.fallbackField
        ? toQuantity(cellValue(row, headers, config.fallbackField))
        : null);
    return quantity === null ? [] : [{ productId: config.productId, quantity }];
  });
}

const KILOGRAMS_PER_METRIC_TON = 1000;

function toQuantity(value: CellValue): number | null {
  if (value === null || value === undefined || value === "") {
    return null;
  }

  const metricTons = Number(String(value).trim());
  if (!Number.isFinite(metricTons) || metricTons === 0) {
    return null;
  }

  const kilograms = Number((metricTons * KILOGRAMS_PER_METRIC_TON).toFixed(6));
  return kilograms === 0 ? null : kilograms;
}

function getEventDate(
  row: CellValue[],
  headers: Record<string, number>,
  field: string,
): SimpleDate | null {
  if (field === "Period_Of_Catch_End_Date") {
    return dateFromParts(row, headers, "End_catch");
  }

  if (field === "Period_Of_Catch_Start_Date") {
    return dateFromParts(row, headers, "Start_catch");
  }

  return toDate(cellValue(row, headers, field));
}

function dateFromParts(
  row: CellValue[],
  headers: Record<string, number>,
  prefix: string,
): SimpleDate | null {
  const day = cellValue(row, headers, `${prefix}_day`);
  const month =
    cellValue(row, headers, `${prefix}_month`) || cellValue(row, headers, `${prefix}_Month`);
  const year = cellValue(row, headers, `${prefix}_year`);

  if (
    day === null ||
    day === undefined ||
    day === "" ||
    month === null ||
    month === undefined ||
    month === "" ||
    year === null ||
    year === undefined ||
    year === ""
  ) {
    return null;
  }

  const monthNumber = monthToNumber(month);
  const parsedDay = Number.parseInt(String(day), 10);
  const parsedYear = Number.parseInt(String(year), 10);

  if (monthNumber === null || !isValidDateParts(parsedYear, monthNumber, parsedDay)) {
    return null;
  }

  return {
    year: parsedYear,
    month: monthNumber,
    day: parsedDay,
  };
}

function monthToNumber(value: CellValue): number | null {
  if (value === null || value === undefined || value === "") {
    return null;
  }

  if (typeof value === "number") {
    return Math.trunc(value);
  }

  const monthNames: Record<string, number> = {
    jan: 1,
    january: 1,
    feb: 2,
    february: 2,
    mar: 3,
    march: 3,
    apr: 4,
    april: 4,
    may: 5,
    jun: 6,
    june: 6,
    jul: 7,
    july: 7,
    aug: 8,
    august: 8,
    sep: 9,
    sept: 9,
    september: 9,
    oct: 10,
    october: 10,
    nov: 11,
    november: 11,
    dec: 12,
    december: 12,
  };

  return monthNames[String(value).trim().toLowerCase()] ?? null;
}

function toDate(value: CellValue): SimpleDate | null {
  if (value === null || value === undefined || value === "") {
    return null;
  }

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return {
      year: value.getFullYear(),
      month: value.getMonth() + 1,
      day: value.getDate(),
    };
  }

  if (typeof value === "number") {
    return null;
  }

  const text = String(value).trim();
  return (
    parseDateWithOrder(text, "ymd", "-") ??
    parseDateWithOrder(text, "dmy", "/") ??
    parseDateWithOrder(text, "mdy", "/") ??
    parseDateWithOrder(text, "dmy", "-") ??
    parseDateWithMonthName(text)
  );
}

function parseDateWithMonthName(text: string): SimpleDate | null {
  const match = text.match(/^(\d{1,2})[-\s/]([A-Za-z]{3,9})[-\s/](\d{2,4})$/);
  if (!match) {
    return null;
  }

  const day = Number.parseInt(match[1], 10);
  const month = monthToNumber(match[2]);
  let year = Number.parseInt(match[3], 10);

  if (month === null || !Number.isFinite(day) || !Number.isFinite(year)) {
    return null;
  }

  if (year < 100) {
    year += 2000;
  }

  return isValidDateParts(year, month, day) ? { year, month, day } : null;
}

function parseDateWithOrder(
  text: string,
  order: "ymd" | "dmy" | "mdy",
  separator: "/" | "-",
): SimpleDate | null {
  const parts = text.split(separator);
  if (parts.length !== 3) {
    return null;
  }

  const numbers = parts.map((part) => Number.parseInt(part, 10));
  if (numbers.some((value) => !Number.isFinite(value))) {
    return null;
  }

  const [first, second, third] = numbers;
  const parsed =
    order === "ymd"
      ? { year: first, month: second, day: third }
      : order === "dmy"
        ? { year: third, month: second, day: first }
        : { year: third, month: first, day: second };

  return isValidDateParts(parsed.year, parsed.month, parsed.day) ? parsed : null;
}

function isValidDateParts(year: number, month: number, day: number): boolean {
  if (!Number.isInteger(year) || !Number.isInteger(month) || !Number.isInteger(day)) {
    return false;
  }

  const testDate = new Date(year, month - 1, day);
  return (
    testDate.getFullYear() === year &&
    testDate.getMonth() === month - 1 &&
    testDate.getDate() === day
  );
}

function formatEventTime(eventDate: SimpleDate, eventClock: string): string {
  return `${formatDate(eventDate)}T${eventClock}+00:00`;
}

function formatEventTimeHoursBefore(
  eventDate: SimpleDate,
  eventClock: string,
  hoursBefore: number,
): string {
  const [hour, minute, second] = eventClock.split(":").map((part) => Number.parseInt(part, 10));
  const dateTime = new Date(eventDate.year, eventDate.month - 1, eventDate.day, hour, minute, second);
  dateTime.setHours(dateTime.getHours() - hoursBefore);

  const adjustedDate: SimpleDate = {
    year: dateTime.getFullYear(),
    month: dateTime.getMonth() + 1,
    day: dateTime.getDate(),
  };
  const adjustedClock = `${dateTime.getHours().toString().padStart(2, "0")}:${dateTime
    .getMinutes()
    .toString()
    .padStart(2, "0")}:${dateTime.getSeconds().toString().padStart(2, "0")}`;

  return formatEventTime(adjustedDate, adjustedClock);
}

function formatDate(eventDate: SimpleDate): string {
  return `${eventDate.year.toString().padStart(4, "0")}-${eventDate.month
    .toString()
    .padStart(2, "0")}-${eventDate.day.toString().padStart(2, "0")}`;
}

function buildOutputWorkbook(rows: CellValue[][]): ExcelJS.Workbook {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "TU Supplier to Wholechain Mapper";
  workbook.created = new Date();

  const worksheet = workbook.addWorksheet(OUTPUT_SHEET_NAME);
  worksheet.addRows(rows.map((row) => row.map((value) => value ?? null)));

  const headerRow = worksheet.getRow(1);
  headerRow.font = { bold: true };
  headerRow.fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FFD9EAF7" },
  };
  headerRow.alignment = {
    wrapText: true,
    vertical: "top",
  };

  worksheet.views = [{ state: "frozen", ySplit: 1 }];
  worksheet.autoFilter = {
    from: {
      row: 1,
      column: 1,
    },
    to: {
      row: Math.max(rows.length, 1),
      column: OUTPUT_COLUMNS.length,
    },
  };

  autosizeColumns(rows).forEach((width, index) => {
    worksheet.getColumn(index + 1).width = width;
  });

  return workbook;
}

function autosizeColumns(rows: CellValue[][]): number[] {
  return OUTPUT_COLUMNS.map((_, columnIndex) => {
    const maxLength = rows.reduce((currentMax, row) => {
      const value = row[columnIndex] ?? "";
      return Math.max(currentMax, String(value).length);
    }, 0);

    return Math.min(Math.max(maxLength + 2, 10), 36);
  });
}
