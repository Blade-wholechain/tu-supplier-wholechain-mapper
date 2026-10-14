import ExcelJS from "exceljs";

export const OUTPUT_FILE_NAME = "Wholechain_events.xlsx";
export const OUTPUT_CSV_FILE_NAME = "Wholechain_events.csv";
export const OUTPUT_SHEET_NAME = "TU Supplier to Wholechain event";

export type OutputFormat = "xlsx" | "csv";
export type ConsigneeCode = "TU" | "TUM";

export const CONSIGNEE_SHIP_TO: Record<ConsigneeCode, string> = {
  TU: "TU (101)",
  TUM: "TUM (102)",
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
] as const;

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

const EVENT_TIME_ZONE = "+7:00";
const SUPPLIER_HEADER_ROW_INDEX = 5; // Excel row 6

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

export async function convertSupplierWorkbook(file: File): Promise<ConversionBundle> {
  const arrayBuffer = await file.arrayBuffer();
  const inputWorkbook = new ExcelJS.Workbook();
  await inputWorkbook.xlsx.load(arrayBuffer);

  const sheetRows = findSupplierSheetRows(inputWorkbook);
  const { outputs: rowOutputs, sourceRows } = generateEvents(sheetRows);
  const outputs: ConversionBundle["outputs"] = {};
  let outputRows = 0;

  for (const consignee of ["TU", "TUM"] as const) {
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

  return {
    sourceRows,
    outputRows,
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

function findSupplierSheetRows(workbook: ExcelJS.Workbook): CellValue[][] {
  if (workbook.worksheets.length === 0) {
    throw new Error("The uploaded workbook does not contain any sheets.");
  }

  for (const worksheet of workbook.worksheets) {
    const sheetRows = worksheetToRows(worksheet);
    if (hasSupplierHeaderRow(sheetRows)) {
      return sheetRows;
    }
  }

  throw new Error(
    `Could not find a worksheet with the supplier header row on row 6 containing: ${REQUIRED_SUPPLIER_HEADERS.join(", ")}.`,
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

function generateEvents(sheetRows: CellValue[][]): {
  outputs: Partial<Record<ConsigneeCode, CellValue[][]>>;
  sourceRows: number;
} {
  const headerRowIndex = getSupplierHeaderRowIndex(sheetRows);
  const headers = buildHeaderIndex(sheetRows[headerRowIndex] ?? []);

  const missing = REQUIRED_SUPPLIER_HEADERS.filter((field) => !(field in headers));
  if (missing.length > 0) {
    throw new Error(
      `Missing required supplier-sheet columns on row ${headerRowIndex + 1}: ${missing.join(", ")}`,
    );
  }

  const sourceRows = sheetRows
    .slice(headerRowIndex + 1)
    .map((row, offset) => ({
      excelRowNumber: headerRowIndex + offset + 2,
      vesselIndex: 0,
      row,
    }))
    .filter(({ row }) => row.some((value) => value !== null && value !== undefined && value !== ""));

  const poGroups = buildPoGroups(sourceRows, headers);
  const buckets: Record<ConsigneeCode, CellValue[][]> = {
    TU: [[...OUTPUT_COLUMNS]],
    TUM: [[...OUTPUT_COLUMNS]],
  };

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
          ),
        );
      }
    }
  }

  for (const poGroup of poGroups) {
    for (const species of poGroup.speciesSummaries.values()) {
      appendGeneratedRows(poGroup, makeTransformRows(poGroup, species, headers));
    }
  }

  for (const poGroup of poGroups) {
    for (const species of poGroup.speciesSummaries.values()) {
      appendGeneratedRows(poGroup, makePoShipToPlantRows(poGroup, species, headers));
    }
  }

  const outputs: Partial<Record<ConsigneeCode, CellValue[][]>> = {};
  for (const consignee of ["TU", "TUM"] as const) {
    if (buckets[consignee].length > 1) {
      outputs[consignee] = buckets[consignee];
    }
  }

  return {
    outputs,
    sourceRows: sourceRows.length,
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
  if (text === "TU" || text === "TUM") {
    return text;
  }

  throw new Error(
    `Unsupported Consignee "${String(value ?? "")}" on supplier sheet row ${excelRowNumber}. Expected TU or TUM.`,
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
  const locationId = eventDef.locationField
    ? cellValue(memberRow.row, headers, eventDef.locationField)
    : null;
  const shipFrom = eventDef.shipFromField
    ? cellValue(memberRow.row, headers, eventDef.shipFromField)
    : null;
  const shipTo = eventDef.shipToField
    ? cellValue(memberRow.row, headers, eventDef.shipToField)
    : null;
  const abbrev = VESSEL_EVENT_ID_ABBREV[eventDef.step] ?? eventDef.eventType;
  const eventId = formatEventId(poGroup.poNumber, abbrev, memberRow.vesselIndex);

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
    }),
  }));
}

function makeTransformRows(
  poGroup: PoGroup,
  species: PoSpeciesSummary,
  headers: Record<string, number>,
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
  const carrier = poGroup.carrierName;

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
      locationId: carrier,
      shipFrom: null,
      shipTo: null,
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
      locationId: carrier,
      shipFrom: null,
      shipTo: null,
    }),
  });

  return rows;
}

function makePoShipToPlantRows(
  poGroup: PoGroup,
  species: PoSpeciesSummary,
  headers: Record<string, number>,
): GeneratedEventRow[] {
  const referenceRow = poGroup.memberRows[0]?.row;
  if (!referenceRow) {
    return [];
  }

  const eventDate = getEventDate(referenceRow, headers, PO_SHIP_TO_PLANT_DEFINITION.dateField);
  if (eventDate === null) {
    return [];
  }

  const eventId = formatEventId(poGroup.poNumber, "ShipPlant", 1);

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
        quantity: species.totalQuantity,
        productInstanceType: null,
        po: poGroup.poNumber,
        locationId: null,
        shipFrom: poGroup.carrierName,
        shipTo: CONSIGNEE_SHIP_TO[poGroup.consignee],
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
  ];
}

function hasSupplierHeaderRow(sheetRows: CellValue[][]): boolean {
  try {
    getSupplierHeaderRowIndex(sheetRows);
    return true;
  } catch {
    return false;
  }
}

function getSupplierHeaderRowIndex(sheetRows: CellValue[][]): number {
  const candidateIndexes = [
    SUPPLIER_HEADER_ROW_INDEX,
    SUPPLIER_HEADER_ROW_INDEX - 1,
    SUPPLIER_HEADER_ROW_INDEX + 1,
    SUPPLIER_HEADER_ROW_INDEX - 2,
    SUPPLIER_HEADER_ROW_INDEX + 2,
  ];

  for (const rowIndex of candidateIndexes) {
    if (rowIndex < 0 || rowIndex >= sheetRows.length) {
      continue;
    }

    const headers = buildHeaderIndex(sheetRows[rowIndex] ?? []);
    if (REQUIRED_SUPPLIER_HEADERS.every((field) => field in headers)) {
      return rowIndex;
    }
  }

  throw new Error("The uploaded workbook does not contain a supplier header row on row 6.");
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

function toQuantity(value: CellValue): number | null {
  if (value === null || value === undefined || value === "") {
    return null;
  }

  const quantity = Number(String(value).trim());
  if (!Number.isFinite(quantity) || quantity === 0) {
    return null;
  }

  return quantity;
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
