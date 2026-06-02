import ExcelJS from "exceljs";

export const OUTPUT_FILE_NAME = "TU Supplier to Wholechain generated.xlsx";
export const OUTPUT_SHEET_NAME = "TU Supplier to Wholechain event";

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
  "PurchaseOrder",
  "Location-Id",
  "ShipFromLocation-Id",
  "ShipToLocation-Id",
] as const;

const SPECIES_QUANTITY_COLUMNS: Record<string, string> = {
  QDID_skipjack: "Skipjack",
  QDID_Yellowfin: "Yellowfin",
  QDID_Big_eye: "Big Eye",
  QDID_ALB: "ALB",
};

const EVENT_TIME_ZONE = "+7:00";
const LANDING_PORT_ID = "BANGKOK PORT";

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

type EventDefinition = {
  step: string;
  eventType: string;
  dateField: string;
  eventTime: string;
  locationField?: string;
  shipFromField?: string;
  shipToField?: string;
  hardcodedShipTo?: string;
  idAlias?: string;
};

export type ConversionResult = {
  workbook: ExcelJS.Workbook;
  rows: CellValue[][];
  outputFileName: string;
  sourceRows: number;
  outputRows: number;
};

const EVENT_DEFINITIONS: EventDefinition[] = [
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
  {
    step: "Shipping to landing",
    eventType: "Ship",
    dateField: "Unload_Start_Date",
    eventTime: "17:00:00",
    shipFromField: "Carrier_Name",
    hardcodedShipTo: LANDING_PORT_ID,
    idAlias: "landing_movement",
  },
  {
    step: "Receiving at landing",
    eventType: "Receive",
    dateField: "Unload_Finish_Date",
    eventTime: "18:00:00",
    shipFromField: "Carrier_Name",
    hardcodedShipTo: LANDING_PORT_ID,
    idAlias: "landing_movement",
  },
];

class EventIdAllocator {
  private nextId = 1;
  private ids = new Map<string, number>();

  getId(key: unknown[]): number {
    const stableKey = JSON.stringify(key);
    const existingId = this.ids.get(stableKey);
    if (existingId) {
      return existingId;
    }

    const id = this.nextId;
    this.ids.set(stableKey, id);
    this.nextId += 1;
    return id;
  }
}

export async function convertSupplierWorkbook(file: File): Promise<ConversionResult> {
  const arrayBuffer = await file.arrayBuffer();
  const inputWorkbook = new ExcelJS.Workbook();
  await inputWorkbook.xlsx.load(arrayBuffer);

  const worksheet = inputWorkbook.worksheets[0];
  if (!worksheet) {
    throw new Error("The uploaded workbook does not contain any sheets.");
  }

  const sheetRows = worksheetToRows(worksheet);
  const { rows, sourceRows } = generateEvents(sheetRows);
  const outputWorkbook = buildOutputWorkbook(rows);

  return {
    workbook: outputWorkbook,
    rows,
    outputFileName: OUTPUT_FILE_NAME,
    sourceRows,
    outputRows: rows.length - 1,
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
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
}

function worksheetToRows(worksheet: ExcelJS.Worksheet): CellValue[][] {
  const rows: CellValue[][] = [];
  const rowCount = worksheet.rowCount;
  const columnCount = worksheet.columnCount;

  for (let rowNumber = 1; rowNumber <= rowCount; rowNumber += 1) {
    const row = worksheet.getRow(rowNumber);
    const values: CellValue[] = [];

    for (let columnNumber = 1; columnNumber <= columnCount; columnNumber += 1) {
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

function generateEvents(sheetRows: CellValue[][]): { rows: CellValue[][]; sourceRows: number } {
  const headerRowIndex = findHeaderRow(sheetRows, [
    "Invoice_no",
    "PO_Number",
    "Lot_no",
    "Fish_Vessel_Name",
  ]);
  const headers = buildHeaderIndex(sheetRows[headerRowIndex] ?? []);

  const required = ["Invoice_no", "PO_Number", "Lot_no", "Fish_Vessel_Name", "Carrier_Name"];
  const missing = required.filter((field) => !(field in headers));
  if (missing.length > 0) {
    throw new Error(`Missing required supplier-sheet columns: ${missing.join(", ")}`);
  }

  const sourceRows = sheetRows
    .slice(headerRowIndex + 1)
    .map((row, offset) => ({
      excelRowNumber: headerRowIndex + offset + 2,
      row,
    }))
    .filter(({ row }) => row.some((value) => value !== null && value !== undefined && value !== ""));

  const idAllocator = new EventIdAllocator();
  const outputRows: CellValue[][] = [[...OUTPUT_COLUMNS]];

  // Stage-major output matches the hand-built mapping and the Python script.
  for (const eventDef of EVENT_DEFINITIONS) {
    for (const { excelRowNumber, row } of sourceRows) {
      outputRows.push(
        ...makeRowsForEventDefinition(eventDef, row, headers, excelRowNumber, idAllocator),
      );
    }
  }

  return {
    rows: outputRows,
    sourceRows: sourceRows.length,
  };
}

function findHeaderRow(sheetRows: CellValue[][], requiredHeaders: string[]): number {
  const required = new Set(requiredHeaders);
  const rowLimit = Math.min(sheetRows.length, 30);

  for (let rowIndex = 0; rowIndex < rowLimit; rowIndex += 1) {
    const headers = new Set((sheetRows[rowIndex] ?? []).map((value) => normalizeHeader(value)));
    if ([...required].every((header) => headers.has(header))) {
      return rowIndex;
    }
  }

  throw new Error(
    `Could not find a header row containing required columns: ${[...required].sort().join(", ")}`,
  );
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
  return Object.entries(SPECIES_QUANTITY_COLUMNS).flatMap(([quantityField, productId]) => {
    const quantity = toQuantity(cellValue(row, headers, quantityField));
    return quantity === null ? [] : [{ productId, quantity }];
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

function makeRowsForEventDefinition(
  eventDef: EventDefinition,
  sourceRow: CellValue[],
  headers: Record<string, number>,
  sourceRowNumber: number,
  idAllocator: EventIdAllocator,
): CellValue[][] {
  const productLines = extractProductLines(sourceRow, headers);
  if (productLines.length === 0) {
    return [];
  }

  const eventDate = getEventDate(sourceRow, headers, eventDef.dateField);
  if (eventDate === null) {
    return [];
  }

  const invoice = cellValue(sourceRow, headers, "Invoice_no");
  const lot = cellValue(sourceRow, headers, "Lot_no");
  const po = cellValue(sourceRow, headers, "PO_Number");
  const eventId = idAllocator.getId(eventKey(eventDef, sourceRow, headers, sourceRowNumber));
  const eventTime = formatEventTime(eventDate, eventDef.eventTime);
  const locationId = eventDef.locationField
    ? cellValue(sourceRow, headers, eventDef.locationField)
    : null;
  const shipFrom = eventDef.shipFromField
    ? cellValue(sourceRow, headers, eventDef.shipFromField)
    : null;
  const shipTo =
    eventDef.hardcodedShipTo ??
    (eventDef.shipToField ? cellValue(sourceRow, headers, eventDef.shipToField) : null);

  return productLines.map((product) => [
    eventDef.step,
    eventDef.eventType,
    eventTime,
    EVENT_TIME_ZONE,
    eventId,
    invoice,
    lot,
    product.productId,
    Number.isInteger(product.quantity) ? product.quantity : Number(product.quantity),
    po,
    locationId,
    shipFrom,
    shipTo,
  ]);
}

function eventKey(
  eventDef: EventDefinition,
  row: CellValue[],
  headers: Record<string, number>,
  sourceRowNumber: number,
): unknown[] {
  const alias = eventDef.idAlias ?? eventDef.step;
  const invoice = cellValue(row, headers, "Invoice_no");
  const lot = cellValue(row, headers, "Lot_no");
  const po = cellValue(row, headers, "PO_Number");
  const vessel = cellValue(row, headers, "Fish_Vessel_Name");
  const carrier = cellValue(row, headers, "Carrier_Name");

  let eventDate: SimpleDate | null;
  if (alias === "transhipment_movement") {
    eventDate = getEventDate(row, headers, "TRANSHIPMENTPERIOD_Start");
  } else if (alias === "landing_movement") {
    eventDate = getEventDate(row, headers, "Unload_Start_Date");
  } else {
    eventDate = getEventDate(row, headers, eventDef.dateField);
  }

  return [
    alias,
    eventDate ? formatDate(eventDate) : null,
    String(invoice ?? ""),
    String(po ?? ""),
    String(lot ?? ""),
    String(vessel ?? ""),
    String(carrier ?? ""),
    sourceRowNumber,
  ];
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
    parseDateWithOrder(text, "dmy", "-")
  );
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
