import ExcelJS from "exceljs";
import { CONSIGNEE_SHIP_TO, OUTPUT_COLUMNS, convertSupplierWorkbook } from "../src/mapping.ts";

function supplierRow(options: {
  consignee: "TU" | "TUM" | "ITAIL";
  po: string;
  invoice: string;
  ready: boolean;
  uploaded: boolean;
}): Array<string | number | boolean | Date> {
  return [
    "Jan",
    options.consignee,
    options.consignee,
    options.invoice,
    12,
    options.po,
    "5/1",
    "VESSEL-A",
    "CARRIER-1",
    12,
    15,
    "Jan",
    2026,
    new Date("2026-01-05"),
    new Date("2026-01-06"),
    new Date("2026-01-13"),
    options.uploaded,
    options.ready,
  ];
}

async function buildWorkbook(): Promise<ExcelJS.Workbook> {
  const workbook = new ExcelJS.Workbook();
  const decoy = workbook.addWorksheet("Notes");
  decoy.addRow(["Month", "Notes"]);
  decoy.addRow(["Jan", "Ignore this sheet"]);

  const sheet = workbook.addWorksheet("Supplier");
  sheet.addRow(["Title"]);
  sheet.addRow([
    "Month",
    "Consignee",
    "Plant",
    "Invoice no.",
    "Invoice Quantity (MT)",
    "PO Number",
    "",
    "",
    "",
    "",
    "",
    "",
    "",
    "",
    "",
    "",
    "Uploaded To Wholechain",
    "Ready For Wholechain Upload",
  ]);
  sheet.addRow([
    "Month",
    "Consignee",
    "Plant",
    "Invoice_no",
    "Invoice_Quantity_MT",
    "PO_Number",
    "Lot_no",
    "Fish_Vessel_Name",
    "Carrier_Name",
    "QDID_skipjack",
    "End_catch_day",
    "End_catch_month",
    "End_catch_year",
    "TRANSHIPMENTPERIOD_Start",
    "TRANSHIPMENTPERIOD_End",
    "Unload_Start_Date",
  ]);
  sheet.addRow(supplierRow({ consignee: "TU", po: "PO-READY", invoice: "INV-1", ready: true, uploaded: false }));
  sheet.addRow(supplierRow({ consignee: "TU", po: "PO-BOTH", invoice: "INV-2", ready: true, uploaded: true }));
  sheet.addRow(supplierRow({ consignee: "TUM", po: "PO-UPLOADED", invoice: "INV-3", ready: false, uploaded: true }));
  sheet.addRow(supplierRow({ consignee: "TUM", po: "PO-NEITHER", invoice: "INV-4", ready: false, uploaded: false }));
  sheet.addRow(supplierRow({ consignee: "TUM", po: "PO-READY-2", invoice: "INV-5", ready: true, uploaded: false }));
  sheet.addRow(supplierRow({ consignee: "ITAIL", po: "PO-ITAIL", invoice: "INV-6", ready: true, uploaded: false }));
  return workbook;
}

const workbook = await buildWorkbook();
const buffer = await workbook.xlsx.writeBuffer();
const file = new File([buffer], "supplier.xlsx");
const faoFile = new File(["fao-zone,latitude,longitude\n"], "fao-zone-reference.csv", {
  type: "text/csv",
});
const result = await convertSupplierWorkbook(file, faoFile);

const invoices = Object.values(result.outputs)
  .flatMap((output) => output?.rows.slice(1).map((row) => String(row[5])) ?? []);

const failures: string[] = [];
if (result.sourceRows !== 3) {
  failures.push(`expected 3 source rows, got ${result.sourceRows}`);
}
if (result.skippedRows !== 3) {
  failures.push(`expected 3 skipped rows, got ${result.skippedRows}`);
}
if (!invoices.includes("INV-1") || !invoices.includes("INV-5") || !invoices.includes("INV-6")) {
  failures.push(`missing ready invoices in ${invoices.join(", ")}`);
}
const itailShips = result.outputs.ITAIL?.rows.filter(
  (row) => row[OUTPUT_COLUMNS.indexOf("SupplyChainStep")] === "Shipping to landing",
);
if (!itailShips || itailShips.length === 0) {
  failures.push("ITAIL consignee did not produce a landing shipment");
} else if (
  itailShips.some((row) => row[OUTPUT_COLUMNS.indexOf("ShipToLocation-Id")] !== CONSIGNEE_SHIP_TO.ITAIL)
) {
  failures.push(`ITAIL landing ship-to should be ${CONSIGNEE_SHIP_TO.ITAIL}`);
}
if (invoices.some((invoice) => ["INV-2", "INV-3", "INV-4"].includes(invoice))) {
  failures.push(`processed a skipped invoice: ${invoices.join(", ")}`);
}

if (failures.length > 0) {
  console.error(failures.join("\n"));
  process.exit(1);
}

console.log(
  `OK: processed ${result.sourceRows} rows, skipped ${result.skippedRows}, output rows ${result.outputRows}`,
);

const row6Workbook = new ExcelJS.Workbook();
const row6Sheet = row6Workbook.addWorksheet("Supplier");
row6Sheet.addRow(["Title"]);
row6Sheet.addRow([]);
row6Sheet.addRow([
  "Month",
  "Consignee",
  "Plant",
  "Invoice no.",
  "Invoice Quantity (MT)",
  "PO Number",
  "",
  "",
  "",
  "",
  "",
  "",
  "",
  "",
  "",
  "",
  "Uploaded To Wholechain",
  "Ready For Wholechain Upload",
]);
row6Sheet.addRow([
  "Month",
  "Consignee",
  "Plant",
  "Invoice label",
  "Quantity label",
  "PO Number",
]);
row6Sheet.addRow(["subheader"]);
row6Sheet.addRow([
  "Month",
  "Consignee",
  "Plant",
  "Invoice_no",
  "Invoice_Quantity_MT",
  "PO_Number",
  "Lot_no",
  "Fish_Vessel_Name",
  "Carrier_Name",
  "QDID_skipjack",
  "End_catch_day",
  "End_catch_month",
  "End_catch_year",
  "TRANSHIPMENTPERIOD_Start",
  "TRANSHIPMENTPERIOD_End",
  "Unload_Start_Date",
]);
row6Sheet.addRow(supplierRow({ consignee: "TU", po: "PO-ROW6", invoice: "INV-ROW6", ready: true, uploaded: false }));

const row6Buffer = await row6Workbook.xlsx.writeBuffer();
const row6File = new File([row6Buffer], "row6-supplier.xlsx");
const row6Result = await convertSupplierWorkbook(row6File, faoFile);
const row6Invoices = Object.values(row6Result.outputs).flatMap(
  (output) => output?.rows.slice(1).map((row) => String(row[5])) ?? [],
);
if (!row6Invoices.includes("INV-ROW6")) {
  console.error(`Row 6 header was not used. Invoices: ${row6Invoices.join(", ")}`);
  process.exit(1);
}
console.log("OK: technical columns were read from row 6");
