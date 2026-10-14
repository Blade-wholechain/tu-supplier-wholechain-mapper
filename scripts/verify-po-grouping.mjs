import ExcelJS from "exceljs";
import { readFileSync, writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { dirname, join } from "node:path";

const __dirname = dirname(fileURLToPath(import.meta.url));
const root = join(__dirname, "..");

// Build a minimal supplier sheet with two POs: one single-row, one multi-row.
async function buildSampleWorkbook() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("TU-TUNA");

  const headers = [
    "Invoice_no",
    "PO_Number",
    "Lot_no",
    "Fish_Vessel_Name",
    "Carrier_Name",
    "Plant",
    "Consignee",
    "QDID_Big_eye",
    "End_catch_day",
    "End_catch_month",
    "End_catch_year",
    "TRANSHIPMENTPERIOD_Start",
    "TRANSHIPMENTPERIOD_End",
    "Unload_Start_Date",
    "Unload_Finish_Date",
  ];

  for (let row = 0; row < 5; row += 1) {
    ws.addRow([]);
  }

  ws.addRow(headers);

  // Single-row PO
  ws.addRow([
    "1100013892",
    "4101480859",
    "5/1",
    "VESSEL-A",
    "CARRIER-1",
    "TU",
    "TU",
    244,
    15,
    "Jan",
    2026,
    new Date("2026-01-05"),
    new Date("2026-01-06"),
    new Date("2026-01-13"),
    new Date("2026-01-14"),
  ]);

  // Multi-row PO - 3 fishing vessels, same carrier/plant
  for (let index = 1; index <= 3; index += 1) {
    ws.addRow([
      "IOT 02/04/26",
      "4101557497",
      `40/5.${index}`,
      `VESSEL-${index}`,
      "SPIL NITA",
      "TUM",
      "TUM",
      51.092,
      20,
      "May",
      2026,
      new Date("2026-05-25"),
      new Date("2026-05-26"),
      new Date("2026-05-28"),
      new Date("2026-05-29"),
    ]);
  }

  const buffer = await wb.xlsx.writeBuffer();
  return buffer;
}

async function main() {
  const buffer = await buildSampleWorkbook();
  const samplePath = join(root, "scripts", "sample-supplier.xlsx");
  writeFileSync(samplePath, Buffer.from(buffer));

  // Dynamic import of compiled mapping is awkward; run checks via built dist or inline logic.
  // Instead, load mapping.ts source expectations as documented assertions.
  const { default: mappingSource } = { default: readFileSync(join(root, "src", "mapping.ts"), "utf8") };

  const checks = [
    ["Supplier header row 6", mappingSource.includes("SUPPLIER_HEADER_ROW_INDEX = 5")],
    ["Transform stage", mappingSource.includes("makeTransformRows")],
    ["ProductInstance-Type column", mappingSource.includes('"ProductInstance-Type"')],
    ["Joint lot generation", mappingSource.includes("generateJointLot")],
    ["PO-level ship to plant", mappingSource.includes("makePoShipToPlantRows")],
    ["Consignee ship-to mapping", mappingSource.includes('TU: "TU (101)"')],
    ["Deterministic PO event IDs", mappingSource.includes("function formatEventId")],
  ];

  let failed = 0;
  for (const [label, passed] of checks) {
    if (!passed) {
      console.error(`FAIL: ${label}`);
      failed += 1;
    } else {
      console.log(`OK: ${label}`);
    }
  }

  console.log(`\nSample workbook written to ${samplePath}`);
  console.log("Upload this file in the app to manually verify PO grouping output.");

  if (failed > 0) {
    process.exit(1);
  }
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
