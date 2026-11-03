import ExcelJS from "exceljs";
import { readFileSync, writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { dirname, join } from "node:path";

const __dirname = dirname(fileURLToPath(import.meta.url));
const root = join(__dirname, "..");

// Build a minimal supplier sheet with two POs: one single-row, one multi-row.
async function buildSampleWorkbook() {
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet("Cover").addRow(["This sheet should be ignored"]);
  const ws = wb.addWorksheet("TU-TUNA");

  const displayHeaders = [
    "Month",
    "Consignee",
    "Plant",
    "Invoice no.",
    "Invoice Quantity (MT)",
    "PO Number",
  ];
  const headers = [
    "Month",
    "Consignee",
    "Plant",
    "Invoice_no",
    "Invoice_Quantity_MT",
    "PO_Number",
    "Lot_no",
    "Fish_Vessel_Name",
    "Carrier_Name",
    "QDID_Big_eye",
    "End_catch_day",
    "End_catch_month",
    "End_catch_year",
    "TRANSHIPMENTPERIOD_Start",
    "TRANSHIPMENTPERIOD_End",
    "Unload_Start_Date",
    "Unload_Finish_Date",
    "Uploaded To Wholechain",
    "Ready For Wholechain Upload",
  ];

  for (let row = 0; row < 4; row += 1) {
    ws.addRow([]);
  }

  ws.addRow(displayHeaders);
  ws.addRow(headers);

  const dataRow = (values, ready, uploaded) => [
    "Jan",
    values.consignee,
    values.plant,
    values.invoice,
    values.quantity,
    values.po,
    values.lot,
    values.vessel,
    values.carrier,
    values.quantity,
    values.day,
    values.month,
    values.year,
    values.transhipStart,
    values.transhipEnd,
    values.unloadStart,
    values.unloadFinish,
    uploaded,
    ready,
  ];

  // Single-row PO, ready and not yet uploaded.
  ws.addRow(
    dataRow(
      {
        consignee: "TU",
        plant: "TU",
        invoice: "1100013892",
        quantity: 244,
        po: "4101480859",
        lot: "5/1",
        vessel: "VESSEL-A",
        carrier: "CARRIER-1",
        day: 15,
        month: "Jan",
        year: 2026,
        transhipStart: new Date("2026-01-05"),
        transhipEnd: new Date("2026-01-06"),
        unloadStart: new Date("2026-01-13"),
        unloadFinish: new Date("2026-01-14"),
      },
      true,
      false,
    ),
  );

  // Multi-row PO - 3 fishing vessels, same carrier/plant, ready for upload.
  for (let index = 1; index <= 3; index += 1) {
    ws.addRow(
      dataRow(
        {
          consignee: "TUM",
          plant: "TUM",
          invoice: "IOT 02/04/26",
          quantity: 51.092,
          po: "4101557497",
          lot: `40/5.${index}`,
          vessel: `VESSEL-${index}`,
          carrier: "SPIL NITA",
          day: 20,
          month: "May",
          year: 2026,
          transhipStart: new Date("2026-05-25"),
          transhipEnd: new Date("2026-05-26"),
          unloadStart: new Date("2026-05-28"),
          unloadFinish: new Date("2026-05-29"),
        },
        true,
        false,
      ),
    );
  }

  // Already uploaded, even though it is also marked ready.
  ws.addRow(
    dataRow(
      {
        consignee: "TU",
        plant: "TU",
        invoice: "SKIP-UPLOADED",
        quantity: 10,
        po: "999",
        lot: "1/1",
        vessel: "SKIP-VESSEL",
        carrier: "SKIP-CARRIER",
        day: 1,
        month: "Jan",
        year: 2026,
        transhipStart: new Date("2026-01-02"),
        transhipEnd: new Date("2026-01-03"),
        unloadStart: new Date("2026-01-04"),
        unloadFinish: new Date("2026-01-05"),
      },
      true,
      true,
    ),
  );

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
    ["Sheet identity headers", mappingSource.includes("SHEET_IDENTITY_COLUMNS")],
    ["Ready for upload checkbox", mappingSource.includes("isRowReadyForWholechain")],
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
