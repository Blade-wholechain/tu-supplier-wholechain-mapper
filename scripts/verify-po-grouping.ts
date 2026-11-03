import { readFileSync } from "node:fs";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { convertSupplierWorkbook, CONSIGNEE_SHIP_TO, OUTPUT_COLUMNS } from "../src/mapping.ts";

const __dirname = dirname(fileURLToPath(import.meta.url));

async function main() {
  const samplePath = join(__dirname, "sample-supplier.xlsx");
  const buffer = readFileSync(samplePath);
  const file = new File([buffer], "sample-supplier.xlsx", {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });

  const faoFile = new File(["fao-zone,latitude,longitude\n"], "fao-zone-reference.csv", {
    type: "text/csv",
  });
  const bundle = await convertSupplierWorkbook(file, faoFile);
  const tuResult = bundle.outputs.TU;
  const tumResult = bundle.outputs.TUM;
  if (!tuResult || !tumResult) {
    throw new Error(
      `Expected both TU and TUM outputs, got TU=${Boolean(tuResult)} TUM=${Boolean(tumResult)}`,
    );
  }

  const dataRows = [...tuResult.rows.slice(1), ...tumResult.rows.slice(1)];

  const byStep = new Map<string, number>();
  const transformInputs = dataRows.filter(
    (row) => row[1] === "Transform" && row[OUTPUT_COLUMNS.indexOf("ProductInstance-Type")] === "input",
  );
  const transformOutputs = dataRows.filter(
    (row) => row[1] === "Transform" && row[OUTPUT_COLUMNS.indexOf("ProductInstance-Type")] === "output",
  );
  const landingShips = dataRows.filter(
    (row) => row[OUTPUT_COLUMNS.indexOf("SupplyChainStep")] === "Shipping to landing",
  );
  const landingReceives = dataRows.filter(
    (row) => row[OUTPUT_COLUMNS.indexOf("SupplyChainStep")] === "Receiving at landing",
  );

  for (const row of dataRows) {
    const step = String(row[0] ?? "");
    byStep.set(step, (byStep.get(step) ?? 0) + 1);
  }

  console.log("Output rows:", dataRows.length);
  console.log("Steps:", Object.fromEntries(byStep));
  console.log("Transform inputs:", transformInputs.length);
  console.log("Transform outputs:", transformOutputs.length);
  console.log("PO-level landing ships:", landingShips.length);

  // Single-row PO: 1 transform input + 1 output; multi-row PO: 3 inputs + 1 output
  if (transformInputs.length !== 4) {
    throw new Error(`Expected 4 transform input rows, got ${transformInputs.length}`);
  }
  if (transformOutputs.length !== 2) {
    throw new Error(`Expected 2 transform output rows, got ${transformOutputs.length}`);
  }
  if (landingShips.length !== 2) {
    throw new Error(`Expected 2 PO-level landing ship rows, got ${landingShips.length}`);
  }
  if (landingReceives.length !== 0) {
    throw new Error(`Expected no receive-at-plant rows, got ${landingReceives.length}`);
  }

  const lotIndex = OUTPUT_COLUMNS.indexOf("ProductInstance-LotSerial");
  const multiPoOutput = transformOutputs.find((row) =>
    String(row[lotIndex] ?? "").includes("40/5.1"),
  );
  const jointLot = String(multiPoOutput?.[lotIndex] ?? "");
  if (
    jointLot !==
    "4101557497 - (4101557497 - 40/5.1)/(4101557497 - 40/5.2)/(4101557497 - 40/5.3)"
  ) {
    throw new Error(`Unexpected joint lot format: ${jointLot}`);
  }

  const catchingRows = dataRows.filter(
    (row) => row[OUTPUT_COLUMNS.indexOf("SupplyChainStep")] === "Catching",
  );
  const prefixedVesselLot = catchingRows.find((row) => String(row[lotIndex] ?? "").includes("40/5.1"));
  if (String(prefixedVesselLot?.[lotIndex] ?? "") !== "4101557497 - 40/5.1") {
    throw new Error(
      `Expected PO-prefixed vessel lot "4101557497 - 40/5.1", got ${String(prefixedVesselLot?.[lotIndex] ?? "")}`,
    );
  }

  const tuShips = tuResult.rows.slice(1).filter(
    (row) => row[OUTPUT_COLUMNS.indexOf("SupplyChainStep")] === "Shipping to landing",
  );
  const tumShips = tumResult.rows.slice(1).filter(
    (row) => row[OUTPUT_COLUMNS.indexOf("SupplyChainStep")] === "Shipping to landing",
  );
  if (tuShips.some((row) => row[OUTPUT_COLUMNS.indexOf("ShipToLocation-Id")] !== CONSIGNEE_SHIP_TO.TU)) {
    throw new Error(`TU landing ship-to should be ${CONSIGNEE_SHIP_TO.TU}`);
  }
  if (tumShips.some((row) => row[OUTPUT_COLUMNS.indexOf("ShipToLocation-Id")] !== CONSIGNEE_SHIP_TO.TUM)) {
    throw new Error(`TUM landing ship-to should be ${CONSIGNEE_SHIP_TO.TUM}`);
  }

  const idColumnIndex = OUTPUT_COLUMNS.indexOf("Id");
  const typeColumnIndex = OUTPUT_COLUMNS.indexOf("Type");
  const stepColumnIndex = OUTPUT_COLUMNS.indexOf("SupplyChainStep");
  const rowsByEventId = new Map<string, typeof dataRows>();

  for (const row of dataRows) {
    const eventId = String(row[idColumnIndex] ?? "");
    rowsByEventId.set(eventId, [...(rowsByEventId.get(eventId) ?? []), row]);
  }

  for (const [eventId, groupedRows] of rowsByEventId) {
    if (groupedRows.length === 1) {
      continue;
    }

    const steps = new Set(groupedRows.map((row) => String(row[stepColumnIndex] ?? "")));
    const eventTypes = new Set(groupedRows.map((row) => String(row[typeColumnIndex] ?? "")));

    if (steps.size !== 1 || eventTypes.size !== 1) {
      throw new Error(
        `Event ID ${eventId} is reused across unrelated rows: steps=${[...steps].join(", ")}, types=${[...eventTypes].join(", ")}`,
      );
    }
  }

  const vesselRows = dataRows.filter((row) =>
    ["Catching", "Shipping to transhipment", "Receiving at transhipment"].includes(
      String(row[stepColumnIndex] ?? ""),
    ),
  );
  const transformRows = dataRows.filter((row) => String(row[typeColumnIndex]) === "Transform");
  const landingRows = dataRows.filter(
    (row) => String(row[stepColumnIndex] ?? "") === "Shipping to landing",
  );

  const uniqueVesselIds = new Set(vesselRows.map((row) => String(row[idColumnIndex] ?? ""))).size;
  const uniqueTransformIds = new Set(transformRows.map((row) => String(row[idColumnIndex] ?? ""))).size;
  const uniqueLandingIds = new Set(landingRows.map((row) => String(row[idColumnIndex] ?? ""))).size;

  // Sample workbook: 4 vessel source rows, 2 POs with 1 species each, ship-to-plant only.
  if (uniqueVesselIds !== 12) {
    throw new Error(`Expected 12 unique vessel event IDs, got ${uniqueVesselIds}`);
  }
  if (uniqueTransformIds !== 2) {
    throw new Error(`Expected 2 unique transform event IDs, got ${uniqueTransformIds}`);
  }
  if (uniqueLandingIds !== 2) {
    throw new Error(`Expected 2 unique ship-to-plant event IDs, got ${uniqueLandingIds}`);
  }
  if (rowsByEventId.size !== 16) {
    throw new Error(`Expected 16 total unique event IDs, got ${rowsByEventId.size}`);
  }

  const landingShipIds = new Set(
    landingShips.map((row) => String(row[idColumnIndex] ?? "")),
  );
  if (landingShipIds.size !== 2) {
    throw new Error(`Expected 2 unique landing ship IDs (one per PO), got ${landingShipIds.size}`);
  }

  const expectedIds = [
    "4101480859 - Com1",
    "4101480859 - ShipTranship1",
    "4101480859 - RecTranship1",
    "4101480859 - Transform1",
    "4101480859 - ShipPlant1",
    "4101557497 - Com1",
    "4101557497 - Com3",
    "4101557497 - ShipTranship2",
    "4101557497 - RecTranship3",
    "4101557497 - Transform1",
    "4101557497 - ShipPlant1",
  ];
  for (const expectedId of expectedIds) {
    if (!rowsByEventId.has(expectedId)) {
      throw new Error(`Missing expected event ID ${expectedId}`);
    }
  }

  console.log("\nAll integration checks passed.");
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
