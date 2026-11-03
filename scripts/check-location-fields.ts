import ExcelJS from "exceljs";
import { writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import {
  CONSIGNEE_SHIP_TO,
  OUTPUT_COLUMNS,
  convertSupplierWorkbook,
  faoZoneTemplateCsv,
  type ConversionBundle,
} from "../src/mapping.ts";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");

const HEADERS = [
  "Month",
  "Consignee",
  "Plant",
  "Invoice_no",
  "Invoice_Quantity_MT",
  "PO_Number",
  "Lot_no",
  "Fish_Vessel_Name",
  "FV_IMO_no",
  "Carrier_Name",
  "Carrier_IMO_no",
  "QDID_skipjack",
  "End_catch_day",
  "End_catch_month",
  "End_catch_year",
  "TRANSHIPMENTPERIOD_Start",
  "TRANSHIPMENTPERIOD_End",
  "Unload_Start_Date",
  "Name_of_Supplier",
  "HA_FAOZone_no",
  "HA_Catching_area",
  "Fish_Vessel_Origin_by_fishing_vessel_flag",
  "FV_Registration_no",
  "Catch_Method",
  "Start_catch_day",
  "Start_catch_month",
  "Start_catch_year",
  "COORDINATES_AT_SEA_TRANSHIPMENT",
  "OriginLdPort_TRANSAREA",
  "Uploaded To Wholechain",
  "Ready For Wholechain Upload",
] as const;

type SupplierInput = {
  consignee: "TU" | "TUM";
  po: string;
  invoice: string;
  lot: string;
  vessel: string;
  imo?: string | number;
  carrier: string;
  carrierImo?: string | number;
  supplier: string;
  faoZone: string | number;
  catchArea?: string;
  flag?: string;
  registration?: string;
  gearType?: string;
  coordinates: string;
  port?: string;
  quantity?: number;
};

const FAO_CSV = ["fao-zone,latitude,longitude", "71,-5.0000,140.0000", "77,-8.0000,150.0000"].join(
  "\n",
);

function supplierRow(input: SupplierInput): Array<string | number | boolean | Date> {
  return [
    "Jan",
    input.consignee,
    input.consignee,
    input.invoice,
    input.quantity ?? 50,
    input.po,
    input.lot,
    input.vessel,
    input.imo === undefined ? 9634919 : input.imo,
    input.carrier,
    input.carrierImo === undefined ? 8807430 : input.carrierImo,
    input.quantity ?? 50,
    15,
    "Jan",
    2026,
    new Date("2026-02-01"),
    new Date("2026-02-02"),
    new Date("2026-02-10"),
    input.supplier,
    input.faoZone,
    input.catchArea ?? "",
    input.flag ?? "",
    input.registration ?? "",
    input.gearType ?? "",
    1,
    "Jan",
    2026,
    input.coordinates,
    input.port ?? "",
    false,
    true,
  ];
}

async function buildSupplierWorkbook(
  rows: SupplierInput[],
): Promise<ExcelJS.Workbook> {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Supplier");
  sheet.addRow([...HEADERS]);
  for (const row of rows) {
    sheet.addRow(supplierRow(row));
  }
  return workbook;
}

type OutputRow = readonly (string | number | boolean | Date | null | undefined)[];

function value(row: OutputRow, column: (typeof OUTPUT_COLUMNS)[number]) {
  const found = row[OUTPUT_COLUMNS.indexOf(column)];
  return found === null || found === undefined ? "" : String(found);
}

function rowsFor(bundle: ConversionBundle, invoice: string, step: string): OutputRow[] {
  return Object.values(bundle.outputs).flatMap(
    (output) =>
      output?.rows.slice(1).filter((row) => value(row, "InvoiceNumber") === invoice && value(row, "SupplyChainStep") === step) ??
      [],
  );
}

function assertEqual(actual: string, expected: string, label: string, failures: string[]) {
  if (actual !== expected) {
    failures.push(`${label}: expected "${expected}", got "${actual}"`);
  }
}

function assertBlank(row: OutputRow, columns: readonly (typeof OUTPUT_COLUMNS)[number][], label: string, failures: string[]) {
  for (const column of columns) {
    assertEqual(value(row, column), "", `${label} ${column}`, failures);
  }
}

const LOCATION_COLUMNS = [
  "location-name",
  "location-tradepartnerconnectiontype",
  "location-tradepartnerid",
  "location-tradepartnername",
  "location-latitude",
  "location-longitude",
] as const;

const SHIP_FROM_COLUMNS = [
  "shipfromlocation-latitude",
  "shipfromlocation-longitude",
  "shipfromlocation-name",
  "shipfromlocation-tradepartnerid",
  "shipfromlocation-tradepartnername",
  "shipfromlocation-tradepartnerconnectiontype",
] as const;

const SHIP_TO_COLUMNS = [
  "shiptolocation-latitude",
  "shiptolocation-longitude",
  "shiptolocation-name",
  "shiptolocation-tradepartnerconnectiontype",
  "shiptolocation-tradepartnerid",
  "shiptolocation-tradepartnername",
] as const;

function assertFishingVessel(row: OutputRow, latitude: string, longitude: string, label: string, failures: string[]) {
  assertEqual(value(row, "shipfromlocation-name"), "FV Ocean Star", `${label} ship-from name`, failures);
  assertEqual(value(row, "shipfromlocation-tradepartnerid"), "FV-FV Ocean Star-9634919", `${label} ship-from partner id`, failures);
  assertEqual(value(row, "shipfromlocation-tradepartnername"), "FV Ocean Star", `${label} ship-from partner name`, failures);
  assertEqual(value(row, "shipfromlocation-tradepartnerconnectiontype"), "SUPPLIER", `${label} ship-from connection`, failures);
  assertEqual(value(row, "shipfromlocation-latitude"), latitude, `${label} ship-from latitude`, failures);
  assertEqual(value(row, "shipfromlocation-longitude"), longitude, `${label} ship-from longitude`, failures);
}

function assertCarrier(
  row: OutputRow,
  prefix: "shipfromlocation" | "shiptolocation",
  carrier: string,
  latitude: string,
  longitude: string,
  label: string,
  failures: string[],
) {
  const name = prefix === "shipfromlocation" ? "shipfromlocation-name" : "shiptolocation-name";
  const partnerId = prefix === "shipfromlocation" ? "shipfromlocation-tradepartnerid" : "shiptolocation-tradepartnerid";
  const partnerName = prefix === "shipfromlocation" ? "shipfromlocation-tradepartnername" : "shiptolocation-tradepartnername";
  const connection =
    prefix === "shipfromlocation"
      ? "shipfromlocation-tradepartnerconnectiontype"
      : "shiptolocation-tradepartnerconnectiontype";
  const latitudeColumn = prefix === "shipfromlocation" ? "shipfromlocation-latitude" : "shiptolocation-latitude";
  const longitudeColumn = prefix === "shipfromlocation" ? "shipfromlocation-longitude" : "shiptolocation-longitude";
  assertEqual(value(row, name), carrier, `${label} name`, failures);
  assertEqual(value(row, partnerId), `CV-${carrier}-8807430`, `${label} partner id`, failures);
  assertEqual(value(row, partnerName), carrier, `${label} partner name`, failures);
  assertEqual(value(row, connection), "SUPPLIER", `${label} connection`, failures);
  assertEqual(value(row, latitudeColumn), latitude, `${label} latitude`, failures);
  assertEqual(value(row, longitudeColumn), longitude, `${label} longitude`, failures);
}

function rowsToCsv(rows: OutputRow[]): string {
  return rows
    .map((row) =>
      row
        .map((entry) => {
          if (entry === null || entry === undefined) {
            return "";
          }
          const text = entry instanceof Date ? entry.toISOString() : String(entry);
          return /[",\r\n]/.test(text) ? `"${text.replaceAll('"', '""')}"` : text;
        })
        .join(","),
    )
    .join("\r\n");
}

const cases: SupplierInput[] = [
  {
    consignee: "TU",
    po: "PO-FULL",
    invoice: "INV-FULL",
    lot: "1",
    vessel: "FV Ocean Star",
    imo: 9634919,
    carrier: "MV Pacific Carrier",
    supplier: "ABC Fisheries",
    faoZone: 71,
    catchArea: "WESTERN PACIFIC",
    flag: "Taiwan",
    registration: "CT4-1234",
    gearType: "POLE AND LINE",
    coordinates: "S14.32' W119.05'",
    port: "HONIARA,SOLOMON",
  },
  {
    consignee: "TU",
    po: "PO-NOFAO",
    invoice: "INV-NOFAO",
    lot: "2",
    vessel: "FV Missing Zone",
    carrier: "MV Pacific Carrier",
    supplier: "ABC Fisheries",
    faoZone: 99,
    coordinates: "S12.4500' E145.6700'",
  },
  {
    consignee: "TU",
    po: "PO-NOSEA",
    invoice: "INV-NOSEA",
    lot: "3",
    vessel: "FV Ocean Star",
    carrier: "MV Pacific Carrier",
    supplier: "ABC Fisheries",
    faoZone: "71",
    coordinates: "-",
    port: "HONIARA, SOLOMON",
  },
  {
    consignee: "TU",
    po: "PO-NONE",
    invoice: "INV-NONE",
    lot: "4",
    vessel: "FV Nowhere",
    carrier: "MV Pacific Carrier",
    supplier: "ABC Fisheries",
    faoZone: 99,
    coordinates: "",
    port: "SINGAPORE",
  },
  {
    consignee: "TU",
    po: "PO-MULTI",
    invoice: "INV-MULTI",
    lot: "5.1",
    vessel: "FV One",
    carrier: "MV Shared",
    supplier: "ABC Fisheries",
    faoZone: 71,
    coordinates: "S12.4500' E145.6700'",
  },
  {
    consignee: "TU",
    po: "PO-MULTI",
    invoice: "INV-MULTI",
    lot: "5.2",
    vessel: "FV Two",
    carrier: "MV Shared",
    supplier: "ABC Fisheries",
    faoZone: 77,
    coordinates: "S12.4500' E145.6700'",
  },
  {
    consignee: "TU",
    po: "PO-CARRIER-A",
    invoice: "INV-A",
    lot: "6",
    vessel: "FV Alpha",
    carrier: "MV Pacific Carrier",
    supplier: "ABC Fisheries",
    faoZone: 71,
    coordinates: "S12.4500' E145.6700'",
  },
  {
    consignee: "TUM",
    po: "PO-CARRIER-B",
    invoice: "INV-B",
    lot: "7",
    vessel: "FV Beta",
    carrier: "MV Atlantic Carrier",
    supplier: "ABC Fisheries",
    faoZone: 77,
    coordinates: "N1.2500' E103.8000'",
  },
  {
    consignee: "TU",
    po: "PO-DIFF",
    invoice: "INV-DIFF",
    lot: "8.1",
    vessel: "FV North",
    carrier: "MV Split",
    supplier: "ABC Fisheries",
    faoZone: 71,
    coordinates: "S12.4500' E145.6700'",
  },
  {
    consignee: "TU",
    po: "PO-DIFF",
    invoice: "INV-DIFF",
    lot: "8.2",
    vessel: "FV South",
    carrier: "MV Split",
    supplier: "ABC Fisheries",
    faoZone: 71,
    coordinates: "N3.0000' E100.0000'",
  },
  {
    consignee: "TU",
    po: "PO-BAD",
    invoice: "INV-BAD",
    lot: "9",
    vessel: "FV Unreadable",
    imo: "",
    carrier: "MV Pacific Carrier",
    carrierImo: "",
    supplier: "ABC Fisheries",
    faoZone: 71,
    coordinates: "near Honiara",
  },
  {
    consignee: "TU",
    po: "PO-AMP",
    invoice: "INV-AMP",
    lot: "10",
    vessel: "FV Amp",
    carrier: "MV Amp Carrier",
    supplier: "ABC Fisheries",
    faoZone: 71,
    coordinates: "35.01S & 38.41E",
  },
  {
    consignee: "TU",
    po: "PO-SLASH",
    invoice: "INV-SLASH",
    lot: "11",
    vessel: "FV Slash",
    carrier: "MV Slash Carrier",
    supplier: "ABC Fisheries",
    faoZone: 71,
    coordinates: "20.11'S / 067.19'E",
  },
  {
    consignee: "TU",
    po: "PO-PICK",
    invoice: "INV-PICK",
    lot: "12",
    vessel: "FV Pick",
    carrier: "MV Pick Carrier",
    supplier: "ABC Fisheries",
    faoZone: 71,
    coordinates: "33.01S & 36.32E ,34.52S & 39.24E",
  },
  {
    consignee: "TU",
    po: "PO-DUP",
    invoice: "INV-DUP",
    lot: "13",
    vessel: "FV Duplicate",
    carrier: "MV Duplicate Carrier",
    supplier: "ABC Fisheries",
    faoZone: 71,
    coordinates: "33.01S & 36.32E ,33.01S & 36.32E",
  },
  {
    consignee: "TU",
    po: "PO-COLD",
    invoice: "INV-COLD",
    lot: "14",
    vessel: "FV Cold",
    imo: 9634919,
    carrier: "Cold Storage",
    carrierImo: "",
    supplier: "FCF",
    faoZone: 71,
    coordinates: "S14.32' W119.05'",
    port: "HONIARA,SOLOMON",
  },
  {
    consignee: "TU",
    po: "PO-EXCOLD",
    invoice: "INV-EXCOLD",
    lot: "15",
    vessel: "FV Ex Cold",
    imo: 9634919,
    carrier: "EX Cold Storage",
    carrierImo: "",
    supplier: "FCF",
    faoZone: 71,
    coordinates: "35.01S & 38.41E",
    port: "POHNPEI,FSM",
  },
  {
    consignee: "TU",
    po: "PO-FAOTEXT",
    invoice: "INV-FAOTEXT",
    lot: "16",
    vessel: "FV Many Zones",
    imo: "F20250250",
    carrier: "MV Pacific Carrier",
    supplier: "ABC Fisheries",
    faoZone: "71, 77",
    catchArea: "INDIAN OCEAN",
    flag: "-",
    registration: "P1194B-01-08-E",
    coordinates: "S14.32' W119.05'",
  },
];

const workbook = await buildSupplierWorkbook(cases);
const supplierBuffer = await workbook.xlsx.writeBuffer();
const supplierFile = new File([supplierBuffer], "sample-location-supplier.xlsx");
const faoFile = new File([FAO_CSV], "sample-fao-zones.csv", { type: "text/csv" });
const bundle = await convertSupplierWorkbook(supplierFile, faoFile);
const failures: string[] = [];

if (faoZoneTemplateCsv() !== "fao-zone,latitude,longitude\r\n,,\r\n,,\r\n,,\r\n") {
  failures.push("FAO template CSV does not match the expected header and blank rows");
}

const fullOutput = bundle.outputs.TU;
if (!fullOutput) {
  failures.push("Expected a TU workbook");
} else if (fullOutput.rows[0].join("|") !== OUTPUT_COLUMNS.join("|")) {
  failures.push("Output header does not match OUTPUT_COLUMNS");
} else if (fullOutput.rows.some((row) => row.length !== OUTPUT_COLUMNS.length)) {
  failures.push("An output row does not include every column");
}

const catching = rowsFor(bundle, "INV-FULL", "Catching")[0];
const ship1 = rowsFor(bundle, "INV-FULL", "Shipping to transhipment")[0];
const receive = rowsFor(bundle, "INV-FULL", "Receiving at transhipment")[0];
const transform = rowsFor(bundle, "INV-FULL", "Transform on carrier")[0];
const ship2 = rowsFor(bundle, "INV-FULL", "Shipping to landing")[0];

if (!catching || !ship1 || !receive || !transform || !ship2) {
  failures.push("PO-FULL did not produce catching, both shipments, receive, and transform rows");
} else {
  assertEqual(value(catching, "ProductInstance-Quantity"), "50000", "Catching quantity in kilograms", failures);
  assertEqual(value(catching, "Location-Id"), "FV_IMO_9634919", "Catching Location-Id", failures);
  assertEqual(value(catching, "location-name"), "FV Ocean Star", "Catching location name", failures);
  assertEqual(value(catching, "location-tradepartnerconnectiontype"), "SUPPLIER", "Catching connection", failures);
  assertEqual(value(catching, "location-tradepartnerid"), "FV-FV Ocean Star-9634919", "Catching partner id", failures);
  assertEqual(value(catching, "location-tradepartnername"), "FV Ocean Star", "Catching partner name", failures);
  assertEqual(value(catching, "location-latitude"), "-5.0000", "Catching latitude", failures);
  assertEqual(value(catching, "location-longitude"), "140.0000", "Catching longitude", failures);
  assertBlank(catching, [...SHIP_FROM_COLUMNS, ...SHIP_TO_COLUMNS], "Catching", failures);
  assertEqual(value(catching, "custom-faoNumber"), "71", "Catching FAO number", failures);
  assertEqual(value(catching, "custom-oceanArea"), "WESTERN PACIFIC", "Catching ocean area", failures);
  assertEqual(value(catching, "custom-fishingVesselName"), "FV Ocean Star", "Catching vessel name", failures);
  assertEqual(value(catching, "custom-fishingVesselFlag"), "Taiwan", "Catching vessel flag", failures);
  assertEqual(value(catching, "custom-tripStartDate"), "2026-01-01", "Catching trip start", failures);
  assertEqual(value(catching, "custom-tripEndDate"), "2026-01-15", "Catching trip end", failures);
  assertEqual(value(catching, "custom-vesselImoNumber"), "9634919", "Catching vessel IMO", failures);
  assertEqual(value(catching, "custom-vesselRegistrationNumber"), "CT4-1234", "Catching vessel registration", failures);
  assertEqual(value(catching, "custom-gearType"), "POLE AND LINE", "Catching gear type", failures);
  assertBlank(
    ship1,
    [
      "custom-faoNumber",
      "custom-oceanArea",
      "custom-fishingVesselName",
      "custom-fishingVesselFlag",
      "custom-tripStartDate",
      "custom-tripEndDate",
      "custom-vesselImoNumber",
      "custom-vesselRegistrationNumber",
      "custom-gearType",
    ],
    "Shipment 1 commission fields",
    failures,
  );

const multiFaoCatch = rowsFor(bundle, "INV-FAOTEXT", "Catching")[0];
if (!multiFaoCatch) {
  failures.push("Multiple FAO numbers produced no catching row");
} else {
  assertEqual(value(multiFaoCatch, "custom-faoNumber"), "71, 77", "Multiple FAO numbers stay free text", failures);
  assertEqual(value(multiFaoCatch, "custom-oceanArea"), "INDIAN OCEAN", "Ocean area from catching area", failures);
  assertEqual(value(multiFaoCatch, "custom-fishingVesselFlag"), "", "Blank flag placeholder", failures);
  assertEqual(value(multiFaoCatch, "custom-vesselImoNumber"), "F20250250", "Non-numeric IMO stays as text", failures);
  assertEqual(
    value(multiFaoCatch, "custom-vesselRegistrationNumber"),
    "P1194B-01-08-E",
    "Vessel registration",
    failures,
  );
}

  assertEqual(value(ship1, "ShipFromLocation-Id"), "FV_IMO_9634919", "Shipment 1 ShipFromLocation-Id", failures);
  assertEqual(value(ship1, "ShipToLocation-Id"), "CV_MV Pacific Carrier_IMO_8807430", "Shipment 1 ShipToLocation-Id", failures);
  assertBlank(ship1, LOCATION_COLUMNS, "Shipment 1", failures);
  assertFishingVessel(ship1, "-5.0000", "140.0000", "Shipment 1", failures);
  assertCarrier(ship1, "shiptolocation", "MV Pacific Carrier", "-14.32", "-119.05", "Shipment 1 ship-to", failures);
  assertEqual(value(ship1, "shiptolocation-addressline1"), "", "Coordinates replace the offloading port address", failures);
  assertEqual(value(ship1, "shiptolocation-country"), "", "Coordinates replace the offloading port country", failures);

  assertEqual(value(receive, "ShipFromLocation-Id"), "FV_IMO_9634919", "Receive ShipFromLocation-Id", failures);
  assertEqual(value(receive, "ShipToLocation-Id"), "CV_MV Pacific Carrier_IMO_8807430", "Receive ShipToLocation-Id", failures);
  assertFishingVessel(receive, "-5.0000", "140.0000", "Receive", failures);
  assertCarrier(receive, "shiptolocation", "MV Pacific Carrier", "-14.32", "-119.05", "Receive ship-to", failures);

  assertEqual(value(transform, "Location-Id"), "CV_MV Pacific Carrier_IMO_8807430", "Transform Location-Id", failures);
  assertEqual(value(transform, "location-name"), "MV Pacific Carrier", "Transform location name", failures);
  assertEqual(value(transform, "location-tradepartnerconnectiontype"), "SUPPLIER", "Transform connection", failures);
  assertEqual(value(transform, "location-tradepartnerid"), "CV-MV Pacific Carrier-8807430", "Transform partner id", failures);
  assertEqual(value(transform, "location-tradepartnername"), "MV Pacific Carrier", "Transform partner name", failures);
  assertEqual(value(transform, "location-latitude"), "-14.32", "Transform latitude", failures);
  assertEqual(value(transform, "location-longitude"), "-119.05", "Transform longitude", failures);
  assertBlank(transform, [...SHIP_FROM_COLUMNS, ...SHIP_TO_COLUMNS], "Transform", failures);

  assertEqual(value(ship2, "ShipFromLocation-Id"), "CV_MV Pacific Carrier_IMO_8807430", "Shipment 2 ShipFromLocation-Id", failures);
  assertEqual(value(ship2, "ShipToLocation-Id"), CONSIGNEE_SHIP_TO.TU, "Shipment 2 ShipToLocation-Id", failures);
  assertEqual(value(ship2, "PurchaseOrder"), "PO-FULL", "Shipment 2 PurchaseOrder", failures);
  assertBlank(ship2, LOCATION_COLUMNS, "Shipment 2 location", failures);
  assertCarrier(ship2, "shipfromlocation", "MV Pacific Carrier", "-14.32", "-119.05", "Shipment 2 ship-from", failures);
  assertBlank(ship2, SHIP_TO_COLUMNS, "Shipment 2 ship-to", failures);

  for (const column of SHIP_TO_COLUMNS) {
    const shipFromColumn = column.replace("shiptolocation", "shipfromlocation") as (typeof OUTPUT_COLUMNS)[number];
    assertEqual(value(ship2, shipFromColumn), value(ship1, column), `Carrier consistency ${column}`, failures);
  }
}

const missingFaoShip = rowsFor(bundle, "INV-NOFAO", "Shipping to transhipment")[0];
const missingFaoCatch = rowsFor(bundle, "INV-NOFAO", "Catching")[0];
if (!missingFaoShip || !missingFaoCatch) {
  failures.push("Missing FAO zone case produced no events");
} else {
  assertEqual(value(missingFaoCatch, "location-latitude"), "", "Missing FAO latitude", failures);
  assertEqual(value(missingFaoCatch, "location-longitude"), "", "Missing FAO longitude", failures);
  assertEqual(value(missingFaoShip, "shipfromlocation-latitude"), "", "Missing FAO ship-from latitude", failures);
  assertEqual(value(missingFaoShip, "shipfromlocation-longitude"), "", "Missing FAO ship-from longitude", failures);
  assertEqual(value(missingFaoShip, "shiptolocation-latitude"), "-12.4500", "Missing FAO still keeps at-sea latitude", failures);
  assertEqual(value(missingFaoCatch, "location-name"), "FV Missing Zone", "Missing FAO still keeps vessel name", failures);
}

const noSeaShip = rowsFor(bundle, "INV-NOSEA", "Shipping to transhipment")[0];
const noSeaLanding = rowsFor(bundle, "INV-NOSEA", "Shipping to landing")[0];
if (!noSeaShip || !noSeaLanding) {
  failures.push("Missing at-sea coordinate case produced no events");
} else {
  assertEqual(value(noSeaShip, "shipfromlocation-latitude"), "-5.0000", "Missing at-sea keeps FAO latitude", failures);
  assertEqual(value(noSeaShip, "shiptolocation-latitude"), "", "Missing at-sea ship-to latitude", failures);
  assertEqual(value(noSeaShip, "shiptolocation-longitude"), "", "Missing at-sea ship-to longitude", failures);
  assertEqual(value(noSeaShip, "shiptolocation-name"), "MV Pacific Carrier", "Missing at-sea still names the carrier", failures);
  assertEqual(value(noSeaShip, "shiptolocation-addressline1"), "HONIARA", "Offloading port address", failures);
  assertEqual(value(noSeaShip, "shiptolocation-country"), "SOLOMON", "Offloading port country", failures);
  assertEqual(value(noSeaShip, "shipfromlocation-addressline1"), "", "Fishing vessel ship-from stays off the port", failures);
  assertEqual(value(noSeaLanding, "shipfromlocation-latitude"), "", "Shipment 2 stays blank when at-sea is blank", failures);
  assertEqual(value(noSeaLanding, "shipfromlocation-longitude"), "", "Shipment 2 longitude stays blank", failures);
  assertEqual(value(noSeaLanding, "shipfromlocation-name"), "MV Pacific Carrier", "Shipment 2 still names the carrier", failures);
  assertEqual(value(noSeaLanding, "shipfromlocation-addressline1"), "HONIARA", "Shipment 2 uses the offloading port address", failures);
  assertEqual(value(noSeaLanding, "shipfromlocation-country"), "SOLOMON", "Shipment 2 uses the offloading port country", failures);
  assertEqual(value(noSeaLanding, "shiptolocation-addressline1"), "", "Final destination address stays blank", failures);
  assertEqual(value(noSeaLanding, "shiptolocation-country"), "", "Final destination country stays blank", failures);
  const noSeaTransform = rowsFor(bundle, "INV-NOSEA", "Transform on carrier")[0];
  if (!noSeaTransform) {
    failures.push("Missing at-sea case produced no transform row");
  } else {
    assertEqual(value(noSeaTransform, "location-addressline1"), "HONIARA", "Transform uses the offloading port address", failures);
    assertEqual(value(noSeaTransform, "location-country"), "SOLOMON", "Transform uses the offloading port country", failures);
    assertEqual(value(noSeaTransform, "location-latitude"), "", "Transform leaves latitude blank without coordinates", failures);
  }
}

const noneShip = rowsFor(bundle, "INV-NONE", "Shipping to transhipment")[0];
const noneLanding = rowsFor(bundle, "INV-NONE", "Shipping to landing")[0];
if (!noneShip || !noneLanding) {
  failures.push("Both-missing case produced no events");
} else {
  assertEqual(value(noneShip, "shipfromlocation-latitude"), "", "Both missing ship-from latitude", failures);
  assertEqual(value(noneShip, "shiptolocation-latitude"), "", "Both missing ship-to latitude", failures);
  assertEqual(value(noneLanding, "shipfromlocation-latitude"), "", "Both missing shipment 2 latitude", failures);
  assertEqual(value(noneShip, "shipfromlocation-name"), "FV Nowhere", "Both missing still names the vessel", failures);
  assertEqual(value(noneShip, "shiptolocation-addressline1"), "", "Unsplit port address stays blank", failures);
  assertEqual(value(noneShip, "shiptolocation-country"), "", "Unsplit port country stays blank", failures);
}

const multiShips = rowsFor(bundle, "INV-MULTI", "Shipping to transhipment");
const multiLandings = rowsFor(bundle, "INV-MULTI", "Shipping to landing");
if (multiShips.length !== 2 || multiLandings.length !== 2) {
  failures.push(`Expected 2 multi-vessel shipment rows for each leg, got ${multiShips.length} and ${multiLandings.length}`);
} else {
  assertEqual(value(multiShips[0], "shipfromlocation-name"), "FV One", "Multi vessel 1", failures);
  assertEqual(value(multiShips[1], "shipfromlocation-name"), "FV Two", "Multi vessel 2", failures);
  assertEqual(value(multiShips[0], "shipfromlocation-latitude"), "-5.0000", "Multi vessel 1 FAO latitude", failures);
  assertEqual(value(multiShips[1], "shipfromlocation-latitude"), "-8.0000", "Multi vessel 2 FAO latitude", failures);
  assertEqual(value(multiShips[0], "shipfromlocation-tradepartnername"), "FV One", "Shared supplier vessel 1", failures);
  assertEqual(value(multiShips[1], "shipfromlocation-tradepartnername"), "FV Two", "Shared supplier vessel 2", failures);
  assertCarrier(multiShips[0], "shiptolocation", "MV Shared", "-12.4500", "145.6700", "Multi vessel 1 ship-to", failures);
  assertCarrier(multiShips[1], "shiptolocation", "MV Shared", "-12.4500", "145.6700", "Multi vessel 2 ship-to", failures);
  assertCarrier(multiLandings[0], "shipfromlocation", "MV Shared", "-12.4500", "145.6700", "Multi shipment 2 first row", failures);
  assertCarrier(multiLandings[1], "shipfromlocation", "MV Shared", "-12.4500", "145.6700", "Multi shipment 2 second row", failures);
  assertEqual(value(multiLandings[0], "ProductInstance-Quantity"), "50000", "Same coordinates stay on separate shipment 2 rows", failures);
  assertEqual(value(multiLandings[1], "ProductInstance-Quantity"), "50000", "Same coordinates stay on the second shipment 2 row", failures);
}

const carrierA = rowsFor(bundle, "INV-A", "Shipping to landing")[0];
const carrierBShip = rowsFor(bundle, "INV-B", "Shipping to transhipment")[0];
const carrierB = rowsFor(bundle, "INV-B", "Shipping to landing")[0];
if (!carrierA || !carrierBShip || !carrierB) {
  failures.push("Different carrier cases produced no landing rows");
} else {
  assertCarrier(carrierA, "shipfromlocation", "MV Pacific Carrier", "-12.4500", "145.6700", "Carrier A shipment 2", failures);
  assertCarrier(carrierBShip, "shiptolocation", "MV Atlantic Carrier", "1.2500", "103.8000", "Carrier B shipment 1", failures);
  assertCarrier(carrierB, "shipfromlocation", "MV Atlantic Carrier", "1.2500", "103.8000", "Carrier B shipment 2", failures);
  assertEqual(value(carrierB, "ShipToLocation-Id"), CONSIGNEE_SHIP_TO.TUM, "TUM ship-to id", failures);
  assertBlank(carrierB, SHIP_TO_COLUMNS, "TUM shipment 2 ship-to detail", failures);
}

const diffShips = rowsFor(bundle, "INV-DIFF", "Shipping to transhipment");
const diffLandings = rowsFor(bundle, "INV-DIFF", "Shipping to landing");
if (diffShips.length !== 2 || diffLandings.length !== 2) {
  failures.push("Differing coordinate case did not produce both vessels and both shipment 2 rows");
} else {
  assertEqual(value(diffShips[0], "shiptolocation-latitude"), "-12.4500", "Diff vessel 1 keeps its latitude", failures);
  assertEqual(value(diffShips[1], "shiptolocation-latitude"), "3.0000", "Diff vessel 2 keeps its latitude", failures);
  assertCarrier(diffLandings[0], "shipfromlocation", "MV Split", "-12.4500", "145.6700", "Diff shipment 2 first coordinate", failures);
  assertCarrier(diffLandings[1], "shipfromlocation", "MV Split", "3.0000", "100.0000", "Diff shipment 2 second coordinate", failures);
  const diffTransforms = rowsFor(bundle, "INV-DIFF", "Transform on carrier");
  if (diffTransforms.length === 0) {
    failures.push("Differing coordinate case produced no transform rows");
  }
  for (const transformRow of diffTransforms) {
    assertEqual(value(transformRow, "location-latitude"), "3.0000", "Transform uses the last carrier latitude", failures);
    assertEqual(value(transformRow, "location-longitude"), "100.0000", "Transform uses the last carrier longitude", failures);
  }
  assertEqual(value(diffLandings[0], "ProductInstance-Quantity"), "50000", "Diff shipment 2 first quantity", failures);
  assertEqual(value(diffLandings[1], "ProductInstance-Quantity"), "50000", "Diff shipment 2 second quantity", failures);
}

const badShip = rowsFor(bundle, "INV-BAD", "Shipping to transhipment")[0];
if (!badShip) {
  failures.push("Unreadable coordinate case produced no shipment");
} else {
  assertEqual(value(badShip, "shiptolocation-latitude"), "", "Unreadable coordinate latitude", failures);
  assertEqual(value(badShip, "shiptolocation-longitude"), "", "Unreadable coordinate longitude", failures);
  assertEqual(value(badShip, "shipfromlocation-latitude"), "-5.0000", "Unreadable coordinate does not replace FAO latitude", failures);
  assertEqual(value(badShip, "ShipFromLocation-Id"), "", "Missing IMO leaves the fishing vessel location id blank", failures);
  assertEqual(value(badShip, "ShipToLocation-Id"), "", "Missing carrier IMO leaves the carrier location id blank", failures);
}

const ampShip = rowsFor(bundle, "INV-AMP", "Shipping to transhipment")[0];
if (!ampShip) {
  failures.push("Ampersand coordinate case produced no shipment");
} else {
  assertEqual(value(ampShip, "shiptolocation-latitude"), "-35.01", "Ampersand latitude", failures);
  assertEqual(value(ampShip, "shiptolocation-longitude"), "38.41", "Ampersand longitude", failures);
}

const slashShip = rowsFor(bundle, "INV-SLASH", "Shipping to transhipment")[0];
if (!slashShip) {
  failures.push("Slash coordinate case produced no shipment");
} else {
  assertEqual(value(slashShip, "shiptolocation-latitude"), "-20.11", "Slash latitude", failures);
  assertEqual(value(slashShip, "shiptolocation-longitude"), "67.19", "Slash longitude", failures);
}

const pickShip = rowsFor(bundle, "INV-PICK", "Shipping to transhipment")[0];
const pickSource = "33.01S & 36.32E ,34.52S & 39.24E";
if (!pickShip) {
  failures.push("Multiple coordinate case produced no shipment");
} else {
  assertEqual(value(pickShip, "shiptolocation-latitude"), "", "Unselected coordinates stay blank", failures);
  assertEqual(value(pickShip, "shiptolocation-longitude"), "", "Unselected longitude stays blank", failures);
}
const pendingPick = bundle.pendingCoordinates.find((item) => item.source === pickSource);
if (!pendingPick) {
  failures.push("Multiple coordinates were not offered for selection");
} else if (pendingPick.options.join("|") !== "33.01S & 36.32E|34.52S & 39.24E") {
  failures.push(`Coordinate options were ${pendingPick.options.join("|")}`);
} else if (pendingPick.id !== "15") {
  failures.push(`Coordinate question should be for supplier row 15, got ${pendingPick.id}`);
}

const duplicateShip = rowsFor(bundle, "INV-DUP", "Shipping to transhipment")[0];
if (!duplicateShip) {
  failures.push("Repeated coordinate case produced no shipment");
} else {
  assertEqual(value(duplicateShip, "shiptolocation-latitude"), "-33.01", "Repeated coordinate latitude", failures);
  assertEqual(value(duplicateShip, "shiptolocation-longitude"), "36.32", "Repeated coordinate longitude", failures);
}
if (bundle.pendingCoordinates.some((item) => item.source.includes("33.01S & 36.32E ,33.01S & 36.32E"))) {
  failures.push("Identical coordinates were sent to the user for a choice");
}

const coldShip = rowsFor(bundle, "INV-COLD", "Shipping to transhipment")[0];
const coldTransform = rowsFor(bundle, "INV-COLD", "Transform on carrier")[0];
const coldLanding = rowsFor(bundle, "INV-COLD", "Shipping to landing")[0];
if (!coldShip || !coldTransform || !coldLanding) {
  failures.push("Cold Storage case produced no shipment, transform, or landing row");
} else {
  assertEqual(value(coldShip, "ShipToLocation-Id"), "Cold Storage", "Cold Storage ship-to id", failures);
  assertEqual(value(coldShip, "shiptolocation-name"), "Cold Storage", "Cold Storage ship-to name", failures);
  assertEqual(value(coldShip, "shiptolocation-tradepartnerid"), "FCF", "Cold Storage ship-to partner id", failures);
  assertEqual(value(coldShip, "shiptolocation-tradepartnername"), "FCF", "Cold Storage ship-to partner name", failures);
  assertEqual(value(coldShip, "shiptolocation-latitude"), "", "Cold Storage leaves latitude blank", failures);
  assertEqual(value(coldShip, "shiptolocation-longitude"), "", "Cold Storage leaves longitude blank", failures);
  assertEqual(value(coldShip, "shiptolocation-addressline1"), "", "Cold Storage leaves address blank", failures);
  assertEqual(value(coldShip, "shiptolocation-country"), "", "Cold Storage leaves country blank", failures);
  assertEqual(value(coldTransform, "Location-Id"), "Cold Storage", "Cold Storage transform id", failures);
  assertEqual(value(coldTransform, "location-name"), "Cold Storage", "Cold Storage transform name", failures);
  assertEqual(value(coldTransform, "location-tradepartnerid"), "FCF", "Cold Storage transform partner id", failures);
  assertEqual(value(coldTransform, "location-latitude"), "", "Cold Storage transform latitude", failures);
  assertEqual(value(coldLanding, "ShipFromLocation-Id"), "Cold Storage", "Cold Storage shipment 2 id", failures);
  assertEqual(value(coldLanding, "shipfromlocation-name"), "Cold Storage", "Cold Storage shipment 2 name", failures);
  assertEqual(value(coldLanding, "shipfromlocation-latitude"), "", "Cold Storage shipment 2 latitude", failures);
}

const exColdShip = rowsFor(bundle, "INV-EXCOLD", "Shipping to transhipment")[0];
const exColdTransform = rowsFor(bundle, "INV-EXCOLD", "Transform on carrier")[0];
if (!exColdShip || !exColdTransform) {
  failures.push("EX Cold Storage case produced no shipment or transform");
} else {
  assertEqual(value(exColdShip, "ShipToLocation-Id"), "EX Cold Storage", "EX Cold Storage ship-to id", failures);
  assertEqual(value(exColdShip, "shiptolocation-name"), "Cold Storage", "EX Cold Storage ship-to name", failures);
  assertEqual(value(exColdShip, "shiptolocation-tradepartnerid"), "FCF", "EX Cold Storage partner id", failures);
  assertEqual(value(exColdShip, "shiptolocation-tradepartnername"), "FCF", "EX Cold Storage partner name", failures);
  assertEqual(value(exColdShip, "shiptolocation-latitude"), "", "EX Cold Storage leaves latitude blank", failures);
  assertEqual(value(exColdShip, "shiptolocation-addressline1"), "", "EX Cold Storage leaves address blank", failures);
  assertEqual(value(exColdTransform, "Location-Id"), "EX Cold Storage", "EX Cold Storage transform id", failures);
  assertEqual(value(exColdTransform, "location-name"), "Cold Storage", "EX Cold Storage transform name", failures);
}

const warningText = bundle.warnings.join("\n");
if (!warningText.includes("FAO zone 99")) {
  failures.push(`Missing FAO lookup was not reported:\n${warningText}`);
}
if (!warningText.includes("PO-DIFF")) {
  failures.push("Differing at-sea coordinates were not reported");
}
if (!bundle.pendingPorts.includes("SINGAPORE")) {
  failures.push(`Expected SINGAPORE to be asked of the user, got ${bundle.pendingPorts.join(", ")}`);
}
if (bundle.pendingPorts.some((port) => port.includes(","))) {
  failures.push(`A comma-separated port was sent to the user: ${bundle.pendingPorts.join(", ")}`);
}

const resolved = await convertSupplierWorkbook(supplierFile, faoFile, {
  SINGAPORE: { addressLine1: "SINGAPORE", country: "SINGAPORE" },
});
const resolvedShip = rowsFor(resolved, "INV-NONE", "Shipping to transhipment")[0];
if (!resolvedShip) {
  failures.push("Resolved port conversion produced no shipment");
} else {
  assertEqual(value(resolvedShip, "shiptolocation-addressline1"), "SINGAPORE", "User-supplied port address", failures);
  assertEqual(value(resolvedShip, "shiptolocation-country"), "SINGAPORE", "User-supplied port country", failures);
}
if (resolved.pendingPorts.length !== 0) {
  failures.push(`Port questions remained after an answer: ${resolved.pendingPorts.join(", ")}`);
}
if (!warningText.includes("FV_IMO_no") || !warningText.includes("Carrier_IMO_no")) {
  failures.push("A missing fishing vessel IMO number was not reported");
}
if (!warningText.includes("near Honiara") || !warningText.includes("20.11'S / 067.19'E")) {
  failures.push("Unreadable at-sea coordinates were not reported with the accepted formats");
}
if (!warningText.includes("Please select one of these coordinates") || !warningText.includes("We can only accept one")) {
  failures.push("Multiple at-sea coordinates were not reported");
}
const picked = await convertSupplierWorkbook(supplierFile, faoFile, {}, {
  "15": "34.52S & 39.24E",
});
const pickedShip = rowsFor(picked, "INV-PICK", "Shipping to transhipment")[0];
if (!pickedShip) {
  failures.push("Selected coordinate conversion produced no shipment");
} else {
  assertEqual(value(pickedShip, "shiptolocation-latitude"), "-34.52", "Selected latitude", failures);
  assertEqual(value(pickedShip, "shiptolocation-longitude"), "39.24", "Selected longitude", failures);
}
if (picked.pendingCoordinates.length !== 0) {
  failures.push("Coordinate questions remained after a selection");
}
if (warningText.includes("PO-NOSEA") || warningText.toLowerCase().includes('("-")')) {
  failures.push("A blank at-sea coordinate was reported as invalid");
}
if (bundle.outputRows === 0) {
  failures.push("Conversion produced no rows");
}

if (fullOutput) {
  const sampleRows = fullOutput.rows.filter(
    (row, index) => index === 0 || value(row, "InvoiceNumber") === "INV-FULL",
  );
  writeFileSync(join(root, "scripts", "sample-location-export.csv"), rowsToCsv(sampleRows));
}

writeFileSync(join(root, "scripts", "sample-fao-zones.csv"), `${FAO_CSV}\n`);
writeFileSync(join(root, "scripts", "sample-location-supplier.xlsx"), Buffer.from(supplierBuffer));

if (failures.length > 0) {
  console.error(failures.join("\n"));
  process.exit(1);
}

console.log(
  `OK: ${bundle.outputRows} event rows, ${bundle.warnings.length} lookup notes, sample export written`,
);
console.log(bundle.warnings.map((warning) => `- ${warning}`).join("\n"));
