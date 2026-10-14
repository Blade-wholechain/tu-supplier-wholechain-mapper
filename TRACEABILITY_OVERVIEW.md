# Traceability Overview — TU Supplier Sheet Mapper

> **Document purpose:** This is a review-ready reference for the GFP team. It explains how the Supplier Sheet Mapper works today, what it exports, how that data feeds Wholechain Stage 1 traceability, and how SAP data connects via Wholechain **orphans** for Stage 2. Use the [Open questions](#12-open-questions--review-notes) section to add comments and drive design scrutiny.

---

## 1. Executive summary

The **Supplier Sheet Mapper** (Wholechain Events Conversion Tool) is the first stage of a two-part traceability process. It converts the **Special TU/TUM Spreadsheet** — supplier documentation covering the journey from **fishing vessel → carrier vessel → plant** — into Wholechain-compatible event workbooks split by consignee (`Wholechain_events_TU.xlsx` and/or `Wholechain_events_TUM.xlsx`, or CSV).

| Leg | Who / what | Scope |
|-----|------------|-------|
| **Stage 1** | This tool + manual Wholechain upload | Catch through **ship to plant** (supplier-documented traceability) |
| **Stage 2** | SAP goods receipt + Wholechain orphans | SAP posts **one receive event per PO**; orphans auto-connects ship + receive and runs Transform |

Stage 1 establishes the **upstream supply chain story** in Wholechain up to the ship-to-plant event. Stage 2 **connects** that ship event to what the factory actually received in SAP — without CDP polling, location correction jobs, or manual factory transforms.

---

## 2. Actors and systems

| Actor / system | Role |
|----------------|------|
| **GFP Team** | Orders product from suppliers; enters PO, invoice, vessel, carrier, plant, lot, and species data into the TU/TUM spreadsheet |
| **Supplier Sheet Mapper** (this application) | Browser tool that converts the spreadsheet into `Wholechain_events_TU.xlsx` / `Wholechain_events_TUM.xlsx` (or CSV) |
| **Wholechain platform** | Stores, links, and queries traceability events across the supply chain |
| **Wholechain Orphans** | Matches Stage 1 ship events to SAP receive events by PO; overrides ship-to location; inserts auto-Transform |
| **Plant / SAP** | Records physical goods receipt — posts **one receive event per PO** with actual lots, products, and receive locations |

---

## 3. End-to-end process flow

The diagram below shows the full GFP → tool → Wholechain → SAP loop, including where this application sits.

```mermaid
flowchart LR
  subgraph stage1 [Stage 1 - This Tool]
    Order[GFP orders PO + Invoice]
    Sheet[TU/TUM Spreadsheet]
    Tool[Supplier Sheet Mapper]
    Export[Wholechain_events_TU / TUM.xlsx]
    WC1[Upload to Wholechain]
    Order --> Sheet --> Tool --> Export --> WC1
  end

  subgraph stage2 [Stage 2 - SAP]
    SAP[SAP goods receipt]
    SAPReceive[One Receive event per PO]
    SAP --> SAPReceive
  end

  subgraph orphans [Wholechain Orphans]
    Match[Match by PurchaseOrder]
    Override[Override ship ShipTo with receive location]
    AutoTransform[Auto Transform on connect]
    Match --> Override --> AutoTransform
  end

  WC1 --> Match
  SAPReceive --> Match
```

When both the Stage 1 **ship-to-plant** event and the SAP **receive** event exist in Wholechain for the same PO, orphans connects them automatically. No polling, waiting, or manual reconciliation job is required.

---

## 4. How this application works today

### 4.1 User workflow

1. GFP Team completes the **Special TU/TUM Spreadsheet** with product, PO, invoice, supplier, lot, vessel, carrier, plant, dates, and species quantities.
2. User opens the **Supplier Sheet Mapper** web app (runs locally in the browser or via Netlify).
3. User uploads the spreadsheet (`.xlsx`, `.xls`, or `.xlsm`).
4. The tool processes the file **entirely in the browser** — no workbook is sent to a backend server.
5. User downloads **`Wholechain_events_TU.xlsx`** and/or **`Wholechain_events_TUM.xlsx`** (or CSV), depending on which consignees are in the sheet.
6. User uploads each file into **Wholechain**, which creates Stage 1 events for the PO and invoice through **ship to plant**.

### 4.2 Processing rules (from `src/mapping.ts`)

| Rule | Detail |
|------|--------|
| **Input** | Thai Union Big Supplier Sheet workbook |
| **Worksheet** | First worksheet that contains a valid header row on row 6 |
| **Header row** | Row 6 (Excel); tool also scans rows 4–8 as fallback |
| **Data rows** | All non-empty rows below the header row |
| **Grouping** | Rows grouped by `PO_Number` |
| **PO validation** | Same carrier (`Carrier_Name`), plant (`Plant`), and consignee (`Consignee`) required for all rows in a PO |
| **Species expansion** | One output row per non-zero quantity in `QDID_*` columns; falls back to `CC_no*` columns if QDID is empty |
| **Skipped rows** | Rows with no species quantities or missing dates for a given stage produce no events for that stage |
| **Error on empty output** | If source rows exist but zero events are generated, the tool throws an error explaining missing quantities or dates |

### 4.3 Physical supply chain path assumed

The tool models a **linear** traceability path. It does not support alternate routes or partial journeys.

```mermaid
flowchart LR
  FV[Fishing Vessel] -->|"Ship (transhipment)"| CV[Carrier Vessel]
  CV -->|"Receive (transhipment)"| CV
  CV -->|"Transform on carrier"| CV
  CV -->|"Ship (landing)"| Plant[Plant]
```

Stage 1 **ends at ship to plant**. The plant receive event is created later by **SAP** (Stage 2), not by this tool.

Each arrow through ship-to-plant corresponds to Wholechain event types generated by this tool (see Section 5).

### 4.4 Multi-vessel PO handling

A single PO can have **multiple spreadsheet rows**, each representing a different **fishing vessel** contributing catch to the same carrier and plant. The tool:

- Generates **vessel-level** events (catch, ship to carrier, receive on carrier) per fishing-vessel row.
- **Sums** species quantities across all vessel rows in the PO.
- Generates a **joint lot** per PO from PO-prefixed vessel lots.
- Generates **PO-level** transform and ship-to-plant events using the joint lot and summed quantities.

---

## 5. Events generated

Events are written in **stage-major order**: all Catching rows first, then all transhipment ships, then all transhipment receives, then all transforms, then all ship-to-plant rows.

### 5.1 Event stages summary

| Order | SupplyChainStep | Type | Location logic | Lot used | PurchaseOrder |
|-------|-----------------|------|----------------|----------|---------------|
| 1 | Catching | Commission | `Location-Id` = `Fish_Vessel_Name` | `{PO_Number} - {Lot_no}` | *(blank)* |
| 2 | Shipping to transhipment | Ship | `ShipFrom` = fishing vessel, `ShipTo` = carrier | `{PO_Number} - {Lot_no}` | *(blank)* |
| 3 | Receiving at transhipment | Receive | `ShipFrom` = fishing vessel, `ShipTo` = carrier | `{PO_Number} - {Lot_no}` | *(blank)* |
| 4 | Transform on carrier | Transform | `Location-Id` = carrier | Inputs: vessel lots; Output: joint lot | *(blank)* |
| 5 | Shipping to landing | Ship | `ShipFrom` = carrier, `ShipTo` = `TU (101)` or `TUM (102)` from `Consignee` | Joint lot | `PO_Number` |

**Not generated by this tool:** Receiving at landing (plant receive) — created by SAP in Stage 2.

### 5.2 Event timing

All events use `EventTimeZone` = **`+7:00`**. Clock times are appended to dates from the supplier sheet:

| Stage | Date source (supplier columns) | Time |
|-------|-------------------------------|------|
| Catching | `End_catch_day`, `End_catch_month` / `End_catch_Month`, `End_catch_year` | 13:00 |
| Ship to transhipment | `TRANSHIPMENTPERIOD_Start` | 14:00 |
| Receive at transhipment | `TRANSHIPMENTPERIOD_End` | 15:00 |
| Transform on carrier | `Unload_Start_Date` (1 hour before ship-to-plant) | 16:00 |
| Ship to landing | `Unload_Start_Date` | 17:00 |

Date formats supported include Excel date cells, `YYYY-MM-DD`, `DD/MM/YYYY`, and text dates like `22-Apr-26`.

### 5.3 Transform event detail

For each **PO + species** combination, the tool generates:

| Row type | ProductInstance-Type | Lot | Quantity |
|----------|---------------------|-----|----------|
| One row per fishing-vessel contribution | `input` | `{PO_Number} - {Lot_no}` | Per-vessel quantity for that species |
| One output row per species | `output` | Joint lot (`{PO_Number} - ({PO_Number} - {lot1})/({PO_Number} - {lot2})/...`) | Sum of all vessel quantities for that species |

`ShipFromLocation-Id` and `ShipToLocation-Id` are **blank** on Transform rows. `Location-Id` is the carrier name.

### 5.4 Worked example — one spreadsheet row, five species, one PO

Suppose a single row has quantities for Skipjack (50), Yellowfin (20), Big Eye (30), ALB (20), and Bonito (45):

| Stage | Output rows | Shared event IDs |
|-------|-------------|------------------|
| Catching | 5 (one per species) | 1 |
| Ship to transhipment | 5 | 1 |
| Receive at transhipment | 5 | 1 |
| Transform on carrier | 10 (5 input + 5 output) | 5 (one per species) |
| Ship to landing | 5 | 1 |
| **Total** | **30 rows** | **8 unique IDs** |

Plant receive and orphans auto-Transform happen in Stage 2, outside this tool.

---

## 6. Event ID rules

Event IDs (`Id` column) link rows that belong to the **same logical event** in Wholechain. IDs are **deterministic** from the PO number, event type, and index within that PO, so re-uploading the same supplier sheet produces the same IDs.

Format: `{PO_Number} - {Abbrev}{n}`

| Event | Abbrev | `n` |
|-------|--------|-----|
| Catching | `Com` | Vessel index within the PO (1, 2, 3…) |
| Ship to transhipment | `ShipTranship` | Same vessel index as Catching |
| Receive at transhipment | `RecTranship` | Same vessel index as Catching |
| Transform on carrier | `Transform` | Species index in Skipjack, Yellowfin, Big Eye, ALB, Bonito order (only species present) |
| Ship to plant | `ShipPlant` | Always `1` for that PO |

Example PO `123` with two fishing-vessel rows and two species:

- `123 - Com1`, `123 - Com2`
- `123 - ShipTranship1`, `123 - ShipTranship2`
- `123 - RecTranship1`, `123 - RecTranship2`
- `123 - Transform1`, `123 - Transform2`
- `123 - ShipPlant1`

### 6.1 Sharing rules (current implementation)

| Event category | ID sharing rule |
|----------------|-----------------|
| **Vessel stages** (Catching, Ship/Receive transhipment) | All species lines on the **same vessel row** and **same stage** share one ID |
| **Transform on carrier** | All input rows + the output row for a given **PO + species** share one ID |
| **Ship to plant** | All species lines for a given **PO** share `ShipPlant1` |
| **Cross-stage** | Different stages always get different IDs |

---

## 7. Output file specification

### 7.1 File details

| Property | Value |
|----------|-------|
| **Filename** | `Wholechain_events_TU.xlsx` / `Wholechain_events_TUM.xlsx` (or `.csv`) |
| **Sheet name** | `TU Supplier to Wholechain event` (Excel only) |
| **Format** | Excel workbook with header row, frozen panes, and column sizing; or CSV |

### 7.2 Column schema

| Column | Description | Populated on |
|--------|-------------|--------------|
| `SupplyChainStep` | Human-readable stage name (e.g. `Catching`, `Shipping to landing`) | All rows |
| `Type` | Wholechain event type: `Commission`, `Ship`, `Receive`, `Transform` | All rows |
| `EventTime` | ISO-like datetime string (e.g. `2026-04-22T17:00:00+00:00`) | All rows |
| `EventTimeZone` | Business timezone offset (`+7:00`) | All rows |
| `Id` | Deterministic event ID (`{PO} - Com1`, `{PO} - ShipPlant1`, …) | All rows |
| `InvoiceNumber` | From `Invoice_no` | All rows |
| `ProductInstance-LotSerial` | Lot code — vessel lot or joint lot | All rows |
| `ProductInstance-ProductId` | Species name: Skipjack, Yellowfin, Big Eye, ALB, Bonito | All rows |
| `ProductInstance-Quantity` | Weight/count from supplier sheet | All rows |
| `ProductInstance-Type` | `input` or `output` on Transform rows; blank elsewhere | Transform only |
| `PurchaseOrder` | PO number — **orphan matching key** | Ship-to-plant rows only |
| `Location-Id` | Commission location or Transform carrier | Catching, Transform |
| `ShipFromLocation-Id` | Origin location name | Ship, Receive |
| `ShipToLocation-Id` | Destination location name | Ship, Receive |

### 7.3 Lot serial format

Individual lots on catching, transhipment, and transform **input** rows are prefixed with the PO number:

```
{PO_Number} - {Lot_no}
```

Example: `4101557497 - 40/5.1`

When a PO has multiple fishing-vessel rows, the tool generates a **joint lot** for transform outputs and ship-to-plant events:

```
{PO_Number} - ({PO_Number} - {lot1})/({PO_Number} - {lot2})/({PO_Number} - {lot3})
```

Example: `4101557497 - (4101557497 - 40/5.1)/(4101557497 - 40/5.2)/(4101557497 - 40/5.3)`

---

## 8. Stage 1 vs Stage 2 boundary

This is the **critical handoff** between what this tool produces and what SAP + Wholechain orphans does next.

### 8.1 Two different Transform events

| | Stage 1 Transform (this tool) | Orphans Transform (Wholechain) |
|--|------------------------------|-------------------------------|
| **When** | On the carrier, before ship to plant | On orphan connection (between ship and SAP receive) |
| **Where in flow** | Between receive-at-transhipment and ship-to-plant | After SAP receive is matched to Stage 1 ship |
| **Purpose** | Consolidate multiple fishing-vessel lots into one joint lot per PO + species | Map ship lots/products → SAP receive lots/products |
| **Inputs** | Individual vessel lots with per-vessel quantities | Lots and products from the **ship-to-plant** event |
| **Outputs** | Joint lot on the carrier with summed supplier quantities | Lots and products from the **SAP receive** event |
| **Who creates it** | Supplier Sheet Mapper export | Wholechain orphans (automatic) |

### 8.2 Connection point

```mermaid
flowchart TD
  ToolExport["Stage 1: Wholechain_events_TU / TUM.xlsx"]
  WCShip["Wholechain: Ship to plant event"]
  SAPData["SAP: one Receive event per PO"]
  Orphans["Wholechain Orphans"]
  AutoTransform["Auto Transform on connect"]

  ToolExport -->|"upload"| WCShip
  SAPData -->|"upload"| Orphans
  WCShip -->|"PurchaseOrder match"| Orphans
  Orphans -->|"override ship ShipTo location"| AutoTransform
  Orphans -->|"ship lots in, receive lots out"| AutoTransform
```

**Connection rules:**

1. **Match key:** Same `PurchaseOrder` on the Stage 1 ship-to-plant event and the SAP receive event.
2. **Location override:** The ship event's `ShipToLocation-Id` (`TU (101)` or `TUM (102)` from `Consignee`) may differ from the SAP receive location — **orphans overrides** the ship-to with the receive location. This is expected and acceptable.
3. **Product/lot mismatch:** Ship event lots/products (joint lot, species quantities from supplier sheet) will differ from SAP receive lots/products — **orphans inserts a Transform** automatically, using ship event data as inputs and SAP receive data as outputs.

This is the **bridge** between supplier-documented traceability (Stage 1) and factory-documented reality (Stage 2).

---

## 9. SAP integration flow (detailed)

The following expands the expected GFP + SAP + Wholechain process.

### Step 1 — GFP orders from supplier

GFP Team places an order linked to a **PO** (e.g. `PO1234`) and **Invoice** (e.g. `Invoice ABC`).

### Step 2 — GFP completes the TU/TUM spreadsheet

GFP enters into the Special TU/TUM Spreadsheet:

- PO number, invoice number
- Supplier name, plant, carrier
- Fishing vessel name, lot number
- Species quantities (QDID or CC columns)
- Catch, transhipment, and unload dates

### Step 3 — Spreadsheet conversion (this tool)

GFP drops the completed spreadsheet into the **Supplier Sheet Mapper**. The tool outputs `Wholechain_events_TU.xlsx` and/or `Wholechain_events_TUM.xlsx` (or CSV), one file per consignee present in the sheet.

### Step 4 — Upload to Wholechain

The converted events file is uploaded to Wholechain. Wholechain creates Stage 1 events for PO1234 and Invoice ABC through **ship to plant** — including the on-carrier Transform and ship-to-plant rows with `PurchaseOrder` populated.

### Step 5 — Plant receives goods in SAP

The physical goods arrive at the plant. The plant records the **actual received quantity**, factory lots, and receive location in **SAP**.

### Step 6 — SAP posts one receive event per PO

**SAP structural change required:** TU must post **one receive event per PO** in Wholechain (not one receive per PO line item). This receive event carries the actual lots, products, and receive location from SAP.

### Step 7 — Wholechain orphans connects ship and receive

When both events exist for the same PO:

```mermaid
flowchart TD
  Ship["Stage 1: Ship to plant"]
  Receive["Stage 2: SAP Receive per PO"]
  Orphans[Wholechain Orphans]
  Override["Override ship ShipTo with receive location"]
  Transform["Auto Transform: ship lots to receive lots"]
  Done[Traceability chain complete]

  Ship --> Orphans
  Receive --> Orphans
  Orphans --> Override --> Transform --> Done
```

Orphans matches by `PurchaseOrder`, overrides the ship-to location if needed, and inserts the Transform event between ship and receive.

### Step 8 — Process complete

Traceability is connected from fishing vessel through factory receipt. Stage 1 (supplier documentation) and Stage 2 (SAP actuals) are linked in Wholechain automatically.

---

## 10. Assumptions and constraints

The following assumptions are baked into the tool and the expected integration flow.

### Supply chain structure

- **Linear path only:** Fishing vessel → carrier vessel → plant. No alternate routes, transshipment to multiple carriers, or direct vessel-to-plant paths.
- **One carrier per PO:** All rows sharing a `PO_Number` must have the same `Carrier_Name`.
- **One plant per PO:** All rows sharing a `PO_Number` must have the same `Plant` value.

### Spreadsheet format

- **Header row on row 6:** Technical column names (e.g. `Invoice_no`, `PO_Number`) are always on Excel row 6.
- **Worksheet selection:** The tool uses the first worksheet that contains a valid header row.

### Data requirements

- **Species quantities required:** At least one non-zero value in `QDID_skipjack`, `QDID_Yellowfin`, `QDID_Big_eye`, `QDID_ALB`, or `QDID_Bonito` (or matching `CC_no*` fallback columns) per data row.
- **Dates required:** Catch end date parts, transhipment period dates, and unload start date must be present for the corresponding events to be generated.
- **Required columns:** `Invoice_no`, `PO_Number`, `Lot_no`, `Fish_Vessel_Name`, `Carrier_Name`, `Plant`.

### Product and location mapping

- **Product IDs are species names:** Skipjack, Yellowfin, Big Eye, ALB, Bonito — taken directly from the supplier sheet, not ERP product codes.
- **Locations are name strings:** `Fish_Vessel_Name` and `Carrier_Name` are used as-is. Ship-to-plant uses `TU (101)` or `TUM (102)` from `Consignee`.
- **PurchaseOrder on ship-to-plant only:** The PO number appears on Shipping to landing rows and is the **orphan matching key**.
- **Plant location may differ from SAP:** Stage 1 ship-to is `TU (101)` or `TUM (102)` from `Consignee`; SAP receive location may differ — orphans overrides ship-to on connection.

### Traceability scope

- **Stage 1 ends at ship to plant:** This tool's output covers supplier-documented traceability through **Shipping to landing** only. Plant receive is Stage 2 (SAP).
- **Stage 1 Transform is lot consolidation:** The on-carrier Transform merges vessel lots; it is **not** the orphans Transform that maps to SAP actuals.
- **Orphans replaces CDP reconciliation:** No polling, daily retry, location correction, or manual factory Transform job is required.

### SAP requirements

- **One receive per PO:** SAP must post a single receive event per PO (not per line item) for orphans matching to work.

### Privacy and deployment

- **Browser-only processing:** The spreadsheet is not uploaded to any backend by this app after the page loads.
- **Netlify deployment:** The tool can be hosted as a static site; conversion logic runs client-side.

---

## 11. Input columns reference

The supplier sheet has many columns (A through DL). The table below lists the columns **used by this tool** for event generation. All are expected on **row 6** as technical header names.

### Core identification

| Column | Header name | Used for |
|--------|-------------|----------|
| B | `Consignee` | Splits export files; ship-to-plant is `TU (101)` or `TUM (102)` |
| C | `Plant` | PO validation (must be consistent per PO) |
| D | `Invoice_no` | `InvoiceNumber` on all events |
| F | `PO_Number` | Grouping; `PurchaseOrder` on ship-to-plant rows (orphan match key) |
| L | `Unload_Start_Date` | Ship-to-plant and Transform timing |
| M | `Unload_Finish_Date` | *(not used by mapper; optional in sheet)* |
| Q | `Carrier_Name` | Transhipment and ship-to-plant ship-from; Transform location |
| X | `Lot_no` | Per-vessel lot; exported as `{PO_Number} - {Lot_no}` |
| Y | `Fish_Vessel_Name` | Catch location; transhipment ship-from |

### Catch dates

| Columns | Header names | Used for |
|---------|-------------|----------|
| BG–BI | `Start_catch_day`, `Start_catch_month`, `Start_catch_year` | *(available; Catching uses end date)* |
| BJ–BL | `End_catch_day`, `End_catch_month` / `End_catch_Month`, `End_catch_year` | Catching event date |

### Transhipment dates

| Columns | Header names | Used for |
|---------|-------------|----------|
| BQ | `TRANSHIPMENTPERIOD_Start` | Ship-to-transhipment date |
| BR | `TRANSHIPMENTPERIOD_End` | Receive-at-transhipment date |

### Species quantities

| Columns | Header names | Product ID | Fallback column |
|---------|-------------|------------|-----------------|
| BU | `CC_noSkipjack` | — | Fallback for QDID |
| BV | `CC_noYellowfin` | — | Fallback for QDID |
| BW | `CC_noBig_eye` | — | Fallback for QDID |
| BX | `CC_noALB` | — | Fallback for QDID |
| BY | `QDID_skipjack` | Skipjack | — |
| BZ | `QDID_Yellowfin` | Yellowfin | — |
| CA | `QDID_Big_eye` | Big Eye | — |
| CB | `QDID_ALB` | ALB | — |
| CC | `QDID_Bonito` | Bonito | — |

All other columns in the supplier sheet (ARS100 breakdowns, vessel certifications, remarks, etc.) are **not used** by this tool and do not affect event generation.

---

## 12. Open questions / review notes

Use this section to capture GFP team comments and design decisions still to be made.

| # | Question | Notes / decision |
|---|----------|------------------|
| 1 | Is the **on-carrier Transform** in Stage 1 still needed if orphans also runs a Transform at connection? | |
| 2 | What are the exact **orphans matching rules** beyond `PurchaseOrder`? | |
| 3 | Can the SAP receive event arrive in Wholechain **before** the Stage 1 ship upload? | |
| 4 | What happens if **multiple ship events** exist for the same PO? | |
| 5 | What happens when **supplier sheet quantities** differ from **SAP received quantities**? | Orphans Transform maps ship → receive |
| 6 | Should **product IDs** remain species names, or should they map to ERP product codes? | Currently species names |
| 7 | What is the expected behavior when a PO has **multiple invoices** in the supplier sheet? | Currently one invoice per PO group (from first row) |
| 8 | How does SAP aggregate **line items into one receive per PO**? | Required SAP structural change |
| 9 | Are there scenarios where goods skip the **carrier vessel** (direct to plant)? | Not supported today |

---

## Related files

| File | Description |
|------|-------------|
| [`src/mapping.ts`](src/mapping.ts) | Core conversion logic |
| [`src/App.tsx`](src/App.tsx) | Upload/download UI |
| [`README.md`](README.md) | Developer setup and deployment |
| [`scripts/verify-po-grouping.ts`](scripts/verify-po-grouping.ts) | Integration tests for PO grouping and event IDs |

---

*Last updated: reflects the orphans-based traceability flow. Stage 1 ends at ship to plant; SAP receive + Wholechain orphans handles Stage 2 connection.*
