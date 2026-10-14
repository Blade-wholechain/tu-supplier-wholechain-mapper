# TU Supplier to Wholechain Mapper

A Netlify-ready web app that converts the Thai Union Big Supplier Sheet into the Wholechain event workbook.

For the full traceability flow (Stage 1 tool output, Wholechain upload, and SAP/CDP Stage 2 integration), see **[TRACEABILITY_OVERVIEW.md](TRACEABILITY_OVERVIEW.md)**.

The browser app converts supplier rows into Wholechain events grouped by **PO number**:

- Reads supplier-sheet headers from **row 6** of the first worksheet.
- Groups fishing-vessel rows by `PO_Number` and validates consistent carrier, plant, and consignee per PO.
- Expands non-empty species quantity columns for Skipjack, Yellowfin, Big Eye, ALB, and Bonito.
- Creates vessel-level catch, ship-to-carrier, and receive-on-carrier events per fishing vessel row.
- Creates **Transform** events on the carrier that merge individual lots into one joint lot per PO (`{PO_Number} - ({PO_Number} - {lot1})/({PO_Number} - {lot2})/...`).
- Prefixes individual lots as `{PO_Number} - {lot}` on catching, transhipment, and transform input rows.
- Creates one ship-to-plant row per PO and species using the joint lot and summed quantity.
- Ships to **TU (101)** or **TUM (102)** based on the `Consignee` column.
- Emits events in stage-major order: Catching, Ship to transhipment, Receive at transhipment, Transform, Ship to plant.
- Adds a `ProductInstance-Type` column (`input`/`output` on Transform rows, blank elsewhere).
- Uses species names from the supplier sheet (Skipjack, Yellowfin, Big Eye, ALB) as product IDs.
- Writes separate workbooks `Wholechain_events_TU.xlsx` and/or `Wholechain_events_TUM.xlsx` (or CSV).

## Run Locally

```bash
npm install
npm run dev
```

Open the local URL Vite prints, upload the supplier workbook, then download the TU and/or TUM Wholechain files.

## Build

```bash
npm run build
```

The production site is generated in `dist/`.

## Deploy To Netlify

1. Push this folder to a GitHub repository.
2. In Netlify, choose **Add new site** > **Import an existing project**.
3. Connect the GitHub repository.
4. Use these build settings:
   - Build command: `npm run build`
   - Publish directory: `dist`
5. Deploy.

`netlify.toml` already contains the same build settings, so Netlify should detect them automatically.

## Privacy

Spreadsheet conversion runs in the browser after the site loads. The workbook is not sent to a backend service by this app.
