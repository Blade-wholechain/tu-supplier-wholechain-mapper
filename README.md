# TU Supplier to Wholechain Mapper

A Netlify-ready web app that converts the Thai Union Big Supplier Sheet into the Wholechain event workbook.

The browser app preserves the transformation logic from `Tu_supplier_mapping.py`:

- Finds the supplier-sheet header row in the first 30 rows.
- Expands non-empty species quantity columns for Skipjack, Yellowfin, Big Eye, and ALB.
- Creates the five Wholechain event stages in stage-major order.
- Reuses event IDs for paired ship/receive movements.
- Skips incomplete stages instead of inventing missing dates.
- Writes a workbook named `TU Supplier to Wholechain generated.xlsx` with the sheet `TU Supplier to Wholechain event`.

## Run Locally

```bash
npm install
npm run dev
```

Open the local URL Vite prints, upload the supplier workbook, then download the generated Wholechain workbook.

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
