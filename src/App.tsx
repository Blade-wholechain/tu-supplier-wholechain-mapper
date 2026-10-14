import { useMemo, useRef, useState } from "react";
import {
  convertSupplierWorkbook,
  downloadConversionResult,
  outputFileNameFor,
  type ConsigneeCode,
  type ConversionBundle,
  type OutputFormat,
} from "./mapping";

type Status = "idle" | "processing" | "ready" | "error";

export default function App() {
  const inputRef = useRef<HTMLInputElement | null>(null);
  const [status, setStatus] = useState<Status>("idle");
  const [selectedFile, setSelectedFile] = useState<File | null>(null);
  const [result, setResult] = useState<ConversionBundle | null>(null);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [outputFormat, setOutputFormat] = useState<OutputFormat>("xlsx");

  const helperText = useMemo(() => {
    if (status === "processing") {
      return "Reading the workbook and building Wholechain event rows...";
    }

    if (status === "ready" && result) {
      const consignees = (["TU", "TUM"] as const).filter((code) => result.outputs[code]);
      const consigneeLabel = consignees.length > 0 ? consignees.join(" and ") : "no consignee";
      return `Created ${result.outputRows.toLocaleString()} event/product rows from ${result.sourceRows.toLocaleString()} supplier rows (${consigneeLabel}).`;
    }

    return "Upload the Thai Union Big Supplier Sheet workbook to generate the Wholechain event file.";
  }, [result, status]);

  async function handleFile(file: File | null) {
    if (!file) {
      return;
    }

    setSelectedFile(file);
    setResult(null);
    setErrorMessage(null);
    setStatus("processing");

    try {
      const conversionResult = await convertSupplierWorkbook(file);
      setResult(conversionResult);
      setStatus("ready");
    } catch (error) {
      setStatus("error");
      setErrorMessage(error instanceof Error ? error.message : "Unable to convert the workbook.");
    }
  }

  async function handleDownload(consignee: ConsigneeCode) {
    const output = result?.outputs[consignee];
    if (!output) {
      return;
    }

    await downloadConversionResult(output, outputFormat);
  }

  function resetUpload() {
    setSelectedFile(null);
    setResult(null);
    setErrorMessage(null);
    setStatus("idle");
    if (inputRef.current) {
      inputRef.current.value = "";
    }
  }

  return (
    <main className="app-shell">
      <section className="hero-card">
        <div className="eyebrow">Wholechain Tools</div>
        <h1>Supplier sheet mapper</h1>
        <p>
          Convert the big supplier sheet into the Wholechain event workbook using the same
          mapping logic as the original Python script.
        </p>

        <label className="upload-zone">
          <input
            ref={inputRef}
            type="file"
            accept=".xlsx,.xls,.xlsm"
            onChange={(event) => void handleFile(event.target.files?.[0] ?? null)}
          />
          <span className="upload-title">
            {selectedFile ? selectedFile.name : "Choose supplier workbook"}
          </span>
          <span className="upload-subtitle">Excel files only: .xlsx, .xls, or .xlsm</span>
        </label>

        <div className={`status-panel status-${status}`}>
          <span className="status-dot" />
          <span>{status === "error" ? errorMessage : helperText}</span>
        </div>

        <div className="actions">
          <label className="format-select">
            <span>Download as</span>
            <select
              value={outputFormat}
              disabled={!result}
              onChange={(event) => setOutputFormat(event.target.value as OutputFormat)}
            >
              <option value="xlsx">Excel (.xlsx)</option>
              <option value="csv">CSV (.csv)</option>
            </select>
          </label>
          <button
            type="button"
            className="primary-button"
            disabled={!result?.outputs.TU}
            onClick={() => void handleDownload("TU")}
          >
            Download TU {outputFileNameFor("TU", outputFormat)}
          </button>
          <button
            type="button"
            className="primary-button"
            disabled={!result?.outputs.TUM}
            onClick={() => void handleDownload("TUM")}
          >
            Download TUM {outputFileNameFor("TUM", outputFormat)}
          </button>
          <button type="button" className="secondary-button" onClick={resetUpload}>
            Start over
          </button>
        </div>
      </section>

      <section className="details-grid" aria-label="Mapping details">
        <article>
          <h2>What It Generates</h2>
          <p>
            Separate event files for <strong>TU</strong> and <strong>TUM</strong> consignees
            ({outputFileNameFor("TU", "xlsx")} / {outputFileNameFor("TUM", "xlsx")}, or CSV), with a
            sheet named <strong>TU Supplier to Wholechain event</strong>.
          </p>
        </article>
        <article>
          <h2>Events Included</h2>
          <p>
            Catching, shipping to transhipment, receiving at transhipment, transform on carrier,
            and shipping to plant — grouped by PO number. Ship-to-plant uses{" "}
            <strong>TU (101)</strong> or <strong>TUM (102)</strong>.
          </p>
        </article>
        <article>
          <h2>Runs Locally</h2>
          <p>
            The spreadsheet is processed in the browser. No workbook is uploaded to a server after
            the page loads.
          </p>
        </article>
      </section>
    </main>
  );
}
