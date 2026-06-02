import { useMemo, useRef, useState } from "react";
import {
  convertSupplierWorkbook,
  downloadWorkbook,
  type ConversionResult,
  OUTPUT_FILE_NAME,
} from "./mapping";

type Status = "idle" | "processing" | "ready" | "error";

export default function App() {
  const inputRef = useRef<HTMLInputElement | null>(null);
  const [status, setStatus] = useState<Status>("idle");
  const [selectedFile, setSelectedFile] = useState<File | null>(null);
  const [result, setResult] = useState<ConversionResult | null>(null);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  const helperText = useMemo(() => {
    if (status === "processing") {
      return "Reading the workbook and building Wholechain event rows...";
    }

    if (status === "ready" && result) {
      return `Created ${result.outputRows.toLocaleString()} event/product rows from ${result.sourceRows.toLocaleString()} supplier rows.`;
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

  async function handleDownload() {
    if (!result) {
      return;
    }

    await downloadWorkbook(result.workbook, result.outputFileName);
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
        <h1>TU Supplier Sheet Mapper</h1>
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
          <button
            type="button"
            className="primary-button"
            disabled={!result}
            onClick={() => void handleDownload()}
          >
            Download {OUTPUT_FILE_NAME}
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
            A workbook named <strong>{OUTPUT_FILE_NAME}</strong> with a sheet named{" "}
            <strong>TU Supplier to Wholechain event</strong>.
          </p>
        </article>
        <article>
          <h2>Events Included</h2>
          <p>
            Catching, shipping to transhipment, receiving at transhipment, shipping to landing,
            and receiving at landing.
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
