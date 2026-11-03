import { useMemo, useRef, useState, type FormEvent } from "react";
import {
  convertSupplierWorkbook,
  downloadConversionResult,
  downloadFaoZoneTemplate,
  CONSIGNEE_CODES,
  CONSIGNEE_SHIP_TO,
  outputFileNameFor,
  type ConsigneeCode,
  type ConversionBundle,
  type OffloadingPortChoice,
  type OutputFormat,
} from "./mapping";

type Status = "idle" | "processing" | "ready" | "error";

function formatConsigneeList(consignees: readonly string[]): string {
  if (consignees.length <= 1) {
    return consignees[0] ?? "no consignee";
  }

  if (consignees.length === 2) {
    return `${consignees[0]} and ${consignees[1]}`;
  }

  return `${consignees.slice(0, -1).join(", ")}, and ${consignees[consignees.length - 1]}`;
}

export default function App() {
  const supplierInputRef = useRef<HTMLInputElement | null>(null);
  const faoInputRef = useRef<HTMLInputElement | null>(null);
  const [status, setStatus] = useState<Status>("idle");
  const [supplierFile, setSupplierFile] = useState<File | null>(null);
  const [faoFile, setFaoFile] = useState<File | null>(null);
  const [result, setResult] = useState<ConversionBundle | null>(null);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [outputFormat, setOutputFormat] = useState<OutputFormat>("xlsx");
  const [portChoices, setPortChoices] = useState<Record<string, OffloadingPortChoice>>({});
  const [portDrafts, setPortDrafts] = useState<Record<string, OffloadingPortChoice>>({});
  const [coordinateChoices, setCoordinateChoices] = useState<Record<string, string>>({});
  const [coordinateDrafts, setCoordinateDrafts] = useState<Record<string, string>>({});

  const helperText = useMemo(() => {
    if (status === "processing") {
      return "Reading the workbook and building Wholechain event rows...";
    }

    if (status === "ready" && result) {
      const consignees = CONSIGNEE_CODES.filter((code) => result.outputs[code]);
      const consigneeLabel = consignees.length > 0 ? formatConsigneeList(consignees) : "no consignee";
      const skippedNote =
        result.skippedRows > 0
          ? ` Skipped ${result.skippedRows.toLocaleString()} row(s) already uploaded or not marked ready.`
          : "";
      const warningNote =
        result.warnings.length > 0
          ? ` ${result.warnings.length.toLocaleString()} lookup note(s) are listed below.`
          : "";
      const portNote =
        result.pendingPorts.length > 0
          ? ` ${result.pendingPorts.length.toLocaleString()} offloading port(s) need an address and country.`
          : "";
      const coordinateNote =
        result.pendingCoordinates.length > 0
          ? ` ${result.pendingCoordinates.length.toLocaleString()} transshipment coordinate(s) need one selection.`
          : "";
      return `Created ${result.outputRows.toLocaleString()} event/product rows from ${result.sourceRows.toLocaleString()} supplier rows (${consigneeLabel}).${skippedNote}${warningNote}${portNote}${coordinateNote}`;
    }

    if (!supplierFile || !faoFile) {
      return "Choose the supplier workbook and the FAO zone reference file to generate the Wholechain event file.";
    }

    return "Upload the Thai Union Big Supplier Sheet workbook to generate the Wholechain event file.";
  }, [faoFile, result, status, supplierFile]);

  async function convertFiles(
    supplier: File,
    fao: File,
    choices: Record<string, OffloadingPortChoice> = {},
    coordinates: Record<string, string> = {},
  ) {
    setResult(null);
    setErrorMessage(null);
    setStatus("processing");

    try {
      const conversionResult = await convertSupplierWorkbook(supplier, fao, choices, coordinates);
      setPortDrafts((current) => {
        const next = { ...current };
        for (const port of conversionResult.pendingPorts) {
          next[port] ??= choices[port] ?? { addressLine1: "", country: "" };
        }
        return next;
      });
      setResult(conversionResult);
      setStatus("ready");
    } catch (error) {
      setStatus("error");
      setErrorMessage(error instanceof Error ? error.message : "Unable to convert the workbook.");
    }
  }

  function handleSupplierFile(file: File | null) {
    setSupplierFile(file);
    setPortChoices({});
    setPortDrafts({});
    setCoordinateChoices({});
    setCoordinateDrafts({});
    if (!file || !faoFile) {
      setResult(null);
      setErrorMessage(null);
      setStatus("idle");
      return;
    }

    void convertFiles(file, faoFile);
  }

  function handleFaoFile(file: File | null) {
    setFaoFile(file);
    setPortChoices({});
    setPortDrafts({});
    setCoordinateChoices({});
    setCoordinateDrafts({});
    if (!file || !supplierFile) {
      setResult(null);
      setErrorMessage(null);
      setStatus("idle");
      return;
    }

    void convertFiles(supplierFile, file);
  }

  async function handleDownload(consignee: ConsigneeCode) {
    const output = result?.outputs[consignee];
    if (!output) {
      return;
    }

    await downloadConversionResult(output, outputFormat);
  }

  function applyPortChoices(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (!supplierFile || !faoFile || !result) {
      return;
    }

    const nextChoices = { ...portChoices };
    for (const port of result.pendingPorts) {
      nextChoices[port] = portDrafts[port] ?? { addressLine1: "", country: "" };
    }
    setPortChoices(nextChoices);
    void convertFiles(supplierFile, faoFile, nextChoices, coordinateChoices);
  }

  function applyCoordinateChoices(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (!supplierFile || !faoFile || !result) {
      return;
    }

    const nextChoices = { ...coordinateChoices };
    for (const item of result.pendingCoordinates) {
      const selected = coordinateDrafts[item.id];
      if (selected) {
        nextChoices[item.id] = selected;
      }
    }
    setCoordinateChoices(nextChoices);
    void convertFiles(supplierFile, faoFile, portChoices, nextChoices);
  }

  function resetUpload() {
    setSupplierFile(null);
    setFaoFile(null);
    setPortChoices({});
    setPortDrafts({});
    setCoordinateChoices({});
    setCoordinateDrafts({});
    setResult(null);
    setErrorMessage(null);
    setStatus("idle");
    if (supplierInputRef.current) {
      supplierInputRef.current.value = "";
    }
    if (faoInputRef.current) {
      faoInputRef.current.value = "";
    }
  }

  return (
    <main className="app-shell">
      <section className="hero-card">
        <div className="eyebrow">Wholechain Tools</div>
        <h1>Supplier sheet mapper</h1>
        <p>
          Convert the big supplier sheet into the Wholechain event workbook. Location coordinates
          come from an FAO zone reference file and the at-sea transshipment coordinates already
          on the supplier sheet.
        </p>

        <div className="upload-grid">
          <label className="upload-zone">
            <input
              ref={supplierInputRef}
              type="file"
              accept=".xlsx,.xls,.xlsm"
              onChange={(event) => handleSupplierFile(event.target.files?.[0] ?? null)}
            />
            <span className="upload-title">
              {supplierFile ? supplierFile.name : "Choose supplier workbook"}
            </span>
            <span className="upload-subtitle">Excel files only: .xlsx, .xls, or .xlsm</span>
          </label>

          <label className="upload-zone">
            <input
              ref={faoInputRef}
              type="file"
              accept=".csv,.xlsx,.xlsm"
              onChange={(event) => handleFaoFile(event.target.files?.[0] ?? null)}
            />
            <span className="upload-title">
              {faoFile ? faoFile.name : "Choose FAO zone reference"}
            </span>
            <span className="upload-subtitle">CSV or Excel with fao-zone, latitude, longitude</span>
          </label>
        </div>

        <div className={`status-panel status-${status}`}>
          <span className="status-dot" />
          <span>{status === "error" ? errorMessage : helperText}</span>
        </div>

        {status === "ready" && result && result.pendingPorts.length > 0 ? (
          <form className="port-question-panel" onSubmit={applyPortChoices}>
            <h2>Offloading port needs a split</h2>
            <p>
              These values in Original Offloading Port have no comma, so address line 1 and country
              cannot be chosen automatically.
            </p>
            {result.pendingPorts.map((port) => {
              const draft = portDrafts[port] ?? { addressLine1: "", country: "" };
              return (
                <fieldset key={port}>
                  <legend>{port}</legend>
                  <label>
                    Address line 1
                    <input
                      value={draft.addressLine1}
                      onChange={(event) =>
                        setPortDrafts((current) => ({
                          ...current,
                          [port]: { ...draft, addressLine1: event.target.value },
                        }))
                      }
                    />
                  </label>
                  <label>
                    Country
                    <input
                      value={draft.country}
                      onChange={(event) =>
                        setPortDrafts((current) => ({
                          ...current,
                          [port]: { ...draft, country: event.target.value },
                        }))
                      }
                    />
                  </label>
                </fieldset>
              );
            })}
            <button type="submit" className="primary-button">
              Apply port details
            </button>
          </form>
        ) : null}

        {status === "ready" && result && result.pendingCoordinates.length > 0 ? (
          <form className="coordinate-question-panel" onSubmit={applyCoordinateChoices}>
            <h2>Select one transshipment coordinate</h2>
            <p>
              These cells contain more than one coordinate. Please select one for this
              transshipment. We can only accept one.
            </p>
            {result.pendingCoordinates.map((item) => (
              <fieldset key={item.id}>
                <legend>
                  Supplier row {item.rows.join(", ")}: {item.source}
                </legend>
                <div className="choice-list">
                  {item.options.map((option) => (
                    <label key={option} className="choice-option">
                      <input
                        type="radio"
                        name={item.id}
                        value={option}
                        checked={coordinateDrafts[item.id] === option}
                        onChange={() =>
                          setCoordinateDrafts((current) => ({
                            ...current,
                            [item.id]: option,
                          }))
                        }
                      />
                      {option}
                    </label>
                  ))}
                </div>
              </fieldset>
            ))}
            <button type="submit" className="primary-button">
              Use selected coordinates
            </button>
          </form>
        ) : null}

        {status === "ready" && result && result.warnings.length > 0 ? (
          <div className="warning-panel">
            <strong>Lookup notes</strong>
            <ul>
              {result.warnings.map((warning) => (
                <li key={warning}>{warning}</li>
              ))}
            </ul>
          </div>
        ) : null}

        <div className="actions">
          <button type="button" className="secondary-button" onClick={downloadFaoZoneTemplate}>
            Download FAO zone template
          </button>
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
          {CONSIGNEE_CODES.map((code) => (
            <button
              key={code}
              type="button"
              className="primary-button"
              disabled={!result?.outputs[code]}
              onClick={() => void handleDownload(code)}
            >
              Download {code} {outputFileNameFor(code, outputFormat)}
            </button>
          ))}
          <button type="button" className="secondary-button" onClick={resetUpload}>
            Start over
          </button>
        </div>
      </section>

      <section className="details-grid" aria-label="Mapping details">
        <article>
          <h2>What It Generates</h2>
          <p>
            Separate event files for <strong>TU</strong>, <strong>TUM</strong>, and <strong>ITAIL</strong>{" "}
            consignees ({CONSIGNEE_CODES.map((code) => outputFileNameFor(code, "xlsx")).join(" / ")}, or
            CSV), with location, ship-from, and ship-to fields for the fishing vessel and carrier vessel.
          </p>
        </article>
        <article>
          <h2>Events Included</h2>
          <p>
            Catching uses the fishing vessel and FAO zone coordinates. Shipping to the carrier uses
            at-sea transshipment coordinates. Shipping to plant repeats that carrier location, and
            ship-to-plant uses <strong>{CONSIGNEE_SHIP_TO.TU}</strong> for TU,{" "}
            <strong>{CONSIGNEE_SHIP_TO.TUM}</strong> for TUM, and{" "}
            <strong>{CONSIGNEE_SHIP_TO.ITAIL}</strong> for ITAIL.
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
