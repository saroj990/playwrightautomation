import React, { useEffect, useRef, useState } from "react";

const STATUS_LABELS = {
  idle: "Idle",
  running: "Running",
  completed: "Completed",
  failed: "Failed",
  stopped: "Stopped",
};

export default function App() {
  const [view, setView] = useState("dashboard"); // "dashboard" | "bhulekh-cess"
  const [uploading, setUploading] = useState(false);
  const [uploadError, setUploadError] = useState(null);
  const [uploadedFile, setUploadedFile] = useState(null);

  const [options, setOptions] = useState({
    headless: true,
    skip_success: true,
    only_failed: false,
    test_mode: false,
    fast: false,
  });

  const [jobStatus, setJobStatus] = useState("idle");
  const [logs, setLogs] = useState([]);
  const [summary, setSummary] = useState(null);
  const [actionError, setActionError] = useState(null);

  const nextLogIndexRef = useRef(0);
  const logBoxRef = useRef(null);

  useEffect(() => {
    if (logBoxRef.current) {
      logBoxRef.current.scrollTop = logBoxRef.current.scrollHeight;
    }
  }, [logs]);

  useEffect(() => {
    let timer = null;

    const pollStatus = async () => {
      try {
        const res = await fetch(
          `/api/bhulekh/status?since=${nextLogIndexRef.current}`
        );
        if (!res.ok) return;
        const data = await res.json();
        setJobStatus(data.status);
        if (data.logs && data.logs.length > 0) {
          setLogs((prev) => [...prev, ...data.logs]);
        }
        nextLogIndexRef.current = data.next_index ?? nextLogIndexRef.current;
        if (data.summary) {
          setSummary(data.summary);
        }
      } catch {
        // Ignore transient network errors while polling
      }
    };

    pollStatus();
    if (jobStatus === "running") {
      timer = setInterval(pollStatus, 1500);
    }

    return () => {
      if (timer) clearInterval(timer);
    };
  }, [jobStatus]);

  const handleFileChange = async (event) => {
    const file = event.target.files?.[0];
    if (!file) return;

    setUploading(true);
    setUploadError(null);
    setActionError(null);
    setUploadedFile(null);
    setSummary(null);

    const formData = new FormData();
    formData.append("file", file);

    try {
      const res = await fetch("/api/bhulekh/upload", {
        method: "POST",
        body: formData,
      });
      const data = await res.json();
      if (!res.ok) {
        const detail = data.detail;
        if (detail && typeof detail === "object") {
          setUploadError({
            message: detail.message || "Validation failed.",
            errors: detail.errors || [],
          });
        } else {
          setUploadError({
            message: typeof detail === "string" ? detail : "Upload failed.",
            errors: [],
          });
        }
        return;
      }

      setUploadedFile(data);
      setSummary(data.summary);
    } catch (err) {
      setUploadError({
        message: `Could not reach backend API: ${err.message}`,
        errors: [],
      });
    } finally {
      setUploading(false);
    }
  };

  const handleRun = async () => {
    if (!uploadedFile?.file_id) return;
    setActionError(null);
    setLogs([]);
    nextLogIndexRef.current = 0;

    try {
      const res = await fetch("/api/bhulekh/run", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          file_id: uploadedFile.file_id,
          ...options,
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        setActionError(
          typeof data.detail === "string" ? data.detail : "Failed to start run."
        );
        return;
      }
      setJobStatus("running");
    } catch (err) {
      setActionError(`Failed to start run: ${err.message}`);
    }
  };

  const handleStop = async () => {
    setActionError(null);
    try {
      await fetch("/api/bhulekh/stop", { method: "POST" });
      setJobStatus("stopped");
    } catch (err) {
      setActionError(`Failed to stop run: ${err.message}`);
    }
  };

  const isRunning = jobStatus === "running";

  return (
    <div className="app-shell">
      <header className="topbar">
        <div className="topbar-left">
          <div className="brand-dot" />
          <div>
            <h1 className="brand-title">Bhulekh Automation</h1>
            <p className="brand-subtitle">Land Revenue Operations Dashboard</p>
          </div>
        </div>
        <div className="topbar-right">
          <span className={`status-pill status-${jobStatus}`}>
            {STATUS_LABELS[jobStatus] || jobStatus}
          </span>
        </div>
      </header>

      <main className="main-content">
        {view === "dashboard" ? (
          <section>
            <div className="section-header">
              <h2>Automations</h2>
              <p>Select an operation below to upload data and run automation.</p>
            </div>

            <div className="card-grid">
              <button
                type="button"
                className="automation-card"
                onClick={() => setView("bhulekh-cess")}
              >
                <div className="card-top">
                  <span className="card-badge">RoR &amp; Cess</span>
                  <span className={`card-dot status-${jobStatus}`} />
                </div>
                <h3>Bhulekh Cess</h3>
                <p>
                  Upload a Register No. III-A Excel workbook, validate headers,
                  and automatically fetch old/new owner, remarks, tax, and cess
                  from Bhulekh Odisha.
                </p>
                <div className="card-footer">
                  <span className="card-cta">Open &amp; Run →</span>
                </div>
              </button>

              <div className="automation-card automation-card-muted">
                <div className="card-top">
                  <span className="card-badge muted">Coming Soon</span>
                </div>
                <h3>More Automations</h3>
                <p>
                  Additional land revenue scripts and batch tools can be added
                  here as new cards.
                </p>
              </div>
            </div>
          </section>
        ) : (
          <section className="runner-section">
            <div className="runner-header">
              <button
                type="button"
                className="back-btn"
                onClick={() => setView("dashboard")}
              >
                ← Back to Dashboard
              </button>
              <div>
                <h2>Bhulekh Cess</h2>
                <p>
                  Upload your <code>.xlsx</code> workbook to validate headers,
                  then run the Playwright automation.
                </p>
              </div>
            </div>

            <div className="panel">
              <h3>1. Upload &amp; Validate Excel Workbook</h3>
              <label className="upload-box">
                <input
                  type="file"
                  accept=".xlsx"
                  onChange={handleFileChange}
                  disabled={uploading || isRunning}
                />
                <span>
                  {uploading
                    ? "Validating workbook headers..."
                    : uploadedFile
                    ? `Selected: ${uploadedFile.filename} (click to replace)`
                    : "Choose .xlsx file to upload and validate"}
                </span>
              </label>

              {uploadError && (
                <div className="alert alert-error">
                  <strong>{uploadError.message}</strong>
                  {uploadError.errors?.length > 0 && (
                    <ul>
                      {uploadError.errors.map((err, idx) => (
                        <li key={idx}>{err}</li>
                      ))}
                    </ul>
                  )}
                </div>
              )}

              {uploadedFile && (
                <div className="alert alert-success">
                  <strong>
                    Headers validated ({uploadedFile.sheet_name})
                  </strong>
                  <div className="stats-row">
                    <span>Total rows: {summary?.total_rows ?? 0}</span>
                    <span>Pending: {summary?.pending_rows ?? 0}</span>
                    <span>Success: {summary?.success_rows ?? 0}</span>
                    <span>Failed: {summary?.failed_rows ?? 0}</span>
                  </div>
                  {uploadedFile.warnings?.length > 0 && (
                    <ul className="warnings-list">
                      {uploadedFile.warnings.map((w, idx) => (
                        <li key={idx}>{w}</li>
                      ))}
                    </ul>
                  )}
                </div>
              )}
            </div>

            <div className="panel">
              <h3>2. Run Options &amp; Execution</h3>
              <div className="options-grid">
                <label className="checkbox-label">
                  <input
                    type="checkbox"
                    checked={options.headless}
                    disabled={isRunning}
                    onChange={(e) =>
                      setOptions((o) => ({ ...o, headless: e.target.checked }))
                    }
                  />
                  Headless browser
                </label>
                <label className="checkbox-label">
                  <input
                    type="checkbox"
                    checked={options.skip_success}
                    disabled={isRunning || options.only_failed}
                    onChange={(e) =>
                      setOptions((o) => ({
                        ...o,
                        skip_success: e.target.checked,
                      }))
                    }
                  />
                  Skip Success rows
                </label>
                <label className="checkbox-label">
                  <input
                    type="checkbox"
                    checked={options.only_failed}
                    disabled={isRunning}
                    onChange={(e) =>
                      setOptions((o) => ({
                        ...o,
                        only_failed: e.target.checked,
                      }))
                    }
                  />
                  Retry only Failed rows
                </label>
                <label className="checkbox-label">
                  <input
                    type="checkbox"
                    checked={options.test_mode}
                    disabled={isRunning}
                    onChange={(e) =>
                      setOptions((o) => ({ ...o, test_mode: e.target.checked }))
                    }
                  />
                  Test mode (first 5 rows)
                </label>
                <label className="checkbox-label">
                  <input
                    type="checkbox"
                    checked={options.fast}
                    disabled={isRunning}
                    onChange={(e) =>
                      setOptions((o) => ({ ...o, fast: e.target.checked }))
                    }
                  />
                  Fast mode
                </label>
              </div>

              {actionError && (
                <div className="alert alert-error">{actionError}</div>
              )}

              <div className="actions-row">
                <button
                  type="button"
                  className="btn btn-primary"
                  disabled={!uploadedFile || isRunning}
                  onClick={handleRun}
                >
                  {isRunning ? "Running..." : "Run Bhulekh Cess"}
                </button>

                {isRunning && (
                  <button
                    type="button"
                    className="btn btn-danger"
                    onClick={handleStop}
                  >
                    Stop
                  </button>
                )}

                {uploadedFile && !isRunning && jobStatus !== "idle" && (
                  <a
                    className="btn btn-secondary"
                    href={`/api/bhulekh/download/${uploadedFile.file_id}`}
                  >
                    Download Updated Excel
                  </a>
                )}
              </div>
            </div>

            <div className="panel">
              <h3>3. Live Logs</h3>
              <pre className="log-box" ref={logBoxRef}>
                {logs.length > 0
                  ? logs.join("\n")
                  : "No logs yet. Upload a valid workbook and click 'Run Bhulekh Cess'."}
              </pre>
            </div>
          </section>
        )}
      </main>
    </div>
  );
}
