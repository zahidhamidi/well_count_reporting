import { useMemo, useState } from "react";

const API_BASE =
  (import.meta.env.VITE_API_BASE && String(import.meta.env.VITE_API_BASE).trim()) ||
  `${window.location.protocol}//${window.location.hostname}:8787`;

function getTabLabel(fileName) {
  const upper = String(fileName || "").toUpperCase();
  const basinMatch = upper.match(/\b(AMR|ASIA|EAF|MENA|NAL)\b/);
  if (basinMatch) {
    return basinMatch[1];
  }
  if (upper.includes("COST") || upper.includes("RECHARGE")) {
    return "COST";
  }
  return String(fileName || "").replace(/\.xlsx$/i, "");
}

function toDisplayFiles(files) {
  return (files || [])
    .filter((f) => !String(f.name || "").toLowerCase().startsWith("normalized_input_"))
    .map((f) => ({ ...f, tabLabel: getTabLabel(f.name) }));
}

function downloadFile(runId, fileName) {
  const url = `${API_BASE}/api/download/${encodeURIComponent(runId)}/${encodeURIComponent(fileName)}`;
  window.open(url, "_blank");
}

export default function App() {
  const [file, setFile] = useState(null);
  const [loading, setLoading] = useState(false);
  const [progress, setProgress] = useState(0);
  const [logs, setLogs] = useState("");
  const [error, setError] = useState("");
  const [result, setResult] = useState(null);
  const [activeFile, setActiveFile] = useState(0);
  const [activeSheet, setActiveSheet] = useState(0);

  const activeFileData = useMemo(() => {
    if (!result?.files?.length) return null;
    return result.files[activeFile] || null;
  }, [result, activeFile]);

  const activeSheetData = useMemo(() => {
    if (!activeFileData?.sheets?.length) return null;
    return activeFileData.sheets[activeSheet] || null;
  }, [activeFileData, activeSheet]);

  async function onSubmit(e) {
    e.preventDefault();
    if (!file) return;

    setLoading(true);
    setProgress(0);
    setLogs("");
    setError("");
    setResult(null);

    const form = new FormData();
    form.append("file", file);

    try {
      const startResp = await fetch(`${API_BASE}/api/process-start`, {
        method: "POST",
        body: form
      });

      const startData = await startResp.json();
      if (!startResp.ok) {
        throw new Error(startData?.error || "Failed to start processing");
      }

      const runId = startData.runId;
      if (!runId) {
        throw new Error("Missing run id");
      }

      const poll = async () => {
        const statusResp = await fetch(`${API_BASE}/api/run/${encodeURIComponent(runId)}`);
        const statusData = await statusResp.json();

        if (!statusResp.ok) {
          throw new Error(statusData?.error || "Failed to fetch run status");
        }

        setProgress(statusData.progress || 0);
        setLogs(statusData.logs || "");

        if (statusData.status === "done") {
          setResult({
            runId,
            files: toDisplayFiles(statusData.files || [])
          });
          setActiveFile(0);
          setActiveSheet(0);
          return;
        }

        if (statusData.status === "error") {
          throw new Error(statusData.error || "Processing failed");
        }

        await new Promise((resolve) => setTimeout(resolve, 1200));
        await poll();
      };

      await poll();
      setActiveFile(0);
      setActiveSheet(0);
    } catch (err) {
      setError(String(err.message || err));
    } finally {
      setLoading(false);
    }
  }

  return (
    <div className="page">
      <header>
        <h1>InterACT Well Count Reporting</h1>
        <p>Generate monthly InterACT well count reporting for cost recharging to global GeoUnit</p>
      </header>

      <form className="panel" onSubmit={onSubmit}>
        <label>
          Monthly input file (.xlsx)
          <input type="file" accept=".xlsx" onChange={(e) => setFile(e.target.files?.[0] || null)} required />
        </label>

        <button type="submit" disabled={!file || loading}>
          {loading ? "Processing..." : "Generate Outputs"}
        </button>
      </form>

      {loading ? (
        <section className="panel">
          <div className="progress-head">
            <strong>Processing in progress</strong>
            <span>{progress}%</span>
          </div>
          <div className="progress-bar">
            <div className="progress-fill" style={{ width: `${progress}%` }} />
          </div>
          <pre className="logs">{logs || "Preparing job..."}</pre>
        </section>
      ) : null}

      {error ? <div className="error">{error}</div> : null}

      {result ? (
        <section className="panel">
          <div className="basin-row">
            <div className="tabs-scroll basin-tabs">
              <div className="tabs">
                {result.files.map((f, idx) => (
                  <button
                    key={f.name}
                    className={idx === activeFile ? "active" : ""}
                    onClick={() => {
                      setActiveFile(idx);
                      setActiveSheet(0);
                    }}
                  >
                    {f.tabLabel}
                  </button>
                ))}
              </div>
            </div>

            <div className="icon-actions">
              <button
                className="icon-btn"
                aria-label="Download all files"
                title="Download all files"
                onClick={() => window.open(`${API_BASE}/api/download-all/${encodeURIComponent(result.runId)}`, "_blank")}
              >
                <svg viewBox="0 0 24 24" width="18" height="18" aria-hidden="true">
                  <path d="M12 3v10m0 0l4-4m-4 4l-4-4M5 15v4h14v-4" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                </svg>
              </button>

              {activeFileData ? (
                <button
                  className="icon-btn"
                  aria-label={`Download ${activeFileData.name}`}
                  title={`Download ${activeFileData.name}`}
                  onClick={() => downloadFile(result.runId, activeFileData.name)}
                >
                  <svg viewBox="0 0 24 24" width="18" height="18" aria-hidden="true">
                    <path d="M12 3v10m0 0l4-4m-4 4l-4-4M6 20h12" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                  </svg>
                </button>
              ) : null}
            </div>
          </div>

          {activeFileData ? (
            <>
              <div className="tabs-scroll">
                <div className="tabs subtabs">
                  {activeFileData.sheets.map((s, idx) => (
                    <button key={s.name} className={idx === activeSheet ? "active" : ""} onClick={() => setActiveSheet(idx)}>
                      {s.name}
                    </button>
                  ))}
                </div>
              </div>

              {activeSheetData ? (
                <div className="table-wrap">
                  <table>
                    <thead>
                      <tr>
                        {activeSheetData.columns.map((c) => (
                          <th key={c}>{c}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {activeSheetData.rows.map((r, i) => (
                        <tr key={i}>
                          {activeSheetData.columns.map((c) => (
                            <td key={c}>{String(r[c] ?? "")}</td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              ) : null}
            </>
          ) : null}
        </section>
      ) : null}
    </div>
  );
}
