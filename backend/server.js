import archiver from "archiver";
import cors from "cors";
import express from "express";
import fs from "fs";
import multer from "multer";
import path from "path";
import { spawn } from "child_process";
import { fileURLToPath } from "url";
import { v4 as uuidv4 } from "uuid";
import XLSX from "xlsx";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
const PORT = 8787;

const toolRoot = path.resolve(__dirname, "..");
const sharedProjectsRoot = path.resolve(toolRoot, "..");
const optimizedScript = path.join(toolRoot, "interact_well_count", "well_count_optimized.py");

function resolvePythonExec() {
  if (process.env.PYTHON_EXEC) {
    return process.env.PYTHON_EXEC;
  }

  const candidates = [
    path.join(sharedProjectsRoot, "ddh_internal_tool", ".venv", "bin", "python"),
    path.join(sharedProjectsRoot, "ddh_internal_tool", ".venv", "Scripts", "python.exe")
  ];

  const found = candidates.find((candidate) => fs.existsSync(candidate));
  if (found) {
    return found;
  }

  // Fall back to PATH-resolved Python executables.
  return process.platform === "win32" ? "python" : "python3";
}

const pythonExec = resolvePythonExec();

const runsDir = path.join(__dirname, "runs");
fs.mkdirSync(runsDir, { recursive: true });
const runState = new Map();

const upload = multer({ dest: path.join(__dirname, "tmp") });

app.use(cors());
app.use(express.json());

function markerProgressFromLogs(logText) {
  let progress = 3;

  if (
    logText.includes("Country guardrail updates applied to input") ||
    logText.includes("Country guardrail update: no input country normalization changes applied")
  ) {
    progress = Math.max(progress, 8);
  }

  if (logText.includes("Country name diagnostics:") || logText.includes("Country code diagnostics:")) {
    progress = Math.max(progress, 14);
  }

  if (logText.includes("Processing basin")) {
    progress = Math.max(progress, 20);
  }

  const doneBasins = (logText.match(/Done basin\s+/g) || []).length;
  if (doneBasins > 0) {
    progress = Math.max(progress, Math.min(82, 20 + doneBasins * 12));
  }

  if (logText.includes("Generated outputs:")) {
    progress = Math.max(progress, 90);
  }

  if (logText.includes("Verification passed against legacy geounit tabs.")) {
    progress = Math.max(progress, 96);
  }

  if (logText.includes("Summary well count verification passed against reference date")) {
    progress = Math.max(progress, 98);
  }

  return Math.min(99, progress);
}

function updateProgressFromLogs(state, chunk) {
  state.logs += chunk;
  state.lastLogAt = Date.now();

  const markerProgress = markerProgressFromLogs(state.logs);
  state.markerProgress = markerProgress;

  if (markerProgress > state.progress) {
    state.progress = markerProgress;
    state.lastProgressAt = Date.now();
    return;
  }

  // When logs keep arriving within the same stage, nudge progress forward gently.
  const stageCap = Math.min(95, markerProgress + 8);
  if (state.progress < stageCap) {
    state.progress += 1;
    state.lastProgressAt = Date.now();
  }
}

function nudgeProgressWhileRunning(state) {
  if (state.status !== "running") return;

  const now = Date.now();
  const idleMs = now - state.lastProgressAt;
  if (idleMs < 1800) return;

  // Keep a small heartbeat even in quiet phases so users can see movement.
  const stageCap = Math.min(95, (state.markerProgress || 3) + 8);
  if (state.progress < stageCap) {
    state.progress += 1;
    state.lastProgressAt = now;
  }
}

function loadWorkbookPreview(filePath) {
  const wb = XLSX.readFile(filePath);
  const sheets = wb.SheetNames.map((sheetName) => {
    const ws = wb.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
    const columns = rows.length ? Object.keys(rows[0]) : [];
    return {
      name: sheetName,
      columns,
      rows: rows.slice(0, 200)
    };
  });

  return {
    name: path.basename(filePath),
    sheets
  };
}

app.post("/api/process-start", upload.single("file"), async (req, res) => {
  if (!req.file) {
    res.status(400).json({ error: "No file uploaded" });
    return;
  }

  const runId = uuidv4();
  const runDir = path.join(runsDir, runId);
  const outputDir = path.join(runDir, "output");
  fs.mkdirSync(outputDir, { recursive: true });

  const originalExt = path.extname(req.file.originalname || "") || ".xlsx";
  const inputFile = path.join(runDir, `input${originalExt}`);
  fs.renameSync(req.file.path, inputFile);

  const args = [
    "-u",
    optimizedScript,
    "--input",
    inputFile,
    "--output-dir",
    outputDir
  ];

  runState.set(runId, {
    status: "running",
    logs: "",
    progress: 3,
    markerProgress: 3,
    startedAt: Date.now(),
    lastLogAt: Date.now(),
    lastProgressAt: Date.now(),
    files: [],
    error: null
  });

  res.json({ runId });

  const child = spawn(pythonExec, args, {
    cwd: toolRoot,
    stdio: ["ignore", "pipe", "pipe"]
  });

  child.on("error", (err) => {
    const state = runState.get(runId);
    if (!state) return;

    state.status = "error";
    state.progress = 100;
    state.error = `Unable to start Python process (${pythonExec}): ${err.message}`;
    state.logs += `\n[launcher error] ${err.message}\n`;
  });

  child.stdout.on("data", (d) => {
    const chunk = d.toString();
    const state = runState.get(runId);
    if (!state) return;
    updateProgressFromLogs(state, chunk);
  });

  child.stderr.on("data", (d) => {
    const chunk = d.toString();
    const state = runState.get(runId);
    if (!state) return;
    updateProgressFromLogs(state, chunk);
  });

  child.on("close", (code) => {
    const state = runState.get(runId);
    if (!state) return;

    if (code !== 0) {
      state.status = "error";
      state.error = `Processing failed (code ${code})`;
      state.progress = 100;
      return;
    }

    const files = fs
      .readdirSync(outputDir)
      .filter((f) => f.toLowerCase().endsWith(".xlsx"))
      .map((f) => path.join(outputDir, f))
      .sort();

    state.files = files.map(loadWorkbookPreview);
    state.status = "done";
    state.progress = 100;
  });
});

app.get("/api/run/:runId", (req, res) => {
  const state = runState.get(req.params.runId);
  if (!state) {
    res.status(404).json({ error: "Run not found" });
    return;
  }

  nudgeProgressWhileRunning(state);

  res.json({
    runId: req.params.runId,
    status: state.status,
    progress: state.progress,
    logs: state.logs,
    files: state.files,
    error: state.error
  });
});

app.get("/api/download/:runId/:fileName", (req, res) => {
  const { runId, fileName } = req.params;
  const safeName = path.basename(fileName);
  const filePath = path.join(runsDir, runId, "output", safeName);

  if (!fs.existsSync(filePath)) {
    res.status(404).json({ error: "File not found" });
    return;
  }

  res.download(filePath);
});

app.get("/api/download-all/:runId", (req, res) => {
  const { runId } = req.params;
  const outputDir = path.join(runsDir, runId, "output");

  if (!fs.existsSync(outputDir)) {
    res.status(404).json({ error: "Run not found" });
    return;
  }

  res.attachment(`well_count_outputs_${runId}.zip`);
  const archive = archiver("zip", { zlib: { level: 9 } });
  archive.pipe(res);
  archive.directory(outputDir, false);
  archive.finalize();
});

app.listen(PORT, () => {
  console.log(`Well count backend running at http://localhost:${PORT}`);
  console.log(`Using Python executable: ${pythonExec}`);
});
