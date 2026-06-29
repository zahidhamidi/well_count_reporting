# Well Count React App

This app has two parts:

- Backend API: receives uploaded file, runs well count generator, provides previews and downloads.
- Frontend React UI: upload, view each output file in tabs, download single file or all files.

## Structure

- backend
- frontend

## Prerequisites

- Node.js 18+
- Python environment available either as:
  - /Users/zahidhamidi96/Projects/ddh_internal_tool/.venv/bin/python (macOS/Linux), or
  - /Users/zahidhamidi96/Projects/ddh_internal_tool/.venv/Scripts/python.exe (Windows)
- Well count engine script:
  - /Users/zahidhamidi96/Projects/interact_well_count/well_count_optimized.py

Optional environment variable for backend Python path:

```bash
PYTHON_EXEC=/absolute/path/to/python
```

Optional frontend API override:

```bash
VITE_API_BASE=http://<host>:8787
```

## Run Backend

```bash
cd /Users/zahidhamidi96/Projects/well_count_app/backend
npm install
npm start
```

Backend starts on:
- http://localhost:8787

## Run Frontend

```bash
cd /Users/zahidhamidi96/Projects/well_count_app/frontend
npm install
npm run dev
```

Frontend starts on:
- http://localhost:5173

## One-Command Launcher

From app root, run:

```bash
cd /Users/zahidhamidi96/Projects/well_count_app
./start_well_count_app.sh
```

This launches backend and frontend together, and stops both when you press Ctrl+C.

## Features

- Upload monthly input .xlsx
- Optional reference date tag input
- Output file previews in separate file tabs
- Sheet-level tabs per output file
- Download each file separately
- Download all files as a single zip

## Notes

- Table previews are capped to first 200 rows per sheet for responsiveness.
- Generated files are stored under backend/runs per run ID.
