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
  - /Users/zahidhamidi96/Projects/well_count_tool/interact_well_count/well_count_optimized.py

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
cd /Users/zahidhamidi96/Projects/well_count_tool/backend
npm install
npm start
```

Backend starts on:
- http://localhost:8787

Windows PowerShell example:

```powershell
cd C:\Users\<you>\Projects\well_count_tool\backend
$env:PYTHON_EXEC="C:\Users\<you>\Projects\ddh_internal_tool\.venv\Scripts\python.exe"
npm install
npm start
```

Windows Command Prompt example:

```bat
cd C:\Users\<you>\Projects\well_count_tool\backend
set PYTHON_EXEC=C:\Users\<you>\Projects\ddh_internal_tool\.venv\Scripts\python.exe
npm install
npm start
```

## Run Frontend

```bash
cd /Users/zahidhamidi96/Projects/well_count_tool/frontend
npm install
npm run dev
```

Frontend starts on:
- http://localhost:5173

Windows PowerShell example:

```powershell
cd C:\Users\<you>\Projects\well_count_tool\frontend
$env:VITE_API_BASE="http://localhost:8787"
npm install
npm run dev
```

Windows Command Prompt example:

```bat
cd C:\Users\<you>\Projects\well_count_tool\frontend
set VITE_API_BASE=http://localhost:8787
npm install
npm run dev
```

## One-Command Launcher

From app root, run:

```bash
cd /Users/zahidhamidi96/Projects/well_count_tool
./start_well_count_app.sh
```

This launches backend and frontend together, and stops both when you press Ctrl+C.

Windows PowerShell launcher:

```powershell
cd C:\Users\<you>\Projects\well_count_tool
.\start_well_count_app_windows.ps1
```

On Windows, use the PowerShell launcher above, or start backend and frontend in separate terminals using the examples above if you prefer manual control.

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
