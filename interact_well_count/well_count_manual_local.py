from __future__ import annotations

import subprocess
import sys
import os
from pathlib import Path

# ==============================
# USER CONFIGURATION
# ==============================
# Set your monthly input Excel path here (fallback only), then run:
# python well_count_manual_local.py
#
# Preferred usage:
# python well_count_manual_local.py <input path>
#
# If the path contains spaces, users can still paste it after the script name.
# The script joins all trailing CLI tokens back into one path string.
INPUT_FILE = ""

# Optional reference summary date tag, e.g. "20260625".
# Leave as "" to skip reference summary check.
REFERENCE_DATE_TAG = ""

# Optional explicit engine path to well_count_optimized.py.
# Leave empty for auto-discovery.
ENGINE_SCRIPT = ""

# Optional output directory override.
# Leave empty to default to user's Downloads folder.
OUTPUT_DIR = ""


def resolve_engine_script() -> Path:
    # Priority order:
    # 1) CLI/script constant ENGINE_SCRIPT
    # 2) Environment variable WELL_COUNT_ENGINE
    # 3) Auto-discovery near this script
    candidates = []

    if ENGINE_SCRIPT.strip():
        candidates.append(Path(ENGINE_SCRIPT.strip()).expanduser())

    env_engine = os.environ.get("WELL_COUNT_ENGINE", "").strip()
    if env_engine:
        candidates.append(Path(env_engine).expanduser())

    here = Path(__file__).resolve().parent
    candidates.extend(
        [
            here / "well_count_optimized.py",
        ]
    )

    for c in candidates:
        p = c.resolve()
        if p.exists():
            return p

    raise FileNotFoundError(
        "Could not locate well_count_optimized.py. "
        "Set ENGINE_SCRIPT in this file or set WELL_COUNT_ENGINE env var."
    )


def resolve_output_dir() -> Path:
    env_out = os.environ.get("WELL_COUNT_OUTPUT_DIR", "").strip()
    if OUTPUT_DIR.strip():
        out = Path(OUTPUT_DIR.strip()).expanduser().resolve()
    elif env_out:
        out = Path(env_out).expanduser().resolve()
    else:
        out = (Path.home() / "Downloads").resolve()

    out.mkdir(parents=True, exist_ok=True)
    return out


def run_manual(input_file: Path, reference_date_tag: str | None = None) -> int:
    script_path = resolve_engine_script()
    output_dir = resolve_output_dir()

    cmd = [
        sys.executable,
        str(script_path),
        "--input",
        str(input_file),
        "--output-dir",
        str(output_dir),
    ]

    if reference_date_tag:
        cmd.extend(["--reference-date-tag", reference_date_tag])

    print("Running well count generation...")
    print("Input:", input_file)
    print("Output directory:", output_dir)

    result = subprocess.run(cmd, check=False)
    if result.returncode == 0:
        print("Done. Files are saved in", output_dir)
    else:
        print("Failed with exit code", result.returncode)
    return result.returncode


def resolve_input_path(raw_path: str) -> Path:
    # Remove surrounding quotes if present.
    cleaned = raw_path.strip().strip('"').strip("'")

    candidates = [cleaned]
    # Tolerate pasted Windows-style separators on Unix-like systems.
    if "\\" in cleaned:
        candidates.append(cleaned.replace("\\", "/"))

    for item in candidates:
        p = Path(item).expanduser().resolve()
        if p.exists():
            return p

    raise FileNotFoundError(f"Input file not found. Tried: {candidates}")


def main() -> None:
    cli_input = " ".join(sys.argv[1:]).strip()

    if cli_input:
        input_file = resolve_input_path(cli_input)
    else:
        if not INPUT_FILE.strip():
            raise SystemExit(
                "Provide input as: python well_count_manual_local.py <input path> "
                "or set INPUT_FILE in the script."
            )
        input_file = resolve_input_path(INPUT_FILE)

    ref_tag = REFERENCE_DATE_TAG.strip() or None
    exit_code = run_manual(input_file=input_file, reference_date_tag=ref_tag)
    raise SystemExit(exit_code)


if __name__ == "__main__":
    main()
