#!/usr/bin/env bash
#
# Cross-implementation INC round-trip check (JavaScript / Python / Julia).
#
# Builds local Python and Julia environments under test/interop/ on first run
# (gitignored), then drives compare.mjs. Python and/or Julia are skipped if the
# interpreter is not on PATH.
#
# Usage:  ./test/interop/run.sh
set -euo pipefail

HERE="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
OUT="$HERE/out"
mkdir -p "$OUT"

# --- Python ---------------------------------------------------------------
PY_BIN=""
if command -v python3 >/dev/null 2>&1; then
  VENV="$HERE/.venv"
  if [ ! -x "$VENV/bin/python" ]; then
    echo "Setting up Python env (one-time)…"
    python3 -m venv "$VENV"
    "$VENV/bin/pip" install --quiet --disable-pip-version-check inccsv
  fi
  PY_BIN="$VENV/bin/python"
else
  echo "python3 not found — skipping Python."
fi

# --- Julia ----------------------------------------------------------------
JULIA_BIN="$(command -v julia || true)"
if [ -n "$JULIA_BIN" ]; then
  JLENV="$HERE/.jl-env"
  if [ ! -f "$JLENV/Project.toml" ]; then
    echo "Setting up Julia env (one-time, this can take a few minutes)…"
    "$JULIA_BIN" --project="$JLENV" -e \
      'import Pkg; Pkg.add(url="https://github.com/mroughan/IncCSV.jl"); Pkg.add("DataFrames")'
  fi
else
  echo "julia not found — skipping Julia."
fi

# --- Run ------------------------------------------------------------------
INTEROP_FIXTURES="$HERE/fixtures" \
INTEROP_OUT="$OUT" \
PY_BIN="$PY_BIN" \
PY_SCRIPT="$HERE/py_roundtrip.py" \
JULIA_BIN="$JULIA_BIN" \
JL_SCRIPT="$HERE/jl_roundtrip.jl" \
node "$HERE/compare.mjs"
