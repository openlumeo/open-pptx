#!/bin/sh
# One-time setup: separate uv venvs per library (paper-xlsx refuses to import
# next to upstream openpyxl) and release builds of the Lumeo CLI and oracle.
# Network: PyPI (packages) and, if not cached, crates.io. No paid API, no LLM.
set -eu
cd "$(dirname "$0")"
REPO=$(cd ../.. && pwd)

uv venv --python 3.13 venvs/paper-pptx
uv pip install --python venvs/paper-pptx/bin/python paper-pptx==0.2.1

(cd "$REPO" && cargo build --release -p lumeo-pptx-cli)
