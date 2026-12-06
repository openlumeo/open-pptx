#!/bin/sh
# Cheap paid pilot of the PowerPoint plumbing on Paper's harness (Harbor + OpenCode):
# GLM 5.3 Flash x Paper's 15 pptx tasks x {paper, lumeo} x 1 trial = 30 trials, cap $2.
# One pptx_pilot.py run (job names pptx-check-<setup>-bN); a finished job is skipped. The key comes
# from the environment or the macOS Keychain item "openrouter-api-key" (pptx_pilot.py does that).
#
#   sh pptx_check.sh            run
#   sh pptx_check.sh --plan     print what would run; runs nothing
# Table afterwards: python3 -I pptx_table.py pptx-check
set -eu
cd "$(dirname "$0")"
TASKS="$(ls 04-lumeo-pptx/tasks | tr '\n' ' ')"
COUNT=$(ls 04-lumeo-pptx/tasks | wc -l | tr -d ' ')
[ "$COUNT" -eq 15 ] || { echo "expected Paper's 15 pptx tasks, found $COUNT" >&2; exit 2; }
python3 -I make_lumeo_pptx_treatment.py --check >/dev/null || { echo "the Lumeo treatment does not verify; run make_lumeo_pptx_treatment.py" >&2; exit 2; }
CAP_USD="${CAP_USD:-2.00}" PILOT_PREFIX="${PILOT_PREFIX:-pptx-check}" MODEL="z-ai/glm-5.3-flash" ATTEMPTS=1 \
  PPTX_SETUPS="paper lumeo" PPTX_TASKS="$TASKS" python3 -I pptx_pilot.py "$@"
