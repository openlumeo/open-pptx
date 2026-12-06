#!/bin/sh
# Step 1 of the blog-style PowerPoint comparison (Paper's method, https://www.paperinstruments.com/blog/introducing-paper-office):
# Paper's 15 pptx tasks x {paper, lumeo} x 1 trial, on Harbor + OpenCode, for the two inexpensive models
# of Paper's five: GLM 5.3 Flash, then DeepSeek v4.1 Flash. 30 trials per model, 60 in all.
#
# Each model is its own pptx_pilot.py run (job names pptx-blog-<model>-<setup>-bN), so it can be resumed
# or re-run alone; a finished job is skipped. The OpenRouter key is taken from the environment, or from
# the macOS Keychain item "openrouter-api-key" when the environment has none (pptx_pilot.py does that).
#
#   sh blog_pptx_step1.sh            run both models
#   sh blog_pptx_step1.sh --plan     print what would run; runs nothing
#   MODELS="deepseek" sh blog_pptx_step1.sh    one model only
# Table afterwards: python3 -I blog_pptx_table.py
set -eu
cd "$(dirname "$0")"
TASKS="$(ls 04-lumeo-pptx/tasks | tr '\n' ' ')"
COUNT=$(ls 04-lumeo-pptx/tasks | wc -l | tr -d ' ')
[ "$COUNT" -eq 15 ] || { echo "expected Paper's 15 pptx tasks, found $COUNT" >&2; exit 2; }
python3 -I make_lumeo_pptx_treatment.py --check >/dev/null || { echo "the Lumeo treatment does not verify; run make_lumeo_pptx_treatment.py" >&2; exit 2; }
for m in ${MODELS:-glm deepseek}; do
  case "$m" in
    glm) id="z-ai/glm-5.3-flash" ;;
    deepseek) id="deepseek/deepseek-v4.1-flash" ;;
    *) echo "unknown model $m (glm, deepseek)" >&2; exit 2 ;;
  esac
  echo "=== $m ($id): 15 tasks x paper, lumeo x 1 trial"
  CAP_USD="${CAP_USD:-2.00}" PILOT_PREFIX="pptx-blog-$m" MODEL="$id" ATTEMPTS=1 PPTX_TASKS="$TASKS" \
    python3 -I pptx_pilot.py "$@"
done
