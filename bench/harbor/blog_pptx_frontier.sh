#!/bin/sh
# Steps 2-3 of the blog-style PowerPoint comparison (Paper's method): Paper's 15 pptx tasks x {paper, lumeo}
# x 1 trial on Harbor + OpenCode, for the three frontier models of Paper's five: GPT 5.6 Sol, Grok 4.6,
# Opus 5. Same build as step 1 (the one make_lumeo_pptx_treatment.py --check verifies; record it before
# step 1, as FREEZE.md records the Word build).
#
#   sh blog_pptx_frontier.sh opus-check       Opus on 2 tasks only, to measure its cost first;
#                                             job names pptx-opuscheck-*, not counted in the table
#   sh blog_pptx_frontier.sh gpt              one model (gpt, grok or opus), all 15 tasks
#   sh blog_pptx_frontier.sh gpt grok opus    several, in order
#   add --plan at the end to print what would run and run nothing
#
# Per model: trials at once (JOB_CONCURRENCY per job, two jobs together), the cautious per-trial cost
# used until 4 trials are seen (PRIOR_USD), and a spending cap (CAP_USD), all overridable. Same settings
# as the Word frontier script, with the caps scaled to 15 tasks. Opus and Grok run one trial per job at
# a time: at 8 at once they hit OpenRouter's per-minute request limit in the xlsx run. A trial that never
# reaches the grader is re-run once at the end of its model.
# The key comes from the environment or the macOS Keychain item "openrouter-api-key".
# Table: python3 -I blog_pptx_table.py
set -eu
cd "$(dirname "$0")"
TASKS="$(ls 04-lumeo-pptx/tasks | tr '\n' ' ')"
COUNT=$(ls 04-lumeo-pptx/tasks | wc -l | tr -d ' ')
[ "$COUNT" -eq 15 ] || { echo "expected Paper's 15 pptx tasks, found $COUNT" >&2; exit 2; }
python3 -I make_lumeo_pptx_treatment.py --check >/dev/null || { echo "the Lumeo treatment does not verify; run make_lumeo_pptx_treatment.py" >&2; exit 2; }

plan=""
models=""
for a in "$@"; do
  case "$a" in
    --plan) plan="--plan" ;;
    *) models="$models $a" ;;
  esac
done
[ -n "$models" ] || { echo "usage: sh blog_pptx_frontier.sh opus-check | gpt | grok | opus ... [--plan]" >&2; exit 2; }

for m in $models; do
  prefix="pptx-blog-$m"; tasks="$TASKS"
  case "$m" in
    gpt)  id="openai/gpt-5.6-sol";       conc=2; prior=0.70; cap=20 ;;
    grok) id="x-ai/grok-4.6";            conc=1; prior=0.70; cap=20 ;;
    opus) id="anthropic/claude-opus-5";  conc=1; prior=1.50; cap=35 ;;
    opus-check)
          id="anthropic/claude-opus-5";  conc=1; prior=1.50; cap=6
          prefix="pptx-opuscheck"; tasks="cross-deck-slide-import revision-review" ;;
    *) echo "unknown model $m (gpt, grok, opus, opus-check)" >&2; exit 2 ;;
  esac
  echo "=== $m ($id): $(echo $tasks | wc -w | tr -d ' ') tasks x paper, lumeo x 1 trial; $conc at once per job; cap \$${CAP_USD:-$cap}"
  CAP_USD="${CAP_USD:-$cap}" PRIOR_USD="${PRIOR_USD:-$prior}" JOB_CONCURRENCY="${JOB_CONCURRENCY:-$conc}" \
    PILOT_PREFIX="$prefix" MODEL="$id" ATTEMPTS=1 PPTX_TASKS="$tasks" \
    python3 -I pptx_pilot.py $plan
done
