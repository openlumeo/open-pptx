# Frozen build for the blog-style PowerPoint comparison

Every model in the PowerPoint comparison runs on this build of Lumeo Office. Do not rebuild
`wheels-amd64-pptx/` or regenerate `04-lumeo-pptx/` until all five models have run, or the results
would come from different builds. The Word build is frozen separately (`FREEZE.md`, in
`wheels-amd64/`).

| What | Value |
|---|---|
| Engine (wheel and CLI) | commit `f3cf24e` (`lumeo_office-0.1.0-cp39-abi3-manylinux_2_34_x86_64.whl` sha256 `5b30de5f55fe…`, CLI sha256 `579104ac3976…`), in `wheels-amd64-pptx/`; the earlier freeze `d6212ba` is archived in `frozen/pptx-d6212ba/` |
| Agent guide | `docs/pptx/SKILL.md` (sha256 `790d86723632…`) |
| Treatment | `04-lumeo-pptx/tasks` from `make_lumeo_pptx_treatment.py` (`--check` passes) |
| Free checks on it | oracle 15/15 at 1.0 with integrity ok (`jobs/oracle-pptx-lumeo`, `oracle-pptx-lumeo-f3cf24e.log`); tamper test 3/3 at 0, control 1.0 (`jobs/oracle-pptx-tamper`); leakscan 0 found |
| Paper's setup | `paper-office-evals/paper-pptx/02-paper-instruments`, unmodified (oracle 15/15: `jobs/oracle-pptx-paper`) |
| Harness | Harbor 0.27.0 + OpenCode 1.19.6 (pinned in `pptx_pilot.py`), `DOCKER_DEFAULT_PLATFORM=linux/amd64` |
| Method | Paper's 15 pptx tasks x {paper, lumeo} x 1 trial per model, as in Paper's post |

Runs: step 1 `blog_pptx_step1.sh` (GLM 5.3 Flash, DeepSeek v4.1 Flash), steps 2-3
`blog_pptx_frontier.sh` (GPT 5.6 Sol, Grok 4.6, Opus 5). Table: `blog_pptx_table.py`.

Before the freeze, the PowerPoint engine was checked on Paper's tasks with one GLM 5.3 Flash pilot
(`pptx-check`, 15 tasks x {paper, lumeo} x 1, build `bcdfaff`): Lumeo 14/15, Paper 13/15. One
change came from a task's own failure there, to disclose: `section-aware-slide-lifecycle`
(`add_slide` warns when no other slide uses the chosen layout, commit `8ec7e30`). A GLM re-check of
that task on `d6212ba` (`pptx-recheck`, 3 trials) still failed 3/3: the model saw the warning and
kept its reading of the instruction. All other engine changes came from code review, stress tests
and the head-to-head with paper-pptx, not from Paper's graders.

Re-freeze 2026-12-01 at `f3cf24e`. Step 1 on `d6212ba` (GLM + DeepSeek, jobs moved to
`jobs-incomplete/pptx-blog-d6212ba/`) gave Paper 28/30, Lumeo 27/30; every Lumeo miss but one was
`section-aware-slide-lifecycle` (0/6 across all Lumeo trials; Paper 1/3). Second change from that
task's own failure, to disclose: when `add_slide` uses a layout no other slide uses and the new
slide's title or body look different from the deck's reference slide, the warning now states the
differences (font, size, colour, bold, bullets) and gives the duplicate_slide + set_text ops that
copy the reference's look (commit `f3cf24e`). GLM re-check on this build (`pptx-recheck2`, 3
trials): 1/3 (the passing trial followed the warning's ops; the other two read the warning and
kept the layout reading of the instruction).

The local scripted specs (`bench/office-h2h/pptx-tasks/`, 15/15) were written by the agents that
built the ops, with Paper's graders available to them; they test the engine, not a model.
