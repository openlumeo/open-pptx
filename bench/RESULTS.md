# Benchmark: Lumeo Office for PowerPoint on Paper's harness

## The comparison with a model (Paper's method)

Paper Instruments published an eval of its own Office libraries: Harbor runs each task in a Docker
container, the OpenCode agent does the work with a library and its guide (a "skill"), and Paper's
unmodified grader scores the output. Lumeo was added to that harness as one more setup next to Paper's
(`02-paper-instruments`): the same tasks, images, agent, graders and models, with the library layer and
the guide swapped. Each of Paper's five models ran each of Paper's 15 pptx tasks once per setup,
as in Paper's post.

| | Paper (paper-pptx) | Lumeo (lumeo-pptx) |
|---|---|---|
| Passed (5 models x 15 tasks x 1 trial) | 72/75 (96.0%) | 72/75 (96.0%) |
| Tokens, all graded trials | 53.7M | 12.9M (-76%) |
| Cost of the graded trials | $32.11 | $9.74 (-70%) |
| Trials that wrote raw package XML | 3 | 0 |

Paper's own post reports 92.0% (69/75) for its setup. Tokens are input plus output as OpenCode reports them (cached input included); cost is
what OpenRouter reported.

Passed per model:

| Model | Paper | Lumeo |
|---|---|---|
| GLM-5.3-Flash | 14/15 | 14/15 |
| DeepSeek V4.1 Flash | 15/15 | 15/15 |
| GPT-5.6 Sol | 14/15 | 14/15 |
| Grok 4.6 | 15/15 | 15/15 |
| Opus 5 | 14/15 | 14/15 |

Each model ran each task once, so the differences in accuracy are not statistically significant.
The token and cost savings hold on every model.

Disclosures:

- section-aware-slide-lifecycle got two engine changes from its own failures (bench/harbor/FREEZE-pptx.md describes both).
- Trials whose setup failed or whose agent was killed by the system (exit 137) were re-run for both setups under one rule fixed before the re-runs; the first graded trial per task counts.
- The counted runs all use one frozen build, guide and setup. An earlier step-1 run on the previous freeze was set aside after the second change (bench/harbor/FREEZE-pptx.md).

The scripts that built the Lumeo setup and ran and tabulated the trials are in `harbor/` (see
`harbor/README.md` and `harbor/FREEZE-pptx.md`). The runs themselves (Harbor job folders with every agent transcript)
are not in this repository.

## The same tasks without a model

`office-h2h/run_pptx_tasks.py` applies a fixed list of Lumeo ops to each of Paper's 15 pptx tasks and grades the
output with the task's own grader, copied unmodified. With this repository's `lumeo-pptx`, Lumeo passes 15/15.
The op lists were written by the engine's developers, with Paper's graders available
to them: they test what the engine can express, not what a model does with it.

```sh
cargo build --release -p lumeo-pptx-cli
PAPER_EVALS=/path/to/paper-office-evals python3 -I bench/office-h2h/run_pptx_tasks.py
```

`PAPER_EVALS` defaults to `../paper-office-evals` (next to this repository). The graders need Python 3.9 or newer, standard library only (`PPTX_GRADER_PYTHON` names one); the runner writes `office-h2h/results/pptx-tasks.json`.

## The engines head to head (no model)

`office-h2h/PPTX-H2H.md` compares Lumeo with paper-pptx directly, on generated and corpus
files. Highlights, losses included:

- Speed and memory, 18 open-edit-save operations on 4 large decks: every edit correct on both sides; Lumeo's median wall time is 2.5-23.5x lower and its peak memory 2.0-3.4x lower.
- Edit traps (21 judged): Lumeo 21 right. paper-pptx 12 right, 6 refused where an edit was possible, 3 silently wrong (formatting of unchanged letters, a grouped shape placed in child space, a placeholder given a position without a size).
- Preservation on 20 decks (a one-word edit, deleting the last slide): Lumeo 40/40, paper-pptx 36/40.
- Hostile packages: Lumeo's `apply` refuses all 30 attack variants at about 11 MB; paper-pptx accepts both zip bombs it can read (peak memory 1.0-1.3 GB).
- Where Paper is better: on 6 structurally broken decks paper-pptx refuses 5 edits, while Lumeo edits 4 of them with a verify warning (3 of those outputs still fail Paper's checks, as their inputs do), and Lumeo's intake `check` accepts structurally broken decks. A terse hand-written paper-pptx script prints less than Lumeo's documented read route on 20 of 22 decks.
- Not measured: no output was opened in PowerPoint or rendered (neither PowerPoint nor LibreOffice Impress was available); "valid" means Paper's package checks and the other library's reader.

## A note on names

These records were written in Lumeo Office's development repository, from which this repository is
exported. There the command was `lumeo-office`, the Python package `lumeo_office`, and commit hashes in
the records refer to its history. The Harbor scripts in `harbor/` are kept as they ran, with those names.
