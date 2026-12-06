# lumeo-pptx

Lumeo Office for PowerPoint: a command line, an MCP server and a Python package that let AI agents edit
existing PowerPoint presentations (.pptx) without breaking them.

An agent sends JSON ops. `lumeo-pptx` applies all of them or none, checks the result and saves it, and it
reports every change it made, including the ones that followed from the request. Parts of the file
that an edit does not need are written back byte for byte. When an op cannot be done safely, it is
refused with a reason written for a model and, when the fix is knowable, ready-to-run corrected ops.
It runs locally: no network calls, no telemetry.

What it covers: text with its run formatting, slides added, duplicated, moved and deleted with their sections and custom shows, layouts, shapes and groups, pictures, tables, charts with their embedded data, speaker notes, inherited formatting, decks combined, and a reviewer's diff of two decks.

## Why

Agents asked to change an Office file tend to unzip it and edit the XML, or to regenerate it with a
library that drops what it does not model. Both break real files: references go stale, formatting
and comments disappear, the application refuses to open the result or "repairs" it. lumeo-pptx is built
for the other case: a person's existing file, where everything except the requested change must
stay as it was, and where the agent needs to know what its edit touched.

## Install from source

Needs a recent stable Rust (tested with 1.99 and 1.100).

```sh
git clone https://github.com/openlumeo/lumeo-pptx && cd lumeo-pptx
cargo install --path crates/lumeo-pptx-cli   # the lumeo-pptx command
cargo install --path crates/lumeo-mcp        # the lumeo-pptx-mcp server
pip install ./crates/lumeo-py                # the Python package lumeo_pptx (built with maturin)
```

Release binaries and wheels (`pip install lumeo-pptx`) come with tagged releases.

## Quick start

```sh
cp tests/corpus/paper-evals/pptx--clone-slide-with-independent-graphs--eval_fixture_04_structure.pptx /tmp/deck.pptx
cd /tmp
lumeo-pptx outline deck.pptx                    # slides, layouts, sections, custom shows
lumeo-pptx read deck.pptx s2                    # every shape: id, name, kind, position, text
lumeo-pptx find deck.pptx "Quarterly forecast"
lumeo-pptx apply deck.pptx '[{"op":"replace_text","target":{"text":"Quarterly forecast","slide":"s2"},"with":"Annual forecast"},{"op":"move_slide","slide":"s4","after":"s5"}]' --out deck-v2.pptx
lumeo-pptx diff deck.pptx deck-v2.pptx --full   # slide order, text, tables, notes, as a reviewer sees them
lumeo-pptx schema pptx replace_text move_slide  # ops with an example and their rules
```

Output is one line of JSON; `--full` prints the complete report. Exit codes: 0 done, 2 refused
(nothing written), 1 usage or I/O error. The agent guide, [`docs/pptx/SKILL.md`](docs/pptx/SKILL.md), is the
whole manual for a model; give it to your agent as a skill.

## MCP server and Python

`claude mcp add lumeo-pptx -- lumeo-pptx-mcp` (or any MCP client, stdio). Tools: open, outline, read, find, explain, plan, commit, verify, undo, save, close, op_schema. The server's
instructions and tool descriptions carry the editing loop and how to act on each refusal.

```python
import lumeo_pptx

doc = lumeo_pptx.open("deck.pptx")
doc.outline(budget=2000)
receipt = doc.commit([{"op": "set_notes", "slide": "s2", "text": "Say the date."}], expect=doc.revision)
assert doc.verify()["passed"]
doc.save("deck-v3.pptx")
```

Every failure raises `lumeo_pptx.Refusal` with `kind`, `where_`, `why`, `retryable` and `options`. The MCP,
Python and Rust reference is [`docs/API.md`](docs/API.md).

## Benchmark: Paper's harness

Paper Instruments' published Office eval (Harbor + OpenCode, Paper's tasks and unmodified graders),
with Lumeo added as one more setup: 15 pptx tasks x 5 models x 1 trial per setup, Paper's method.

| | Paper (paper-pptx) | Lumeo (lumeo-pptx) |
|---|---|---|
| Passed (5 models x 15 tasks x 1 trial) | 72/75 (96.0%) | 72/75 (96.0%) |
| Tokens, all graded trials | 53.7M | 12.9M (-76%) |
| Cost of the graded trials | $32.11 | $9.74 (-70%) |
| Trials that wrote raw package XML | 3 | 0 |

Paper's own post reports 92.0% (69/75) for its setup.

| Model | Paper | Lumeo |
|---|---|---|
| GLM-5.3-Flash | 14/15 | 14/15 |
| DeepSeek V4.1 Flash | 15/15 | 15/15 |
| GPT-5.6 Sol | 14/15 | 14/15 |
| Grok 4.6 | 15/15 | 15/15 |
| Opus 5 | 14/15 | 14/15 |

Each model ran each task once: the accuracy differences are not statistically significant. The
token and cost savings hold on every model.

- section-aware-slide-lifecycle got two engine changes from its own failures (bench/harbor/FREEZE-pptx.md describes both).
- Trials whose setup failed or whose agent was killed by the system (exit 137) were re-run for both setups under one rule fixed before the re-runs; the first graded trial per task counts.
- The counted runs all use one frozen build, guide and setup. An earlier step-1 run on the previous freeze was set aside after the second change (bench/harbor/FREEZE-pptx.md).

Method, scripts and records: [`bench/RESULTS.md`](bench/RESULTS.md).

## Head-to-head with Paper's library (no model)

From [`bench/office-h2h/PPTX-H2H.md`](bench/office-h2h/PPTX-H2H.md), on generated and corpus files:

- Speed and memory, 18 open-edit-save operations on 4 large decks: every edit correct on both sides; Lumeo's median wall time is 2.5-23.5x lower and its peak memory 2.0-3.4x lower.
- Edit traps (21 judged): Lumeo 21 right. paper-pptx 12 right, 6 refused where an edit was possible, 3 silently wrong (formatting of unchanged letters, a grouped shape placed in child space, a placeholder given a position without a size).
- Preservation on 20 decks (a one-word edit, deleting the last slide): Lumeo 40/40, paper-pptx 36/40.
- Hostile packages: Lumeo's `apply` refuses all 30 attack variants at about 11 MB; paper-pptx accepts both zip bombs it can read (peak memory 1.0-1.3 GB).
- Where Paper is better: on 6 structurally broken decks paper-pptx refuses 5 edits, while Lumeo edits 4 of them with a verify warning (3 of those outputs still fail Paper's checks, as their inputs do), and Lumeo's intake `check` accepts structurally broken decks. A terse hand-written paper-pptx script prints less than Lumeo's documented read route on 20 of 22 decks.
- Not measured: no output was opened in PowerPoint or rendered (neither PowerPoint nor LibreOffice Impress was available); "valid" means Paper's package checks and the other library's reader.

## Repository layout

- `crates/lumeo-core`: the package layer (safe zip intake, byte-preserving save) and the agent contract
  (ops, receipts, refusals, verify).
- `crates/lumeo-pptx`: the engine.
- `crates/lumeo-office`: opens a file as an editing session. `crates/lumeo-pptx-cli`: the command line
  (binary `lumeo-pptx`; the crate is `lumeo-pptx-cli` because `lumeo-pptx` is the engine).
  `crates/lumeo-mcp`: the MCP server. `crates/lumeo-py`: the Python package.
- `tests/corpus`: hostile packages, Paper's MIT eval fixtures for pptx, and one xlsx and one docx fixture that the shared tests open read-only.
- `bench`: the benchmark scripts, specs and records.

Gates: `cargo fmt --all --check`, `cargo clippy --workspace --all-targets -- -D warnings`,
`cargo test --workspace`.

## Sibling repositories

The three repositories share one core and are exported from one source, so `lumeo-core` is the same in
each; parts of the shared source that serve the other formats are compiled out here.

- [`lumeo-xlsx`](https://github.com/openlumeo/lumeo-xlsx): Excel
- [`lumeo-docx`](https://github.com/openlumeo/lumeo-docx): Word
- [`lumeo-pptx`](https://github.com/openlumeo/lumeo-pptx): PowerPoint (this repository)

## License and credits

MIT OR Apache-2.0 (`LICENSE-MIT`, `LICENSE-APACHE`). Third-party material: `THIRD_PARTY_NOTICES.md`.

- [Paper Instruments](https://www.paperinstruments.com)' Office evals (MIT): the task fixtures in
  `tests/corpus/paper-evals/` (`LICENSE-paper-office-evals`), and the tasks and graders the benchmark
  runs. Lumeo Office is not a fork of Paper's libraries and contains none of their code.
