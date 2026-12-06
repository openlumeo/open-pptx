"""Capped PowerPoint (pptx) pilot on Paper's harness (Harbor + OpenCode). Stdlib only.

    GLM-5.3-Flash x 6 of Paper's 15 pptx tasks x {paper, lumeo} x 1 trial = 12 trials

The 6 tasks span the areas of Paper's pptx suite (override with PPTX_TASKS="a b c"):
    charts            chart-data-update-with-isolation
    tables            merge-safe-table-expansion
    speaker notes     notes-edit-without-materialization
    sections          section-aware-slide-lifecycle
    cross-deck        cross-deck-slide-import
    pictures          isolate-shared-image-replacement

Setups: paper = Paper's 02-paper-instruments tasks with --skill <02-paper-instruments>/skill/pptx,
exactly as Paper passes it; lumeo = 04-lumeo-pptx/tasks (make_lumeo_pptx_treatment.py) with
--skill skill/lumeo-office-pptx (a copy of docs/pptx/).

Run from bench/harbor in a terminal where OPENROUTER_API_KEY is exported:
    python3 -I pptx_pilot.py           run (skips jobs that already finished)
    python3 -I pptx_pilot.py --plan    print what would run and the cap check; runs nothing
Table afterwards: python3 -I pptx_table.py pptx-glm

Paper's pptx images only build for linux/amd64 (FROM --platform=linux/amd64, and their
wheelhouse ships x86_64-only lxml and Pillow wheels), so DOCKER_DEFAULT_PLATFORM=linux/amd64 is
set for Harbor and Docker; on Apple silicon the containers run under emulation (Rosetta). That
makes OpenCode's in-container install slower, hence --agent-setup-timeout-multiplier 10 (3600 s),
as in the Word runs.

Spending cap. Harbor has none, so this script keeps one. The reported cost of every trial in
jobs/<PILOT_PREFIX>-* is added up before each batch, and a batch (2 tasks, both setups at the
same time = 4 trials) starts only if   spent + 4 x per-trial bound <= CAP_USD (default 1.00).
The per-trial bound is PRIOR_USD ($0.05) until 4 trials have finished, then twice the dearest
trial seen. A finished trial that used tokens but reports no cost stops the pilot, since spend
can then not be counted. Trials already running always finish. The key's own credit limit on
OpenRouter is the backstop.

The child environment has OPENAI_API_KEY removed (Harbor's fallback key; never sent to
OpenRouter). This script never prints or logs OPENROUTER_API_KEY; it only checks it is set.
When it is not set, the key is read from the macOS Keychain item "openrouter-api-key" (account
$USER; save it once with: security add-generic-password -a "$USER" -s openrouter-api-key -w) and
passed only to the harbor processes this script starts.
"""
from __future__ import annotations

import json
import os
import subprocess
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
CAP_USD = float(os.environ.get("CAP_USD", "1.00"))
JOBS = Path(os.environ.get("JOBS_DIR", HERE / "jobs"))
LOGS = JOBS.parent / "logs"
HARBOR = os.environ.get("HARBOR", str(Path.home() / ".local/bin/harbor"))
EVALS = Path(os.environ.get("PAPER_EVALS", Path(__file__).resolve().parents[2].parent / "paper-office-evals"))
EVALS = EVALS / "paper-pptx" / "02-paper-instruments"
SETUPS = {
    "paper": (EVALS / "tasks", EVALS / "skill" / "pptx"),
    "lumeo": (HERE / "04-lumeo-pptx" / "tasks", HERE / "skill" / "lumeo-office-pptx"),
}
MODEL = os.environ.get("MODEL", "z-ai/glm-5.3-flash")
PREFIX = os.environ.get("PILOT_PREFIX", "pptx-glm")  # a new prefix starts a new run (and a new cap count)
TASKS = os.environ.get("PPTX_TASKS", "chart-data-update-with-isolation merge-safe-table-expansion "
                       "notes-edit-without-materialization section-aware-slide-lifecycle "
                       "cross-deck-slide-import isolate-shared-image-replacement").split()
# PPTX_SETUPS="lumeo" runs one setup only; ATTEMPTS=3 runs each task 3 times (Harbor -k)
_only = os.environ.get("PPTX_SETUPS", "").split()
SETUPS = {k: v for k, v in SETUPS.items() if not _only or k in _only}
ATTEMPTS = max(1, int(os.environ.get("ATTEMPTS", "1")))
# cautious per-trial cost until 4 trials are seen (then twice the dearest seen); frontier models cost more
PRIOR_USD = float(os.environ.get("PRIOR_USD", "0.05"))
BATCH = max(1, int(os.environ.get("BATCH", "2")))  # tasks per batch; both setups run at once
# trials Harbor runs at once per job (two jobs run together); 1 keeps a slow-quota model under
# OpenRouter's per-minute request limit
JOB_CONCURRENCY = int(os.environ.get("JOB_CONCURRENCY", "4"))
SETUP_MULT = 10  # 360 s x 10; OpenCode installs itself in each emulated amd64 container


def trial_results():
    for root in (JOBS, JOBS.parent / "jobs-incomplete"):
        for p in sorted(root.glob(PREFIX + "-*/*/result.json")):
            try:
                yield p, json.loads(p.read_text())
            except Exception:
                continue


def cost(r) -> float:
    return float((r.get("agent_result") or {}).get("cost_usd") or 0.0)


def uncounted() -> list[str]:
    """Finished trials that used tokens but report no cost: spend cannot be counted."""
    out = []
    for p, r in trial_results():
        ar = r.get("agent_result") or {}
        used = (ar.get("n_input_tokens") or 0) + (ar.get("n_output_tokens") or 0)
        if used and ar.get("cost_usd") is None:
            out.append(str(p.parent))
    return out


def spent() -> float:
    return sum(cost(r) for _, r in trial_results())


def bound() -> float:
    costs = [cost(r) for _, r in trial_results()]
    return PRIOR_USD if len(costs) < 4 else max(2 * max(costs), 0.001)


def ungraded_tasks(setup: str) -> list[str]:
    """Tasks of this run and setup with no graded trial in any of its jobs."""
    best: dict[str, bool] = {}
    for root in (JOBS, JOBS.parent / "jobs-incomplete"):
        for p in sorted(root.glob(f"{PREFIX}-{setup}-*/*/result.json")):
            try:
                r = json.loads(p.read_text())
            except Exception:
                continue
            if not r.get("finished_at"):
                continue
            # Harbor cuts trial folder names to 32 characters: match by prefix
            short = p.parent.name.split("__")[0]
            for task in (t for t in TASKS if t.startswith(short)):
                best[task] = best.get(task, False) or graded(r)
    return sorted(t for t in TASKS if t in best and not best[t])


def graded(r: dict) -> bool:
    """A trial counts as graded when the grader ran, except when the agent process was killed by
    the system (exit status 137, e.g. the Docker VM out of memory) and the trial did not pass:
    that is an infrastructure failure, re-run like an ungraded trial, for either setup (rule fixed
    on 2026-12-01 before the re-runs, after the first such kill)."""
    if not r.get("reward_valid"):
        return False
    msg = str((r.get("exception_info") or {}).get("exception_message") or "")
    passed = ((r.get("verifier_result") or {}).get("rewards") or {}).get("reward") == 1.0
    return passed or "exit status 137" not in msg


def job_done(name: str) -> bool:
    """Harbor writes the job's result.json when the job starts; it is done once finished_at is set."""
    try:
        return bool(json.loads((JOBS / name / "result.json").read_text()).get("finished_at"))
    except Exception:
        return False


# OpenCode is installed in each container by Harbor; unpinned it is npm's "latest", and a new
# release on 2026-11-28 failed to install there (wrong platform package). Every Word benchmark
# trial and the first PowerPoint check ran on 1.19.6, so that is the default.
OPENCODE_VERSION = os.environ.get("OPENCODE_VERSION", "1.19.6")


def command(name: str, setup: str, tasks: list[str]) -> list[str]:
    tasks_dir, skill = SETUPS[setup]
    cmd = [HARBOR, "run", "-p", str(tasks_dir)]
    for t in tasks:
        cmd += ["-i", t]
    return cmd + ["--skill", str(skill), "-a", "opencode", "--ak", f"version={OPENCODE_VERSION}",
                  "-m", f"openrouter/{MODEL}",
                  "--api-key-name", "OPENROUTER_API_KEY", "-e", "docker",
                  "-n", str(max(1, min(JOB_CONCURRENCY, len(tasks) * ATTEMPTS))), "-k", str(ATTEMPTS),
                  "--agent-setup-timeout-multiplier", str(SETUP_MULT), "-y", "-o", str(JOBS),
                  "--job-name", name]


def start_job(name: str, setup: str, tasks: list[str], env) -> subprocess.Popen:
    part = JOBS / name
    if part.exists() and not job_done(name):  # an interrupted earlier attempt: keep it, out of the way
        dest = JOBS.parent / "jobs-incomplete" / f"{name}-{int(time.time())}"
        dest.parent.mkdir(exist_ok=True)
        part.rename(dest)
    LOGS.mkdir(exist_ok=True)
    log = open(LOGS / f"{name}.log", "w")
    return subprocess.Popen(command(name, setup, tasks), env=env, stdout=log, stderr=subprocess.STDOUT)


def keychain_key() -> str:
    """The OpenRouter key from the macOS Keychain item "openrouter-api-key" (account $USER),
    or "" when there is none. Never printed or written anywhere."""
    try:
        out = subprocess.run(
            ["security", "find-generic-password", "-a", os.environ.get("USER", ""),
             "-s", "openrouter-api-key", "-w"],
            capture_output=True, text=True, timeout=60)
    except Exception:
        return ""
    return out.stdout.strip() if out.returncode == 0 else ""


def main() -> int:
    plan = "--plan" in sys.argv
    key = os.environ.get("OPENROUTER_API_KEY", "")
    if not plan and not key:
        key = keychain_key()
        if key:
            print("OPENROUTER_API_KEY not set in this terminal; using the Keychain item openrouter-api-key")
    if not plan and not key:
        print("OPENROUTER_API_KEY is not set in this terminal and no Keychain item openrouter-api-key "
              "was found. Nothing was run.", file=sys.stderr)
        return 2
    env = {k: v for k, v in os.environ.items() if k != "OPENAI_API_KEY"}
    if key:
        env["OPENROUTER_API_KEY"] = key  # only for the harbor processes this script starts
    env["DOCKER_DEFAULT_PLATFORM"] = "linux/amd64"
    for setup, (tasks_dir, skill) in SETUPS.items():
        if not tasks_dir.is_dir() or not (skill / "SKILL.md").is_file():
            print(f"missing {setup} tasks or skill: {tasks_dir} {skill}", file=sys.stderr)
            return 2
        missing = [t for t in TASKS if not (tasks_dir / t / "task.toml").is_file()]
        if missing:
            print(f"{setup}: no such tasks {missing} in {tasks_dir}", file=sys.stderr)
            return 2
    batches = [TASKS[i:i + BATCH] for i in range(0, len(TASKS), BATCH)]
    if not SETUPS:
        print(f"PPTX_SETUPS names no known setup: {_only}", file=sys.stderr)
        return 2
    print(f"pptx pilot: {MODEL} x {len(TASKS)} tasks x {len(SETUPS)} setups ({', '.join(SETUPS)}) x {ATTEMPTS} trial(s); "
          f"cap ${CAP_USD:.2f}; spent ${spent():.4f}; DOCKER_DEFAULT_PLATFORM=linux/amd64; "
          f"setup timeout {360 * SETUP_MULT} s")
    stopped = False
    projected = 0.0  # --plan only: worst case of the batches it would have started
    for b, batch in enumerate(batches, 1):
        names = {s: f"{PREFIX}-{s}-b{b}" for s in SETUPS}
        todo = [s for s in SETUPS if not job_done(names[s])]
        for s in SETUPS:
            if s not in todo:
                print(f"-- {names[s]}: already done, skipped")
        if not todo:
            continue
        if uncounted():
            print(f"== stopping: trials report tokens but no cost, so spend cannot be counted: {uncounted()}")
            stopped = True
            break
        need = len(batch) * len(todo) * ATTEMPTS * bound()
        if spent() + projected + need > CAP_USD:
            print(f"== cap: batch {b} needs up to ${need:.2f}, spent ${spent() + projected:.4f} of ${CAP_USD:.2f}; stopping")
            stopped = True
            break
        print(f"-- batch {b}/{len(batches)}: {' '.join(batch)} ({', '.join(todo)}; worst case ${need:.2f})")
        if plan:
            projected += need
            for s in todo:
                print("   would run: " + " ".join(command(names[s], s, batch)))
            continue
        t0 = time.time()
        procs = [(names[s], start_job(names[s], s, batch, env)) for s in todo]
        for name, p in procs:
            print(f"   {name}: harbor exit {p.wait()} (log: logs/{name}.log)")
        print(f"   batch took {(time.time() - t0) / 60:.1f} min; spend so far ${spent():.4f} of ${CAP_USD:.2f}")
    # one retry per run of each task that never reached the grader (a rate limit, a setup
    # timeout, a network outage); a later run of the same prefix retries into the next free
    # job name (retry2, retry3...), so graded results are never re-run
    def retry_name(s: str) -> str:
        n = 1
        while (JOBS / f"{PREFIX}-{s}-retry{n}").exists():
            n += 1
        return f"{PREFIX}-{s}-retry{n}"

    if not stopped and not plan:
        retry = {s: ungraded_tasks(s) for s in SETUPS}
        retry = {s: t for s, t in retry.items() if t}
        need = sum(len(t) for t in retry.values()) * ATTEMPTS * bound()
        if retry and spent() + need > CAP_USD:
            print(f"== cap: the retry needs up to ${need:.2f}; skipped. Not graded: {retry}")
        elif retry:
            print(f"-- retry of trials that were not graded: {retry}")
            names = {s: retry_name(s) for s in retry}
            procs = [(names[s], start_job(names[s], s, t, env)) for s, t in retry.items()]
            for name, p in procs:
                print(f"   {name}: harbor exit {p.wait()} (log: logs/{name}.log)")
    print(f"{'stopped' if stopped else 'plan printed' if plan else 'done'}; spend ${spent():.4f} of ${CAP_USD:.2f}")
    print(f"table: python3 -I pptx_table.py {PREFIX}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
