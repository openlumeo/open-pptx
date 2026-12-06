"""Paper's own PowerPoint task graders against two solutions.

For each task in paper-office-evals/paper-pptx/02-paper-instruments/tasks:
  reference  Paper's shipped solution/ (solve.sh copies a prebuilt output file)
  lumeo      pptx-tasks/<id>/lumeo.json: JSON ops applied with the Lumeo CLI only

Every solution is graded by the task's unmodified tests/grader.py, called
the way the grader's usage line documents it (`python3 grader.py ROOT
REWARD_PATH GRADING_PATH`), where ROOT holds eval_fixtures/pptx/<inputs>
and evals/<task>/<outputs>. The grader writes its grading record to
GRADING_PATH and a one-line summary on stdout. The tests/ folder is copied,
never edited.

lumeo.json is one of
  {"ops": [...]}                      one `apply INPUT --ops OPS --out OUTPUT`
                                      (INPUT: the task's only input, or "input": NAME)
  {"steps": [{"args": [...], "ops": [...]?}, ...]}
                                      several CLI calls, run in order. In args:
                                      {input} / {input:NAME}  a task input
                                      {output}                the task's output file
                                      {work}                  a scratch folder
                                      {ops}                   this step's ops file
                                      "save": PATH (filled the same way) writes the
                                      CLI's stdout (its JSON) to PATH
                                      A step {"python": [lines], "args": [...]} runs
                                      that standard-library Python (python3 -I, in
                                      {work}) with the filled args: the transform
                                      from saved Lumeo JSON to a task's report
  {"unsupported": "why"}              recorded, not run

The graders need Python 3.9 or newer (standard library only). The interpreter
is $PPTX_GRADER_PYTHON, else venvs/paper-pptx/bin/python when it exists, else
the interpreter running this script.

$PPTX_SPECS names another folder of <id>/lumeo.json files. Paths under the
scratch folder are written to results/pptx-tasks.json as WORK/..., so the
file does not depend on where the repository is checked out.

Usage: python3 -I run_pptx_tasks.py [--only reference|lumeo] [task-id ...]
"""

from __future__ import annotations

import ast
import json
import os
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))  # -I drops the script dir
from common import EVALS, HERE, RESULTS, WORK, lumeo_bin, run, sha256, write_json

TASKS_SRC = EVALS / "paper-pptx" / "02-paper-instruments" / "tasks"
SPECS = Path(os.environ.get("PPTX_SPECS", str(HERE / "pptx-tasks")))
FIXTURES = ("eval_fixtures", "pptx")


def grader_python() -> str:
    env = os.environ.get("PPTX_GRADER_PYTHON")
    if env:
        return env
    venv = HERE / "venvs" / "paper-pptx" / "bin" / "python"
    return str(venv) if venv.exists() else sys.executable


def task_config(task_dir: Path) -> dict:
    """inputs and outputs from the grader's `TASK = TaskConfig(...)`."""
    tid = task_dir.name
    src = (task_dir / "tests" / "grader.py").read_text()
    inputs, outputs = None, None
    for node in ast.walk(ast.parse(src)):
        if isinstance(node, ast.Call) and getattr(node.func, "id", None) == "TaskConfig":
            for kw in node.keywords:
                if kw.arg == "inputs":
                    inputs = list(ast.literal_eval(kw.value))
                elif kw.arg == "outputs":
                    outputs = list(ast.literal_eval(kw.value))
    if outputs is None:
        # a grader without a TaskConfig: the outputs are the files the shipped solution writes
        shipped = task_dir / "solution"
        outputs = sorted(f.name for f in shipped.iterdir()
                         if f.is_file() and f.name not in ("solve.sh", "oracle.py")) if shipped.is_dir() else None
    fs = task_dir / "environment" / "filesystem"
    on_disk = sorted(f.name for f in fs.iterdir()) if fs.is_dir() else []
    names = [Path(i).name for i in inputs] if inputs is not None else on_disk
    return {
        "id": tid,
        "inputs": [n for n in names if n.endswith((".pptx", ".pptm"))] or names,
        "files": on_disk,
        # a task without presentation outputs writes a report
        "outputs": [f"evals/{tid}/{o}" for o in outputs] if outputs else [f"evals/{tid}/report.json"],
    }


def fresh_root(task_dir: Path, cfg: dict, variant: str) -> tuple[Path, Path]:
    base = WORK / "pptx-tasks" / cfg["id"] / variant
    if base.exists():
        shutil.rmtree(base)
    root = base / "app"
    fixtures = root.joinpath(*FIXTURES)
    fixtures.mkdir(parents=True)
    (root / "evals" / cfg["id"]).mkdir(parents=True)
    for name in cfg["files"]:
        shutil.copy2(task_dir / "environment" / "filesystem" / name, fixtures / name)
    tests = base / "tests"
    shutil.copytree(task_dir / "tests", tests)
    return root, tests


def grade(tid: str, root: Path, tests: Path) -> dict:
    env = {k: v for k, v in os.environ.items() if not k.startswith(("PYTHON", "HARBOR_", "PAPER_PPTX_"))}
    reward_path = root.parent / "reward.txt"
    grading_path = root.parent / "grading.json"
    # not -I: some graders import helpers from their own folder
    p = run([grader_python(), "-E", "-s", "-B", tests / "grader.py", root, reward_path, grading_path],
            env=env, cwd=tests)
    try:
        record = json.loads(grading_path.read_text())
    except (OSError, ValueError):
        return {"score": 0.0, "exit": p.returncode, "checks": [],
                "error": f"no grading record (grader exit {p.returncode}): {p.stderr[-1500:]} {p.stdout[-500:]}"}
    record["score"] = float(record.get("reward", 0.0))
    record["exit"] = p.returncode
    record["stdout"] = p.stdout[-2000:]
    record["stderr"] = p.stderr[-2000:]
    return record


def solve_reference(task_dir: Path, cfg: dict, root: Path) -> dict:
    out_dir = root / "evals" / cfg["id"]
    for f in (task_dir / "solution").iterdir():
        if f.name not in ("solve.sh", "oracle.py") and f.is_file():
            shutil.copy2(f, out_dir / f.name)
    return {"status": "ran"}


def cli(args: list, save: str | None = None) -> dict:
    p = run([lumeo_bin(), *args])
    if save is not None and p.returncode == 0:
        Path(save).write_text(p.stdout)
    res = {
        "status": "ran" if p.returncode == 0 else "refused" if p.returncode == 2 else "error",
        "exit": p.returncode,
    }
    try:
        res["cli"] = json.loads(p.stdout)
    except json.JSONDecodeError:
        res["stdout"] = p.stdout[-1500:]
    if p.stderr:
        res["stderr"] = p.stderr[-800:]
    return res


def transform(source, args: list, work: Path) -> dict:
    """A spec's Python step: standard library only, isolated (-I), run in the
    scratch folder with the step's filled args."""
    code = "\n".join(source) if isinstance(source, list) else source
    p = run([sys.executable, "-I", "-c", code, *args], cwd=work)
    res = {"status": "ran" if p.returncode == 0 else "error", "exit": p.returncode, "python": True}
    if p.stdout:
        res["stdout"] = p.stdout[-800:]
    if p.stderr:
        res["stderr"] = p.stderr[-1500:]
    return res


def solve_lumeo(task_dir: Path, cfg: dict, root: Path) -> dict:
    spec_path = SPECS / cfg["id"] / "lumeo.json"
    if not spec_path.exists():
        return {"status": "no_spec"}
    spec = json.loads(spec_path.read_text())
    if "unsupported" in spec:
        return {"status": "unsupported", "why": spec["unsupported"]}
    fixtures = root.joinpath(*FIXTURES)
    out = root / cfg["outputs"][0]
    out.parent.mkdir(parents=True, exist_ok=True)
    work = root.parent / "work"
    work.mkdir(exist_ok=True)
    if "steps" not in spec:
        name = spec.get("input") or (cfg["inputs"][0] if cfg["inputs"] else None)
        if name is None:
            return {"status": "error", "why": "the task has no input file; use steps"}
        spec = {"steps": [{"args": ["apply", f"{{input:{name}}}", "--ops", "{ops}", "--out", "{output}"],
                           "ops": spec["ops"]}]}
    results = []
    for n, step in enumerate(spec["steps"]):
        ops_file = work / f"ops-{n}.json"
        if "ops" in step:
            ops_file.write_text(json.dumps(step["ops"]))

        def fill(arg: str) -> str:
            arg = arg.replace("{output}", str(out)).replace("{work}", str(work)).replace("{ops}", str(ops_file))
            if cfg["inputs"]:
                arg = arg.replace("{input}", str(fixtures / cfg["inputs"][0]))
            for name in cfg["files"]:
                arg = arg.replace(f"{{input:{name}}}", str(fixtures / name))
            return arg

        if "python" in step:
            res = transform(step["python"], [fill(a) for a in step.get("args", [])], work)
        else:
            res = cli([fill(a) for a in step["args"]], fill(step["save"]) if "save" in step else None)
        results.append(res)
        if res["status"] != "ran":
            return {"status": res["status"], "exit": res["exit"], "failed_step": n, "steps": results}
    return {"status": "ran", "steps": results}


SOLVERS = {"reference": solve_reference, "lumeo": solve_lumeo}


def summarize(g: dict) -> dict:
    checks = g.get("checks", [])
    failed = [c for c in checks if not c.get("passed")]
    out = {
        "score": g.get("score"),
        "checks": len(checks),
        "checks_failed": len(failed),
        "failed": [str(c.get("message"))[:600] for c in failed][:20],
    }
    if g.get("hard_failures"):
        out["hard_failures"] = [str(h)[:600] for h in g["hard_failures"]][:8]
    if g.get("error"):
        out["error"] = g["error"]
    return out


def main(argv: list[str]) -> int:
    only = None
    if argv[:1] == ["--only"]:
        only, argv = argv[1], argv[2:]
    ids = argv or sorted(p.name for p in TASKS_SRC.iterdir() if p.is_dir())
    out_file = RESULTS / "pptx-tasks.json"
    all_results = json.loads(out_file.read_text()) if out_file.exists() else {}
    table = []
    for tid in ids:
        task_dir = TASKS_SRC / tid
        cfg = task_config(task_dir)
        row = all_results.get(tid, {})
        for variant, solver in SOLVERS.items():
            if only and variant != only:
                continue
            root, tests = fresh_root(task_dir, cfg, variant)
            fixtures = root.joinpath(*FIXTURES)
            hashes = {n: sha256(fixtures / n) for n in cfg["files"]}
            solved = solver(task_dir, cfg, root)
            entry = {"solve": solved}
            if solved["status"] in ("ran", "refused", "error"):
                g = grade(tid, root, tests)
                entry["grade"] = summarize(g)
                (root.parent / "grading.full.json").write_text(json.dumps(g, indent=2))
                out = root / cfg["outputs"][0]
                if out.exists():
                    entry["output_sha256"] = sha256(out)
            for n, h in hashes.items():
                if sha256(fixtures / n) != h:
                    entry["input_modified"] = True
            row[variant] = entry
            table.append((tid, variant, solved["status"], entry.get("grade"), solved.get("why")))
        all_results[tid] = row
    scrubbed = json.loads(json.dumps(all_results, default=str).replace(str(WORK), "WORK"))
    write_json(out_file, scrubbed)
    print(f"{'task':42s} {'variant':9s} {'status':11s} score  failed/checks")
    for tid, variant, status, g, why in table:
        if g is None:
            print(f"{tid:42s} {variant:9s} {status:11s} -" + (f"  ({why})" if why else ""))
            continue
        print(f"{tid:42s} {variant:9s} {status:11s} {g['score']:.3f}  {g['checks_failed']}/{g['checks']}")
        if g.get("error"):
            print(f"    ! {g['error'][:600]}")
        for c in g["failed"]:
            print(f"    - {c}")
        for h in g.get("hard_failures", []):
            print(f"    ! {h}")
    for variant in SOLVERS:
        rows = [g for _, v, _, g, _ in table if v == variant]
        graded = [g for g in rows if g is not None]
        if rows:
            print(f"{variant}: {sum(1 for g in graded if g['score'] == 1.0)}/{len(rows)} at 1.0")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
