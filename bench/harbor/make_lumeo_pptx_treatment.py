"""Build a Lumeo treatment of Paper's 15 pptx tasks for Harbor, next to Paper's own.

Run: python3 -I bench/harbor/make_lumeo_pptx_treatment.py [--paper-evals DIR]
     python3 -I bench/harbor/make_lumeo_pptx_treatment.py --check    re-verify, write nothing

Paper's eval repo (MIT) ships each pptx task in three Harbor treatments that differ only in
the library layer of the task image and in the skill passed with --skill:

    01-anthropic         upstream python-pptx 1.0.2 + Anthropic's skill
    02-paper-instruments paper-pptx 0.2.0 + Paper's skill
    03-no-skill          python-pptx 1.0.2, no skill

This script writes a fourth, built the same way from 02-paper-instruments:

    bench/harbor/04-lumeo-pptx/tasks/<id>/   (generated)
    bench/harbor/skill/lumeo-office-pptx/    (docs/pptx/, copied)

The pptx tasks are laid out differently from the docx ones: the treatment block of the
Dockerfile copies its own wheelhouse (wheelhouse/paper/ -> /tmp/pptx-treatment-wheels/),
there is no condition marker file, and the fingerprint script takes --condition (or
PPTX_ABLATION_CONDITION) and writes the build-time baseline to stdout.

What changes, per task, and nothing else:
  * environment/Dockerfile: the block from "# Selected treatment layer" up to
    "# Task fixture layer" copies wheelhouse/lumeo/ to /tmp/pptx-treatment-wheels/, checks the
    sha256 of the lumeo_office wheel and the lumeo-office CLI (linux/x86_64, built by
    bench/harbor/build_lumeo_amd64.sh with LUMEO_WHEELS_OUT=wheels-amd64-pptx), installs both, removes the copy, and
    records the build-time fingerprint with condition "lumeo", in the same pattern as Paper's
    block (ENV PPTX_ABLATION_CONDITION, pptx-ablation-fingerprint --condition ... >
    /opt/pptx-ablation/treatment-fingerprint.json). paper-pptx and python-pptx are not
    installed. Every other layer (base image, LibreOffice Impress, lxml, Pillow,
    typing_extensions and XlsxWriter from wheelhouse/shared, the agent user, the entrypoint,
    the fixture) is byte-identical.
  * environment/wheelhouse/paper/ is replaced by environment/wheelhouse/lumeo/ (the wheel
    and the CLI). wheelhouse/shared/ is kept: the common layer installs from it.
  * environment/images/common/pptx_treatment_fingerprint.py: Paper's integrity check, plus
    one condition, "lumeo": paper-pptx and python-pptx absent and `import pptx` unavailable
    (as in Paper's "raw"), the lumeo-office distribution present at the built version, an
    importable lumeo_office, the CLI present with the sha256 of this build, and no
    paper_pptx, python_pptx or lumeo_office dist-info in an agent-writable directory
    (/home/agent, /tmp). The lumeo fields (distribution file hashes, module origin and its
    hash, CLI hash and version) are part of the before/after comparison, so the same check in
    tests/test.sh gives reward 0 if the treatment changes during the agent's run. Paper's
    three conditions and their checks are unchanged.
  * task.toml: name "paper-pptx/<id>" becomes "lumeo-pptx/<id>".
  * instruction.md, solution/, tests/ (Paper's grader) and all other files are byte-identical,
    with the same file modes.

The script checks every one of these claims (a full-tree comparison against Paper's task)
and stops on the first mismatch.
"""
from __future__ import annotations

import argparse
import hashlib
import os
import re
import shutil
import stat
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
REPO = HERE.parent.parent
WHEELS = HERE / "wheels-amd64-pptx"  # its own build folder: wheels-amd64/ holds the frozen Word build (FREEZE.md)
SKILL_SRC = REPO / "docs" / "pptx"
SKILL_NAME = "lumeo-office-pptx"
DEFAULT_EVALS = Path(__file__).resolve().parents[2].parent / "paper-office-evals"
N_TASKS = 15

OLD_BLOCK_START = "# Selected treatment layer"
OLD_BLOCK_END = "# Task fixture layer"
PAPER_BLOCK_MARK = "paper-pptx==0.2.0"
NEW_BLOCK = """# Selected treatment layer
# Lumeo Office: the lumeo_office wheel and the lumeo-office command line for linux/x86_64,
# built from the lumeo-office repository at commit {commit} (bench/harbor/build_lumeo_amd64.sh).
# paper-pptx and python-pptx are deliberately not installed.
COPY wheelhouse/lumeo/ /tmp/pptx-treatment-wheels/
RUN printf '%s  %s\\n' \\
      {wheel_sha} /tmp/pptx-treatment-wheels/{wheel} \\
      {cli_sha} /tmp/pptx-treatment-wheels/lumeo-office \\
    | sha256sum -c -
RUN python -m pip install --no-cache-dir --no-index --no-deps \\
      /tmp/pptx-treatment-wheels/{wheel} \\
    && install -m 0755 /tmp/pptx-treatment-wheels/lumeo-office /usr/local/bin/lumeo-office \\
    && rm -rf /tmp/pptx-treatment-wheels \\
    && lumeo-office --version \\
    && python -c "import lumeo_office" \\
    && ! python -c "import pptx" 2>/dev/null

ENV PPTX_ABLATION_CONDITION=lumeo
RUN python3 /usr/local/bin/pptx-ablation-fingerprint \\
      --condition lumeo \\
      > /opt/pptx-ablation/treatment-fingerprint.json

"""

LUMEO_FUNCS = '''# Added for the Lumeo treatment (bench/harbor/make_lumeo_pptx_treatment.py).
LUMEO_VERSION = "{version}"
LUMEO_CLI = Path("/usr/local/bin/lumeo-office")
LUMEO_CLI_SHA256 = "{cli_sha}"


def lumeo_details() -> dict[str, Any]:
    spec = importlib.util.find_spec("lumeo_office")
    origin = None if spec is None or spec.origin is None else Path(spec.origin).resolve()
    present = LUMEO_CLI.is_file()
    cli_version = None
    if present:
        try:
            cli_version = subprocess.run(
                [str(LUMEO_CLI), "--version"],
                stdin=subprocess.DEVNULL,
                capture_output=True,
                text=True,
                timeout=120,
                check=False,
            ).stdout.strip() or None
        except (OSError, subprocess.SubprocessError):
            cli_version = None
    return {{
        "distribution": distribution_snapshot("lumeo-office"),
        "module_origin": None if origin is None else str(origin),
        "module_origin_sha256": None if origin is None or not origin.is_file() else sha256_file(origin),
        "cli_path": str(LUMEO_CLI) if present else None,
        "cli_sha256": sha256_file(LUMEO_CLI) if present else None,
        "cli_version": cli_version,
    }}


def lumeo_assertions(lumeo: dict[str, Any] | None) -> list[str]:
    lumeo = lumeo or {{}}
    errors: list[str] = []
    dist = lumeo.get("distribution")
    if dist is None or dist.get("version") != LUMEO_VERSION:
        errors.append(f"lumeo condition requires exactly lumeo-office=={{LUMEO_VERSION}}")
    if lumeo.get("module_origin") is None:
        errors.append("lumeo condition requires an importable lumeo_office module")
    if lumeo.get("cli_sha256") != LUMEO_CLI_SHA256:
        errors.append("lumeo condition requires the pinned lumeo-office CLI build")
    return errors


def condition_assertions('''

# Exact-text patches to Paper's fingerprint script; each old text must occur exactly once.
FP_PATCHES = [
    (
        "from pathlib import Path\nimport sys\n",
        "from pathlib import Path\nimport subprocess\nimport sys\n",
    ),
    (
        '        "raw": ("paper_pptx", "python_pptx"),\n    }[condition]\n',
        '        "raw": ("paper_pptx", "python_pptx"),\n'
        '        # Lumeo treatment: no PPTX library, and no second lumeo_office installation.\n'
        '        "lumeo": ("paper_pptx", "python_pptx", "lumeo_office"),\n    }[condition]\n',
    ),
    ("def condition_assertions(", LUMEO_FUNCS),
    (
        '    else:\n        errors.append(f"unknown treatment condition: {condition!r}")\n',
        '    elif condition == "lumeo":\n'
        '        if paper is not None or upstream is not None:\n'
        '            errors.append(\n'
        '                "lumeo condition must contain neither presentation distribution"\n'
        '            )\n'
        '        if module is not None:\n'
        '            errors.append("lumeo condition must not have an importable pptx package")\n'
        '    else:\n        errors.append(f"unknown treatment condition: {condition!r}")\n',
    ),
    (
        "    assertions = condition_assertions(condition, distributions, module)\n",
        '    lumeo = lumeo_details() if condition == "lumeo" else None\n'
        "    assertions = condition_assertions(condition, distributions, module)\n"
        '    if condition == "lumeo":\n'
        "        assertions += lumeo_assertions(lumeo)\n",
    ),
    (
        '        "condition_assertions": assertions,\n    }\n',
        '        "condition_assertions": assertions,\n'
        '        "lumeo": lumeo,\n    }\n',
    ),
    (
        '        "condition_assertions": snapshot.get("condition_assertions"),\n    }\n',
        '        "condition_assertions": snapshot.get("condition_assertions"),\n'
        '        "lumeo": snapshot.get("lumeo"),\n    }\n',
    ),
    (
        '        choices=("paper", "python-pptx", "raw"),\n',
        '        choices=("paper", "python-pptx", "raw", "lumeo"),\n',
    ),
]

# The only line of Paper's fingerprint script that is changed rather than added to: the
# --condition choices gain "lumeo". Every other line of Paper's is kept, in order.
REPLACED_FP_LINES = {'        choices=("paper", "python-pptx", "raw"),'}

FP = "environment/images/common/pptx_treatment_fingerprint.py"
# Files that the treatment may change; everything else must match Paper's byte for byte.
CHANGED = {
    "environment/Dockerfile",
    FP,
    "task.toml",
}


class Mismatch(Exception):
    pass


def sha(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()


def files(root: Path) -> dict[str, Path]:
    out = {}
    for p in root.rglob("*"):
        if p.is_symlink():
            raise Mismatch(f"symlink in {root}: {p}")
        if p.is_file():
            out[p.relative_to(root).as_posix()] = p
    return out


def mode(p: Path) -> int:
    return stat.S_IMODE(p.stat().st_mode)


def build_info():
    wheels = sorted(WHEELS.glob("lumeo_office-*-manylinux_*_x86_64.whl"))
    cli = WHEELS / "lumeo-office"
    stamp = WHEELS / "STAMP"
    if len(wheels) != 1 or not cli.is_file() or not stamp.is_file():
        sys.exit(f"expected one x86_64 wheel, the CLI and STAMP in {WHEELS}; run LUMEO_WHEELS_OUT=bench/harbor/wheels-amd64-pptx sh bench/harbor/build_lumeo_amd64.sh")
    head = cli.read_bytes()[:20]
    if head[:4] != b"\x7fELF" or int.from_bytes(head[18:20], "little") != 62:  # EM_X86_64
        sys.exit(f"{cli} is not an x86_64 ELF executable")
    m = re.search(r"^commit ([0-9a-f]{40})$", stamp.read_text(), re.M)
    if not m:
        sys.exit(f"no commit line in {stamp}")
    wheel = wheels[0]
    recorded = {name: digest for digest, name in re.findall(r"^([0-9a-f]{64})  (\S+)$", stamp.read_text(), re.M)}
    for f in (wheel, cli):
        if recorded.get(f.name) != sha(f):
            sys.exit(f"{f.name} does not match the sha256 recorded in {stamp}")
    return {
        "wheel": wheel, "cli": cli, "version": wheel.name.split("-")[1],
        "commit": m.group(1)[:7], "wheel_sha": sha(wheel), "cli_sha": sha(cli),
    }


def expected_dockerfile(paper_df: str, b) -> str:
    if paper_df.count(OLD_BLOCK_START) != 1 or paper_df.count(OLD_BLOCK_END) != 1:
        raise Mismatch("Dockerfile does not have exactly one treatment block")
    i, j = paper_df.index(OLD_BLOCK_START), paper_df.index(OLD_BLOCK_END)
    block = paper_df[i:j]
    if PAPER_BLOCK_MARK not in block or "ENV PPTX_ABLATION_CONDITION=paper" not in block \
       or "COPY wheelhouse/paper/ /tmp/pptx-treatment-wheels/" not in block:
        raise Mismatch("unexpected treatment block in Paper's Dockerfile")
    if "wheelhouse/paper" in paper_df[:i] + paper_df[j:]:
        raise Mismatch("Paper's Dockerfile uses wheelhouse/paper/ outside the treatment block")
    new = NEW_BLOCK.format(commit=b["commit"], wheel=b["wheel"].name,
                           wheel_sha=b["wheel_sha"], cli_sha=b["cli_sha"])
    return paper_df[:i] + new + paper_df[j:]


def expected_fingerprint(paper_fp: str, b) -> str:
    text = paper_fp
    for old, new in FP_PATCHES:
        if text.count(old) != 1:
            raise Mismatch(f"fingerprint patch does not apply once: {old[:60]!r}")
        text = text.replace(old, new.format(version=b["version"], cli_sha=b["cli_sha"])
                            if new is LUMEO_FUNCS else new)
    compile(text, "pptx_treatment_fingerprint.py", "exec")
    return text


def expected_toml(paper_toml: str, task: str) -> str:
    old = f'name = "paper-pptx/{task}"'
    if paper_toml.count(old) != 1:
        raise Mismatch("unexpected task.toml name")
    return paper_toml.replace(old, f'name = "lumeo-pptx/{task}"')


def expected_texts(src: Path, b) -> dict[str, str]:
    return {
        "environment/Dockerfile": expected_dockerfile((src / "environment/Dockerfile").read_text(), b),
        FP: expected_fingerprint((src / FP).read_text(), b),
        "task.toml": expected_toml((src / "task.toml").read_text(), src.name),
    }


def build_task(src: Path, dst: Path, b) -> None:
    texts = expected_texts(src, b)
    shutil.copytree(src, dst, symlinks=False)
    for rel, text in texts.items():
        (dst / rel).write_text(text)
    wh = dst / "environment" / "wheelhouse"
    shutil.rmtree(wh / "paper")
    (wh / "lumeo").mkdir()
    shutil.copy2(b["wheel"], wh / "lumeo" / b["wheel"].name)
    shutil.copy2(b["cli"], wh / "lumeo" / "lumeo-office")
    os.chmod(wh / "lumeo" / b["wheel"].name, 0o644)
    os.chmod(wh / "lumeo" / "lumeo-office", 0o755)


def verify_task(src: Path, dst: Path, b) -> dict:
    """Check every claim in the docstring for one task; raise Mismatch on the first failure."""
    texts = expected_texts(src, b)
    a, z = files(src), files(dst)
    paper_wh = {k for k in a if k.startswith("environment/wheelhouse/paper/")}
    lumeo_wh = {f"environment/wheelhouse/lumeo/{b['wheel'].name}", "environment/wheelhouse/lumeo/lumeo-office"}
    if not paper_wh:
        raise Mismatch("Paper's task has no wheelhouse/paper/")
    if set(z) != (set(a) - paper_wh) | lumeo_wh:
        want = (set(a) - paper_wh) | lumeo_wh
        extra, missing = sorted(set(z) - want), sorted(want - set(z))
        raise Mismatch(f"file set differs: extra {extra}, missing {missing}")
    identical = 0
    for rel in sorted(set(a) - paper_wh):
        if rel in CHANGED:
            if z[rel].read_text() != texts[rel]:
                raise Mismatch(f"{rel} is not the expected Lumeo version")
        elif sha(a[rel]) != sha(z[rel]):
            raise Mismatch(f"{rel} differs from Paper's")
        else:
            identical += 1
        if mode(a[rel]) != mode(z[rel]):
            raise Mismatch(f"{rel}: mode {oct(mode(z[rel]))} differs from Paper's {oct(mode(a[rel]))}")
    if sha(z[f"environment/wheelhouse/lumeo/{b['wheel'].name}"]) != b["wheel_sha"] or \
       sha(z["environment/wheelhouse/lumeo/lumeo-office"]) != b["cli_sha"]:
        raise Mismatch("wheelhouse/lumeo does not hold this build")
    if mode(z["environment/wheelhouse/lumeo/lumeo-office"]) & 0o111 == 0:
        raise Mismatch("wheelhouse/lumeo/lumeo-office is not executable")
    # Dockerfile: outside the treatment block, byte-identical to Paper's (implied by the
    # expected text, checked again directly so the claim stands on its own).
    before, after = (src / "environment/Dockerfile").read_text(), z["environment/Dockerfile"].read_text()
    for cut in (lambda s: s[:s.index(OLD_BLOCK_START)], lambda s: s[s.index(OLD_BLOCK_END):]):
        if cut(before) != cut(after):
            raise Mismatch("Dockerfile differs outside the treatment block")
    block = after[after.index(OLD_BLOCK_START):after.index(OLD_BLOCK_END)]
    if re.search(r"paper[-_]pptx|python[-_]pptx|wheelhouse/paper",
                 block.replace("paper-pptx and python-pptx are deliberately not installed", "")):
        raise Mismatch("treatment block mentions paper-pptx, python-pptx or wheelhouse/paper")
    # Fingerprint: Paper's text is contained, line for line, in the patched one (additions only).
    old_lines, new_lines = a[FP].read_text().splitlines(), z[FP].read_text().splitlines()
    replaced = [line for line in old_lines if line in REPLACED_FP_LINES]
    if len(replaced) != len(REPLACED_FP_LINES):
        raise Mismatch("fingerprint script: the line that lists the conditions was not found")
    it = iter(new_lines)  # subsequence test: each of Paper's other lines found, in order
    if not all(any(line == n for n in it) for line in old_lines if line not in REPLACED_FP_LINES):
        raise Mismatch("fingerprint script removes or changes a line of Paper's")
    return {"identical": identical, "added_fp_lines": len(new_lines) - len(old_lines)}


def verify_skill(out: Path) -> str:
    src = files(SKILL_SRC)
    got = files(out) if out.is_dir() else {}
    if set(src) != set(got) or any(sha(src[k]) != sha(got[k]) for k in src):
        raise Mismatch(f"{out} is not a copy of {SKILL_SRC}")
    lines = (out / "SKILL.md").read_text().splitlines()
    if len(lines) < 3 or lines[0] != "---" or lines[1] != f"name: {SKILL_NAME}":
        raise Mismatch(f"SKILL.md front matter must name the skill {SKILL_NAME} (OpenCode matches it to the folder)")
    return f"{len(src)} file(s), SKILL.md {len((out / 'SKILL.md').read_text())} chars, sha256 {sha(out / 'SKILL.md')[:12]}"


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--paper-evals", type=Path, default=DEFAULT_EVALS)
    ap.add_argument("--check", action="store_true", help="re-verify the existing tree; write nothing")
    args = ap.parse_args()
    src_root = args.paper_evals / "paper-pptx" / "02-paper-instruments" / "tasks"
    out_root = HERE / "04-lumeo-pptx" / "tasks"
    skill_out = HERE / "skill" / SKILL_NAME
    b = build_info()

    tasks = sorted(p for p in src_root.iterdir() if (p / "instruction.md").is_file())
    if len(tasks) != N_TASKS:
        sys.exit(f"expected Paper's {N_TASKS} pptx tasks in {src_root}, found {len(tasks)}")
    if not (SKILL_SRC / "SKILL.md").is_file():
        sys.exit(f"{SKILL_SRC / 'SKILL.md'} is missing")

    if not args.check:
        if out_root.exists():
            shutil.rmtree(out_root)
        out_root.mkdir(parents=True)
        for t in tasks:
            try:
                build_task(t, out_root / t.name, b)
            except Mismatch as e:
                sys.exit(f"{t.name}: {e}")
        if skill_out.exists():
            shutil.rmtree(skill_out)
        shutil.copytree(SKILL_SRC, skill_out)

    present = sorted(p.name for p in out_root.iterdir()) if out_root.is_dir() else []
    if present != [t.name for t in tasks]:
        sys.exit(f"{out_root} holds {len(present)} tasks, not Paper's {N_TASKS}")
    stats = []
    for t in tasks:
        try:
            stats.append(verify_task(t, out_root / t.name, b))
        except Mismatch as e:
            sys.exit(f"{t.name}: {e}")
    try:
        skill = verify_skill(skill_out)
    except Mismatch as e:
        sys.exit(str(e))

    verb = "verified" if args.check else "wrote and verified"
    print(f"{verb} {len(tasks)} tasks in {out_root}")
    print(f"  per task: {', '.join(sorted(CHANGED))} changed as specified; "
          f"wheelhouse/paper/ -> wheelhouse/lumeo/ (wheel + CLI); "
          f"{min(s['identical'] for s in stats)}-{max(s['identical'] for s in stats)} other files byte-identical with Paper's (modes too)")
    print(f"  Dockerfile identical outside the treatment block; fingerprint script: Paper's other lines all kept in order, "
          f"{stats[0]['added_fp_lines']} lines added (lumeo condition), 1 line changed (--condition choices)")
    print(f"skill: {skill_out} ({skill})")
    print(f"lumeo build: commit {b['commit']}, {b['wheel'].name} sha256 {b['wheel_sha'][:12]}, "
          f"CLI sha256 {b['cli_sha'][:12]}, version {b['version']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
