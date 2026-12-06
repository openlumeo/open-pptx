"""Record the conditions of the pptx head-to-head into results/pptx-env.json:
machine, Lumeo commit and CLI version, paper-pptx venv packages, Paper evals commit."""

import json
import platform
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))  # -I drops the script dir
from common import EVALS, REPO, lumeo_bin, run  # noqa: E402
from pptx_common import PAPER_PPTX_PY, RESULTS, write_json  # noqa: E402


def sh(*cmd):
    p = run(list(cmd))
    return (p.stdout or p.stderr).strip()


PKGS = "import json, importlib.metadata as m; print(json.dumps(sorted(d.metadata['Name'] + '==' + d.version for d in m.distributions())))"
env = {
    "machine": {
        "os": f"{platform.system()} {platform.release()}",
        "macos": sh("sw_vers", "-productVersion"),
        "arch": platform.machine(),
        "cpu": sh("sysctl", "-n", "machdep.cpu.brand_string"),
        "cores": sh("sysctl", "-n", "hw.ncpu"),
        "memory_bytes": int(sh("sysctl", "-n", "hw.memsize") or 0),
    },
    "lumeo": {
        "git_head": sh("git", "-C", REPO, "rev-parse", "HEAD"),
        "engine_dirty": bool(sh("git", "-C", REPO, "status", "--porcelain", "--", "crates", "Cargo.toml", "Cargo.lock")),
        "cli_version": sh(lumeo_bin(), "--version"),
        "rustc": sh("rustc", "--version"),
    },
    "paper_pptx": {
        "python": sh(PAPER_PPTX_PY, "-I", "-c", "import sys; print(sys.version.split()[0])"),
        "paper_version": sh(PAPER_PPTX_PY, "-I", "-c", "import pptx; print(pptx.__paper_version__, pptx.__version__)"),
        "packages": json.loads(sh(PAPER_PPTX_PY, "-I", "-c", PKGS)),
    },
    "paper_office_evals_head": sh("git", "-C", EVALS, "rev-parse", "HEAD"),
    "host_python": sys.version.split()[0],
    "impress": "not available: a build of the first two layers of a Paper pptx task Dockerfile with --network=none found no cached layer (the apt step needs the network), so nothing was downloaded",
}
write_json(RESULTS / "pptx-env.json", env)
print(json.dumps(env["machine"]), env["lumeo"]["cli_version"], env["lumeo"]["git_head"])
