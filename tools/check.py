"""Run the GitHub checks on the last commit before pushing it.

The commit is checked out in a separate folder, as on GitHub, so files that exist only on this
computer (uncommitted changes, sibling projects) cannot hide a failure.
"""
import hashlib
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import time

ROOT = Path(__file__).resolve().parents[1]
NAME = "useful-tools"
WORKFLOW = ".github/workflows/ci.yml"
# Each command must also appear in the workflow; main() checks that.
CHECKS = [
    "powershell -NoProfile -ExecutionPolicy Bypass -File SlideWeb/tests/powerpoint-session.ps1 -Case absent",
    "powershell -NoProfile -ExecutionPolicy Bypass -File SlideWeb/tests/powerpoint-session.ps1 -Case close",
    "powershell -NoProfile -ExecutionPolicy Bypass -File SlideWeb/tests/powerpoint-session.ps1 -Case denied",
    "powershell -NoProfile -ExecutionPolicy Bypass -File SlideWeb/tests/powerpoint-session.ps1 -Case probe",
]


def git(*args, cwd=ROOT):
    return subprocess.run(
        ["git", *args], cwd=cwd, check=True, stdout=subprocess.PIPE, text=True
    ).stdout.strip()


def checkout(commit):
    """Reuse one folder so that later runs only rebuild what changed."""
    # Each clone gets its own folder, because a worktree only knows its own clone's commits.
    clone = hashlib.sha256(str(ROOT).encode()).hexdigest()[:8]
    disposable = Path("E:/Temp_X")
    base = disposable / f"{NAME}_x" if disposable.is_dir() else Path(tempfile.gettempdir())
    tree = base / f"{NAME}-check-{clone}"
    linked = (tree / ".git").exists() and subprocess.run(
        ["git", "rev-parse", "HEAD"], cwd=tree, capture_output=True
    ).returncode == 0
    if not linked:
        # Missing, or left over from a deleted clone at the same path.
        if tree.exists():
            shutil.rmtree(tree)
        git("worktree", "prune")
        git("worktree", "add", "--detach", str(tree), commit)
    git("checkout", "--force", "--detach", commit, cwd=tree)
    git("clean", "-ffdxq", "-e", "target", cwd=tree)
    return tree


def main():
    commit = git("rev-parse", "HEAD")
    if git("status", "--porcelain"):
        print("Note: uncommitted changes are not checked, because a push does not send them.")
    tree = checkout(commit)
    workflow = (tree / WORKFLOW).read_text(encoding="utf-8")
    missing = [c for c in CHECKS if c not in workflow]
    if missing:
        sys.exit(f"tools/check.py no longer matches {WORKFLOW}:\n  " + "\n  ".join(missing))

    print(f"Checking {commit[:8]} in {tree}", flush=True)
    failed = []
    for command in CHECKS:
        print(f"\n> {command}", flush=True)
        start = time.monotonic()
        code = subprocess.run(command.split(), cwd=tree, env=os.environ).returncode
        print(f"{'ok' if code == 0 else 'FAILED'} in {time.monotonic() - start:.0f} s", flush=True)
        if code:
            failed.append(command)
    if failed:
        sys.exit("\nDo not push yet. Failed:\n  " + "\n  ".join(failed))
    print("\nAll checks passed.")


if __name__ == "__main__":
    main()
