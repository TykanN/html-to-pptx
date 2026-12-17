"""Check repository contents without logging sensitive matches or unexpected filenames."""
from __future__ import annotations

import argparse
import io
from pathlib import Path
import re
import subprocess
import sys
import unicodedata

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "benchmarks"))
from score import read_trials, report  # noqa: E402

FILES = set("""
.gitattributes .gitignore README.md PRIVACY.md Makefile
benchmarks/README.md benchmarks/RESULTS.md benchmarks/score.py
benchmarks/observations.csv benchmarks/synthetic.py
tools/check_repo.py tests/test_repo.py
""".split())
FILES.update("skills/html-to-pptx/" + name for name in """
SKILL.md references/native.md references/review.md
references/runbook.md references/viewer.html tests/regression.py tests/sample.html
scripts/assets.py scripts/browser.cjs scripts/build.py scripts/calibrate.py
scripts/capture.cjs scripts/chart.py scripts/deck.py scripts/inspect_pptx.py
scripts/office.py scripts/plan.py scripts/preflight.py scripts/repeat_job.py
scripts/review.py scripts/runtime.py scripts/stabilize.py scripts/stage.py
scripts/package.json scripts/package-lock.json scripts/requirements.txt
scripts/schema/OfficeValidator.csproj scripts/schema/Program.cs
""".split())

MAX_SIZE = 256 * 1024
RULES = {
    "local path": r"(?:/(?:Users|home|(?:private/)?var/folders)/[^\s/]+|[a-z]:[\\/]+Users[\\/]+|file:/{2,})",
    "email": r"[\w.%+-]+@[\w.-]+\.[a-z]{2,}",
    "phone": r"(?<!\d)(?<!\d\.)(?:0|\+82[ .-]?)1[016789][ .-]?\d{3,4}[ .-]?\d{4}(?!\d)",
    "identity number": r"(?<!\d)\d{6}[- ][1-8]\d{6}(?!\d)",
    "private key": r"-----BEGIN [A-Z0-9 ]*PRIVATE KEY-----",
    "credential": r"(?:github_pat_|gh[pousr]_|sk-(?:proj-)?|xox[baprs]-)[\w-]{18,}|(?:AKIA|ASIA)[A-Z0-9]{16}",
    "credential URL": r"://[^/ \t\n]+:[^/ \t\n]+@",
    "encoded payload": r"[a-zA-Z0-9+/]{320,}",
}


def scan(data, deny=()):
    if not data or len(data) > MAX_SIZE or b"\x00" in data:
        return ["empty, oversize or binary file"]
    try:
        text = unicodedata.normalize("NFKC", data.decode("utf-8"))
    except UnicodeDecodeError:
        return ["invalid UTF-8"]
    errors = [label for label, regex in RULES.items() if re.search(regex, text, re.I)]
    folded = text.casefold()
    if any(term in folded for term in deny):
        errors.append("private term")
    return errors


def git(*args):
    return subprocess.check_output(["git", *args], cwd=ROOT)


def inventory(staged):
    files = {}
    if staged:
        for entry in git("ls-files", "--stage", "-z").split(b"\0"):
            if entry:
                meta, name = entry.split(b"\t", 1)
                mode, oid, stage = meta.decode("ascii").split()
                if stage != "0" or mode not in ("100644", "100755"):
                    raise SystemExit("Unmerged entry, symlink or submodule in index")
                files[name.decode("utf-8")] = oid
    else:
        names = git("ls-files", "--cached", "--others", "--exclude-standard", "-z")
        files = {n.decode("utf-8"): None for n in names.split(b"\0") if n}
    if set(files) != FILES:
        raise SystemExit(f"Review file list: {len(files.keys() - FILES)} unexpected, "
                         f"{len(FILES - files.keys())} missing")
    return files


def content(name, oid):
    if oid:
        if int(git("cat-file", "-s", oid)) > MAX_SIZE:
            raise SystemExit(f"Oversize file in index: {name}")
        return git("cat-file", "blob", oid)
    p = ROOT / name
    if p.resolve() != p or not p.is_file() or p.stat().st_size > MAX_SIZE:
        raise SystemExit(f"Missing, linked or oversize file: {name}")
    return p.read_bytes()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--staged", action="store_true", help="Read exact staged Git objects")
    parser.add_argument("--deny-file", type=Path, help="Local, outside-repository list, one private term per line")
    args = parser.parse_args()
    deny = []
    if args.deny_file:
        if args.deny_file.resolve().is_relative_to(ROOT):
            parser.error("Keep local deny lists outside the repository")
        deny = [unicodedata.normalize("NFKC", line.strip()).casefold()
                for line in args.deny_file.read_text(encoding="utf-8").splitlines() if line.strip()]
        if not deny:
            parser.error("Empty deny list")
    files = inventory(args.staged)
    snapshot = {}
    for name, oid in sorted(files.items()):
        data = content(name, oid)
        errors = scan(data, deny)
        if errors:
            raise SystemExit(f"{name}: {', '.join(errors)}")
        snapshot[name] = data
    observations = snapshot["benchmarks/observations.csv"].decode("ascii")
    calculated = report(read_trials(io.StringIO(observations)))
    if calculated != snapshot["benchmarks/RESULTS.md"].decode("utf-8"):
        raise SystemExit("Benchmark data and published report differ")
    scope = "Git index" if args.staged else "working tree"
    print(f"OK: {scope}, {len(files)} approved text files, benchmark report verified.")


if __name__ == "__main__":
    main()
