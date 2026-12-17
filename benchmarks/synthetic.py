"""Time the bundled synthetic fixture locally. Outputs stay in a temporary directory."""
import argparse
import json
from pathlib import Path
import statistics
import subprocess
import sys
from tempfile import TemporaryDirectory
from time import perf_counter

SKILL = Path(__file__).resolve().parents[1] / "skills" / "html-to-pptx"
CLI = SKILL / "scripts" / "deck.py"
SAMPLE = SKILL / "tests" / "sample.html"
EXPECTED = {
    "slides": 3, "tables": 1, "charts": 1, "workbooks": 1, "bullets": 5,
    "htmlCells": 10, "htmlValues": 3, "pictures": 0, "shadows": 0,
}


def invoke(*args):
    start = perf_counter()
    cmd = [sys.executable, "-B", str(CLI), *map(str, args)]
    subprocess.run(cmd, check=True, timeout=360, stdout=subprocess.DEVNULL)
    return perf_counter() - start


def trial():
    with TemporaryDirectory(prefix="pptx-sample-") as temp:
        job, draft = Path(temp) / "source", Path(temp) / "draft"
        capture = invoke("capture", SAMPLE, "--selector", ".slide",
                         "--viewport", "980x620", "--out", job)
        build = invoke("build", job, "--out", draft)
        result = json.loads((draft / "audit.json").read_text(encoding="utf-8"))
        if not (draft / "draft.pptx").is_file() or not result["ok"] or result["errors"]:
            raise RuntimeError("Failed to build and validate the synthetic deck")
        for name, expected in EXPECTED.items():
            if result["totals"].get(name) != expected:
                raise RuntimeError(f"Unexpected {name}: expected {expected}")
        return capture, build


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--runs", type=int, default=3)
    args = p.parse_args()
    if args.runs < 1:
        p.error("--runs must be positive")
    print("Synthetic 3-slide CLI benchmark, without desktop PowerPoint")
    print("run   capture_s   build_and_audit_s   total_s")
    durations = []
    for n in range(1, args.runs + 1):
        capture, build = trial()
        durations.append(capture + build)
        print(f"{n:3d}   {capture:9.3f}   {build:17.3f}   {capture+build:7.3f}", flush=True)
    print(f"Median {statistics.median(durations):.3f}s. Object and data checks passed.")


if __name__ == "__main__":
    main()
