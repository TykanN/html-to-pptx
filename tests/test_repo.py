"""Public, artificial test inputs only. No job folders or document contents required."""
import csv
import io
import os
import runpy
from pathlib import Path
import sys
import unittest
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "tools"), str(ROOT / "benchmarks")]
import check_repo
import score


class Results(unittest.TestCase):
    def setUp(self):
        self.source = (ROOT / "benchmarks" / "observations.csv").read_text(encoding="ascii")
        self.raw = list(csv.DictReader(io.StringIO(self.source)))

    def test_six_totals_match_measurements(self):
        cases = score.read_trials(io.StringIO(self.source))
        self.assertEqual(len(cases), 6)
        for case in cases:
            self.assertAlmostEqual(score.score(case).total, case["total"], places=7)
        expected = (ROOT / "benchmarks" / "RESULTS.md").read_text(encoding="utf-8")
        self.assertEqual(score.report(cases), expected)

    def test_weights_and_independent_wall_clock(self):
        perfect = dict.fromkeys((*score.RATES, *score.FLAGS, "clean"), 1)
        self.assertEqual(score.score(perfect), score.Score(40, 30, 20, 10))
        row = score.parse(self.raw[0])
        self.assertEqual(score.score(row), score.score(dict(row, final_s=9999)))
        self.assertEqual(score.score(dict(perfect, clean=0)).total, 96)

    def test_invalid_results_rejected(self):
        for change in ({"note": "unapproved"}, {"total": "9"}, {"skill": "unknown"},
                       {"edge": "1.1"}, {"clean": "2"}, {"draft_s": "NaN"},
                       {"final_s": "0"}, {"cells": "=1"}, {"trial": "1.1"}):
            with self.subTest(field=next(iter(change))), self.assertRaises(ValueError):
                score.parse({**self.raw[0], **change})

    def test_missing_duplicate_and_unexpected_columns_rejected(self):
        lines = self.source.splitlines()
        for rows in (lines[:-1], lines[:-1] + [lines[1]], [line + ",extra" for line in lines]):
            with self.assertRaises(ValueError):
                score.read_trials(io.StringIO("\n".join(rows)))


class StandaloneRuntime(unittest.TestCase):
    script = ROOT / "skills" / "html-to-pptx" / "scripts" / "runtime.py"

    def test_plain_interpreter_and_search_paths(self):
        with patch.dict(os.environ, {"PATH": os.defpath}, clear=True):
            runtime = runpy.run_path(str(self.script))
            self.assertIsNone(runtime["RT"])
            self.assertEqual(Path(runtime["preferred_python"]()), Path(sys.executable))
            self.assertNotIn("NODE_PATH", runtime["env"]())

    def test_explicit_dependency_directory_keeps_the_original_lookup(self):
        modules = str(ROOT / "test modules")
        with patch.dict(os.environ, {"RUNTIME_NODE_MODULES": modules, "NODE_PATH": "shared"}, clear=True):
            runtime = runpy.run_path(str(self.script))
            self.assertEqual(runtime["env"]()["NODE_PATH"], os.pathsep.join((modules, "shared")))
            self.assertEqual(os.environ["NODE_PATH"], "shared")


class Publication(unittest.TestCase):
    def test_personal_and_binary_data(self):
        samples = [
            "/" + "Users/" + "example/private",
            "C:" + "\\Users\\" + "sample",
            "name" + "@" + "example.invalid",
            "010" + "-0000" + "-0000",
            "+82 " + "10 0000 0000",
            "010" + "0" * 8,
            "000000" + "-1000000",
            "ghp" + "_" + "Z" * 30,
            "-----BEGIN " + "PRIVATE KEY-----",
            b"\x00PK", b"\xff", b"x" * (check_repo.MAX_SIZE + 1),
        ]
        for i, value in enumerate(samples):
            with self.subTest(case=i):
                data = value if isinstance(value, bytes) else value.encode()
                self.assertTrue(check_repo.scan(data))

    def test_decimal_and_normalized_private_terms(self):
        self.assertFalse(check_repo.scan(b"92.0114067993"))
        self.assertEqual(check_repo.scan("테스트".encode(), ["테스트"]), ["private term"])

    def test_force_added_file_and_links_rejected(self):
        base = b"100644 1234 0\tREADME.md\0"
        for raw in (base + b"100644 5678 0\tprivate.pptx\0",
                    b"120000 1234 0\tREADME.md\0", b"100644 1234 1\tREADME.md\0"):
            with patch.object(check_repo, "FILES", {"README.md"}), \
                    patch.object(check_repo, "git", return_value=raw), self.assertRaises(SystemExit):
                check_repo.inventory(True)

    def test_index_reads_git_blob(self):
        with patch.object(check_repo, "git", side_effect=[b"6\n", b"staged"]) as git:
            self.assertEqual(check_repo.content("README.md", "1234"), b"staged")
            git.assert_called_with("cat-file", "blob", "1234")


if __name__ == "__main__":
    unittest.main()
