"""Recompute the historical benchmark from blinded, per-trial measurements. Stdlib only."""
from __future__ import annotations

import argparse
import csv
from dataclasses import dataclass
from pathlib import Path
import math
import re
from statistics import median

BASE = Path(__file__).resolve().parent
SKILLS = ("html-to-pptx", "pptx-skill")
TRIALS = (1, 2, 3)
PAGES = 48
FLAGS = ("count", "aspect", "package", "schema", "shadows", "markers")
RATES = ("edge", "ssim", "ink", "text", "cells", "values", "tables", "charts", "books", "lists")
TOTALS = ("total", "draft_total", "html_total", "editor_total", "preview_total")
COLUMNS = (
    "skill", "trial", "draft_s", "final_s", "clean", "body_loss", "partial_loss",
    *RATES, *FLAGS, *TOTALS, "visual_wins", "visual_common",
)


@dataclass(frozen=True)
class Score:
    visual: float
    content: float
    editing: float
    integrity: float

    @property
    def total(self):
        return self.visual + self.content + self.editing + self.integrity


def score(row):
    # A clean open in this dataset always yielded 48 non-blank slides.
    return Score(
        16 * row["edge"] + 16 * row["ssim"] + 8 * row["ink"],
        10 * (row["text"] + row["cells"] + row["values"]),
        6 * (row["tables"] + row["charts"]) + 4 * (row["books"] + row["lists"]),
        4 * row["clean"] + sum(row[k] for k in FLAGS),
    )


def parse(raw):
    if set(raw) != set(COLUMNS) or raw["skill"] not in SKILLS:
        raise ValueError("Unexpected field or skill name")
    row = {"skill": raw["skill"]}
    for key in COLUMNS[1:]:
        value = raw[key]
        if not value or not re.fullmatch(r"[0-9]{1,5}(?:\.[0-9]{1,10})?", value):
            raise ValueError(f"Expected an unsigned number in {key}")
        row[key] = float(value)
    if row["trial"] not in TRIALS:
        raise ValueError("Unknown trial")
    if any(row[k] not in (0, 1) for k in (*FLAGS, "clean")):
        raise ValueError("Invalid pass/fail observation")
    if any(row[k] > 1 for k in RATES) or any(row[k] > 100 for k in TOTALS):
        raise ValueError("Out-of-range metric")
    for key in ("trial", "visual_wins", "body_loss", "partial_loss"):
        if not row[key].is_integer() or row[key] > PAGES:
            raise ValueError(f"Invalid count in {key}")
        row[key] = int(row[key])
    if row["visual_common"] > 40 or row["body_loss"] + row["partial_loss"] > PAGES:
        raise ValueError("Invalid common-page score or loss count")
    if not 0 < row["draft_s"] <= row["final_s"]:
        raise ValueError("Invalid elapsed times")
    if not math.isclose(row["total"], score(row).total, rel_tol=0, abs_tol=1e-7):
        raise ValueError("Stored result differs from the weighted measures")
    return row


def load(path=BASE / "observations.csv"):
    with path.open(encoding="ascii", newline="") as f:
        return read_trials(f)


def read_trials(f):
    reader = csv.DictReader(f)
    if tuple(reader.fieldnames or ()) != COLUMNS:
        raise ValueError("Unexpected CSV header")
    rows = [parse(raw) for raw in reader]
    expected = {(s, i) for s in SKILLS for i in TRIALS}
    if len(rows) != len(expected) or {(r["skill"], r["trial"]) for r in rows} != expected:
        raise ValueError("Missing or duplicate trial")
    if any(sum(r["visual_wins"] for r in rows if r["trial"] == i) != PAGES for i in TRIALS):
        raise ValueError("Inconsistent paired slide counts")
    return sorted(rows, key=lambda r: (r["skill"], r["trial"]))


def minutes(seconds):
    m, s = divmod(math.floor(abs(seconds) + 0.5), 60)
    return f"{m:02d}:{s:02d}"


def summarize(rows):
    return {
        "score": median(score(r).total for r in rows),
        "draft": median(r["draft_s"] for r in rows),
        "final": median(r["final_s"] for r in rows),
        "opens": int(sum(r["clean"] for r in rows)),
    }


def report(rows):
    groups = [[r for r in rows if r["skill"] == k] for k in SKILLS]
    a, b = map(summarize, groups)
    diff = a["score"] - b["score"]
    speed = a["final"] - b["final"]
    accuracy_note = "정확도 중앙값은 같았다."
    timing_note = "최종 제출 시간의 중앙값은 같았다."
    if diff:
        accuracy_note = f"정확도 중앙값은 **{SKILLS[int(diff < 0)]} 쪽이 {abs(diff):.2f}점** 높았다."
    if speed:
        m, sec = divmod(math.floor(abs(speed) + 0.5), 60)
        timing_note = f"자체 검수까지 마친 시간은 **{SKILLS[int(speed > 0)]} 쪽이 {m}분 {sec}초** 빨랐다."
    lines = [
        "# HTML 보고서 변환 벤치마크 결과",
        "",
        "측정 버전은 최초 커밋 `a1162cc`에 보존했습니다. 현재 생성기의 검증 범위는 [실험 방법](README.md)에서 확인할 수 있습니다.",
        "",
        f"같은 48장 문서를 각 스킬로 3회 변환했다. {accuracy_note} {timing_note}",
        "",
        "| 스킬 | 정확도 중앙값 / 100 | 최저–최고 | 복구 없이 열림 | 초안 중앙값 | 최종 중앙값 |",
        "|---|---:|---:|---:|---:|---:|",
    ]
    for skill, group in zip(SKILLS, groups):
        s = summarize(group)
        values = [score(r).total for r in group]
        lines.append(f"| {skill} | {s['score']:.2f} | {min(values):.2f}–{max(values):.2f} | "
                     f"{s['opens']} / {len(group)} | {minutes(s['draft'])} | {minutes(s['final'])} |")
    lines.extend([
        "",
        "## 최종 제출본 6개",
        "",
        "| 스킬 | 회차 | 시각 / 40 | 내용 / 30 | 편집 / 20 | 무결성 / 10 | 총점 | 초안 | 최종 | 본문 소실 / 부분 누락 |",
        "|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|",
    ])
    for r in rows:
        s = score(r)
        lines.append(f"| {r['skill']} | {r['trial']} | {s.visual:.2f} | {s.content:.2f} | "
                     f"{s.editing:.2f} | {s.integrity:.2f} | **{s.total:.2f}** | "
                     f"{minutes(r['draft_s'])} | {minutes(r['final_s'])} | "
                     f"{r['body_loss']} / {r['partial_loss']} |")
    lines.extend([
        "",
        "시간은 분과 초로 표시했다. 본문 손실은 해당 파일에서 관찰한 슬라이드 수다. 총점은 반올림 전에 계산한다.",
        "",
        "## 동일한 6회 실행을 다른 기준으로 본 결과",
        "",
        "| 3회 중앙값 | html-to-pptx | pptx-skill |",
        "|---|---:|---:|",
    ])
    for label, key in (
        ("첫 초안의 종합 점수 / 100", "draft_total"),
        ("HTML에서 명시한 표·차트·목록만 편집성에 반영 / 100", "html_total"),
        ("편집 화면으로 시각 점수만 교체 / 100", "editor_total"),
        ("LibreOffice에서 열고 출력 / 100", "preview_total"),
        ("문제 발생 위치를 양쪽에서 제외한 39장의 시각 점수 / 40", "visual_common"),
    ):
        x, y = [median(r[key] for r in g) for g in groups]
        lines.append(f"| {label} | {x:.2f} | {y:.2f} |")
    wins = [sum(r["visual_wins"] for r in g) for g in groups]
    lines.extend([
        "",
        f"같은 회차끼리 비교한 {sum(wins)}쌍 중 시각 점수가 더 높은 장은 html-to-pptx {wins[0]}장, pptx-skill {wins[1]}장이다. "
        "복구로 생긴 큰 손실이 전체 평가에 영향을 미쳤다.",
        "",
        "평가에 쓴 문서는 html-to-pptx 개발에도 사용됐다. 새 문서에 대한 성능이나 장기 성공률을 추정하기에는 표본이 작다.",
        "",
        "[실험 조건과 한계](README.md) · [집계 입력](observations.csv) · [계산 코드](score.py)",
    ])
    return "\n".join(lines) + "\n"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--check", action="store_true", help="Verify the checked-in report")
    args = parser.parse_args()
    text = report(load())
    if args.check:
        if (BASE / "RESULTS.md").read_text(encoding="utf-8") != text:
            raise SystemExit("Report differs from the recorded observations")
        print("OK: six observations in three pairs and the generated report agree.")
    else:
        print(text, end="")


if __name__ == "__main__":
    main()
