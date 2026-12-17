# HTML to PPTX

HTML 보고서를 편집 가능한 PowerPoint로 만들고, 기존 프레젠테이션에 변경분을 반영하는 범용 에이전트 스킬입니다. 에이전트 없이도 같은 기능을 CLI로 실행할 수 있습니다. 슬라이드별로 브라우저 화면과 PowerPoint 출력을 대조하고, 누락된 내용이나 복구 오류를 추적합니다.

[스킬 지침](skills/html-to-pptx/SKILL.md) · [실행 방법](skills/html-to-pptx/references/runbook.md) · [벤치마크 결과](benchmarks/RESULTS.md) · [데이터 보호](PRIVACY.md)

## 어떤 결과를 만드는가

- 본문과 제목을 텍스트 개체로 만들고 글꼴, 자간, 행 경계와 위치를 맞춥니다.
- 표는 병합 가능한 PowerPoint 표로, 차트는 내장 Excel 통합문서와 연결한 차트로, 목록은 글머리 기호 또는 자동 번호 문단으로 만듭니다.
- 원본 사진과 삽화는 별도 자산으로 유지합니다. 기본 설정은 선·도형·마스터·테마·내장 문서의 그림자를 제거합니다.
- 기존 PPTX는 보존합니다. HTML의 추가·삭제·이동을 확인한 다음 새 파일을 작성합니다.
- 구조 검사, 실제 앱에서의 열기와 화면 비교, 동일 입력 재현을 각각 확인합니다.

## 시작하기

[`skills/html-to-pptx`](skills/html-to-pptx) 폴더에 스킬과 실행 코드가 모두 들어 있습니다. 에이전트에 폴더를 등록하거나 터미널에서 CLI를 바로 실행할 수 있습니다.

### 1. 실행 환경 준비

Python 3.10 이상과 Node.js 20 이상, npm을 준비합니다. 저장소 루트에서 아래 명령을 실행하면 가상 환경과 스킬 폴더에 필요한 공개 패키지를 설치합니다. 아래 명령은 macOS와 Linux 셸 기준입니다.

```sh
S="$PWD/skills/html-to-pptx"
python3 -m venv .venv
. .venv/bin/activate
python -m pip install -r "$S/scripts/requirements.txt"
npm ci --prefix "$S/scripts" --ignore-scripts --no-audit --no-fund
"$S/scripts/node_modules/.bin/playwright" install chromium --only-shell
python "$S/scripts/deck.py" doctor
```

- Playwright와 Chromium으로 HTML을 측정하고, `python-pptx`와 DrawingML로 편집 가능한 슬라이드를 만듭니다. 차트의 Excel 데이터는 XlsxWriter로 작성합니다. [Python 의존성](skills/html-to-pptx/scripts/requirements.txt)과 [Node 의존성](skills/html-to-pptx/scripts/package.json)을 확인할 수 있습니다.
- 새 셸에서는 `. .venv/bin/activate`로 가상 환경을 다시 활성화합니다. 실행 환경을 따로 지정하려면 [설치 경로와 환경 변수](skills/html-to-pptx/references/runbook.md)를 참고하세요.
- PDF 비교에는 Poppler의 `pdfinfo`와 `pdftoppm`을 사용합니다. 선택 사항인 스키마 검사에는 .NET 10과 Open XML SDK가 필요합니다. 실제 앱의 복구·화면 확인에는 데스크톱 Microsoft PowerPoint가 필요합니다.

### 2. 에이전트에서 사용하기

`SKILL.md`를 읽을 수 있는 에이전트에 `skills/html-to-pptx` 폴더를 등록합니다. 전용 스킬 폴더에 복사하는 방식이라면 의존성을 설치하기 전에 폴더 전체를 복사하고, 위 명령에서 `S`를 복사한 위치로 지정합니다. 자동 등록을 지원하지 않는 도구에서는 [SKILL.md](skills/html-to-pptx/SKILL.md)를 직접 읽도록 요청하면 됩니다.

에이전트가 로컬 파일과 명령을 실행할 수 있어야 합니다. 터미널과 별도 환경에서 실행한다면 `RUNTIME_PYTHON`에 가상 환경의 Python 실행 경로를 지정하고 Node.js를 `PATH`에 추가합니다. 스킬 호출 문법은 사용하는 도구에 맞춥니다.

> html-to-pptx 스킬을 사용해 첨부한 HTML의 변경분을 기존 PowerPoint에 반영해 주세요. 표·차트·글머리 기호는 직접 편집할 수 있게 만들고 그림자는 제거해 주세요. 실제 PowerPoint에서 전체 슬라이드를 비교한 뒤 수정본과 검수 결과를 주세요.

## CLI로 예제 변환하기

세 장짜리 [합성 HTML](skills/html-to-pptx/tests/sample.html)을 변환합니다. 위에서 준비한 가상 환경을 활성화한 뒤 저장소 루트에서 실행합니다.

```sh
(
  set -eu
  skill="$PWD/skills/html-to-pptx"
  work="$(mktemp -d)"
  printf '작업 폴더  %s\n' "$work"
  python3 "$skill/scripts/deck.py" capture "$skill/tests/sample.html" \
    --selector .slide --viewport 980x620 --out "$work/source"
  python3 "$skill/scripts/deck.py" build "$work/source" --out "$work/build"
)
```

출력된 임시 폴더에서 `build/draft.pptx`와 구조 검사 결과 `build/audit.json`을 확인합니다. 실제 문서에서 `capture`가 종료 코드 2를 반환하면 `source/plan.json`의 `unresolved` 항목을 확인합니다. CSS로 그린 차트나 복합 도표는 데이터와 개체를 수동으로 대응시켜야 할 수 있습니다.

[개체 매핑](skills/html-to-pptx/references/native.md)과 [PowerPoint 검수·재현](skills/html-to-pptx/references/review.md)에 따라 실제 앱에서 열고 모든 장을 확인합니다. 파일 구조가 유효해도 글꼴이나 앱 버전에 따라 화면이 달라질 수 있습니다.

## 벤치마크와 테스트

[48장 보고서의 6회 측정 결과](benchmarks/RESULTS.md)와 [실험 설계·한계](benchmarks/README.md)를 함께 제공합니다. 과거 실험은 최초 커밋 `a1162cc`에서 보존한 버전으로 측정했습니다. 익명화한 회차별 수치로 당시 점수를 재계산할 수 있습니다. 새 환경에서는 합성 문서로 변환 기능과 속도를 점검할 수 있습니다.

| 명령 | 검사 범위 |
|---|---|
| `make check` | Python 표준 라이브러리와 Git으로 점수·문서·저장소 검사 및 단위 테스트 |
| `make staged` | 다음 커밋에 들어갈 Git 인덱스 전체 점검 |
| `make doctor` | 변환 런타임과 사용 가능한 도구 확인 |
| `make test` | 기본 검사와 합성 문서 회귀 테스트 |
| `make benchmark RUNS=3` | 합성 문서의 캡처·생성·구조 검사 소요 시간 측정 |

실제 보고서와 작업 기록은 저장소 밖에 보관합니다. 배포 전에는 [데이터 보호 지침](PRIVACY.md)을 확인하세요.
