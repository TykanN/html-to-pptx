# HTML to PPTX

HTML 보고서를 편집 가능한 PowerPoint로 만들고, 기존 프레젠테이션에 HTML 변경분을 반영하는 Codex 스킬입니다. 슬라이드별로 브라우저 화면과 PowerPoint 출력을 대조하고, 누락된 내용이나 복구 오류를 추적합니다.

[스킬 지침](skills/html-to-pptx/SKILL.md) · [실행 방법](skills/html-to-pptx/references/runbook.md) · [벤치마크 결과](benchmarks/RESULTS.md) · [데이터 보호](PRIVACY.md)

## 어떤 결과를 만드는가

- 본문과 제목을 텍스트 개체로 만들고 글꼴, 자간, 행 경계와 위치를 맞춥니다.
- 표는 병합 가능한 PowerPoint 표로, 차트는 내장 Excel 통합문서와 연결한 차트로, 목록은 글머리 기호 또는 자동 번호 문단으로 만듭니다.
- 원본 사진과 삽화는 별도 자산으로 유지합니다. 기본 설정은 선·도형·마스터·테마·내장 문서의 그림자를 제거합니다.
- 기존 PPTX는 보존합니다. HTML의 추가·삭제·이동을 확인한 다음 새 파일을 작성합니다.
- 구조 검사, 실제 앱에서의 열기와 화면 비교, 동일 입력 재현을 각각 확인합니다.

## 설치

이 저장소를 복제하고 루트에서 아래 명령을 실행합니다. 이미 설치한 스킬이 있으면 그대로 두고 차이를 먼저 확인합니다.

```sh
dest="${CODEX_HOME:-$HOME/.codex}/skills/html-to-pptx"
if [ -e "$dest" ] || [ -L "$dest" ]; then
  diff -qr skills/html-to-pptx "$dest"
else
  mkdir -p "$(dirname "$dest")" && cp -R skills/html-to-pptx "$dest"
fi
python3 "$dest/scripts/deck.py" doctor
```

새 Codex 세션에서 HTML을 첨부하고 필요한 경우 기존 PPTX도 함께 넣습니다.

> $html-to-pptx 로 첨부 HTML의 변경분을 기존 PowerPoint에 반영해 주세요. 표·차트·글머리 기호를 직접 편집할 수 있게 만들고 그림자는 제거해 주세요. 실제 PowerPoint에서 전체 슬라이드를 비교한 뒤 수정본과 검수 결과를 주세요.

### 실행 환경

- Python 3.10 이상과 `lxml`, `openpyxl`, `Pillow`, `XlsxWriter`, `numpy`가 필요합니다.
- 변환에는 Node.js의 `@oai/artifact-tool`, `playwright`와 로컬 Chromium이 필요합니다. 기본 탐색 위치는 Codex 런타임입니다. `@oai/artifact-tool`이 제공되는 환경에서 실행하세요. 패키지와 앱은 이 저장소에 포함하지 않습니다.
- PDF 비교는 Poppler의 `pdfinfo`와 `pdftoppm`을 사용합니다. 선택 사항인 스키마 검사에는 .NET 10과 Open XML SDK가 필요합니다. 실제 열기·복구·내보내기 확인에는 데스크톱 Microsoft PowerPoint가 필요합니다.
- 다른 환경의 실행 경로와 로컬 스크립트 허용 조건은 [실행 방법](skills/html-to-pptx/references/runbook.md)에 정리했습니다. `doctor` 결과에는 로컬 경로가 들어갈 수 있습니다.

## 예제로 확인하기

세 장짜리 [합성 HTML](skills/html-to-pptx/tests/sample.html)을 변환합니다. 아래 명령은 설치하지 않고도 저장소 루트에서 실행할 수 있습니다.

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

[48장 보고서의 6회 측정 결과](benchmarks/RESULTS.md)와 [실험 설계·한계](benchmarks/README.md)를 함께 제공합니다. 과거 실험은 익명화한 회차별 수치로 점수를 재계산할 수 있습니다. 새 환경에서는 합성 문서로 변환 기능과 속도를 점검할 수 있습니다.

| 명령 | 검사 범위 |
|---|---|
| `make check` | Python 표준 라이브러리와 Git으로 점수·문서·저장소 검사 및 단위 테스트 |
| `make staged` | 다음 커밋에 들어갈 Git 인덱스 전체 점검 |
| `make doctor` | 변환 런타임과 사용 가능한 도구 확인 |
| `make test` | 기본 검사와 합성 문서 회귀 테스트 |
| `make benchmark RUNS=3` | 합성 문서의 캡처·생성·구조 검사 소요 시간 측정 |

실제 보고서와 작업 기록은 저장소 밖에 보관합니다. 배포 전에는 [데이터 보호 지침](PRIVACY.md)을 확인하세요.
