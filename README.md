# HTML to PPTX

HTML 보고서를 편집 가능한 PowerPoint로 만들고, 기존 프레젠테이션에 변경분을 반영하는 범용 에이전트 스킬입니다. 브라우저 화면과 PowerPoint 출력을 대조해 누락이나 복구 오류를 추적합니다. 독립 CLI로도 실행할 수 있습니다.

[에이전트용 설치 가이드](#for-ai-agents) · [skills.sh](https://skills.sh/tykann/html-to-pptx/html-to-pptx) · [스킬 지침](skills/html-to-pptx/SKILL.md) · [벤치마크](benchmarks/RESULTS.md) · [데이터 보호](PRIVACY.md)

## 빠른 설치

**에이전트에게 맡기려면** 아래 요청을 복사해 주세요. 저장소를 미리 복제할 필요가 없습니다.

> https://github.com/TykanN/html-to-pptx#for-ai-agents
>
> 위 가이드에 따라 현재 프로젝트에 html-to-pptx를 설치해 줘. 변환 환경까지 준비하고 예제 3장이 정상적으로 만들어지는지 확인해 줘.

**터미널에서 직접 설치하려면** 프로젝트 루트에서 아래 명령을 실행하고 사용할 에이전트를 선택하세요.

```sh
npx skills add TykanN/html-to-pptx --skill html-to-pptx --project
```

이 명령은 스킬과 스크립트를 설치합니다. 첫 변환 전에는 아래 **2단계와 3단계**까지 진행하세요. [skills.sh 상세 페이지](https://skills.sh/tykann/html-to-pptx/html-to-pptx)에서도 설치 명령과 스킬 내용을 확인할 수 있습니다.

## For AI agents

설치 요청을 받으면 현재 프로젝트에서 아래 세 단계를 수행하세요. GitHub 페이지를 읽기 어려우면 [README 원문](https://raw.githubusercontent.com/TykanN/html-to-pptx/main/README.md)을 사용하세요.

### 1. 프로젝트에 스킬 설치

- 아래 명령은 macOS와 Linux 셸 기준입니다. Git, Python 3.10 이상, npm을 준비하세요. [Skills CLI](https://github.com/vercel-labs/skills/blob/main/package.json)는 Node.js 22.20.0 이상을 요구합니다. 저장소를 직접 복제해 변환기만 쓸 때는 Node.js 20 이상이면 됩니다.
- 대상 프로젝트 루트에서 실행하세요. 기존 설치가 있다면 `npx --yes skills list --json`으로 경로와 출처를 확인하고, 동일한 설치는 재사용하세요. 다른 출처나 수정된 사본을 덮어쓰지 마세요.
- `universal`은 프로젝트의 공용 스킬 폴더를 사용합니다. 전용 경로가 필요한 에이전트라면 [지원 목록](https://github.com/vercel-labs/skills/blob/main/docs/agents.md)에서 해당 ID를 확인하고 `--agent universal` 뒤에 추가하세요. 사용자가 모든 프로젝트에서 쓰겠다고 요청한 경우에만 `--project`를 `--global`로 바꾸세요.

```sh
npx --yes skills add TykanN/html-to-pptx --skill html-to-pptx --project --agent universal --yes
S="$PWD/.agents/skills/html-to-pptx"
```

`S`는 설치된 `SKILL.md`가 있는 폴더입니다. 직접 설치했거나 위치가 다르면 `npx --yes skills list --json` 또는 `npx --yes skills list -g --json`에서 `html-to-pptx`의 `path`를 찾아 `S`로 지정하세요. 설치한 `SKILL.md`와 `references/runbook.md`를 읽고 진행하세요.

### 2. 변환 환경 준비

설치와 검증은 같은 셸에서 진행하세요. 기존 환경에서 `python3 "$S/scripts/deck.py" doctor`가 통과하면 3단계로 이동하세요. 아래 명령은 `skills-lock.json`이 추적하는 스킬 폴더 밖에 의존성을 설치합니다.

```sh
S="${S:-$PWD/.agents/skills/html-to-pptx}"
export HTML_PPTX_RUNTIME="${XDG_DATA_HOME:-$HOME/.local/share}/html-to-pptx"
(
  set -eu
  R="$HTML_PPTX_RUNTIME"
  test -f "$S/SKILL.md"
  python3 -m venv "$R/python"
  "$R/python/bin/python3" -m pip install -r "$S/scripts/requirements.txt"
  mkdir -p "$R/node"
  cp "$S/scripts/package.json" "$S/scripts/package-lock.json" "$R/node/"
  npm ci --prefix "$R/node" --ignore-scripts --no-audit --no-fund
  "$R/node/node_modules/.bin/playwright" install chromium --only-shell
)
```

이 단계는 전용 가상 환경에 [Python 패키지](skills/html-to-pptx/scripts/requirements.txt)를 설치하고, [잠금 파일](skills/html-to-pptx/scripts/package-lock.json)에 맞춰 Playwright와 Chromium을 준비합니다. 이미 준비된 도구를 연결하거나 다른 위치를 사용한다면 [실행 환경 설정](skills/html-to-pptx/references/runbook.md)을 참고하세요.

### 3. 설치 검증

스킬에 포함된 [합성 예제](skills/html-to-pptx/tests/sample.html)를 새 임시 폴더에서 변환하세요.

```sh
(
  set -eu
  D="$S/scripts/deck.py"
  python3 "$D" doctor
  work="$(mktemp -d)"
  printf '검증 폴더  %s\n' "$work"
  python3 "$D" capture "$S/tests/sample.html" \
    --selector .slide --viewport 980x620 --out "$work/source"
  python3 "$D" build "$work/source" --out "$work/build"
)
```

출력된 검증 폴더의 `build/draft.pptx`가 생성되고 `build/audit.json`의 `ok`가 `true`인지 확인하세요. `totals`에는 슬라이드 3장, 표 1개, 차트 1개, 내장 통합문서 1개, 글머리 기호·번호 문단 5개, 그림자 0개가 있어야 합니다.

사용자에게 설치 위치, 검증 결과와 남은 오류를 알려 주세요. 이 테스트는 파일 구조와 데이터를 확인합니다. 실제 PowerPoint 화면과 복구 여부는 [데스크톱 앱 검수 절차](skills/html-to-pptx/references/review.md)에 따라 따로 확인합니다.

## 설치 후 사용

새 셸에서는 아래 두 경로를 다시 지정하세요. 프로젝트 기본 설치 경로와 다른 경우 `S`를 실제 경로로 바꿉니다.

```sh
S="$PWD/.agents/skills/html-to-pptx"
export HTML_PPTX_RUNTIME="${XDG_DATA_HOME:-$HOME/.local/share}/html-to-pptx"
python3 "$S/scripts/deck.py" doctor
```

에이전트가 새 스킬을 발견하지 못하면 새 세션을 열거나 설치된 `SKILL.md`를 직접 읽도록 요청하세요.

> html-to-pptx로 첨부 HTML의 변경분을 기존 PowerPoint에 반영해 주세요. 표·차트·글머리 기호는 직접 편집할 수 있게 만들고 그림자는 제거해 주세요. 실제 PowerPoint에서 전체 슬라이드를 비교한 뒤 수정본과 검수 결과를 주세요.

### 에이전트 없이 CLI로 사용하기

```sh
git clone https://github.com/TykanN/html-to-pptx.git
cd html-to-pptx
S="$PWD/skills/html-to-pptx"
```

이미 복제했다면 저장소 루트에서 `S`만 설정하세요. 위의 2단계와 3단계를 그대로 실행한 후 [실행 방법](skills/html-to-pptx/references/runbook.md)에 따라 실제 HTML과 기존 PPTX를 지정합니다.

## 어떤 결과를 만드는가

- 본문과 제목을 텍스트 개체로 만들고 글꼴, 자간, 행 경계와 위치를 맞춥니다.
- 표는 병합 가능한 PowerPoint 표로, 차트는 내장 Excel 통합문서와 연결한 차트로, 목록은 글머리 기호 또는 자동 번호 문단으로 만듭니다.
- 원본 사진과 삽화는 별도 자산으로 유지합니다. 기본 설정은 선·도형·마스터·테마·내장 문서의 그림자를 제거합니다.
- 기존 PPTX는 보존합니다. HTML의 추가·삭제·이동을 확인한 다음 새 파일을 작성합니다.
- 구조 검사, 실제 앱에서의 열기와 화면 비교, 동일 입력 재현을 각각 확인합니다.

`capture`가 종료 코드 2를 반환하면 `source/plan.json`의 `unresolved`를 확인합니다. CSS로 그린 차트나 복합 도표는 [개체 매핑](skills/html-to-pptx/references/native.md)이 추가로 필요할 수 있습니다. PDF 비교에는 Poppler의 `pdfinfo`와 `pdftoppm`을, 선택 사항인 스키마 검사에는 .NET 10과 Open XML SDK를 사용합니다.

## 벤치마크와 테스트

[48장 보고서의 6회 측정 결과](benchmarks/RESULTS.md)와 [실험 설계·한계](benchmarks/README.md)를 함께 제공합니다. 과거 실험은 최초 커밋 `a1162cc`에서 보존한 버전으로 측정했습니다. 익명화한 회차별 수치로 당시 점수를 재계산할 수 있습니다. 아래 명령은 저장소 루트에서 실행합니다.

| 명령 | 검사 범위 |
|---|---|
| `make check` | Python 표준 라이브러리와 Git으로 점수·문서·저장소 검사 및 단위 테스트 |
| `make staged` | 다음 커밋에 들어갈 Git 인덱스 전체 점검 |
| `make doctor` | 변환 런타임과 사용 가능한 도구 확인 |
| `make test` | 기본 검사와 합성 문서 회귀 테스트 |
| `make benchmark RUNS=3` | 합성 문서의 캡처·생성·구조 검사 소요 시간 측정 |

실제 보고서와 작업 기록은 저장소 밖에 보관합니다. 배포 전에는 [데이터 보호 지침](PRIVACY.md)을 확인하세요.
