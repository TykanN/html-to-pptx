# 실행 방법

`S`는 현재 사용하는 `SKILL.md`가 있는 폴더의 절대 경로다. 프로젝트에 `npx skills add`로 설치했다면 아래 기본 경로를 쓴다. 저장소를 복제했다면 `S="$PWD/skills/html-to-pptx"`를 쓰고, 그 밖의 경우에는 실제 설치 경로를 지정한다.

```bash
S="$PWD/.agents/skills/html-to-pptx"
D="$S/scripts/deck.py"
R="${XDG_DATA_HOME:-$HOME/.local/share}/html-to-pptx"
if [ -z "${HTML_PPTX_RUNTIME:-}" ] && [ -x "$R/python/bin/python3" ]; then
  export HTML_PPTX_RUNTIME="$R"
fi
python3 "$D" doctor
```

별도 설정이 없으면 현재 Python 인터프리터와 `PATH`의 Node.js를 사용한다. `doctor` 출력에는 로컬 경로가 포함될 수 있다. 작업 결과는 스킬 폴더 밖에 보관하고 원본을 보존한다.

### 의존성 준비

변환에는 Python 3.10 이상, Node.js 20 이상과 npm이 필요하다. [Skills CLI를 통한 설치](https://github.com/TykanN/html-to-pptx#for-ai-agents)에는 Node.js 22.20.0 이상을 사용한다. 위 환경 검사를 통과하면 이 절차를 생략한다. 이미 준비한 실행 환경이 있다면 아래 설정을 먼저 확인한다.

처음 설치할 때는 스킬 폴더를 수정하지 않도록 사용자 전용 경로에서 의존성을 준비한다. macOS와 Linux에서 다음 명령을 사용한다.

```bash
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
python3 "$D" doctor
```

설치가 끝나면 [설치 가이드의 3단계](https://github.com/TykanN/html-to-pptx#for-ai-agents)에 따라 `tests/sample.html`을 변환하고 `audit.json`을 확인한다.

### 이미 준비된 환경 사용

| 설정 | 용도 |
|---|---|
| `RUNTIME_PYTHON` | 가상 환경의 Python 실행 파일 |
| `RUNTIME_NODE`, `RUNTIME_NODE_MODULES` | Node.js 실행 파일과 기존 `node_modules` 폴더 |
| `PLAYWRIGHT_BROWSERS_PATH`, `PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH` | Playwright 브라우저 저장 위치 또는 직접 지정한 Chromium 실행 파일 |
| `HTML_PPTX_RUNTIME` | `python/bin/python3`, `node/bin/node`, `node/node_modules`를 갖춘 공용 도구 폴더를 명시적으로 지정하는 경우 |
| `PDFINFO`, `PDFTOPPM`, `SOFFICE` | PDF 비교용 Poppler 또는 미리보기용 LibreOffice의 실행 파일 |

설치된 앱과 시스템 글꼴은 임의로 바꾸지 않는다. 미리보기와 스키마 검사는 선택 사항이다. 실제 앱에서 확인하지 못한 내용은 [검수 절차](review.md)에 따라 구분해 기록한다.

## 기준 화면 측정

HTML과 CSS에서 실제 슬라이드 선택자, 크기와 반응형 분기점을 찾는다. 아래 수치는 예시다. 인쇄용 고정 캔버스는 원래 크기로 측정한다. 반응형 페이지는 의도한 브라우저 크기에서 슬라이드 영역만 측정한다. 페이지 경계가 없는 웹페이지는 먼저 섹션, 차트, 표의 묶음과 제목을 기준으로 분할 계획을 정한다. 중간 행이나 문장을 자르지 않는다.

```bash
python3 "$D" capture "input/report.html" --base "input/previous.pptx" \
  --selector ".slide" --viewport 1280x720 --scale 2 --out work/source
```

- 기존 PPTX가 없으면 `--base`를 생략한다. `--tight`는 고정 인쇄물의 바깥 여백이 화면에 섞일 때만 사용한다. 슬라이드 안쪽 여백은 유지한다. 캡처와 실제 브라우저 기준 화면을 여러 장 대조한다.
- 파일이 서로 다른 폴더에 있으면 필요한 파일만 작업 사본의 HTML 폴더와 하위 폴더에 모은다. 같은 폴더 밖의 자원, 원격 주소, 임의 코드는 기본적으로 차단한다. 동적 문서는 필요한 코드와 자원을 검토하고 로컬 사본에서 `--local-scripts`를 사용한다. 비동기 렌더가 안정될 때까지 `--settle 1000`처럼 대기 시간을 지정하고 다시 측정해 결과를 확인한다. 숨겨진 페이지는 작업 사본에서 한 장씩 표시한다. 외부 데이터나 새 폰트가 필요할 때 기존 권한을 확인한다.
- 누락 이미지가 있으면 기본적으로 원본 PPTX의 `p:pic` 설명, 파일명, 관계, 해시를 추적한다. 서로 다른 후보가 있으면 `recovery.json`에서 검토한 뒤 `{"assets/logo.png":"ppt/media/image4.png"}` 형식의 파일을 `--asset-map mapping.json`으로 전달한다. 근거 없이 가장 비슷한 이미지를 쓰지 않는다.
- `input.json`에는 원본 경로와 조건, `source.json`에는 HTML과 PPTX의 해시, 읽은 리소스, 슬라이드별 DOM 정보, 실제 렌더 크기, 브라우저 버전, 기준 PNG의 해시가 있다. `reference/`와 `art/`는 분리된다. `plan.json`은 초안이다. `capture`가 종료 코드 2를 돌려주면 `unresolved` 목록을 읽고 해결한다. 누락 파일, 오류, 숨겨진 슬라이드, 뒤늦은 글꼴 변경은 측정부터 다시 한다.

## 네이티브 초안

`plan.json`을 작업 사본으로 복사하거나 별도 스크립트로 `mapped.json`을 만든다. 원본 순서, 오브젝트 순서, 신규·삭제 페이지, 보존할 요소와 별도 매핑 사유를 기록한다. 페이지 제목과 원시값을 임의로 바꾸지 않는다. 자세한 키는 [오브젝트 매핑](native.md)에 있다.

- 기존 PPTX 갱신 시 `baseMap`은 **새 HTML 순서**로 적은 이전 페이지 번호 목록이다. 예를 들어 `[3,null,1]`은 3장을 새 1장으로 옮기고 2장을 추가하며 1장을 새 3장으로 옮긴다. 이전 2장을 제외하는 근거를 확인한다. 같은 페이지를 두 번 연결하지 않는다. 자산만 제공한 PPTX라면 `assetsOnly: true`로 지정하고 `baseMap`은 비워 둔다.
- 기본 작성기는 기존 프레젠테이션을 가져와 매핑한 슬라이드의 본문 개체를 재구성한다. 기존 메모, 슬라이드 링크, 애니메이션, 검토 의견, 접근성 정보, 사용자 지정 마스터를 자동 보존한다고 가정하지 않는다. 사용자에게 필요한 기존 전용 요소가 있으면 읽어 내어 프로젝트용 작성기에 반영하고 결과에서 다시 확인한다. 연결된 차트나 매크로가 있는 특수 문서는 손실 여부를 검토한다.
- 어려운 도표는 `source.json`의 원자료를 읽는 별도 변환 코드를 작성한다. 필요하면 작업 폴더에 작성기를 복사해 확장한다. 공용 스킬에 특정 슬라이드 번호, 회사명, 실제 데이터, 파일 경로를 새기지 않는다.

```bash
python3 "$D" build work/source --plan work/mapped.json --out work/build-01
python3 "$D" audit work/build-01/draft.pptx --job work/source \
  --plan work/build-01/plan.json --json work/native-01.json
```

초안의 `unresolved`가 비어 있고 수정할 필요도 없다면 `build`의 `--plan`을 생략한다. `build`는 작업 폴더의 `draft.pptx`를 만들고 구조 검사를 자동 수행한다. `stage.pptx`는 작성 중의 중간 파일이다. 결과는 `audit.json`에서 확인한다. `audit` 단독 실행은 외부 생성 파일이나 다음 수정본을 검사할 때 유용하다. 기준이나 계획이 없으면 그 범위의 누락까지 증명할 수 없다. 통과 후 [실제 앱 검수](review.md)로 이어 간다.

## 도구 자체 확인

```bash
python3 "$S/tests/regression.py" --out work/self-test
```

포함된 가상 데이터로 병합 표, 한글, 기호·번호 목록, 기존 슬라이드 재배치와 추가·삭제, 11가지 차트 설정, 내장 워크북, 일부러 손상한 패키지, 누락 이미지, HTML 캡처 재사용 차단을 점검한다. 이 테스트에서 생성하는 차트 파일은 구조 검사 전용이다. 실제 앱 검증을 대신하지 않는다.

