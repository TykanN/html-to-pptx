# 실제 앱 검수

## 편집 가능성과 구조

`draft.pptx`의 구조를 HTML 및 최종 계획과 대조한다. `audit.json`에 오류가 있으면 원인을 고친다. 자동 검사는 구조 손상, 중복 식별자, 깨진 관계, 그림자, 글머리 기호 오류, 일부 PowerPoint 복구 위험, 표 셀과 병합, 차트 계열과 내장 데이터, 계획의 텍스트와 이미지를 검사한다. 모든 렌더링 오류나 모든 HTML 의미를 자동 판정할 수는 없다. 원본 시각 요소의 누락·중복·그룹화와 데이터 편집 동작도 확인한다.

.NET 10과 Open XML SDK 3.5.1 패키지를 사용할 수 있으면 `scripts/schema`의 검사 프로젝트를 작업 폴더에 복사한다. 빌드 결과를 스킬 폴더에 남기지 않는다. 일반적인 로컬 실행은 아래와 같다. SDK 패키지가 없으면 기존 환경에서 가능한 검사 범위를 기록한다.

```bash
cp -R "$S/scripts/schema" work/schema-check
dotnet run --project work/schema-check -- work/build-01/draft.pptx work/schema-01.json workbooks
```

내용이 많은 장부터 작은 영역을 확대해 확인한다. 임시 렌더가 필요할 때만 `python3 "$S/scripts/preflight.py" work/build-01/draft.pptx --out work/preview`를 사용한다. 로컬 글꼴은 `--font "/path/font.ttf"`를 반복해 지정한다. LibreOffice는 사전 점검 용도다.

## PowerPoint에서 내보내기

1. 실제 검수 대상 파일의 SHA-256을 기록한다. 사본을 읽기 전용으로 연다. 데스크톱 앱과 해당 환경에서 허용된 조작 수단을 사용한다. 다른 프레젠테이션을 닫거나 기존 파일을 덮어쓰지 않는다. 보안 설정을 바꾸거나 외부 연결, 매크로를 활성화하지 않는다.
2. 열린 문서의 이름, 복구 메시지, 앱 버전, 글꼴 대체, 실제 슬라이드 수와 순서를 확인한다. 복구가 발생하면 해당 렌더를 문제 진단용으로만 보관한다. 깨진 원본에서 차트 구조와 관계를 고치고 새 파일을 만든다. 첫 장이 정상이어도 중간과 마지막을 포함한 모든 장을 검사한다.
3. 원본을 저장하지 않는 별도 사본에서 표 셀 선택, 차트의 데이터 편집, 글머리 기호와 들여쓰기 기능을 점검한다. 실제로 조작하지 않은 항목은 구조 확인으로만 보고한다.
4. 해당 파일 전체를 슬라이드만 있는 PDF 또는 페이지 번호가 들어간 PNG로 내보낸다. 노트나 유인물 형식을 피한다. 인쇄 PDF에 여백이 있으면 슬라이드의 경계를 확인한다. 각 페이지 내용의 최외곽 픽셀을 기준으로 자르면 원래 여백과 배치 차이가 사라지므로 금한다. PDF의 `CropBox`를 우선 사용한다. 동일한 흰 여백만 `--crop L,T,R,B`로 제거할 수 있다. PDF는 포인트, PNG는 원본 픽셀 단위다. 이전 렌더에는 같은 설정이 적용된다. 이전본만 다르면 `--previous-crop`을 지정한다.
5. 파일명과 내보내기 원본이 맞는지 재확인한다. 앱이 없거나 내보내기가 막혔으면 얻은 실제 결과와 남은 범위를 분리해 보고한다. 승인받지 않은 설치, 라이선스 등록, 외부 업로드를 진행하지 않는다.

## 전체 비교와 승인

다음 명령의 `APP_VERSION`에는 실제로 확인한 환경과 버전을 넣는다. `clean`은 경고나 복구 없이 열린 경우에만 쓴다. PowerPoint 이외의 렌더는 `--renderer other`로 구분한다.

```bash
python3 "$D" compare work/source --deck work/build-01/draft.pptx \
  --plan work/build-01/plan.json --actual work/export/slides.pdf \
  --renderer powerpoint --version "$APP_VERSION" --open-result clean \
  --out work/review-01
```

같은 순서의 이전 렌더가 있으면 `--previous work/export/previous.pdf`를 추가한다. 장수가 다르거나 순서가 바뀌었으면 `--previous-map work/build-01/plan.json`으로 검토한 `baseMap`을 전달한다. 별도 JSON 배열 `[1,null,2,3]`도 가능하다. 새 장에는 이전 렌더를 넣지 않고 누락된 이전 페이지 번호는 `evidence.json`의 `previous.excluded`에 기록한다. `--focus focus.json`은 `{"2":[40,180,450,140]}`처럼 1부터 시작하는 페이지별 집중 영역을 CSS px로 지정한다.

`compare.html`은 네트워크 없이 열리는 전체 비교 파일이다. HTML과 PowerPoint를 좌우로 맞춘 뒤 겹치기·차이·부분 확대를 사용한다. 시각 검수를 수행하는 에이전트는 저장된 `reference/`와 `actual/` PNG를 직접 나란히 확인해도 된다. `evidence.json`의 수치는 확인 순서를 정하는 데 쓴다. `over28Pct`는 흰 배경 위 RGB 색상 중 한 채널이라도 28보다 많이 달라진 픽셀의 백분율이다. 이는 허용 오차 기준이 아니다.

- 모든 장에서 제목·각주, 줄 수, 글자 밀림과 잘림, 경계선, 수치와 단위, 표의 행·열, 차트 시작점과 끝, 데이터 레이블과 강조선 충돌, 배경·사진 잘림을 확인한다. 글자가 가장 작은 표, 다중 차트와 버블은 원본 배율 이상으로 본다.
- 글꼴 차이와 의도한 그림자 제거가 남아도 빈 장·누락·값 변형·겹침을 승인하지 않는다. 실질적인 차이가 있으면 `fix`를 기록하고 작성기로 돌아가 교정한다. 렌더 이미지나 차이 결과를 직접 편집하지 않는다.
- `decisions.json`의 `pages`를 한 장씩 채운다. 실제 픽셀이 같고 검사 주의점도 없을 때만 `status`를 `match`로 둔다. 눈으로 대조해 의도한 차이나 렌더러에 따른 잔여 차이를 수용한 경우 `accepted`와 그 장의 구체적인 `note`를 기록한다. 검토 전은 `pending`이다. 이전 기록을 재사용할 때는 양쪽 렌더와 생성 파일의 전체 해시가 모두 일치하는지 확인한다.
- 내보낸 앱과 원본 PPTX 해시를 직접 대조한 후에만 `confirmedExport`를 `true`로 설정한다. 구조 경고와 앱 표시를 해소하고 `confirmedWarnings`를 `true`로 설정한다. PDF의 제작 앱 정보, PNG 폴더와 사용자의 진술만으로 검토를 자동 완료하지 않는다.

```bash
python3 "$D" verify work/review-01
```

구조 검사, 입력·출력·렌더 해시, 검토 기록을 다시 검사한다. 오류, 복구, 빈 장, 다른 렌더러, 미검토 항목이 있으면 승인을 보류한다. `verified.json`이 있더라도 파일을 변경하면 다시 내보내고 대조한다. 사전 확인만 한 자료에는 정확한 렌더러를 표시한다.

## 글자 위치 교정

`calibrate`는 기준 화면과 같은 크기로 맞춘 실제 렌더에서 글자의 명암 패턴을 대조한다. 긴 문장, 바뀐 내용, 도형에 붙은 텍스트와 장식이 섞인 영역은 신뢰하기 어려울 수 있다. 결과를 먼저 검토한다.

```bash
python3 "$D" calibrate work/review-01 --out work/fit-01 --apply
python3 "$D" build work/source --plan work/fit-01/candidate.json --out work/build-02
```

`offsets.json`의 `dx`, `dy`는 CSS px로 표시한 이동 제안이다. `--apply`를 쓰면 일치도가 충분한 독립 글상자와 표 셀 여백에만 보정한 사본을 만든다. 원본 범위를 넘어가는 이동은 제외한다. 같은 앱에서 다시 내보내고 교정 전후를 대조한다. 겹침, 잘림이나 기존 정렬을 해친 이동은 되돌린다. 미리보기에서 계산한 보정값이 실제 PowerPoint에서도 유효하다고 가정하지 않는다. 원래 자료에 맞는 차트 축, 레이블과 표의 정확한 데이터는 별도로 확인한다.

## 재현 기록

공용 작성기를 쓴 프로젝트는 마지막 검수 기록과 함께 다음 명령을 사용한다. 실제 PowerPoint 검수가 없으면 `--review`를 생략해 구조 확인 단계로만 기록한다.

```bash
python3 "$D" record work/source --build work/build-01 --review work/review-01 --out work/recipe
python3 "$D" replay work/recipe --html "input/report.html" --base "input/previous.pptx" --out work/reproduction
```

기존 PPTX가 없는 작업은 `--base`를 생략한다. 기록에는 최종 개체 계획과 자료의 원문, 색상·좌표, 입력 해시와 조건, 경우에 따라 별도 추출한 그림이 포함된다. 프로젝트 자료로만 취급한다. 작업 디렉터리를 지우기 전에 원본과 모든 자산, 필요한 글꼴 정보와 해당 스킬 버전을 따로 보관한다. 동적 자료는 재실행 전 코드를 검토한 뒤 `--local-scripts`를 지정한다.

`replay`는 새로 측정한 DOM, 화면 및 자산이 기준과 일치할 때만 최종 계획을 읽어 다시 생성한다. `reproduced.pptx`는 기준 파일과 전체 해시가 같을 때만 생성한다. `reproduction.json`을 확인한다. 일치하는 파일의 재현은 이번에 앱을 다시 열었다는 뜻이 아니다. 원본이 바뀌면 이전 계획을 참고하되 `capture`부터 새로 진행한다.

### 전용 작성기를 사용한 경우


검증된 파일과 다시 생성한 결과가 같은지를 검사하려면 검증본의 변동 식별자와 ZIP 타임스탬프를 기준 파일로 남길 수 있다. 같은 입력과 작업 코드로 별도 디렉터리에서 다시 생성한 후보에만 사용한다.

```bash
python3 "$S/scripts/stabilize.py" pin work/build-01/draft.pptx work/approved.json
python3 "$S/scripts/stabilize.py" check work/build-02/draft.pptx work/approved.json \
  --out work/reproduced.pptx
```

원본·관련 자산·글꼴·도구 버전·측정 조건·매핑 코드·검토 기록과 기준 해시를 프로젝트 안에 보관한다. 도구는 바뀔 수 있는 일부 ID와 시간 정보만 이전 값으로 맞춘 뒤 파일 전체의 SHA-256이 일치해야 결과 파일을 만든다. 달라진 숫자, 그림, 연결 대상, 문자, 스타일에 과거 검증을 부여하지 않는다. 압축 라이브러리나 앱 버전이 바뀌어 실패할 수도 있다. 실패하면 새 입력의 기준과 실제 렌더를 다시 대조한다.

