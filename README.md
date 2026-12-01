# pptx-sb-auto-composer

JSON 화면 스펙과 PowerPoint 마스터 템플릿을 편집 가능한 화면설계서로 컴파일합니다. 표지 다음에 클릭 가능한 목차를 배치하고, 입력 순서대로 화면마다 와이어프레임과 컴포넌트·필드·이벤트 표를 한 장에 담습니다. Python 3.10 이상에서 동작하며 빌드에는 PowerPoint, API 키, 네트워크 연결이 필요하지 않습니다.

## 샘플 실행

저장소 루트에서 실행합니다. 아래 예시는 macOS·Linux용이며, Windows에서는 가상 환경을 `.venv\Scripts\activate`로 활성화합니다.

```sh
python -m venv .venv
. .venv/bin/activate
python -m pip install '.[test]'

python samples/make_master.py out/master.pptx
sbc build samples/spec.sample.json --template out/master.pptx -o out/screen-design.pptx --with-flow
pytest -q
```

[샘플 스펙](samples/spec.sample.json)은 고객의 문의 작성·조회(FO 3화면)와 상담원의 배정·답변 처리(BO 3화면)를 담고 있습니다. 위 명령으로 표지 1장, 목차 1장, 화면 6장이 생성됩니다. 결과를 바로 열어 볼 수 있습니다. [샘플 화면설계서 다운로드](samples/screen-design.pptx)

### 오프라인 설치

같은 OS·아키텍처와 Python 버전의 연결된 컴퓨터에서 한 번 `python -m pip wheel '.[test]' -w wheelhouse`를 실행합니다. 생성된 wheelhouse 폴더를 복사한 뒤 오프라인 환경에서 다음 명령을 실행합니다. 스키마는 패키지에 포함되어 있습니다.

```sh
python -m pip install --no-index --find-links wheelhouse 'pptx-sb-auto-composer[test]'
```

## CLI

```text
sbc build spec.json --template master.pptx -o out/screen-design.pptx [--with-flow]
```

- 입력은 UTF-8 JSON과 `.pptx`입니다. 출력 폴더는 필요한 경우 생성합니다.
- 기본 출력은 화면별 이벤트와 검증 규칙을 포함합니다. `--with-flow`를 주면 `flows`의 출발 화면에 트리거·도착 화면 ID를 적은 화살표가 추가됩니다. 슬라이드 쇼에서 목차 행이나 화살표를 클릭하면 해당 슬라이드가 열립니다.
- 목차가 여러 장이면 모든 목차 페이지를 포함해 슬라이드 번호를 계산합니다. 파일을 임시 위치에 저장하고 다시 열어 화면별 목차 항목, 표시 번호와 실제 링크 대상을 검증한 뒤 출력 파일을 교체합니다.
- 성공 시 출력 경로를 출력합니다. 경고는 표준 오류에 기록하고 계속합니다. 검증·입출력·배치 오류는 0이 아닌 종료 코드로 종료하며 기존 결과 파일을 보존합니다.

## 스펙 작성

기준은 [JSON Schema Draft 2020-12 스키마](docs/spec.schema.json)입니다. 루트에는 `project`, 한 개 이상의 항목이 있는 `screens`, `flows` 배열이 필요합니다. 편집기에서 검증하려면 스펙 파일 위치를 기준으로 `"$schema": "../docs/spec.schema.json"`을 지정할 수 있습니다.

| 항목 | 형식과 용도 |
| --- | --- |
| `project` | 필수 `name`이 표지 제목이 됩니다. 선택 문자열 `version`, `description`은 부제목에 표시합니다. |
| `screens[]` | 각 객체에 `id`, `name`, `type`, `description`, `layout`, `components`, `fields`, `events`, `notes`가 필요합니다. `id`는 문서 전체에서 고유하고 `type`은 `FO` 또는 `BO`입니다. 화면 ID와 이름은 목차 한 줄에 들어갈 길이로 작성합니다. |
| `layout` | 사용할 템플릿 레이아웃 이름입니다. 빈 문자열이면 자동 선택합니다. |
| `components[]` | 필수 `id`(화면 내 고유), `type`, `label`, `grid`와 선택 `description`을 지정합니다. 종류는 `button`, `input`, `list`, `table`, `popup`, `tabs`입니다. |
| `grid` | `col`과 `row`는 1부터 시작합니다. `span`은 너비(컬럼 수), 선택 `rowSpan`은 높이(행 수, 기본 1)입니다. `col + span - 1`이 12 이하여야 합니다. |
| `fields[]` | `name`, `type`, `required`(불리언), `validation`(검증 규칙 문구)이 필수입니다. |
| `events[]` | `trigger`와 `action`을 이벤트 표에 표시합니다. 선택 `target`은 이동할 화면 ID입니다. |
| `notes` | 참고 사항을 담는 문자열 배열입니다. |
| `flows[]` | 각 이동을 `{"from": "FO-01", "to": "FO-02", "trigger": "문의하기"}`처럼 작성합니다. 양쪽 ID는 문서 안의 화면을 가리킵니다. |

등록할 컴포넌트·필드·이벤트·참고 사항·이동이 없으면 해당 배열에 `[]`를 사용합니다. 다음 버튼은 첫 줄의 9~12번째 컬럼을 차지합니다.

```json
{"id": "new", "type": "button", "label": "문의하기", "grid": {"col": 9, "row": 1, "span": 4}}
```

검증기는 필수 키 누락, 알 수 없는 속성·종류, 중복 ID, 존재하지 않는 이동 대상, 그리드 경계 초과를 오류로 보고합니다. 컴포넌트끼리 겹치면 `grid-overlap` 경고에 위치와 두 ID가 표시됩니다. 예를 들어 잘못된 `flows[0].to` 값은 `ERROR [unknown-screen] $.flows[0].to`로 찾을 수 있습니다.

## 마스터 템플릿 준비

1. 바로 시작하려면 `python samples/make_master.py master.pptx`를 실행합니다. 16:9 빈 프레젠테이션에 네 개의 편집 가능한 레이아웃이 만들어집니다.
2. 자체 템플릿은 PowerPoint의 **보기 → 슬라이드 마스터**에서 준비합니다. 표지에는 제목·부제목, 목차와 화면에는 제목과 넓은 본문 또는 콘텐츠 자리 표시자를 배치합니다. 로고와 공통 배경은 마스터 또는 레이아웃에 둡니다.
3. 아래 이름으로 레이아웃을 지정하고 **PowerPoint 프레젠테이션(.pptx)** 형식으로 저장합니다. 템플릿 안에 사용 예시 슬라이드가 있으면 컴파일러는 출력에서 예시를 제거하고 새 표지부터 시작합니다.

| 슬라이드 | 우선 적용하는 레이아웃 |
| --- | --- |
| 표지 | `SBC Cover` |
| 목차 | `SBC TOC` |
| FO | 스펙에 지정한 이름 → `SBC FO` → `SBC Screen` |
| BO | 스펙에 지정한 이름 → `SBC BO` → `SBC Screen` |

모든 마스터를 검색하며 이름의 대소문자, 공백, 하이픈, 밑줄을 무시합니다. 이름이 일치하지 않으면 표지는 제목·부제목이 있는 레이아웃, 화면과 목차는 제목과 넓은 콘텐츠 자리 표시자가 있는 레이아웃을 우선 선택합니다. 조건이 같으면 템플릿 순서를 따릅니다. 제목·부제목은 실제 자리 표시자에 채우고, 자리 표시자가 없으면 텍스트 상자를 만듭니다. 본문은 제목 영역을 피한 콘텐츠 자리 표시자 안에 배치하며 표와 도형에 테마 색을 적용합니다.

## 한계

- 화면 상세는 한 화면당 한 장입니다. 표가 길면 배치를 조정하고 표 글자를 11pt에서 9pt까지 줄입니다. 그래도 담을 수 없으면 해당 화면 ID와 오류를 출력합니다. 본문 자리 표시자를 넓히거나 화면을 나누어 주세요.
- 와이어프레임은 여섯 가지 컴포넌트와 그리드 배치를 표현합니다. 배치 후 높이가 6pt 미만인 도형은 오류로 보고하므로, 불필요한 빈 행을 줄이거나 해당 도형의 행 수를 늘려 주세요. 검증 규칙과 이벤트 동작은 화면 명세에 표시하는 텍스트입니다. `--with-flow`로 그릴 전이는 `flows`에 명시합니다.
- 입력 템플릿은 일반 `.pptx`를 지원합니다. 슬라이드별 애니메이션, 사용자 지정 쇼, 매크로, 예시 슬라이드에 직접 그린 장식은 출력 디자인으로 가져오지 않습니다. 마스터 배경 장식과 생성될 본문이 겹치지 않도록 자리 표시자를 배치하세요.
- 글꼴은 대상 PowerPoint 환경의 테마·설치 글꼴을 사용하므로 한글 글꼴에 따라 줄바꿈이 달라질 수 있습니다.
