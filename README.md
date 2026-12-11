# 화면설계 스토리보드

JSON 화면 명세와 PowerPoint 마스터로 편집 가능한 화면설계서를 만듭니다.

![Windows](https://img.shields.io/badge/Windows-10%2F11-0078d4) ![Python](https://img.shields.io/badge/Python-3.10%2B-2563eb) ![Tests](https://img.shields.io/badge/tests-pytest-16a34a) [![MIT](https://img.shields.io/badge/License-MIT-0f172a)](LICENSE)

![화면설계 스토리보드](docs/screenshots/01-storyboard.png)

## 1분 실행

1. 저장소를 내려받아 압축을 풀고 Python 3.10 이상을 설치합니다.
2. Windows에서 `run.bat`을 더블클릭합니다. 처음 실행할 때 프로젝트 `.venv`와 의존성을 준비합니다.
3. 화면설계 스토리보드 창에서 JSON 명세, 마스터, 출력 경로를 확인하고 **PPTX 생성**을 누릅니다. 기본값은 샘플 명세와 자동 생성 마스터를 사용합니다.

macOS·Linux에서는 Tk가 포함된 Python에서 `sh run.sh`를 실행합니다. 콘솔 입력은 `run.bat --cli` 또는 `sh run.sh --cli`를 사용하며 파일을 `run.bat`으로 끌어다 놓아도 입력할 수 있습니다. 실행 기록은 `logs/`에서 확인합니다. 파일 경로에 공백이 있으면 경로 전체를 입력하거나 입력 질문에서 따옴표를 포함해 붙여넣습니다.

바탕화면과 시작메뉴에 설치하려면 저장소에서 다음을 실행합니다.

```powershell
powershell -ExecutionPolicy Bypass -File setup\setup_desktop.ps1
```

제거는 `setup\remove_shortcuts.ps1`로 실행합니다. [구성과 데이터 흐름](docs/ARCHITECTURE.md)을 확인할 수 있습니다.

## AI 연결과 파일 형식

외부 AI 연결 없이 JSON·PPTX을 처리합니다. 현재 버전은 Ollama, Google AI Studio 또는 OpenAI 호환 API 연결을 제공하지 않으며 API 키 입력이 필요하지 않습니다.

## 사용법과 기능


구조화된 JSON 화면 명세(`spec.json`)와 마스터 템플릿(`.pptx`)을 입력받아 **표지, 자동 페이지 분할 목차(TOC), 좌측 와이어프레임 캔버스, 우측 컴포넌트·검증규칙·이벤트 명세표, 슬라이드 간 내부 하이퍼링크 흐름도**를 갖춘 편집 가능한 화면설계서 PPTX로 컴파일하는 도구입니다.

![Compiled Storyboard Slides](assets/storyboard-preview.png)

## 핵심 기능

- **사전 스펙 정적 검증 (`sbc validate`)**: PowerPoint 템플릿을 열기 전에 JSON Schema(Draft 2020-12), 중복 컴포넌트 ID, 와이어프레임 영역 이탈·겹침, 존재하지 않는 이동 대상 화면 ID를 사전 진단합니다.
- **편집 가능한 네이티브 도형·표 조판**: 이미지가 아닌 실제 PowerPoint 도형과 표로 와이어프레임과 기능 디스크립션을 생성해 기획자·디자이너가 즉시 후속 편집할 수 있습니다.
- **양방향 슬라이드 링크 검증 (`--with-flow`)**: 목차 항목과 화면 하단 이동 화살표에 실제 슬라이드 내부 점프 링크(`ppaction://hlinksldjump`)를 바인딩하고 직렬화 무결성을 검증합니다.

## 컴파일 파이프라인

```mermaid
flowchart LR
  A["화면 명세 (spec.json)"] --> B["사전 검증 (sbc validate)"]
  T["마스터 템플릿 (master.pptx)"] --> C["레이아웃 바인딩 & 목차 분할"]
  B --> C
  C --> D["와이어프레임 도형 + 우측 명세표 렌더링"]
  D --> E["내부 슬라이드 링크 검증 후 PPTX 출력"]
```

## 빠른 시작

```bash
pip install -e .

# 1) JSON 화면 명세 사전 검증 (템플릿 불필요)
python -m sbc validate samples/spec.sample.json
python -m sbc validate samples/spec.sample.json --json

# 2) 샘플 마스터 생성 및 화면설계서 PPTX 컴파일
python samples/make_master.py samples/master.pptx
python -m sbc build samples/spec.sample.json --template samples/master.pptx -o out/storyboard.pptx --with-flow
```

## 테스트

```bash
pytest
```

## 라이선스

[MIT License](LICENSE)
