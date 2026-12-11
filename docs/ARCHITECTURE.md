# 화면설계 스토리보드 구성

```mermaid
flowchart LR
    A[run.bat / run.sh] --> B[launch.py]
    B --> C[프로젝트 .venv와 의존성 확인]
    C --> D[sbc CLI 엔진]
    C --> F[desktop_ui.py Tk 입력 창]
    F --> D
    D --> E[PPTX 출력]
```

JSON 명세 → validation → layouts·screen·wireframe·toc → compiler → 링크가 포함된 PPTX

## 처리와 저장

스펙 스키마, 화면 ID, 좌표, 링크를 검증한 뒤 마스터 레이아웃을 이용해 도형과 명세표를 조판합니다. 저장한 결과는 PowerPoint에서 편집할 수 있습니다.

입력 스펙과 마스터 파일을 보존하며 별도 경로에 결과를 저장합니다.

## AI 연결

현재 기능은 로컬 JSON Schema·OOXML 검증과 조판으로 처리합니다. BYOR/BYOK 어댑터와 외부 AI 요청 경로는 제공하지 않습니다. Ollama, Google AI Studio 및 OpenAI API 키 설정은 필요하지 않습니다.

## 디렉터리와 진입점

- `sbc/`은 업무 엔진과 명령행 처리를 담습니다.
- `samples/`은 예제 스펙과 마스터 생성기를 담습니다.
- `run.bat`, `run.sh`, `launch.py`, `desktop.json`은 실행 환경 준비와 앱 실행을 담당합니다.
- `setup/`은 바탕화면·시작메뉴 링크 생성 및 제거를 담당합니다.
- `tests/`는 코어 동작을 검사합니다.
- `logs/`는 실행 기록과 임시 파일을 저장하며 Git에서 제외합니다.

기본 실행은 Tk 창에서 JSON·마스터·출력 경로를 받고 `sbc build`를 호출합니다. 마스터가 비어 있으면 샘플 마스터를 생성합니다. `--cli` 또는 파일 인자는 기존 대화형 CLI 입력 경로를 사용합니다.
