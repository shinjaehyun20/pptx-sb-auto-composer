# PPTX Storyboard Auto-Composer (`sbc`)

[![Python 3.11+](https://img.shields.io/badge/Python-3.11%2B-2563eb)](https://www.python.org/)
[![Tests](https://img.shields.io/badge/pytest-33%20passed-16a34a)](tests/)
[![License: MIT](https://img.shields.io/badge/License-MIT-0f172a)](LICENSE)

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
