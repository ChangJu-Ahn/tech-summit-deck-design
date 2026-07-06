# Tech Summit Deck Design — 발표 슬라이드 디자인 스킬 (20종)

MCAPS Korea Tech Summit 발표자용 **슬라이드 디자인 스킬**입니다. 공통 Tech Summit 표지 위에,
서로 완전히 다른 **20개 본문 디자인**(다크 7 · 라이트 13) 중 하나를 골라 발표 덱을 만듭니다.
모든 디자인이 표지(다크 네이비 + 블루/바이올렛/앰버 이리데센트 광선) 색 계열과 어울립니다.

이 스킬은 Microsoft Scout / GitHub Copilot 같은 에이전트가 읽고, `pptxgenjs` 또는 `python-pptx`로
`.pptx`를 생성하도록 만든 **에이전트 스킬**입니다.

## 무엇이 들어있나

| 경로 | 내용 |
|------|------|
| `SKILL.md` | 스킬 본문 — 사용법, 공통 규칙, 20개 디자인 인덱스, GPT-5.5 운영 규칙 |
| `designs/design-01..20-*.md` | 20개 본문 디자인 스펙 (팔레트·폰트·배경·모티프·레이아웃·코드 레시피) |
| `Tech summit 발표 템플릿 표지.pptx` | 공통 표지 템플릿 (16:9, python-pptx로 바로 열림) |
| `assets/techsummit-cover-bg.png` | 표지 배경 이미지 (2558×1440) |
| `assets/techsummit-logo.png` | 로고 |

## 설치

이 스킬은 `~/.scout/m-skills/` 아래 폴더명 **`tech-summit-deck-design`** 으로 설치해야 합니다
(스킬 안의 경로가 이 위치를 기준으로 합니다).

```bash
# 방법 A: 설치 스크립트
git clone https://github.com/ChangJu-Ahn/tech-summit-deck-design.git
cd tech-summit-deck-design
./install.sh

# 방법 B: 직접 클론
git clone https://github.com/ChangJu-Ahn/tech-summit-deck-design.git \
  ~/.scout/m-skills/tech-summit-deck-design
```

설치 후 에이전트를 다시 시작하면 `/tech-summit-deck-design` 스킬로 인식됩니다.

## 쓰는 법 (발표자)

1. `SKILL.md`의 인덱스에서 **마음에 드는 디자인 하나**를 고릅니다 (예: `design-03-glass-panels`).
2. 에이전트에게 요청:
   > "design-03 스타일로 8장짜리 덱 만들어줘. 표지는 공통 Tech Summit 표지(번들 이미지),
   > 제목은 '…', 조직/발표자는 '…'."
3. 슬라이드 1은 항상 공통 표지, 슬라이드 2~는 고른 디자인 스타일로 생성됩니다.
4. 빌드 후 시각 QA → 실제 결함만 수정 → 정지.

## 20개 디자인

다크(표지에 바로 이어짐): 01 Dark Keynote · 02 Carbon Grid · 03 Glass Panels · 04 Aurora Gradient ·
05 Particle Constellation · 07 Neon Streams · 09 Orbit Rings

라이트(다크 표지 뒤 밝은 본문): 06 Teal Systems · 08 Rose Quartz · 10 Graphite · 11 Fluent 2 ·
12 Spectrum Mesh · 13 Data Dashboard · 14 Swiss Tech · 15 Mono-hue Blue · 16 Executive Minimal ·
17 Isometric Blocks · 18 Split-Feature · 19 Gradient Duotone · 20 Editorial Tech

## 요구 사항

- `.pptx` 생성 시: `python-pptx` (Python) 또는 `pptxgenjs` (Node) 중 사용하는 방식에 맞춰 설치.
  ```bash
  pip install python-pptx      # python 방식
  npm install pptxgenjs        # node 방식
  ```

## 라이선스

MIT License — `LICENSE` 참고.
