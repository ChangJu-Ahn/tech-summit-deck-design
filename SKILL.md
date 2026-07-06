---
name: tech-summit-deck-design
description: "Tech Summit 발표자용 슬라이드 디자인 스킬. 공통 표지(Tech Summit 번들 이미지) + 서로 완전히 다른 20개 본문 디자인. 모두 표지(다크 네이비 + 이리데센트 광선) 색 계열에 맞춰져 있고, 다크 7 · 라이트 13으로 구성된다. 발표자가 원하는 디자인을 골라 본인 발표 덱을 만든다. 사용자가 'design 03으로', 'Glass Panels로', '표지는 공통 Tech Summit으로'처럼 디자인이나 공통 표지를 지정하면 해당 design 파일을 읽어 그 팔레트·폰트·모티프·레이아웃을 정확히 적용한다. 슬라이드 1은 항상 번들된 표지 이미지를 그대로 삽입한다."
cowork:
  category: writing
  icon: SlideText
---

# MCAPS Korea Tech Summit (Jun 2026) — 발표 디자인 스킬 (20종)

발표자들이 각자 발표 덱을 만들 때 쓰는 디자인 스킬입니다. **표지는 모두 같은 Tech Summit 표지로
통일**(번들된 이미지 파일을 그대로 삽입)하고, **본문은 20개 디자인 중 원하는 것을 골라** 자유롭게
사용합니다. 20개 모두 **표지(다크 네이비 + 블루/바이올렛/앰버 이리데센트 광선)와 어울리는 색
계열**이며, **다크 7 · 라이트 13**으로 구성됩니다. 각자 본인 OneDrive에 저장해 두고 쓰면 됩니다.

## 어떻게 쓰나 (발표자)

1. **마음에 드는 design을 하나 고릅니다** (아래 인덱스에서 번호/이름 선택, 예: `design-03-glass-panels`).
2. 덱을 만들 때: **슬라이드 1 = 공통 Tech Summit 표지**(반드시 번들 이미지 삽입), **슬라이드 2~ = 고른
   design 파일의 본문 스타일**.
3. 모델에게: *"이 design 파일대로 N장짜리 덱을 만들어줘. 표지는 공통 Tech Summit 표지(번들 이미지)."* 라고 요청.
4. 빌드 후 시각 QA → 실제 결함만 수정 → 정지.

## 공통 표지 — 모든 발표자 동일 (번들 표지 파일 사용)

**슬라이드 1은 번들된 표지를 그대로 씁니다.** 색·그라데이션·도형으로 표지를 "다시 그리지" 마세요.
표지는 행사 브랜딩이라 모든 발표자가 동일해야 합니다.

스킬 폴더에는 두 가지 표지 소스가 들어 있습니다 — **방법 1을 우선**으로 쓰세요.

### 방법 1 (권장) — 표지 템플릿 PPT를 시작점으로 사용
- 파일: **이 스킬 폴더의 `Tech summit 발표 템플릿 표지.pptx`** (절대경로:
  `~/.scout/m-skills/tech-summit-deck-design/Tech summit 발표 템플릿 표지.pptx`).
- 구성: **3장** · 16:9(13.333 × 7.5in). **슬라이드 1 = 완성된 공통 표지**(풀블리드 배경 + 좌상단 로고 +
  `Session : 제목`/`조직명 | 발표자 이름` 텍스트박스), 슬라이드 2~3 = 상단 헤더 밴드 + 로고가 들어간 본문 틀.
- ✅ **이 파일은 최신 OOXML `.pptx`라 python-pptx로 바로 열립니다.** (구 버전 안내에 있던 "레거시 바이너리라
  못 연다"는 설명은 이 파일에는 해당하지 않습니다.) 아래 중 편한 방식을 쓰세요.

  **권장(python-pptx): 템플릿을 복사해 시작점으로 열고, 표지 텍스트 2개만 채웁니다.**
  ```python
  import shutil
  import os
  from pptx import Presentation
  from pptx.util import Inches, Pt
  from pptx.dml.color import RGBColor

  TPL = os.path.expanduser("~/.scout/m-skills/tech-summit-deck-design/Tech summit 발표 템플릿 표지.pptx")
  OUT = "my-deck.pptx"
  shutil.copy(TPL, OUT)                 # 표지·로고·본문 틀이 그대로 보존됨
  prs = Presentation(OUT)
  def set_line(shape, text):           # 텍스트박스가 여러 run으로 쪼개져 있어도 안전
      p = shape.text_frame.paragraphs[0]
      for r in list(p.runs)[1:]:       # 첫 run 서식(44pt Bold 등) 유지, 나머지 run 제거
          r._r.getparent().remove(r._r)
      (p.runs[0] if p.runs else p.add_run()).text = text
  for sh in prs.slides[0].shapes:       # 슬라이드 1 = 표지, 텍스트박스 2개 채우기
      if not sh.has_text_frame: continue
      t = sh.text_frame.text
      if t.startswith("Session"):   set_line(sh, "Session : {발표 제목}")
      elif "조직명" in t:            set_line(sh, "{조직명} | {발표자 이름}")
  # 슬라이드 2~ 는 고른 design 파일 스타일로 채우거나, 새 pptxgenjs 덱을 만든 뒤 표지만 방법 2로 가져옴.
  prs.save(OUT)
  ```

  **대안(PowerPoint COM / macOS 아님):** 템플릿의 슬라이드 1을 새 덱 맨 앞으로 복사.
  ```powershell
  $pp  = New-Object -ComObject PowerPoint.Application
  $tpl = $pp.Presentations.Open("<스킬폴더>\Tech summit 발표 템플릿 표지.pptx", $true, $true, $false)
  $tpl.Slides.Item(1).Copy()
  $deck.Slides.Paste(1)        # 본인 덱의 맨 앞에 표지 삽입
  ```
- 표지 위 텍스트 두 개만 채웁니다(아래 텍스트 규칙 — 좌표·크기는 템플릿에 이미 반영됨). 본문(슬라이드 2~)은
  고른 design 스타일로.

> **표지 텍스트 좌표(템플릿 실측):** `Session : 제목` = 44pt Bold @ `x=1.53, y=2.54`,
> `조직명 | 발표자 이름` = 20pt @ `x=1.63, y=4.92`. 아래 "표지 위 텍스트"의 값과 일치합니다.

### 방법 2 (대안) — 표지 이미지를 절대경로로 삽입
- 이미지: **이 스킬 폴더의 `assets/techsummit-cover-bg.png`** (딥 네이비 + 이리데센트 광선, 16:9, 2558×1440).
- ⚠️ **상대경로 `assets/...`는 모델의 실행 작업 폴더가 스킬 폴더와 다르면 조용히 실패**해 빈 표지가
  됩니다. 반드시 **절대경로**로 확인해 삽입하세요. 파일이 없으면 멈추고 알립니다(그라데이션·단색 대체 금지).
  ```javascript
  const fs = require("fs"), path = require("path");
  const cover = path.resolve(__dirname, "assets/techsummit-cover-bg.png");
  if (!fs.existsSync(cover)) throw new Error("표지 이미지를 찾을 수 없습니다: " + cover);
  slide.addImage({ path: cover, x: 0, y: 0, w: 13.333, h: 7.5 });
  ```
  python-pptx: `slide.shapes.add_picture(cover_abs, Inches(0), Inches(0), Inches(13.333), Inches(7.5))`

### 표지 위 텍스트 (두 방법 공통)
흰색, Malgun Gothic, 두 개만:
- `Session : {발표 제목}` — 44pt Bold, `x=1.53, y=2.55`
- `{조직명} | {발표자 이름}` — 20pt, `x=1.63, y=4.90`

표지에는 그 외 장식·로고·도형·보조문구를 추가하지 않습니다.

> pptxgenjs 텍스트 예시:
> ```javascript
> slide.addText("Session : {발표 제목}", { x: 1.53, y: 2.55, w: 9.2, h: 1.0, fontFace: "Malgun Gothic", bold: true, fontSize: 44, color: "FFFFFF", margin: 0 });
> slide.addText("{조직명} | {발표자 이름}", { x: 1.63, y: 4.9, w: 7, h: 0.5, fontFace: "Malgun Gothic", fontSize: 20, color: "FFFFFF", margin: 0 });
> ```

-----

## 모든 스타일 공통 규칙 (절대 불변)

core pptx 스킬에서 유래 — 어떤 디자인에서도 깨지지 않습니다.

- **hex에 `#` 금지** — `"2E6BE6"` (O), `"#2E6BE6"` (X, .pptx 손상).
- **제목 밑줄 악센트선 금지. 장식용 컬러바·엣지 스트라이프 금지.** (AI 생성물의 #1 신호) 카드는
  fill 틴트나 shadow로 구분. "측면 색 블록"이 필요하면 얇은 띠가 아니라 **풀하이트 실제 레이아웃 블록**으로.
- **한 색이 지배(60–70%)** + 보조 1–2 + 악센트 1. 균등 배분 금지. 둘째 악센트 색 추가 금지.
- **모든 슬라이드에 시각 요소** 하나 이상. 제목+불릿만 있는 슬라이드 금지.
- **본문 좌측 정렬;** 제목만 가운데(스타일이 명시하지 않는 한). 제목 36–44 / 헤더 20–24 / 본문 14–16pt.
- **여백 최소 0.5"**, 간격은 0.3"/0.5"로 일관되게.
- **Aptos 기본값 금지.** 한글은 사용자가 지정한 폰트, 없으면 **맑은 고딕(Malgun Gothic)**. 라틴은 QA-safe 폰트만
  (Arial, Calibri, Cambria, Times New Roman, Courier New, Bookman Old Style, Century Schoolbook).
- pptxgenjs는 옵션 객체를 in-place 변형 → 호출마다 새 객체(`makeShadow()` 팩토리).
- **빌드 후 서브에이전트로 시각 QA** → 실제 결함(오버플로·겹침·누락)만 수정 → 정지.

## 이 스킬의 디자인 철학 (Tech Summit)

- **표지(다크 네이비 + 이리데센트 광선)와 어울리는 색**을 쓰되 **다양성은 환영**합니다:
  네이비·블루·바이올렛·마젠타·앰버에 더해 **그레이/그래파이트·틸/청록·에메랄드·은은한 로즈**도
  좋습니다. 한 덱 안에서는 한 색 계열이 지배하고, 표지와 정면충돌하는 쨍한 원색 조합만 피하면 됩니다.
- **다크와 라이트를 섞어** 구성 (현재 다크 7 · 라이트 13). 다크는 표지에 바로 이어지고, 라이트는 "다크 표지 → 밝은 본문" 샌드위치.
- **프리미엄·미래지향·전문적.** 유치한 일러스트, 복고, 뻔한 파란 불릿은 금지.
- 20개는 색 계열만 공유하고 **모티프·폰트·레이아웃은 전부 다릅니다.**

-----

## 20개 본문 디자인 인덱스

각 파일은 독립적으로 사용합니다 (palette · fonts · background · 단일 motif · layout · code recipe 포함).
**다크는 표지에 바로 이어지고, 라이트는 다크 표지 뒤 밝은 본문(샌드위치)입니다.**


| # | 스타일 | 계열 | 파일 |
|--|--------|------|------|
| 01 | Dark Keynote | 다크 | `designs/design-01-dark-keynote.md` |
| 02 | Carbon Grid | 다크 | `designs/design-02-carbon-grid.md` |
| 03 | Glass Panels | 다크 | `designs/design-03-glass-panels.md` |
| 04 | Aurora Gradient | 다크 | `designs/design-04-aurora-gradient.md` |
| 05 | Particle Constellation | 다크 | `designs/design-05-particle-constellation.md` |
| 06 | Teal Systems | 라이트 | `designs/design-06-teal-systems.md` |
| 07 | Neon Streams | 다크 | `designs/design-07-neon-streams.md` |
| 08 | Rose Quartz | 라이트 | `designs/design-08-rose-quartz.md` |
| 09 | Orbit Rings | 다크 | `designs/design-09-orbit-rings.md` |
| 10 | Graphite (Microsoft) | 라이트 | `designs/design-10-graphite-microsoft.md` |
| 11 | Fluent 2 (Microsoft) | 라이트 | `designs/design-11-fluent-2.md` |
| 12 | Spectrum Mesh | 라이트 | `designs/design-12-spectrum-mesh.md` |
| 13 | Data Dashboard | 라이트 | `designs/design-13-data-dashboard.md` |
| 14 | Swiss Tech | 라이트 | `designs/design-14-swiss-tech.md` |
| 15 | Mono-hue Blue | 라이트 | `designs/design-15-mono-hue-blue.md` |
| 16 | Executive Minimal | 라이트 | `designs/design-16-executive-minimal.md` |
| 17 | Isometric Blocks | 라이트 | `designs/design-17-isometric-blocks.md` |
| 18 | Split-Feature | 라이트 | `designs/design-18-split-feature.md` |
| 19 | Gradient Duotone | 라이트 | `designs/design-19-gradient-duotone.md` |
| 20 | Editorial Tech | 라이트 | `designs/design-20-editorial-tech.md` |

-----

## 빠른 선택 (청중·성격별)

- 사내/엔터프라이즈(Microsoft) → **11 Fluent 2**, **10 Graphite (Microsoft)**
- 비전/키노트 (다크) → **01 Dark Keynote**, **04 Aurora Gradient**, **09 Orbit Rings**
- 데이터/엔지니어링 → **02 Carbon Grid**, **05 Particle Constellation**, **13 Data Dashboard**
- 프로세스/시스템 → **06 Teal Systems**, **17 Isometric Blocks**
- 임원/경영 → **16 Executive Minimal**, **20 Editorial Tech**
- 프리미엄/브랜드 모먼트 → **03 Glass Panels**, **08 Rose Quartz**, **12 Spectrum Mesh**
- 표지와 가장 매끄럽게 이어짐 → **04 Aurora Gradient**, **07 Neon Streams**, **09 Orbit Rings**

## 데모 흐름 (서밋용)

1. **한 표지, 스무 가지 본문.** 같은 Tech Summit 표지 뒤에 design 03 / 11 / 19를 붙여 "표지는 통일,
   본문은 완전 다름 — 그러나 모두 한 행사처럼 어울림"을 보여줍니다.
2. **왜 design 파일이 작동하나:** 모델이 정확한 hex·폰트·모티프·코드 레시피를 받기 때문에 generic
   blue bullets로 흐를 수 없습니다.
3. **현장에서 번호를 받아** 즉석 생성.
4. **공통 규칙**(엣지 스트라이프 금지, 제목 밑줄 금지, 한 색 지배, 표지 이미지 필수)이 모든 출력을
   "의도된 디자인"으로 보이게 한다는 점을 짚어줍니다.

-----

# 부록 — GPT-5.5 운영 규칙 (사내 전용)

> 사내에서 **GPT-5.5만** 쓸 수 있으므로, 이 규칙을 프롬프트에 함께 적용하면 디자인이 `AI 기본값`으로
> 흐르지 않습니다. (별도 파일 없이 이 SKILL.md 하나로 관리합니다.)

## PART A — 먼저 읽기: GPT-5.5가 디자인을 망치지 않게 모는 법

GPT-5.5는 코딩·에이전트 작업에 강하지만, **제약하지 않으면** 기본 습성이 슬라이드 디자인을 조용히
무너뜨립니다. 아래 다섯 규칙을 **모든 프롬프트 맨 위**에 두세요.

### A1. reasoning effort를 작업에 고정
GPT-5.5 기본은 **medium**이고 **높을수록 좋은 게 아닙니다** — 도구 접근이 열려 있거나 정지 조건이
약하거나 지시가 충돌하면 *과도하게 생각*해 레이아웃을 계속 탐색하고 첫 행동을 미루며 품질이 떨어집니다.
- **정해진 design으로 덱 1개 → `reasoning.effort: low`(또는 medium).** 고정 스펙 실행은 어려운 추론이
  아닙니다; high effort는 좋은 디자인을 의심하게 만들 뿐입니다.
- `high`/`xhigh`는 완전히 새 스타일을 *발명*할 때만.

### A2. "끝"의 정의 + 자가점검 1회를 명시
> "design-NN 스타일로 N장. 슬라이드 1은 번들 표지 이미지 삽입. 한 번 렌더하고 실제 결함(오버플로·겹침·
> 누락·표지 이미지 미삽입)만 고친 뒤 STOP. 사소한 간격·색 미세조정은 반복하지 말 것."

### A3. 출력 형태를 강제
**정확한 산출물**("pptxgenjs로 작성한 .pptx 하나, 섹션당 슬라이드 1장")과 **따라야 할 design 파일**을
명시하고, 팔레트/폰트/모티프를 그대로 붙여넣으세요. 시각 시스템을 모델 판단에 맡기지 마세요.

### A4. 프롬프트에서 모든 모순 제거
"미니멀"+"꽉 채워라", "브랜드 블루"+"따뜻하게" 같은 충돌은 축마다 하나만. 고정 스타일이면
**"design-NN을 정확히 따르고 팔레트·레이아웃을 즉흥적으로 바꾸지 말 것"**.

### A5. 코드 전에 계획을 말하게
"코드 작성 전에 슬라이드별 계획과 사용할 정확한 hex/폰트를 먼저 나열." 드리프트를 렌더 전에 잡습니다.

### 비협상 디자인 규칙 (어떤 모델이든 불변)
- hex에 `#` 금지 (`"2E6BE6"`).
- **슬라이드 1은 번들 표지 이미지를 절대경로로 삽입.** 색/그라데이션으로 표지를 그리지 말 것.
- **제목 밑줄 금지. 장식 컬러바·엣지 스트라이프 금지.** 카드는 fill 틴트/shadow로 구분.
- **한 색 지배(60–70%)** + 보조 1–2 + 악센트 1. 둘째 악센트 금지.
- 모든 슬라이드에 시각 요소; 제목+불릿만 금지. 본문 좌측 정렬; 제목만 가운데.
- pptxgenjs 호출마다 새 옵션 객체(`makeShadow()` 팩토리).
- **표지와 어울리는 색** (네이비·블루·바이올렛·마젠타·앰버·그레이·틸·에메랄드·로즈). 한 덱 한 색 계열 지배; 표지와 정면충돌하는 쨍한 원색 조합만 회피.
- **Aptos 기본값 금지.** 한글은 사용자 지정 폰트(없으면 맑은 고딕), 라틴은 QA-safe 폰트만.

### 복붙용 프롬프트 래퍼 (GPT-5.5)
```
reasoning.effort = low        # 스타일 실행이지 어려운 추론이 아님
text.verbosity   = low

너는 pptxgenjs로 PowerPoint를 만든다.
- 슬라이드 1은 공통 Tech Summit 표지: <스킬폴더>/assets/techsummit-cover-bg.png 를 절대경로로 확인해
  full-bleed(13.333 x 7.5)로 삽입하고, "Session : {제목}"(Malgun Gothic 44pt Bold) 와
  "{조직} | {발표자}"(20pt) 만 흰색으로 올린다. 이미지가 없으면 멈추고 알린다(그라데이션 대체 금지).
- 슬라이드 2~ 는 designs/design-{NN}-*.md 를 정확히 따른다.
  · 팔레트(이 hex 그대로, # 없이): {붙여넣기}
  · 폰트: {붙여넣기}
  · 배경 + 모티프: {붙여넣기}
- 보편 규칙: 표지 색 계열만, 제목 밑줄 금지, 엣지 스트라이프/컬러바 금지, 한 색 지배, 모든
  슬라이드에 시각 요소, 본문 좌측 정렬, QA-safe 폰트만.
팔레트·폰트·레이아웃을 즉흥적으로 바꾸지 말 것. 둘째 악센트 색을 추가하지 말 것.

코드 전에: 슬라이드별 계획과 사용할 정확한 hex+폰트를 먼저 나열.
그다음 .pptx 하나 작성. 한 번 렌더하고 표지 이미지/오버플로/겹침/누락만 고친 뒤 STOP.
완료 정의: N장, 표지 이미지 삽입됨, 오버플로 없음, design 스펙 일치. 추가 반복 없음.
```

-----

## PART B — 20개 본문 스타일 (압축 스펙)

각 행은 자족적입니다. 해당 행을 위 래퍼에 붙여넣으세요. **코드 레시피는 각 `designs/design-NN-*.md`에 있습니다.**


|# |Style |계열 |Dominant |Support / Accent |Background |Fonts |Motif |
|--|------|----|---------|-----------------|-----------|------|------|
|01|Dark Keynote|다크|black `0A1020`|텍스트 흰색 `F4F6FA`|`0A1020` 단색|Cambria(제목) + Calibri(본문)|**히어로 하나 + 광활한 여백.** 슬라이드당 단 하나의 초점(큰 단어/숫자/도형)과 그 아래 얇은 1px 라이트 헤어라인.|
|02|Carbon Grid|다크|지배 `161616`|악센트 일렉트릭 블루 `2E6BE6`|`161616`|Arial 전반|**모듈러 데이터 타일 그리드** — `222730` 타일 매트릭스, 그 중 한 타일만 블루로 점등.|
|03|Glass Panels|다크|지배 deep navy `0B1838`|악센트 바이올렛 `7C5CFF`|네이비 그라데이션 `0B1838`→`14224A` + 은은한 컬러 오브.|Calibri|**프로스티드 글래스 패널** — 반투명 흰 fill(~14%) + 얇은 바이올렛 스트로크. 뒤에 컬러 오브가 비침.|
|04|Aurora Gradient|다크|지배 navy `0B1838`|바이올렛 `3A1E6B`|**풀블리드 오로라 그라데이션 wash** + 하나의 희미한 대각 라이트 스트릭.|Calibri|부드러운 오로라 wash; 텍스트는 wash의 차분한(좌측) 영역에 둠.|
|05|Particle Constellation|다크|지배 `0A1230`|악센트 cyan `22D3EE`|`0A1230`|Arial|**연결된 노드-도트 네트워크** — 점 + 얇은 연결선, 핵심 노드는 cyan으로 점등.|
|06|Teal Systems|라이트|지배 teal `0E7C86`|보조 emerald `1FA98F`|흰색|Calibri|**청록 노드 + 연결 플로우** — 흰 배경에 teal 라운드 노드가 얇은 선으로 이어진 프로세스 플로우. 글자와 겹치지 않게 노드는 하단/측면에 배치.|
|07|Neon Streams|다크|지배 `0D0221`|악센트 일렉트릭 블루 `2E6BE6`|`0D0221`|Arial|**네온 글로우 스트릭 라인** — 얇은 선 + 컬러 글로우 섀도. 시선을 이끄는 곡선.|
|08|Rose Quartz|라이트|화이트 `FBF4F8`|보조 rose `E48FB1`|**부드러운 로즈→바이올렛 그라데이션 wash**|Calibri|**라이트 글래스모피즘** — 은은한 로즈-바이올렛 wash 위에 제대로 된 프로스티드 글래스 카드 한 장(반투명 흰 + 얇은 흰 스트로크).|
|09|Orbit Rings|다크|지배 `0B1838`|블루 `7C5CFF`|`0B1838`|Calibri|**동심 궤도 링 + 하나의 초점 노드** — 링이 한 코너에 정박, 콘텐츠는 반대편.|
|10|Graphite (Microsoft)|라이트|지배 graphite `3B3F46`|표면 `F3F4F6`|흰색 + 그래파이트 세그먼트 헤더 밴드.|Calibri(Segoe 대체)|**그래파이트 세그먼트 헤더 + 뉴트럴 카드** (Microsoft 스타일, 회색 기반). 한 카드만 teal 강조.|
|11|Fluent 2 (Microsoft)|라이트|지배 Fluent 블루 `0F6CBD`|보조 light `2899F5`|`FAF9F8`|Calibri(Segoe 대체, QA-safe)|**중립 베이스 위 떠 있는 흰 카드 + 균일한 depth shadow** (Fluent 깊이 언어). 둥근 모서리 ~8px.|
|12|Spectrum Mesh|라이트|보조 indigo `4F46E5`|/violet `8A50D8`|흰색 + 부드럽게 번진 컬러 오브.|Calibri|**흰 카드 뒤로 흐릿한 그라데이션 오브** (표지의 이리데센트를 라이트 버전으로).|
|13|Data Dashboard|라이트|지배 slate `1E293B`|보조 teal `0D9488`|흰색 + 슬레이트 헤더 밴드.|Calibri|**네이티브 편집 가능 차트 + 60–72pt 스탯 콜아웃.**|
|14|Swiss Tech|라이트|잉크 `111111`|악센트 일렉트릭 블루 `1E5BE6`|순백.|Arial 전반|**플러시-레프트 타입 컬럼 + 큰 블루 섹션 숫자.** 모든 텍스트가 같은 x에서 시작.|
|15|Mono-hue Blue|라이트|지배 블루 ramp `0A2A6B`|`9FC3F5`|흰색.|Arial|**밸류 사다리** — 색조 깊이만으로 위계, 하나의 hue만.|
|16|Executive Minimal|라이트|지배 charcoal `222630`|white `F4F6FA`|`F4F6FA`|Cambria(제목) + Calibri|**초대형 숫자 하나 + 헤어라인 룰 하나 + 광활한 여백.**|
|17|Isometric Blocks|라이트|지배 indigo `4F46E5`|보조 violet `8A50D8`|`F5F8FD`|Calibri|**아이소메트릭 3D 스택 블록** — 입체 큐브가 쌓인 일러스트.|
|18|Split-Feature|라이트|지배 네이비 블록 `0B1838`|악센트 앰버 `F2A93B`|흰색 + 좌측 풀하이트 네이비 컬럼.|Calibri|**풀하이트 실제 네이비 사이드 컬럼**(얇은 띠가 아니라 진짜 레이아웃 블록)이 제목을 담음.|
|19|Gradient Duotone|라이트|지배 대각 듀오톤 네이비 `0B1838`|일렉트릭 블루 `2E6BE6`|대각 듀오톤 split.|Arial Black(제목) + Arial|**볼드 대각 2톤 split + 하나의 악센트 도형.**|
|20|Editorial Tech|라이트|지배 잉크 `1A1F2B`|white `FBFBFD`|`FBFBFD`|Cambria(헤더) + Calibri(본문)|**초대형 풀-스탯 + 얇은 컬럼 룰** — 클린 테크 에디토리얼 (옛 세리프 잡지 아님).|

-----

## PART C — GPT-5.5가 덱을 망치는 양상 → 해법

|증상 |GPT-5.5 원인 |해법|
|-----|-------------|----|
|**표지가 빈/단색으로 나옴** |상대경로 이미지가 작업 폴더에서 미해석 → 조용히 실패|표지 이미지를 **절대경로**로 확인해 삽입; 없으면 STOP (그라데이션 대체 금지)|
|중반부터 generic 블루로 드리프트|열린 재량 + medium effort 탐색|A3+A4: 정확한 hex 붙여넣기, "팔레트 즉흥 금지"|
|제목 아래 컬러바/사이드 스트라이프|학습된 "AI 슬라이드" 필러|매 프롬프트 엣지-스트라이프 금지 반복|
|무한 재렌더|정지 조건 없음 (A2)|하드 "한 번 렌더, 실제 결함만, STOP"|
|느림·늦은 첫 행동|스펙-팔로잉에 effort 과함|A1: `low`로|
|경쟁 악센트 2~3색|지배색 미적용|"지배 1 + 악센트 1; 둘째 악센트 금지"|
|표지와 정면충돌하는 쨍한 원색|한 덱에 색 계열 미지정|한 색 계열 지배 + 충돌 원색만 회피(그레이·틸·로즈 환영)|
|텍스트 오버플로|비-safe 폰트 크기 무시|QA-safe 폰트; 컨테이너 +10% 여유; 렌더 검증|
|파일 손상|hex `#`, 옵션 객체 재사용|`#` 금지; `makeShadow()` 팩토리|

-----

## PART D — 서밋 데모 흐름 (GPT-5.5 전용)

1. **실패 먼저.** 게으른 프롬프트("멋진 발표 만들어줘") → generic 블루 불릿. 청중이 알아보는 기준선.
2. **표지 이미지 + Part A 래퍼 + design 블록**을 붙이면 → 같은 내용이 디자인된 덱으로. 이 대비가 핵심.
3. **design 04 / 11 / 19로 세 번** 돌려 한 모델에서 나오는 범위 증명 (표지는 동일, 본문은 완전 다름,
   그러나 모두 한 행사처럼 어울림).
4. **결론:** GPT-5.5 기본값(medium effort, 구조 회피, 자유 탐색)이야말로 한 모델에 묶였을 때 명시적
   design 파일과 표지 이미지 강제가 *더* 중요한 이유입니다.
