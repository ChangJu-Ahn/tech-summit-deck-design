---
name: design-05-particle-constellation
description: "Tech Summit 발표 본문 디자인 #05 — Particle Constellation. 표지는 공통 Tech Summit 표지(번들 이미지)를 쓰고, 본문 슬라이드는 이 스타일의 팔레트·폰트·모티프·레이아웃을 정확히 따른다. 발표자가 원하는 디자인을 골라 본인 발표 덱을 만든다. '표지는 공통 Tech Summit으로'라고 하면 슬라이드 1에 공통 표지를 넣는다. 다크 — 표지와 바로 이어짐."
---

# Tech Summit 발표 디자인 #05 — Particle Constellation

한 발표자의 **본문 디자인**입니다. 표지는 공통(Tech Summit 번들 이미지), 본문만 이 스타일.

## 공통 표지 — 모든 발표자 동일 (번들 표지 파일 사용)

**슬라이드 1은 번들된 표지를 그대로 씁니다.** 색·그라데이션·도형으로 표지를 "다시 그리지" 마세요.
표지는 행사 브랜딩이라 모든 발표자가 동일해야 합니다.

스킬 폴더에는 두 가지 표지 소스가 들어 있습니다 — **방법 1을 우선**으로 쓰세요.

### 방법 1 (권장) — 표지 템플릿 PPT를 시작점으로 사용
- 파일: **이 스킬 폴더의 `Tech summit 발표 템플릿 표지.pptx`**
  (절대경로: `~/.scout/m-skills/tech-summit-deck-design/Tech summit 발표 템플릿 표지.pptx`).
- 구성: **3장** · 16:9(13.333 × 7.5in). 슬라이드 1 = 완성된 공통 표지(배경 + 좌상단 로고 +
  `Session : 제목`/`조직명 | 발표자 이름` 텍스트박스).
- ✅ **이 파일은 최신 OOXML `.pptx`라 python-pptx로 바로 열립니다.** 템플릿을 복사해 시작점으로 열고
  표지 텍스트 2개만 채우면 됩니다.
  ```python
  import shutil
  import os
  from pptx import Presentation
  TPL = os.path.expanduser("~/.scout/m-skills/tech-summit-deck-design/Tech summit 발표 템플릿 표지.pptx")
  OUT = "my-deck.pptx"
  shutil.copy(TPL, OUT)                 # 표지·로고·본문 틀 보존
  prs = Presentation(OUT)
  def set_line(shape, text):           # 텍스트박스가 여러 run으로 쪼개져 있어도 안전
      p = shape.text_frame.paragraphs[0]
      for r in list(p.runs)[1:]:       # 첫 run 서식 유지, 나머지 run 제거
          r._r.getparent().remove(r._r)
      (p.runs[0] if p.runs else p.add_run()).text = text
  for sh in prs.slides[0].shapes:      # 슬라이드 1 = 표지
      if not sh.has_text_frame: continue
      t = sh.text_frame.text
      if t.startswith("Session"):   set_line(sh, "Session : {발표 제목}")
      elif "조직명" in t:            set_line(sh, "{조직명} | {발표자 이름}")
  prs.save(OUT)
  ```
  (Windows PowerPoint COM을 쓴다면 템플릿 슬라이드 1을 새 덱 맨 앞으로 Copy/Paste 해도 됩니다.)
- 본문(슬라이드 2~)은 이 design 스타일로 채웁니다.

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

## 본문 디자인 — Particle Constellation (다크)

**Mood:** 네트워크, 데이터, 연결.

**Palette:** 지배 `0A1230`; **악센트 cyan `22D3EE`**; 보조 블루 `2E6BE6`; 텍스트 흰색.

**Fonts:** Arial. 제목 36pt.

**Background:** `0A1230` (표지의 파티클 웨이브 호응).

**Motif (반복 요소):** **연결된 노드-도트 네트워크** — 점 + 얇은 연결선, 핵심 노드는 cyan으로 점등.

**Layout:** 별자리처럼 퍼진 노드, 콘텐츠는 노드에 정착.

**Do:** 점-선 네트워크, 점등 노드, 깊은 네이비.

**Don't:** 두꺼운 도형, 따뜻한 색, 평면 단색 블록.

```javascript
slide.background = { color: "0A1230" };
const nodes=[[2.0,2.2],[4.2,1.6],[3.4,3.6],[5.6,3.0],[1.8,4.4]];
nodes.forEach(([x,y],i)=>{ if(i>0){ const [px,py]=nodes[i-1];
  slide.addShape(pres.shapes.LINE,{ x:Math.min(px,x), y:Math.min(py,y), w:Math.abs(x-px), h:Math.abs(y-py), line:{ color:"2E6BE6", width:0.75, transparency:40 }, flipH:(x<px) }); }});
nodes.forEach(([x,y],i)=> slide.addShape(pres.shapes.OVAL,{ x:x-0.08, y:y-0.08, w:0.16, h:0.16, fill:{ color:i%2?"22D3EE":"2E6BE6" } }));
slide.addText("Everything connects", { x:6.6, y:2.6, w:6, h:1, fontFace:"Arial", bold:true, fontSize:36, color:"FFFFFF", margin:0 });
```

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
  좋습니다. 한 덱 안에서는 한 색 계열이 지배하고, 표지와 정면충돌하는 쨍한 원색 조합(예: 형광
  빨강+초록)만 피하면 됩니다. 라이트 배경도 적극 사용해 "다크 표지 → 밝은 본문" 대비를 줍니다.
- **다크와 라이트를 섞어** 구성 (현재 다크 7 · 라이트 13). 다크는 표지에 바로 이어지고, 라이트는 "다크 표지 → 밝은 본문" 샌드위치.
- **프리미엄·미래지향·전문적.** 유치한 일러스트, 복고, 뻔한 파란 불릿은 금지.
- 20개는 색 계열만 공유하고 **모티프·폰트·레이아웃은 전부 다릅니다.**

