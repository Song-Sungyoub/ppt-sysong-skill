"""A_basic 테마를 바탕으로 B~F 테마 HTML을 다시 만든다.

사용법: python scripts/build_themes.py
- A_basic이 원본이다. 공통 구조·뷰어·스크립트는 A만 고치고 이 스크립트를 실행한다.
- 각 테마의 차이는 아래 VARIANTS의 CSS 덮어쓰기뿐이다.
"""
from pathlib import Path

ASSETS = Path(__file__).resolve().parent.parent / "assets"
BASE = ASSETS / "SYSONG_PPT_THEME_A_basic.html"

VARIANTS = {
"B_minimal": ("미니멀 화이트", """
  /* 시안 B: 미니멀 화이트 — 흰 바탕, 큰 글자, 얇은 선, 색은 포인트로만 */
  .cover, .divider, .end { background: #fff; color: var(--ink); }
  .cover .bar { top: auto; bottom: 0; width: 100%; height: 16px; background: linear-gradient(90deg, var(--navy) 0 70%, var(--sky) 70% 90%, var(--gray) 90%); }
  .cover .inner { top: 340px; }
  .cover h1 { color: var(--navy); font-size: 112px; }
  .cover .sub { color: var(--gray); opacity: 1; }
  .cover .meta { color: var(--gray); opacity: 1; }
  .cover .meta b { color: var(--navy); }
  .head { height: 200px; align-items: flex-end; padding-bottom: 28px; border-bottom: 0; }
  .head::before { display: none; }
  .head h2 { font-size: 64px; }
  .body { top: 200px; }
  .foot::before { height: 2px; background: var(--line); }
  ul.bul > li::before { width: 24px; height: 4px; top: 30px; }
  .toc div { border-bottom-width: 1px; }
  .toc span { font-weight: 200; font-size: 80px; }
  .divider .num { color: var(--sky); font-weight: 200; font-size: 280px; top: 220px; }
  .divider h2 { color: var(--navy); }
  .divider p { color: var(--gray); opacity: 1; }
  .card { border: 0; border-top: 4px solid var(--line); padding: 40px 0; }
  .card h3 { border-bottom: 0; padding-bottom: 0; }
  .card.dark { background: none; color: var(--ink); border-top-color: var(--navy); }
  .card.dark h3 { color: var(--navy); }
  .card.dark ul.bul ul { color: var(--gray); }
  th { background: none; color: var(--navy); border-bottom: 4px solid var(--navy); }
  td { border-bottom-width: 1px; }
  tr:nth-child(even) td { background: none; }
  .kpi { background: none; border-top-width: 4px; padding: 40px 0; }
  .kpi .v { font-weight: 300; }
  .note { background: none; border-left-width: 6px; }
  .end h1 { color: var(--navy); font-weight: 300; }
  .end p { color: var(--sky); }
  .end .stripe { height: 16px; background: linear-gradient(90deg, var(--navy) 0 70%, var(--sky) 70% 90%, var(--gray) 90%); }
"""),
"C_sidepanel": ("좌측 패널", """
  /* 시안 C: 좌측 패널 — 제목을 왼쪽 남색 패널에, 내용은 오른쪽 */
  .head { top: 0; bottom: 0; right: auto; width: 480px; height: auto; padding: 0 64px; flex-direction: column;
    align-items: flex-start; justify-content: center; background: var(--navy); border: 0; }
  .head::before { width: 64px; height: 8px; margin: 0 0 32px; }
  .head h2 { color: #fff; font-size: 52px; line-height: 1.3; }
  .head .sec { order: -1; margin: 0 0 16px; color: var(--sky); font-weight: 700; }
  .body { top: 0; left: 480px; padding: 112px 96px; }
  .foot { left: 480px; padding: 0 96px; }
  .foot::before { height: 2px; background: var(--line); }
  .toc { grid-template-columns: 1fr; gap: 24px; }
  .cols { gap: 48px; }
  .card { padding: 40px; }
  .cover .bar { left: auto; right: 0; width: 600px; }
  .cover .bar::after { content: ""; position: absolute; left: 0; bottom: 0; width: 100%; height: 30%; background: var(--gray); }
  .cover .inner { left: 160px; right: 760px; top: 320px; }
  .cover h1 { font-size: 84px; }
  .cover .meta { left: 160px; }
  .divider { background: #fff; color: var(--ink); }
  .divider::before { content: ""; position: absolute; left: 0; top: 0; bottom: 0; width: 480px; background: var(--navy); }
  .divider .num { left: 96px; top: 400px; color: var(--sky); font-size: 180px; }
  .divider h2 { left: 576px; top: 430px; color: var(--navy); }
  .divider p { left: 576px; top: 560px; color: var(--gray); opacity: 1; }
  .end { padding-right: 600px; }
  .end .stripe { top: 0; left: auto; right: 0; width: 600px; height: auto; background: var(--sky); }
"""),
"D_dark": ("다크", """
  /* 시안 D: 다크 — 어두운 회의실·대형 화면용. 바탕은 무채색, 강조는 하늘색 */
  :root { --line: #2A2F36; }
  .slide, .cover, .divider, .end { background: #101418; color: #EDEFF2; }
  .cover .tag { color: var(--sky); }
  .head h2 { color: #fff; }
  .toc div { color: #fff; }
  .divider .num { color: var(--sky); }
  .divider p { opacity: .7; }
  .card { border-color: var(--line); }
  .card h3 { color: #fff; }
  .card.dark { background: var(--navy); border-color: var(--navy); }
  td { border-color: var(--line); }
  tr:nth-child(even) td { background: #161B22; }
  .kpi { background: #161B22; }
  .kpi .v { color: #fff; }
  .note { background: #161B22; }
  .foot .no { color: var(--sky); }
  .end p { color: var(--sky); }
"""),
"E_gauge": ("게이지", """
  /* 테마 E: 게이지 — 바닥 장식 띠를 발표 진행 게이지로 바꾼다. 장이 넘어갈수록 남색이 차오른다.
     본문은 바닥글 위 게이지, 간지는 큰 게이지와 진행률, 마무리는 가득 찬 게이지. */
  .foot { height: 96px; }
  .body { bottom: 96px; }
  .foot::before { height: 12px; background: var(--line); }
  .foot::after { content: ""; position: absolute; top: 0; left: 0; height: 12px; width: calc(var(--progress) * 100%);
    background: linear-gradient(90deg, var(--navy) calc(100% - 40px), var(--sky) 0); }
  .foot .no::after { content: " / " attr(data-total); color: var(--gray); font-weight: 400; }
  .divider::before { content: ""; position: absolute; left: 200px; top: 840px; width: 1520px; height: 24px; background: rgba(255,255,255,.35); }
  .divider::after { content: ""; position: absolute; left: 200px; top: 840px; height: 24px; width: calc(var(--progress) * 1520px);
    background: var(--navy); }
  .divider p { top: 690px; }
  .end .stripe { height: 24px; background: var(--sky); }
  @media screen {
    .slide.on .foot::after { animation: gauge-foot .8s ease-out both; }
    .slide.on.divider::after { animation: gauge-divider .8s ease-out both; }
    .slide.on.end .stripe { animation: gauge-end .8s ease-out both; }
  }
  @keyframes gauge-foot { from { width: calc(var(--prev) * 100%); } to { width: calc(var(--progress) * 100%); } }
  @keyframes gauge-divider { from { width: calc(var(--prev) * 1520px); } to { width: calc(var(--progress) * 1520px); } }
  @keyframes gauge-end { from { width: calc(var(--prev) * 100%); } to { width: 100%; } }
"""),
"F_plain": ("기본 서식", """
  /* 테마 F: 기본 서식 — 장식 없음. 제목·본문은 검정, 색은 글머리 기호·강조 글자·쪽 번호·표 머리에만.
     변환하면 이 글자 서식이 PowerPoint 마스터가 되고, --potx로 PowerPoint 서식 파일도 만든다. */
  .cover, .divider, .end { background: #fff; color: var(--ink); }
  .cover .bar, .end .stripe, .head::before, .foot::before { display: none; }
  .cover .sub, .cover .meta, .divider p { opacity: 1; }
  .cover .meta b { color: var(--ink); }
  .head { border-bottom: 0; }
  .head h2, .card h3, .card.dark h3, .kpi .v, .end h1 { color: var(--ink); }
  .foot .no { font-weight: 400; color: var(--gray); }
  ul.bul ul, .card.dark ul.bul ul { color: var(--ink); }
  ul.bul ul li::before { color: var(--gray); }
  .divider .num { color: var(--sky); }
  .card h3 { border-bottom: 0; padding-bottom: 0; }
  .card.dark { background: none; color: var(--ink); border-color: var(--line); }
  .kpi { background: none; border-top: 2px solid var(--line); padding: 40px 0; }
  .kpi:nth-child(n) { border-color: var(--line); }
  .note { background: none; border-left-width: 6px; }
  .end p { color: var(--gray); }
"""),
}


base = BASE.read_text(encoding="utf-8")
for key, (name, css) in VARIANTS.items():
    html = base.replace("<title>SYSONG_PPT_THEME A_basic</title>", f"<title>SYSONG_PPT_THEME {key}</title>")
    html = html.replace("</head>", f"<style>{css}</style>\n</head>", 1)
    out = ASSETS / f"SYSONG_PPT_THEME_{key}.html"
    out.write_text(html, encoding="utf-8", newline="")
    print(out.name)
