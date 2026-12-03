"""SYSONG 발표 HTML을 편집 가능한 PPTX로 만들고, 그 PPTX로 PDF를 만든다.

사용법
  python convert.py deck.html [-o 출력폴더]   HTML → PPTX → PDF
  python convert.py deck.pptx [-o 출력폴더]   PPT에서 고친 PPTX → PDF

PPTX 구성 (슬라이드마다)
- 배경 그림: 글자를 지우고 렌더링한 슬라이드 (색 면, 띠, 게이지, 표 선, 배지 등 장식)
- 텍스트 상자: HTML의 글자를 같은 위치·크기·색·굵기로 옮긴 것. PowerPoint에서 바로 고칠 수 있다.
- 발표자 노트: <aside class="desc"> 설명
ponytail: 장식은 배경 그림이라 PPT에서 옮기거나 늘릴 수 없다. 장 추가·배치 변경은 HTML에서 하고 다시 변환한다.

PDF는 PowerPoint(없으면 LibreOffice)로 PPTX를 저장해 만든다. 그래서 PPT에서 고친 내용이 PDF에 그대로 들어간다.
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from html import unescape
from pathlib import Path

import pymupdf
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

EMU = 6350  # 1px. 1920px = 12192000 EMU = 13.333in
FONT = "Pretendard"
ALIGN = {"center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT, "end": PP_ALIGN.RIGHT, "justify": PP_ALIGN.JUSTIFY}

BROWSERS = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    shutil.which("msedge") or "",
    shutil.which("google-chrome") or "",
    shutil.which("chromium") or "",
]

# 화면 보기 도구를 끄고 모든 슬라이드를 1920x1080 원래 크기로 펼친다.
FLAT_CSS = """<style>
*{animation:none!important;transition:none!important}
.ui-bar,.ui-panel{display:none!important}
html,body{height:auto!important;overflow:visible!important}
.slide{position:relative!important;left:0!important;top:0!important;transform:none!important;zoom:1!important;
  margin:0!important;box-shadow:none!important;outline:none!important}
</style>"""
HIDE_TEXT_CSS = "<style>*{color:transparent!important;text-shadow:none!important}</style>"

# 슬라이드별 글자 덩어리(블록)의 위치와 글자 조각(run)의 스타일을 읽어 <html data-layout>에 남긴다.
LAYOUT_JS = r"""<script>
(async () => {
  await document.fonts.ready;
  document.body.classList.add('all');  // 전체 보기: 모든 슬라이드를 표시 (zoom은 FLAT_CSS가 1로 고정)
  const alphaOf = (el, stop) => { let a = 1; for (; el && el !== stop; el = el.parentElement) a *= +getComputedStyle(el).opacity; return a; };
  const run = (t, st, a) => ({ t, c: st.color, fs: parseFloat(st.fontSize), fw: +st.fontWeight, ls: parseFloat(st.letterSpacing) || 0, a });
  const pseudo = (el, w) => {
    const st = getComputedStyle(el, w), c = st.content;
    if (!c || c === 'none' || c === 'normal' || st.display === 'none' || st.position === 'absolute' || st.position === 'fixed') return null;
    let s = ''; c.replace(/"((?:[^"\\]|\\.)*)"|attr\(([\w-]+)\)/g, (_, q, n) => s += q != null ? q : (el.getAttribute(n) || ''));
    return s ? [s, st] : null;
  };
  function collect(el, a, runs, nodes) {
    const pre = pseudo(el, '::before'); if (pre) runs.push(run(pre[0], pre[1], a));
    for (const n of el.childNodes) {
      if (n.nodeType === 3) { runs.push(run(n.data, getComputedStyle(el), a)); nodes.push(n); continue; }
      if (n.nodeType !== 1) continue;
      const st = getComputedStyle(n);
      if (st.display === 'none' || st.visibility === 'hidden') continue;
      if (n.tagName === 'BR') runs.push(run('\n', st, a));
      else if (st.display === 'inline') {
        // ponytail: 인라인 좌우 여백은 공백 하나로 근사한다
        if (parseFloat(st.marginLeft) > 0) runs.push(run(' ', st, a));
        collect(n, a * +st.opacity, runs, nodes);
        if (parseFloat(st.marginRight) > 0) runs.push(run(' ', st, a));
      }
    }
    const post = pseudo(el, '::after'); if (post) runs.push(run(post[0], post[1], a));
  }
  const out = [...document.querySelectorAll('.slide')].map(s => {
    const o = s.getBoundingClientRect(), blocks = [];
    for (const el of s.querySelectorAll('*')) {
      const st = getComputedStyle(el);
      if (st.display === 'inline' || st.display === 'none' || el.closest('.desc')) continue;
      const runs = [], nodes = [];
      collect(el, alphaOf(el, s.parentElement), runs, nodes);
      if (!runs.some(r => r.t.trim())) continue;
      const rects = nodes.flatMap(n => { const r = document.createRange(); r.selectNodeContents(n); return [...r.getClientRects()]; })
        .filter(r => r.width && r.height);
      if (!rects.length) continue;
      const b = el.getBoundingClientRect(), px = v => parseFloat(v) || 0;
      const x0 = Math.min(...rects.map(r => r.left)), x1 = Math.max(...rects.map(r => r.right));
      const y0 = Math.min(...rects.map(r => r.top)), first = rects.find(r => r.top === y0);
      const lh = st.lineHeight === 'normal' ? first.height : px(st.lineHeight);
      const cx = b.left + px(st.borderLeftWidth) + px(st.paddingLeft);
      const cw = b.right - px(st.borderRightWidth) - px(st.paddingRight) - cx;
      const lines = new Set(rects.map(r => Math.round(r.top + r.height / 2))).size;
      // ::before 글자(예: "– ")는 텍스트 노드보다 앞에서 시작하므로 내용 영역 왼쪽부터 잡는다.
      const left = pseudo(el, '::before') ? Math.min(x0, cx) : x0;
      blocks.push({ x: left - o.left, y: y0 - (lh - first.height) / 2 - o.top, w: x1 - left, lh, lines,
        cx: cx - o.left, cw, align: st.textAlign, runs });
    }
    return { notes: (s.querySelector('.desc')?.textContent || '').replace(/\s+/g, ' ').trim(), blocks };
  });
  document.documentElement.setAttribute('data-layout', JSON.stringify(out));
})();
</script>"""


def find_browser():
    for b in BROWSERS:
        if b and os.path.exists(b):
            return b
    sys.exit("Edge 또는 Chrome을 찾지 못했습니다.")


def headless(args, profile):
    return subprocess.run([
        find_browser(), "--headless=new", "--disable-gpu", "--no-first-run", f"--user-data-dir={profile}",
        "--window-size=1920,1080", "--virtual-time-budget=10000",  # 웹 글꼴 로딩 대기
        *args], check=True, capture_output=True, timeout=180).stdout


def variant(html: Path, tmp: Path, name: str, extra: str) -> Path:
    """원본에 <base>(상대 경로 유지)와 추가 CSS/JS를 넣은 임시 사본."""
    src = html.read_text(encoding="utf-8")
    src = src.replace("<head>", f'<head><base href="{html.parent.as_uri()}/">', 1)
    i = src.rindex("</head>")
    p = tmp / name
    p.write_text(src[:i] + FLAT_CSS + extra + src[i:], encoding="utf-8")
    return p


def read_layout(html: Path, tmp: Path):
    dom = headless(["--dump-dom", variant(html, tmp, "layout.html", LAYOUT_JS).as_uri()], tmp / "p1")
    m = re.search(rb'data-layout="([^"]*)"', dom)
    if not m:
        sys.exit("슬라이드 배치를 읽지 못했습니다.")
    return json.loads(unescape(m.group(1).decode("utf-8")))


def render_backgrounds(html: Path, tmp: Path):
    pdf = tmp / "bg.pdf"
    headless(["--no-pdf-header-footer", f"--print-to-pdf={pdf}",
              variant(html, tmp, "bg.html", HIDE_TEXT_CSS).as_uri()], tmp / "p2")
    pngs = []
    with pymupdf.open(pdf) as doc:
        for k, page in enumerate(doc):
            png = tmp / f"bg{k:03}.png"
            page.get_pixmap(matrix=pymupdf.Matrix(1920 / page.rect.width, 1920 / page.rect.width)).save(png)
            pngs.append(png)
    return pngs


def rgba(css: str):
    v = [float(x) for x in re.findall(r"[\d.]+", css)]
    return RGBColor(*(round(c) for c in v[:3])), (v[3] if len(v) > 3 else 1)


def clean_runs(runs):
    """HTML처럼 공백을 접는다: 연속 공백 1개, 블록 앞뒤 공백 제거."""
    out, prev_space = [], True
    for r in runs:
        if r["t"] == "\n":
            out.append(dict(r)); prev_space = True; continue
        t = re.sub(r"\s+", " ", r["t"])
        if prev_space:
            t = t.lstrip(" ")
        if t:
            out.append({**r, "t": t}); prev_space = t.endswith(" ")
    if out and out[-1]["t"] != "\n":
        out[-1]["t"] = out[-1]["t"].rstrip(" ")
    return [r for r in out if r["t"]]


def add_text(slide, b):
    one = b["lines"] <= 1
    x, w = (b["x"], b["w"]) if one else (b["cx"], b["cw"])
    tb = slide.shapes.add_textbox(Emu(round(x * EMU)), Emu(round(b["y"] * EMU)),
                                  Emu(round(w * EMU)), Emu(round(b["lines"] * b["lh"] * EMU)))
    tf = tb.text_frame
    tf.word_wrap = not one  # 한 줄 글자는 줄바꿈 없이, 여러 줄은 HTML과 같은 폭에서 줄바꿈
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = ALIGN.get(b["align"], PP_ALIGN.LEFT)
    p.line_spacing = Pt(b["lh"] * 0.5)
    for r in clean_runs(b["runs"]):
        if r["t"] == "\n":
            p.add_line_break(); continue
        run = p.add_run()
        run.text = r["t"]
        f = run.font
        f.name, f.size, f.bold = FONT, Pt(r["fs"] * 0.5), r["fw"] >= 600
        color, a = rgba(r["c"])
        f.color.rgb = color
        rpr = run._r.get_or_add_rPr()
        rpr.find(qn("a:latin")).addnext(etree.Element(qn("a:ea"), typeface=FONT))  # 한글 글꼴
        if r["ls"]:
            rpr.set("spc", str(round(r["ls"] * 50)))  # 1px = 0.5pt, 단위 1/100pt
        if a * r["a"] < 0.999:
            alpha = etree.SubElement(rpr.find(qn("a:solidFill"))[0], qn("a:alpha"))
            alpha.set("val", str(round(a * r["a"] * 100000)))


def html_to_pptx(html: Path, pptx: Path):
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        layout = read_layout(html, tmp)
        pngs = render_backgrounds(html, tmp)
        if len(pngs) != len(layout):
            sys.exit(f"슬라이드 {len(layout)}장인데 배경이 {len(pngs)}장입니다. 내용 넘침이나 @page 설정을 확인하세요.")
        prs = Presentation()
        prs.slide_width, prs.slide_height = Emu(1920 * EMU), Emu(1080 * EMU)
        for s, png in zip(layout, pngs):
            slide = prs.slides.add_slide(prs.slide_layouts[6])  # 빈 레이아웃
            slide.shapes.add_picture(str(png), 0, 0, prs.slide_width, prs.slide_height).name = "배경(장식)"
            for b in s["blocks"]:
                add_text(slide, b)
            if s["notes"]:
                slide.notes_slide.notes_text_frame.text = s["notes"]  # 설명 → 발표자 노트
        prs.save(pptx)
    return len(layout)


def pptx_to_pdf(pptx: Path, pdf: Path):
    if os.name == "nt":
        ps = ("$ErrorActionPreference='Stop';$a=New-Object -ComObject PowerPoint.Application;"
              "$p=$a.Presentations.Open($env:SRC,$true,$false,$false);$p.SaveAs($env:DST,32);$p.Close();"
              "if($a.Presentations.Count -eq 0){$a.Quit()}")  # 사용자가 열어 둔 PPT가 있으면 종료하지 않는다
        r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, timeout=300,
                           env={**os.environ, "SRC": str(pptx), "DST": str(pdf)})
        if r.returncode == 0 and pdf.exists():
            return
    soffice = shutil.which("soffice") or r"C:\Program Files\LibreOffice\program\soffice.exe"
    if os.path.exists(soffice):
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(pdf.parent), str(pptx)],
                       check=True, capture_output=True, timeout=300)
        if pdf.exists():
            return
    sys.exit("PDF 변환 실패: PowerPoint 또는 LibreOffice가 필요합니다.")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src", help="발표 HTML 또는 PPT에서 고친 PPTX")
    ap.add_argument("-o", "--out", help="출력 폴더 (기본: 원본과 같은 폴더)")
    a = ap.parse_args()

    src = Path(a.src).resolve()
    out = Path(a.out).resolve() if a.out else src.parent
    out.mkdir(parents=True, exist_ok=True)
    pptx, pdf = out / f"{src.stem}.pptx", out / f"{src.stem}.pdf"

    if src.suffix.lower() == ".pptx":
        if src != pptx:
            shutil.copy2(src, pptx)
        expected = len(Presentation(pptx).slides)
    else:
        expected = html_to_pptx(src, pptx)
    pptx_to_pdf(pptx, pdf)

    with pymupdf.open(pdf) as doc:
        pages, rect = len(doc), doc[0].rect
    ratio_ok = abs(rect.width / rect.height - 16 / 9) < 0.01
    print(f"PPTX: {pptx}\nPDF : {pdf}\n슬라이드 {expected}장 / PDF {pages}페이지 / 페이지 비율 16:9={ratio_ok}")
    if pages != expected or not ratio_ok:
        sys.exit("경고: 슬라이드 수 또는 비율이 맞지 않습니다.")


if __name__ == "__main__":
    main()
