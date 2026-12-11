"""SYSONG 발표 HTML을 편집 가능한 PPTX로 만들고, 그 PPTX로 PDF를 만든다.

사용법
  python convert.py deck.html [-o 출력폴더]   HTML → PPTX → PDF
  python convert.py deck.pptx [-o 출력폴더]   PPT에서 고친 PPTX → PDF
  --potx 경로                                 PowerPoint 서식 파일(.potx)도 만든다

테마·마스터: HTML의 브랜드 색(--navy·--sky·--gray·--ink), Pretendard, 가장 흔한 제목·글머리 서식을
PowerPoint 테마 색·글꼴·마스터 글자 서식으로 넣는다. 그래서 PPT에서 새 슬라이드를 추가해도 같은 서식이 된다.

PPTX 구성 (슬라이드마다)
- 슬라이드 배경: 글자와 아래 개체를 뺀 장식(색 띠, 게이지, 제목 막대 등)만 그린 그림. 선택되지 않는다.
- 제목: 슬라이드 제목 개체(h1/h2). 개요 보기·PDF 책갈피·접근성 검사에 쓰인다.
- 글머리 목록: 목록 하나가 텍스트 상자 하나. Enter로 항목 추가, Tab/Shift+Tab으로 수준 변경.
- 표: PowerPoint 표. 행 추가·열 폭 변경 가능.
- 카드·수치 상자·결론 상자·배지: PowerPoint 도형. 배지와 결론 상자는 도형 안에 글자가 들어 있다.
- 그 밖의 글자: 텍스트 상자 (줄바꿈 켜짐, 옆 요소까지의 폭)
- 발표자 노트: <aside class="desc"> 설명
ponytail: 둥근 모서리·그림자·그라데이션 상자, 가상 요소(::before/::after) 장식은 배경 그림으로 둔다.
ponytail: 표의 colspan/rowspan은 지원하지 않는다. 필요해지면 병합 셀을 추가한다.

PDF는 PowerPoint(없으면 LibreOffice)로 PPTX를 저장해 만든다. 그래서 PPT에서 고친 내용이 PDF에 그대로 들어간다.
"""
import argparse
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from html import unescape
from pathlib import Path

import pymupdf
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

BASE = Path(__file__).resolve().with_name("base_16x9.pptx")
EMU = 6350  # 1px. 1920px = 12192000 EMU = 13.333in
FONT = "Pretendard"
BULLET_FONT = "Malgun Gothic"  # ■ – — 글리프가 있는 기본 글꼴
NO_TABLE_STYLE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # 스타일 없음, 눈금 없음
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
# 배경 그림용: 글자와 PowerPoint 개체로 옮기는 요소를 지운다.
BG_CSS = """<style>
*{color:transparent!important;text-shadow:none!important}
[data-native=box],[data-native=table],[data-native=table] *{background:transparent!important;border-color:transparent!important;box-shadow:none!important}
[data-native=list] li::before,[data-native=list] li::after{visibility:hidden!important}
</style>"""

# 요소 분류(data-native)와, 배치 읽기 모드일 때 슬라이드별 개체 목록을 <html data-layout>에 남긴다.
JS = r"""<script>
(() => {
const px = v => parseFloat(v) || 0;
const solid = c => { const m = (c || '').match(/[\d.]+/g); return !!m && (m.length < 4 || +m[3] > 0); };
const hasPseudo = el => ['::before', '::after'].some(w => { const c = getComputedStyle(el, w).content; return c && c !== 'none' && c !== 'normal'; });
// 테두리·채우기가 단색인 상자만 도형으로 옮긴다. 그라데이션·둥근 모서리·가상 요소 장식이 있으면 배경 그림에 둔다.
function boxInfo(el, st) {
  if (st.backgroundImage !== 'none' || px(st.borderTopLeftRadius) || hasPseudo(el)) return null;
  const fill = solid(st.backgroundColor) ? st.backgroundColor : null;
  const sides = ['Top', 'Right', 'Bottom', 'Left'].map(k => {
    const w = px(st[`border${k}Width`]), c = st[`border${k}Color`], s = st[`border${k}Style`];
    return w > 0 && s !== 'none' && s !== 'hidden' && solid(c) ? { w, c } : null;
  });
  if (!fill && !sides.some(Boolean)) return null;
  const uniform = sides.every(b => b && b.w === sides[0].w && b.c === sides[0].c);
  return { fill, sides, uniform };
}
function mark() {
  for (const s of document.querySelectorAll('.slide')) for (const el of s.querySelectorAll('*')) {
    if (el.closest('.desc') || getComputedStyle(el).display === 'none') continue;
    if (el.tagName === 'TABLE') { el.dataset.native = 'table'; continue; }
    if (el.closest('[data-native=list]')) continue;
    if (/^(UL|OL)$/.test(el.tagName)) { el.dataset.native = 'list'; continue; }
    if (el.closest('table') && (/^(TBODY|THEAD|TFOOT|TR|TD|TH|CAPTION|COL|COLGROUP)$/.test(el.tagName) || !el.closest('td, th'))) continue;
    if (boxInfo(el, getComputedStyle(el))) el.dataset.native = 'box';
  }
}
document.addEventListener('DOMContentLoaded', mark);
if (!window.__LAYOUT__) return;

const alphaOf = (el, stop) => { let a = 1; for (; el && el !== stop; el = el.parentElement) a *= +getComputedStyle(el).opacity; return a; };
const run = (t, st, a) => ({ t, c: st.color, fs: px(st.fontSize), fw: +st.fontWeight, ls: px(st.letterSpacing), a });
const pseudoText = (el, w) => {
  const st = getComputedStyle(el, w), c = st.content;
  if (!c || c === 'none' || c === 'normal' || st.display === 'none' || st.position === 'absolute' || st.position === 'fixed') return null;
  let s = ''; c.replace(/"((?:[^"\\]|\\.)*)"|attr\(([\w-]+)\)/g, (_, q, n) => s += q != null ? q : (el.getAttribute(n) || ''));
  return s ? [s, st] : null;
};
// 요소 안의 인라인 글자만 모은다. 블록 자식은 따로 처리한다.
function collect(el, a, runs, nodes, skipBefore) {
  const pre = !skipBefore && pseudoText(el, '::before'); if (pre) runs.push(run(pre[0], pre[1], a));
  for (const n of el.childNodes) {
    if (n.nodeType === 3) { runs.push(run(n.data, getComputedStyle(el), a)); nodes.push(n); continue; }
    if (n.nodeType !== 1) continue;
    const st = getComputedStyle(n);
    if (st.display === 'none' || st.visibility === 'hidden') continue;
    if (n.tagName === 'BR') runs.push(run('\n', st, a));
    else if (st.display === 'inline') {
      // ponytail: 인라인 좌우 여백은 공백 하나로 근사한다
      if (px(st.marginLeft) > 0) runs.push(run(' ', st, a));
      collect(n, a * +st.opacity, runs, nodes);
      if (px(st.marginRight) > 0) runs.push(run(' ', st, a));
    }
  }
  const post = pseudoText(el, '::after'); if (post) runs.push(run(post[0], post[1], a));
}
const textRects = nodes => nodes.flatMap(n => { const r = document.createRange(); r.selectNodeContents(n); return [...r.getClientRects()]; })
  .filter(r => r.width && r.height);
// 글자 줄 정보: 첫 줄 위(줄 높이 기준), 마지막 줄 아래, 줄 수, 글자 왼쪽·오른쪽
function lineInfo(rects, lh) {
  const sorted = [...rects].sort((p, q) => p.top - q.top);
  let lines = 0, bottom = -1e9, firstH = 0;
  for (const r of sorted) { if (r.top >= bottom - 2) { lines++; if (lines === 1) firstH = r.height; bottom = r.bottom; } else bottom = Math.max(bottom, r.bottom); }
  const top = sorted[0].top, maxB = Math.max(...rects.map(r => r.bottom));
  return { top: top - (lh - firstH) / 2, bottom: maxB + Math.max(0, (lh - firstH) / 2), lines,
    left: Math.min(...rects.map(r => r.left)), right: Math.max(...rects.map(r => r.right)) };
}
const lhOf = (st, rects) => st.lineHeight === 'normal' ? Math.max(...rects.map(r => r.height)) : px(st.lineHeight);
const content = (el, st) => { const b = el.getBoundingClientRect();
  const l = b.left + px(st.borderLeftWidth) + px(st.paddingLeft), t = b.top + px(st.borderTopWidth) + px(st.paddingTop);
  return { l, t, r: b.right - px(st.borderRightWidth) - px(st.paddingRight), b: b.bottom - px(st.borderBottomWidth) - px(st.paddingBottom) }; };

function textItem(el, st, o, runs, nodes) {
  const rects = textRects(nodes); if (!rects.length) return null;
  const lh = lhOf(st, rects), li = lineInfo(rects, lh);
  const own = el.getBoundingClientRect(), par = el.parentElement, pst = getComputedStyle(par), pc = content(par, pst);
  let x = pseudoText(el, '::before') ? Math.min(li.left, content(el, st).l) : li.left, right = pc.r, align = st.textAlign;
  // 부모 안에서 가운데 놓인 글자는 부모 폭 전체에 가운데 정렬로 둔다 (글자가 늘어도 가운데 유지)
  if (Math.abs((own.left + own.right) / 2 - (pc.l + pc.r) / 2) < 2 && own.width < pc.r - pc.l - 2) { x = pc.l; align = 'center'; }
  else {
    // 같은 줄 오른쪽에 다른 요소가 있으면 그 앞까지만 쓴다
    // 뒤따르는 형제(요소·글자)와 블록 자식(예: 바닥글의 쪽번호)이 같은 줄에 있으면 그 앞까지만 쓴다
    const next = []; for (let k = el.nextSibling; k; k = k.nextSibling) next.push(k);
    for (const k of [...next, ...el.children]) {
      let r;
      if (k.nodeType === 1) r = k.getBoundingClientRect();
      else if (k.nodeType === 3 && k.data.trim()) { const g = document.createRange(); g.selectNodeContents(k); r = g.getBoundingClientRect(); }
      if (r && r.width && r.top < li.bottom && r.bottom > li.top && r.left >= li.right - 1) right = Math.min(right, r.left);
    }
    if (/right|end/.test(align)) { x = Math.min(x, content(el, st).l); right = Math.max(li.right, content(el, st).r); }
    // 부모 오른쪽 끝에 붙은 글자(구역 표시·쪽번호)는 오른쪽 정렬해 길어지면 왼쪽으로 늘어나게 한다
    else if (Math.abs(own.right - pc.r) < 2 && own.left > pc.l + 2
      && (content(el, st).r - content(el, st).l) - (li.right - li.left) < 4) align = 'right';  // 글자 폭에 맞춰 줄어든 요소만
  }
  // 폭 여유가 없는 한 줄 글자는 줄바꿈을 끈다 (PowerPoint 글꼴이 조금 넓어도 두 줄로 깨지지 않게)
  const nowrap = li.lines === 1 && (Math.max(right, li.right) - x) - (li.right - li.left) < 8;
  return { type: 'text', title: el.matches('h1, h2') && !el.closest('table'), x: x - o.left, y: li.top - o.top,
    w: Math.max(right, li.right) - x, h: li.bottom - li.top, lh, align, nowrap, runs, name: el.textContent.trim().slice(0, 16) };
}

function listItem(ul, o, a) {
  const ust = getComputedStyle(ul), c = content(ul, ust), paras = [];
  for (const li of ul.querySelectorAll('li')) {
    const st = getComputedStyle(li); if (st.display === 'none') continue;
    const runs = [], nodes = []; collect(li, a * alphaOf(li, ul), runs, nodes, true);
    const rects = textRects(nodes); if (!rects.length) continue;
    const lh = lhOf(st, rects), info = lineInfo(rects, lh), b = getComputedStyle(li, '::before'), lc = content(li, st);
    let marker = null;
    if (b.content && b.content !== 'none' && b.display !== 'none') {
      const pt = pseudoText(li, '::before');
      if (pt) marker = { kind: 'text', ch: pt[0].trim(), color: b.color, x: lc.l };
      else if (b.position === 'absolute' && solid(b.backgroundColor))
        marker = { kind: 'box', color: b.backgroundColor, w: px(b.width), h: px(b.height), x: li.getBoundingClientRect().left + px(st.borderLeftWidth) + px(b.left) };
    }
    let level = 0; for (let p = li.parentElement; p !== ul; p = p.parentElement) if (p.tagName === 'LI') level++;
    paras.push({ level, runs, lh, align: st.textAlign, top: info.top, bottom: info.bottom, marL: info.left - c.l,
      ind: marker ? marker.x - info.left : 0, marker, fs: px(st.fontSize), fw: +st.fontWeight, color: st.color });
  }
  if (!paras.length) return null;
  const y = paras[0].top;
  paras.forEach((p, k) => { p.before = k ? Math.max(0, p.top - paras[k - 1].bottom) : 0; });
  return { type: 'list', x: c.l - o.left, y: y - o.top, w: c.r - c.l, h: Math.max(ul.getBoundingClientRect().bottom, paras.at(-1).bottom) - y, paras };
}

function tableItem(t, o, a) {
  const r = t.getBoundingClientRect();
  const rows = [...t.rows].map(tr => ({ h: tr.getBoundingClientRect().height, cells: [...tr.cells].map(td => {
    const st = getComputedStyle(td), runs = [], nodes = []; collect(td, a, runs, nodes);
    const rects = textRects(nodes), info = boxInfo(td, st);
    return { w: td.getBoundingClientRect().width, runs: rects.length ? runs : [], lh: rects.length ? lhOf(st, rects) : px(st.fontSize) * 1.2,
      fill: info && info.fill, sides: info ? info.sides : [null, null, null, null],
      pad: ['Top', 'Right', 'Bottom', 'Left'].map(k => px(st[`padding${k}`])), align: st.textAlign, valign: st.verticalAlign,
      fs: px(st.fontSize) };
  }) }));
  return { type: 'table', x: r.left - o.left, y: r.top - o.top, w: r.width, h: r.height, rows };
}

function boxItem(el, st, o, a) {
  const b = el.getBoundingClientRect(), info = boxInfo(el, st);
  const item = { type: 'box', x: b.left - o.left, y: b.top - o.top, w: b.width, h: b.height, ...info,
    border: ['Top', 'Right', 'Bottom', 'Left'].map(k => px(st[`border${k}Width`])),
    pad: ['Top', 'Right', 'Bottom', 'Left'].map(k => px(st[`padding${k}`])), name: el.className || el.tagName };
  // 도형이 있고 블록 자식 없이 글자만 담은 상자(배지·결론 상자)는 글자를 도형 안에 넣는다
  const runs = [], nodes = []; collect(el, a, runs, nodes);
  const blockKids = [...el.children].some(k => getComputedStyle(k).display !== 'inline' && k.textContent.trim());
  const rects = textRects(nodes);
  if ((info.fill || info.uniform) && rects.length && !blockKids) {
    const lh = lhOf(st, rects), li = lineInfo(rects, lh);
    const badge = /inline-block/.test(st.display);
    item.text = { runs, lh, align: badge ? 'center' : st.textAlign, nowrap: badge, top: li.top - b.top };
  }
  return item;
}

(async () => {
  // mark()가 먼저 돌도록 문서 로딩을 기다린다 (글꼴이 캐시에 있으면 fonts.ready가 더 빨리 끝난다)
  if (document.readyState === 'loading') await new Promise(r => document.addEventListener('DOMContentLoaded', r));
  await document.fonts.ready;
  document.body.classList.add('all');  // 전체 보기: 모든 슬라이드를 표시 (zoom은 FLAT_CSS가 1로 고정)
  const out = [...document.querySelectorAll('.slide')].map(s => {
    const o = s.getBoundingClientRect(), items = [];
    for (const el of s.querySelectorAll('*')) {
      const st = getComputedStyle(el), kind = el.dataset.native;
      if (el.closest('.desc') || st.display === 'none') continue;
      const a = alphaOf(el, s.parentElement);
      if (kind === 'table') { items.push(tableItem(el, o, a)); continue; }
      if (kind === 'list') { const it = listItem(el, o, a); if (it) items.push(it); continue; }
      if (el.closest('[data-native=list]') || (el.closest('table') && kind !== 'box')) continue;
      if (kind === 'box') { const it = boxItem(el, st, o, a); items.push(it); if (it.text) continue; }
      if (st.display === 'inline') continue;
      const runs = [], nodes = []; collect(el, a, runs, nodes);
      if (!runs.some(r => r.t.trim())) continue;
      const it = textItem(el, st, o, runs, nodes); if (it) items.push(it);
    }
    return { notes: (s.querySelector('.desc')?.textContent || '').replace(/\s+/g, ' ').trim(), items };
  });
  const probe = document.body.appendChild(document.createElement('i'));
  const vars = Object.fromEntries(['navy', 'sky', 'gray', 'ink'].map(k => { probe.style.color = `var(--${k})`; return [k, getComputedStyle(probe).color]; }));
  probe.remove();
  document.documentElement.setAttribute('data-vars', JSON.stringify(vars));
  document.documentElement.setAttribute('data-layout', JSON.stringify(out));
})();
})();
</script>"""


def headless(args, profile, made=None):
    """헤드리스 Edge/Chrome 실행. 결과(출력 또는 made 파일)가 없으면 다음 브라우저로 넘어간다 (업데이트 중인 Edge 등)."""
    for k, b in enumerate(dict.fromkeys(b for b in BROWSERS if b and os.path.exists(b))):
        out = subprocess.run([
            b, "--headless=new", "--disable-gpu", "--no-first-run", f"--user-data-dir={profile}-{k}",  # 브라우저마다 따로
            "--window-size=1920,1080", "--virtual-time-budget=10000",  # 웹 글꼴 로딩 대기
            *args], capture_output=True, timeout=180).stdout
        if (made.exists() if made else out.strip()):
            return out
    sys.exit("Edge 또는 Chrome 헤드리스 실행에 실패했습니다.")


def variant(html: Path, tmp: Path, name: str, extra: str) -> Path:
    """원본에 <base>(상대 경로 유지)와 추가 CSS/JS를 넣은 임시 사본."""
    src = html.read_text(encoding="utf-8")
    src = src.replace("<head>", f'<head><base href="{html.parent.as_uri()}/">', 1)
    i = src.rindex("</head>")
    p = tmp / name
    p.write_text(src[:i] + FLAT_CSS + extra + src[i:], encoding="utf-8")
    return p


def read_layout(html: Path, tmp: Path):
    page = variant(html, tmp, "layout.html", "<script>window.__LAYOUT__=1</script>" + JS)
    dom = headless(["--dump-dom", page.as_uri()], tmp / "p1")
    m, v = re.search(rb'data-layout="([^"]*)"', dom), re.search(rb'data-vars="([^"]*)"', dom)
    if not m:
        sys.exit("슬라이드 배치를 읽지 못했습니다.")
    return json.loads(unescape(m.group(1).decode("utf-8"))), json.loads(unescape(v.group(1).decode("utf-8")))


def render_backgrounds(html: Path, tmp: Path):
    pdf = tmp / "bg.pdf"
    headless(["--no-pdf-header-footer", f"--print-to-pdf={pdf}", variant(html, tmp, "bg.html", BG_CSS + JS).as_uri()], tmp / "p2", pdf)
    pngs = []
    with pymupdf.open(pdf) as doc:
        for k, page in enumerate(doc):
            png = tmp / f"bg{k:03}.png"
            page.get_pixmap(matrix=pymupdf.Matrix(1920 / page.rect.width, 1920 / page.rect.width)).save(png)
            pngs.append(png)
    return pngs


# ---------- PPTX 작성 ----------

def E(v):
    return Emu(round(v * EMU))


def rgba(css: str):
    v = [float(x) for x in re.findall(r"[\d.]+", css)]
    return RGBColor(*(round(c) for c in v[:3])), (v[3] if len(v) > 3 else 1)


def srgb(css: str, alpha=1.0):
    color, a = rgba(css)
    el = etree.Element(qn("a:srgbClr"), val=str(color))
    if a * alpha < 0.999:
        etree.SubElement(el, qn("a:alpha"), val=str(round(a * alpha * 100000)))
    return el


def solid_fill(css, alpha=1.0):
    f = etree.Element(qn("a:solidFill"))
    f.append(srgb(css, alpha))
    return f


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


def set_rpr(rpr, r, default=None):
    """글자 조각 서식. default(목록 수준 기본값)와 같은 값은 생략해 Tab으로 수준을 바꾸면 그 수준 서식을 따르게 한다."""
    d = default or {}
    for tag in ("a:solidFill", "a:latin", "a:ea"):
        for old in rpr.findall(qn(tag)):
            rpr.remove(old)
    if r["fs"] != d.get("fs"):
        rpr.set("sz", str(round(r["fs"] * 50)))  # 1px = 0.5pt, 단위 1/100pt
    if (r["fw"] >= 600) != (d.get("fw", 400) >= 600) or not d:
        rpr.set("b", "1" if r["fw"] >= 600 else "0")
    if r["ls"]:
        rpr.set("spc", str(round(r["ls"] * 50)))
    kids = []
    if r["c"] != d.get("color") or r["a"] < 0.999:
        kids.append(solid_fill(r["c"], r["a"]))
    if not d:
        kids += [etree.Element(qn("a:latin"), typeface=FONT), etree.Element(qn("a:ea"), typeface=FONT)]
    for k in reversed(kids):  # solidFill → latin → ea 순서, 다른 자식보다 앞
        rpr.insert(0, k)


def fill_paragraph(p, runs, default=None):
    for r in clean_runs(runs):
        if r["t"] == "\n":
            p.add_line_break(); continue
        run = p.add_run()
        run.text = r["t"]
        set_rpr(run._r.get_or_add_rPr(), r, default)


def setup_tf(tf, margins=(0, 0, 0, 0), anchor=MSO_ANCHOR.TOP, wrap=True):
    tf.word_wrap = wrap
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_top, tf.margin_right, tf.margin_bottom, tf.margin_left = (E(m) for m in margins)
    tf.vertical_anchor = anchor


def write_text(tf, runs, lh, align):
    p = tf.paragraphs[0]
    p.alignment = ALIGN.get(align, PP_ALIGN.LEFT)
    p.line_spacing = Pt(lh * 0.5)
    fill_paragraph(p, runs)


def plain(shape):
    """python-pptx 기본 도형의 테마 스타일(그림자·윤곽선 등)을 없앤다."""
    st = shape._element.find(qn("p:style"))
    if st is not None:
        shape._element.remove(st)
    return shape


def add_rect(slide, x, y, w, h, fill, name, line=None):
    shp = plain(slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, E(x), E(y), E(max(w, 0.5)), E(max(h, 0.5))))
    shp.name = name
    sppr = shp._element.spPr
    if fill:
        shp.fill.solid()
        sppr.replace(sppr.find(qn("a:solidFill")), solid_fill(fill))
    else:
        shp.fill.background()
    if line:
        shp.line.width = E(line[0])
        shp.line.fill.solid()
        ln = sppr.find(qn("a:ln"))
        ln.replace(ln.find(qn("a:solidFill")), solid_fill(line[1]))
    else:
        shp.line.fill.background()
    return shp


def add_box(slide, it):
    x, y, w, h = it["x"], it["y"], it["w"], it["h"]
    bt, br, bb, bl = it["border"]
    shp = None
    if it["uniform"]:
        bw = it["sides"][0]["w"]
        shp = add_rect(slide, x + bw / 2, y + bw / 2, w - bw, h - bw, it["fill"], "상자", (bw, it["sides"][0]["c"]))
        inset = [bw / 2 + p for p in it["pad"]]
    elif it["fill"]:
        shp = add_rect(slide, x + bl, y + bt, w - bl - br, h - bt - bb, it["fill"], "상자")
        inset = list(it["pad"])
    if not it["uniform"]:  # 한쪽 테두리는 얇은 사각형으로
        for side, s in zip("TRBL", it["sides"]):
            if s:
                geo = {"T": (x, y, w, s["w"]), "B": (x, y + h - s["w"], w, s["w"]),
                       "L": (x, y, s["w"], h), "R": (x + w - s["w"], y, s["w"], h)}[side]
                add_rect(slide, *geo, s["c"], "선")
    if shp is not None and it.get("text"):
        t = it["text"]
        shp.name = "배지" if t["align"] == "center" else "글상자"
        top = t["top"] - (it["uniform"] and it["sides"][0]["w"] / 2 or bt)
        setup_tf(shp.text_frame, (top, inset[1], 0, inset[3]), wrap=not t["nowrap"])
        write_text(shp.text_frame, t["runs"], t["lh"], t["align"])


def add_textbox(slide, it, title_used):
    if it["title"] and not title_used:
        shp = slide.shapes.title
        shp.left, shp.top, shp.width, shp.height = E(it["x"]), E(it["y"]), E(it["w"]), E(it["h"])
        shp.name = "제목"
    else:
        shp = slide.shapes.add_textbox(E(it["x"]), E(it["y"]), E(it["w"]), E(it["h"]))
        shp.name = f"텍스트: {it['name']}"
    setup_tf(shp.text_frame, wrap=not it["nowrap"])
    write_text(shp.text_frame, it["runs"], it["lh"], it["align"])
    return it["title"] and not title_used


def level_ppr(tag, p):
    """목록 수준별 서식(들여쓰기·글머리 기호·줄 간격·기본 글자) → <a:lvlNpPr>."""
    el = etree.Element(qn(tag), marL=str(round(p["marL"] * EMU)), indent=str(round(p["ind"] * EMU)))
    ln = etree.SubElement(el, qn("a:lnSpc"))
    etree.SubElement(ln, qn("a:spcPts"), val=str(round(p["lh"] * 50)))
    sb = etree.SubElement(el, qn("a:spcBef"))  # 새 항목(Enter·Tab)도 같은 간격을 갖도록 수준 기본값으로 둔다
    etree.SubElement(sb, qn("a:spcPts"), val=str(round(p["gap"] * 50)))
    m = p["marker"]
    if m:
        clr = etree.SubElement(el, qn("a:buClr"))
        clr.append(srgb(m["color"]))
        if m["kind"] == "box":
            wide = m["w"] > 2 * m["h"]
            # 글리프 크기 보정값은 맑은 고딕 기준 눈대중 (■ 높이 ≈ 0.8em, ▬ 폭 ≈ 0.8em)
            ch, pct = ("▬", m["w"] / p["fs"] / 0.8) if wide else ("■", m["h"] / p["fs"] / 0.8)
        else:
            ch, pct = m["ch"] or "–", 1.0
        etree.SubElement(el, qn("a:buSzPct"), val=str(round(min(max(pct, 0.25), 4) * 100000)))
        etree.SubElement(el, qn("a:buFont"), typeface=BULLET_FONT)
        etree.SubElement(el, qn("a:buChar"), char=ch)
    else:
        etree.SubElement(el, qn("a:buNone"))
    d = etree.SubElement(el, qn("a:defRPr"), sz=str(round(p["fs"] * 50)), b="1" if p["fw"] >= 600 else "0")
    d.append(solid_fill(p["color"]))
    d.append(etree.Element(qn("a:latin"), typeface=FONT))
    d.append(etree.Element(qn("a:ea"), typeface=FONT))
    return el


def add_list(slide, it):
    shp = slide.shapes.add_textbox(E(it["x"]), E(it["y"]), E(it["w"]), E(it["h"]))
    shp.name = "글머리 목록"
    tf = shp.text_frame
    setup_tf(tf)
    lst = tf._txBody.find(qn("a:lstStyle"))
    levels = {}
    for p in it["paras"]:
        levels.setdefault(p["level"], p)
    for lv, first in levels.items():  # 수준별 위 간격: 그 수준에서 가장 흔한 값 (첫 항목 제외)
        gaps = [round(p["before"]) for k, p in enumerate(it["paras"]) if k and p["level"] == lv]
        first["gap"] = max(set(gaps), key=gaps.count) if gaps else 0
    for lv in sorted(levels):
        lst.append(level_ppr(f"a:lvl{lv + 1}pPr", levels[lv]))
    for k, p in enumerate(it["paras"]):
        para = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        para.level = p["level"]
        before = 0 if k == 0 else round(p["before"])
        if before != levels[p["level"]]["gap"]:
            para.space_before = Pt(before * 0.5)
        if p["align"] in ALIGN:
            para.alignment = ALIGN[p["align"]]
        fill_paragraph(para, p["runs"], levels[p["level"]])


def cell_line(tag, side):
    ln = etree.Element(qn(tag), w=str(round(side["w"] * EMU)) if side else "0")
    ln.append(solid_fill(side["c"]) if side else etree.Element(qn("a:noFill")))
    return ln


def add_table(slide, it):
    rows = it["rows"]
    ncol = max(len(r["cells"]) for r in rows)
    gf = slide.shapes.add_table(len(rows), ncol, E(it["x"]), E(it["y"]), E(it["w"]), E(it["h"]))
    gf.name = "표"
    tbl = gf.table
    tbl.first_row = tbl.horz_banding = False
    style = tbl._tbl.tblPr.find(qn("a:tableStyleId"))
    if style is None:
        style = etree.SubElement(tbl._tbl.tblPr, qn("a:tableStyleId"))
    style.text = NO_TABLE_STYLE
    for j, c in enumerate(rows[0]["cells"]):
        tbl.columns[j].width = E(c["w"])
    for i, r in enumerate(rows):
        tbl.rows[i].height = E(r["h"])
        for j, c in enumerate(r["cells"]):
            cell = tbl.cell(i, j)
            pt, pr, pb, pl = c["pad"]
            cell.margin_top, cell.margin_right, cell.margin_bottom, cell.margin_left = E(pt), E(pr), E(pb), E(pl)
            cell.vertical_anchor = {"top": MSO_ANCHOR.TOP, "bottom": MSO_ANCHOR.BOTTOM}.get(c["valign"], MSO_ANCHOR.MIDDLE)
            tcpr = cell._tc.get_or_add_tcPr()
            if c["fill"]:
                cell.fill.solid()
                tcpr.replace(tcpr.find(qn("a:solidFill")), solid_fill(c["fill"]))
            else:
                cell.fill.background()
            s_t, s_r, s_b, s_l = c["sides"]
            # 테두리 없는 변은 칸 채우기 색의 1px 선으로 둔다 (PDF에서 칸 사이 흰 틈이 보이지 않게)
            seam = {"w": 1, "c": c["fill"]} if c["fill"] else None
            for k, (tag, side) in enumerate((("a:lnL", s_l), ("a:lnR", s_r), ("a:lnT", s_t), ("a:lnB", s_b))):
                tcpr.insert(k, cell_line(tag, side or seam))
            p = cell.text_frame.paragraphs[0]
            p.alignment = ALIGN.get(c["align"], PP_ALIGN.LEFT)
            p.line_spacing = Pt(c["lh"] * 0.5)
            if c["runs"]:
                fill_paragraph(p, c["runs"])
            else:  # 빈 칸도 글자 크기를 맞춰 행 높이가 커지지 않게 한다
                p._p.get_or_add_endParaRPr().set("sz", str(round(c["fs"] * 50)))


def set_background(slide, png: Path):
    """그림을 슬라이드 배경으로 넣는다. 도형이 아니라 클릭·이동되지 않는다."""
    _, rid = slide.part.get_or_add_image_part(str(png))
    bg = etree.fromstring(
        f'<p:bg xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="{rid}"/><a:srcRect/>'
        f'<a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>')
    slide._element.cSld.insert(0, bg)


SCHEME = {"ink": "tx1", "navy": "accent1", "sky": "accent2", "gray": "accent3"}


def most_common(xs, key):
    keys = [key(x) for x in xs]
    return xs[keys.index(max(keys, key=keys.count))] if xs else None


def style_master(prs, layout, brand):
    """HTML의 색·글꼴·제목·글머리 서식을 테마와 슬라이드 마스터에 넣는다.
    PowerPoint에서 새 슬라이드를 추가하거나 .potx로 쓸 때 같은 서식이 나온다.
    ponytail: 개체 위치·바탕색은 PowerPoint 기본 레이아웃 그대로 둔다."""
    rgb = {k: rgba(v)[0] for k, v in brand.items()}
    tint = lambda c: RGBColor(*((x + 255) // 2 for x in c))  # 50% 밝게 (차트용)
    colors = {"dk1": rgb["ink"], "lt1": "FFFFFF", "dk2": rgb["navy"], "lt2": "F4F8FC",
              "accent1": rgb["navy"], "accent2": rgb["sky"], "accent3": rgb["gray"],
              "accent4": tint(rgb["sky"]), "accent5": tint(rgb["navy"]), "accent6": tint(rgb["gray"]),
              "hlink": rgb["sky"], "folHlink": rgb["gray"]}
    master = prs.slide_master
    theme = master.part.part_related_by(RT.THEME)
    th = etree.fromstring(theme.blob)
    th.set("name", "SYSONG")
    cs = th.find(f".//{qn('a:clrScheme')}")
    cs.set("name", "SYSONG")
    for tag, c in colors.items():
        el = cs.find(qn(f"a:{tag}"))
        el.clear()
        etree.SubElement(el, qn("a:srgbClr"), val=str(c))
    fs = th.find(f".//{qn('a:fontScheme')}")
    fs.set("name", "SYSONG")
    for kind in ("a:majorFont", "a:minorFont"):
        f = fs.find(qn(kind))
        f.find(qn("a:latin")).attrib.clear()  # panose 등 원래 글꼴 정보 제거
        for el in (f.find(qn("a:latin")), f.find(qn("a:ea")), *[x for x in f.findall(qn("a:font")) if x.get("script") == "Hang"]):
            el.set("typeface", FONT)
    theme._blob = etree.tostring(th, xml_declaration=True, encoding="UTF-8", standalone=True)

    items = [it for s in layout for it in s["items"]]
    tx = master._element.find(qn("p:txStyles"))
    title = most_common([r for it in items if it["type"] == "text" and it["title"] for r in it["runs"][:1]],
                        lambda r: (r["fs"], r["c"], r["fw"]))
    if title:
        d = tx.find(f"{qn('p:titleStyle')}/{qn('a:lvl1pPr')}/{qn('a:defRPr')}")
        d.set("sz", str(round(title["fs"] * 50)))
        d.set("b", "1" if title["fw"] >= 600 else "0")
        d.replace(d.find(qn("a:solidFill")), solid_fill(title["c"]))
    paras = [p for it in items if it["type"] == "list" for p in it["paras"]]
    body = tx.find(qn("p:bodyStyle"))
    lv = []
    for n in (0, 1):
        ps = [p for p in paras if p["level"] == n]
        p = most_common(ps, lambda p: (p["fs"], p["color"], p["fw"], json.dumps(p["marker"], sort_keys=True)))
        if p:
            gaps = [round(q["before"]) for q in ps if q["before"] > 0]
            lv.append({**p, "gap": most_common(gaps, int) or 0})
    if lv:
        step = round((lv[-1]["marL"] - lv[0]["marL"]) * EMU) if len(lv) > 1 else 0
        for n in range(1, 10):
            src = lv[min(n, len(lv)) - 1]
            el = level_ppr(f"a:lvl{n}pPr", src)
            if n > 2:
                el.set("marL", str(int(el.get("marL")) + (n - 2) * step))
            old = body.find(qn(f"a:lvl{n}pPr"))
            old.addnext(el)
            body.remove(old)
    # 브랜드 색과 같은 색은 테마 색으로 바꾼다 (PowerPoint에서 테마 색을 바꾸면 따라간다)
    to_scheme = {str(c): SCHEME[k] for k, c in rgb.items()}
    for el in list(tx.iter(qn("a:srgbClr"))):
        if el.get("val") in to_scheme and not len(el):
            el.addnext(etree.Element(qn("a:schemeClr"), val=to_scheme[el.get("val")]))
            el.getparent().remove(el)


def save_potx(pptx: Path, potx: Path):
    """슬라이드를 뺀 PowerPoint 서식 파일(.potx)로 저장한다. 테마·마스터·레이아웃만 남는다."""
    prs = Presentation(pptx)
    ids = prs.slides._sldIdLst
    for sid in list(ids):
        prs.part.drop_rel(sid.rId)
        ids.remove(sid)
    buf = io.BytesIO()
    prs.save(buf)
    with zipfile.ZipFile(buf) as zin, zipfile.ZipFile(potx, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in zin.namelist():  # 패키지 형식만 서식 파일로 바꾼다
            d = zin.read(n)
            zout.writestr(n, d.replace(CT.PML_PRESENTATION_MAIN.encode(), CT.PML_TEMPLATE_MAIN.encode()) if n == "[Content_Types].xml" else d)


def html_to_pptx(html: Path, pptx: Path):
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as t:
        tmp = Path(t)
        layout, brand = read_layout(html, tmp)
        pngs = render_backgrounds(html, tmp)
        if len(pngs) != len(layout):
            sys.exit(f"슬라이드 {len(layout)}장인데 배경이 {len(pngs)}장입니다. 내용 넘침이나 @page 설정을 확인하세요.")
        prs = Presentation(BASE)  # PowerPoint가 만든 빈 16:9 (기본 레이아웃 11종)
        style_master(prs, layout, brand)
        title_only = prs.slide_layouts[5]  # 제목만
        for s, png in zip(layout, pngs):
            slide = prs.slides.add_slide(title_only)
            set_background(slide, png)
            title_used = False
            for it in s["items"]:
                if it["type"] == "box":
                    add_box(slide, it)
                elif it["type"] == "list":
                    add_list(slide, it)
                elif it["type"] == "table":
                    add_table(slide, it)
                else:
                    title_used |= add_textbox(slide, it, title_used)
            if not title_used:  # 제목이 없는 장은 빈 제목 개체를 지운다
                ph = slide.shapes.title
                ph._element.getparent().remove(ph._element)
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
    ap.add_argument("--potx", metavar="경로", help="PowerPoint 서식 파일(.potx)도 만든다 (슬라이드 없이 테마·마스터만)")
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
    if a.potx:
        save_potx(pptx, Path(a.potx).resolve())
        print(f"POTX: {Path(a.potx).resolve()}")

    with pymupdf.open(pdf) as doc:
        pages, rect = len(doc), doc[0].rect
    ratio_ok = abs(rect.width / rect.height - 16 / 9) < 0.01
    print(f"PPTX: {pptx}\nPDF : {pdf}\n슬라이드 {expected}장 / PDF {pages}페이지 / 페이지 비율 16:9={ratio_ok}")
    if pages != expected or not ratio_ok:
        sys.exit("경고: 슬라이드 수 또는 비율이 맞지 않습니다.")


if __name__ == "__main__":
    main()
