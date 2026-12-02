"""SYSONG 발표 HTML을 PDF와 PPTX로 변환한다.

사용법: python convert.py <slides.html> [-o 출력폴더]
- PDF: Edge/Chrome 헤드리스 인쇄 (슬라이드 1장 = 1페이지, 1920x1080)
- PPTX: PDF 각 페이지를 1920x1080 이미지로 렌더링해 16:9 슬라이드에 꽉 채움
  ponytail: PPTX는 이미지 슬라이드라 PPT에서 글자 편집 불가. 편집은 HTML에서 한다.
"""
import argparse
import os
from html import unescape
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import pymupdf
from pptx import Presentation
from pptx.util import Emu

BROWSERS = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    shutil.which("msedge") or "",
    shutil.which("google-chrome") or "",
    shutil.which("chromium") or "",
]


def find_browser():
    for b in BROWSERS:
        if b and os.path.exists(b):
            return b
    sys.exit("Edge 또는 Chrome을 찾지 못했습니다.")


def html_to_pdf(html: Path, pdf: Path):
    with tempfile.TemporaryDirectory() as profile:  # 실행 중인 브라우저와 프로필 충돌 방지
        subprocess.run([
            find_browser(), "--headless=new", "--disable-gpu", "--no-first-run",
            f"--user-data-dir={profile}", "--no-pdf-header-footer",
            "--virtual-time-budget=10000",  # 웹 글꼴 로딩 대기
            f"--print-to-pdf={pdf}", html.as_uri(),
        ], check=True, capture_output=True, timeout=120)
    if not pdf.exists():
        sys.exit("PDF 생성 실패")


def slide_descs(html_text: str):
    """슬라이드별 <aside class="desc"> 설명을 텍스트로 추출한다. 없으면 빈 문자열."""
    out = []
    for sec in re.findall(r'<section\s+class="slide\b.*?</section>', html_text, re.S):
        m = re.search(r'<aside\s+class="desc">(.*?)</aside>', sec, re.S)
        out.append(unescape(re.sub(r"<[^>]+>", "", m.group(1))).strip() if m else "")
    return out


def pdf_to_pptx(pdf: Path, pptx: Path, notes: list):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(12192000), Emu(6858000)  # 16:9 (13.333 x 7.5 in)
    with pymupdf.open(pdf) as doc, tempfile.TemporaryDirectory() as tmp:
        for i, page in enumerate(doc):
            pix = page.get_pixmap(matrix=pymupdf.Matrix(1920 / page.rect.width, 1920 / page.rect.width))
            png = Path(tmp) / f"{i:03}.png"
            pix.save(png)
            slide = prs.slides.add_slide(prs.slide_layouts[6])  # 빈 레이아웃
            slide.shapes.add_picture(str(png), 0, 0, prs.slide_width, prs.slide_height)
            if i < len(notes) and notes[i]:
                slide.notes_slide.notes_text_frame.text = notes[i]  # 설명 → 발표자 노트
        prs.save(pptx)
        return len(doc), doc[0].rect


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("html")
    ap.add_argument("-o", "--out", help="출력 폴더 (기본: HTML과 같은 폴더)")
    a = ap.parse_args()

    html = Path(a.html).resolve()
    out = Path(a.out).resolve() if a.out else html.parent
    out.mkdir(parents=True, exist_ok=True)
    pdf, pptx = out / f"{html.stem}.pdf", out / f"{html.stem}.pptx"

    descs = slide_descs(html.read_text(encoding="utf-8"))
    html_to_pdf(html, pdf)
    pages, rect = pdf_to_pptx(pdf, pptx, descs)

    expected = len(descs)
    ratio_ok = abs(rect.width / rect.height - 16 / 9) < 0.01
    print(f"PDF : {pdf}\nPPTX: {pptx}\n슬라이드 {expected}장 / PDF {pages}페이지 / 페이지 비율 16:9={ratio_ok}")
    if pages != expected or not ratio_ok:
        sys.exit("경고: 슬라이드 수 또는 비율이 맞지 않습니다. 내용 넘침이나 @page 설정을 확인하세요.")


if __name__ == "__main__":
    main()
