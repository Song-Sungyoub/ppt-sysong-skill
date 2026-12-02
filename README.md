# ppt-sysong-skill

16:9 비율 HTML 슬라이드로 사내 발표 자료를 만들고, 최종본을 PPTX와 PDF로 변환하는 에이전트 스킬입니다. Claude Code, Codex 등 `SKILL.md` 호환 에이전트에서 사용할 수 있습니다.

포인트 컬러: `#004A8F` (P104-16C), `#00A1E4` (P112-7C), `#807F83` (P179-10C)

## 테마

같은 3색과 같은 레이아웃 8종에 디자인만 다른 테마 4종이 있습니다. `assets/compare.html`에서 나란히 비교할 수 있습니다.

| 테마 | 특징 |
| --- | --- |
| A. 기본 (`A_basic`) | 남색 표지, 하늘색 간지, 상단 제목 막대. 기본값 |
| B. 미니멀 화이트 (`B_minimal`) | 흰 바탕, 큰 글자, 얇은 선 |
| C. 좌측 패널 (`C_sidepanel`) | 왼쪽 남색 제목 패널, 3색 면 분할 표지 |
| D. 다크 (`D_dark`) | 어두운 바탕, 하늘색 강조 |

## 설치

이 폴더를 다음 위치에 복사합니다.

- Claude Code: `~/.claude/skills/ppt-sysong-skill/`
- Codex 등: `~/.codex/skills/ppt-sysong-skill/` 또는 `.agents/skills/ppt-sysong-skill/`

변환에는 Edge 또는 Chrome과 Python 패키지가 필요합니다.

```
pip install pymupdf python-pptx
```

## 사용

1. 원하는 테마(`assets/SYSONG_PPT_THEME_*.html`)를 복사해 HTML에서 편집합니다. 브라우저에서 ←/→로 넘겨 보고, 설명 버튼(D)으로 슬라이드별 설명(`<aside class="desc">`)을 볼 수 있습니다. 전체화면(F), 전체 보기(A)와 클릭 이동, 넘침 표시, 쪽번호 자동 입력을 지원합니다.
2. 최종 변환:

```
python scripts/convert.py 발표명.html -o out
```

`out/발표명.pdf`와 `out/발표명.pptx`가 생성됩니다. PPTX는 슬라이드별 이미지로 만들어지므로 수정은 HTML에서 합니다. 설명은 PPTX 발표자 노트로 들어갑니다.
