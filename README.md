# ppt-sysong-skill

16:9 비율 HTML 슬라이드로 사내 발표 자료를 만들고, 최종본을 PPTX와 PDF로 변환하는 에이전트 스킬입니다. Claude Code, Codex 등 `SKILL.md` 호환 에이전트에서 사용할 수 있습니다.

포인트 컬러: `#004A8F` (P104-16C), `#00A1E4` (P112-7C), `#807F83` (P179-10C)

## 설치

이 폴더를 다음 위치에 복사합니다.

- Claude Code: `~/.claude/skills/ppt-sysong-skill/`
- Codex 등: `~/.codex/skills/ppt-sysong-skill/` 또는 `.agents/skills/ppt-sysong-skill/`

변환에는 Edge 또는 Chrome과 Python 패키지가 필요합니다.

```
pip install pymupdf python-pptx
```

## 사용

1. `assets/SYSONG_PPT_THEME.html`을 복사해 HTML에서 편집합니다. 브라우저에서 ←/→로 넘겨 보고, 설명 버튼(D)으로 슬라이드별 설명(`<aside class="desc">`)을 볼 수 있습니다. 전체화면(F), 전체 보기(A)와 클릭 이동, 넘침 표시, 쪽번호 자동 입력을 지원합니다.
2. 최종 변환:

```
python scripts/convert.py 발표명.html -o out
```

`out/발표명.pdf`와 `out/발표명.pptx`가 생성됩니다. PPTX는 슬라이드별 이미지로 만들어지므로 수정은 HTML에서 합니다. 설명은 PPTX 발표자 노트로 들어갑니다.
