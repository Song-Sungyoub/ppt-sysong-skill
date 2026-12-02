---
name: ppt-sysong-skill
description: SYSONG 사내 발표 자료를 1920x1080 고정 HTML 슬라이드로 작성·편집하고, 최종 변환 요청 시 PPTX와 PDF로 변환한다. 사내 발표, 발표 자료, 슬라이드, PPT, 보고 장표 작성 요청이나 "SYSONG 테마", "최종 변환" 요청에 사용한다.
---

# ppt-sysong-skill

편집은 HTML에서 하고, 사용자가 **최종 변환**을 요청할 때만 PPTX와 PDF를 만든다.

## 구성

- `assets/SYSONG_PPT_THEME.html`: 테마 원본. 레이아웃 8종 견본이 들어 있다.
- `scripts/convert.py`: HTML → PDF(Edge/Chrome 헤드리스) → PPTX(페이지 이미지) 변환.

## 작업 순서

1. 새 발표는 `assets/SYSONG_PPT_THEME.html`을 작업 폴더에 `발표명.html`로 복사해서 시작한다. 원본 테마는 수정하지 않는다.
2. 견본 슬라이드(`<section class="slide ...">`)를 복제·삭제해 내용을 채운다. `<style>`은 테마 변경 요청이 없으면 그대로 둔다.
3. 편집할 때마다 브라우저로 열어 확인한다. 각 `.slide`가 1920x1080이고 내용이 넘치지 않아야 한다.
   ```js
   [...document.querySelectorAll('.slide')].map((s,i)=>i+1+':'+(s.scrollHeight>1080||s.scrollWidth>1920?'넘침':'OK'))
   ```
4. 사용자가 최종 변환을 요청하면 실행한다.
   ```
   python scripts/convert.py 발표명.html [-o 출력폴더]
   ```
   출력: `발표명.pdf`, `발표명.pptx`. 슬라이드 수와 PDF 페이지 수가 다르거나 비율이 16:9가 아니면 오류로 끝난다. 결과 PDF의 몇 페이지를 이미지로 확인한 뒤 보고한다.

## 디자인 규칙

- 슬라이드 크기는 1920x1080 고정이다. 확대·축소나 반응형 레이아웃을 넣지 않는다.
- 색은 테마 변수만 쓴다. 포인트 컬러는 3색이며 그 외에는 흰색, `--ink`, `--line`, 연한 배경 `#F4F8FC`만 쓴다.

  | 변수 | 색 | Pantone | 용도 |
  | --- | --- | --- | --- |
  | `--navy` | `#004A8F` (0/74/143) | P104-16C | 제목, 표지·마무리 배경, 표 머리, 완료 |
  | `--sky` | `#00A1E4` (0/161/228) | P112-7C | 강조 글자, 글머리표, 간지 배경, 진행 |
  | `--gray` | `#807F83` (128/127/131) | P179-10C | 보조 설명, 바닥글, 보류 |

- 글꼴은 Pretendard이며, 없으면 맑은 고딕으로 대체된다. 글자 크기는 본문 36px, 보조 28px, 표 30px 이상을 유지한다.
- 한 슬라이드에는 메시지 하나만 둔다. 글머리 항목은 5개 이내, 항목당 2줄 이내로 쓴다.
- 그라데이션 배경, 그림자 카드, 이모지 아이콘, 장식용 도형 등 의미 없는 꾸밈은 추가하지 않는다.
- 확인되지 않은 수치·담당자·기한은 만들지 않는다. 정해지지 않은 값은 `미정`으로 쓴다.
- 쪽번호(`.foot .no`)는 실제 순서와 맞춘다. 표지·간지·마무리에는 바닥글이 없다.

## 레이아웃

| 클래스·구조 | 용도 |
| --- | --- |
| `slide cover` | 표지: `.tag`, `h1`, `.sub`, `.meta` |
| `slide` + `.toc` | 목차: `<div><span>01</span>항목</div>` |
| `slide divider` | 간지: `.num`, `h2`, `p` |
| `slide` + `ul.bul` | 본문 글머리. 하위 `ul`은 보조 설명, `.accent`는 강조 |
| `slide` + `.cols` > `.card`(`.dark`) | 2단 비교 |
| `slide` + `table` | 표. 상태 배지는 `.badge.b-done`, `.b-prog`, `.b-hold` |
| `slide` + `.kpis` > `.kpi` + `.note` | 수치 강조와 결론 한 줄 |
| `slide end` | 마무리 |

본문 슬라이드의 머리글은 `.head`(`h2`, `.sec`), 바닥글은 `.foot`(`.no`)이고, 내용은 `.body`에 넣는다.

## 변환 참고

- 필요 도구: Edge 또는 Chrome, Python 3, `pymupdf`, `python-pptx`(`pip install pymupdf python-pptx`).
- PPTX는 슬라이드마다 1920x1080 이미지 한 장으로 들어간다. PPT에서 글자를 고칠 수 없으므로 수정은 HTML에서 하고 다시 변환한다.
- 웹 글꼴은 변환할 때 인터넷이 필요하다. 인터넷이 없으면 맑은 고딕으로 출력된다.
