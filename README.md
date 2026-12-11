# ppt-sysong-skill

An agent skill for building internal presentations as **16:9 HTML slides** and exporting the final version to an **editable PPTX**, then to **PDF**. Works with Claude Code, Codex, and other `SKILL.md`-compatible agents.

You (or the agent) edit slides in HTML, review them in the browser, and convert only when the deck is final.

**Brand colors**

| Variable | Hex | RGB | Pantone |
| --- | --- | --- | --- |
| `--navy` | `#004A8F` | 0/74/143 | P104-16C |
| `--sky` | `#00A1E4` | 0/161/228 | P112-7C |
| `--gray` | `#807F83` | 128/127/131 | P179-10C |

## Themes

Six themes share the same three colors, the same eight slide layouts, and the same viewer. Only the visual style differs. Pick one per deck. If none is specified, the agent uses **A. Basic**.

To compare them in the browser, open [`assets/compare.html`](assets/compare.html).

Each preview shows the cover, a section divider, a two-column comparison, and a table (for E, a later slide so the gauge is fuller).

### A. Basic (default)

`assets/SYSONG_PPT_THEME_A_basic.html`

Navy cover, sky-blue section dividers, and a title bar across the top of each content slide. A safe choice for regular status reports.

![Theme A: Basic](docs/images/theme-a-basic.png)

### B. Minimal White

`assets/SYSONG_PPT_THEME_B_minimal.html`

White background, large type, light numerals, and thin rules. Color is used only for accents. Suits text- and table-heavy reports, and prints cleanly.

![Theme B: Minimal White](docs/images/theme-b-minimal.png)

### C. Side Panel

`assets/SYSONG_PPT_THEME_C_sidepanel.html`

The slide title sits in a navy panel on the left, with content on the right. The cover is split into blocks of all three brand colors. Use it when you want the brand to stand out.

![Theme C: Side Panel](docs/images/theme-c-sidepanel.png)

### D. Dark

`assets/SYSONG_PPT_THEME_D_dark.html`

Near-black neutral background with sky-blue accents. Made for dark meeting rooms and large screens.

![Theme D: Dark](docs/images/theme-d-dark.png)

### E. Gauge

`assets/SYSONG_PPT_THEME_E_gauge.html`

Theme A with a progress gauge. The decorative stripe above the footer becomes a gauge that fills with navy as the deck advances, and the page number reads `n / total`. Section dividers show a large gauge, and the closing slide shows it full. In the browser the gauge animates from the previous slide's level when you move forward. Good for multi-stage reports and progress updates, where the audience should always know how far along the talk is.

The gauge sits at the bottom edge, just above the footer, because that area already holds a stripe in every theme. Turning it into a gauge adds meaning without taking space from the content or competing with the slide title.

![Theme E: Gauge](docs/images/theme-e-gauge.png)

### F. Plain (PowerPoint template)

`assets/SYSONG_PPT_THEME_F_plain.html`

No decoration. Titles and body text are black; color appears only on bullets (sky-blue ■, gray –), accent text, section numbers, and the table header. It is also the source of the PowerPoint template `assets/SYSONG_PPT_BASIC.potx`, so you edit the template in HTML and convert it:

```bash
python scripts/convert.py assets/SYSONG_PPT_THEME_F_plain.html -o out --potx assets/SYSONG_PPT_BASIC.potx
```

The `.potx` has no slides, only the theme and slide master: brand colors as theme colors (Accent 1–3 navy, sky blue, gray; Accent 4–6 their 50% tints for charts), Pretendard as the theme font, and the title and bullet styles of the HTML. Double-click it to start a deck in PowerPoint, or apply it with **Design → Themes → Browse for Themes**.

![Theme F: Plain](docs/images/theme-f-plain.png)

## Install

Copy this repository folder to your agent's skills directory:

- Claude Code: `~/.claude/skills/ppt-sysong-skill/`
- Codex and others: `~/.codex/skills/ppt-sysong-skill/` or `.agents/skills/ppt-sysong-skill/`

```bash
git clone https://github.com/Song-Sungyoub/ppt-sysong-skill.git ~/.claude/skills/ppt-sysong-skill
```

Conversion requires Microsoft Edge or Google Chrome, Microsoft PowerPoint (or LibreOffice), Python 3, and two packages:

```bash
pip install pymupdf python-pptx
```

## Usage

With the skill installed, you can simply ask the agent, for example: "Make a 6-slide project status deck with the minimal theme", then "Do the final conversion." The steps below are what the agent does, and you can also do them by hand.

### 1. Start from a theme

Copy a theme file into your working folder and rename it:

```bash
cp assets/SYSONG_PPT_THEME_B_minimal.html my-deck.html
```

Do not edit the theme files in `assets/` themselves.

### 2. Edit the slides

Each slide is a `<section class="slide">`. Duplicate, delete, and reorder the sample slides, then fill in the content. Leave `<style>`, the control bar, and `<script>` unchanged.

```html
<section class="slide">
  <aside class="desc">Speaker note: purpose of this slide, talking points, sources.</aside>
  <div class="head"><h2>Slide title</h2><span class="sec">01 Background</span></div>
  <div class="body">
    <ul class="bul">
      <li>Key message with an <span class="accent">accent</span>
        <ul><li>Supporting detail</li></ul>
      </li>
    </ul>
  </div>
  <div class="foot">Company · Internal briefing<span class="no"></span></div>
</section>
```

- The optional `<aside class="desc">` is the slide's description. It shows in the browser only when you press **설명** (Description), never appears in the PDF, and becomes the **speaker notes** in the PPTX.
- Leave the page number `<span class="no"></span>` empty. It is filled in automatically in slide order.

Available layouts:

| Class / structure | Use |
| --- | --- |
| `slide cover` | Cover: `.tag`, `h1`, `.sub`, `.meta` |
| `slide` + `.toc` | Table of contents: `<div><span>01</span>Item</div>` |
| `slide divider` | Section divider: `.num`, `h2`, `p` |
| `slide` + `ul.bul` | Bullets. A nested `ul` is supporting detail and `.accent` highlights text |
| `slide` + `.cols` > `.card` (`.dark`) | Two-column comparison |
| `slide` + `table` | Table. Status badges: `.badge.b-done`, `.b-prog`, `.b-hold` |
| `slide` + `.kpis` > `.kpi` + `.note` | Three key figures and a one-line conclusion |
| `slide end` | Closing slide |

### 3. Review in the browser

Open the HTML file in Edge or Chrome. Slides are shown one at a time, scaled to the window at 16:9. The control bar labels are in Korean; English equivalents are in parentheses below.

| Control | Action |
| --- | --- |
| ◀ ▶, ← / →, Space, PageUp / PageDown | Previous / next slide |
| Home / End | First / last slide |
| **설명** (Description), D | Show or hide the current slide's description |
| **전체 보기** (Overview), A | All slides in one scrolling list. Click a slide to jump to it |
| **전체화면** (Fullscreen), F | Toggle browser fullscreen |
| `#4` at the end of the URL | Open slide 4 directly |

The control bar is a floating glass bar that hides after 2.5 seconds without mouse movement. It switches to icons in windows 560px wide or narrower. Shortcuts also work while a Korean input method is active.

**Check for overflow** before converting. Run this in the browser console:

```js
checkOverflow()   // [] means every slide fits; otherwise it lists the overflowing slide numbers
```

In Overview, overflowing slides get a red outline and an overflow label.

### 4. Convert the final version

```bash
python scripts/convert.py my-deck.html -o out
```

This builds `out/my-deck.pptx` first, then saves it as `out/my-deck.pdf` through PowerPoint (or LibreOffice if PowerPoint is not installed). Each slide is 16:9. The script exits with an error if the slide count and the PDF page count differ, or if the pages are not 16:9.

The PPTX uses native PowerPoint structure, placed at the same position, size, color, and weight as the HTML:

| HTML | PPTX |
| --- | --- |
| First `h1`/`h2` on each slide | Slide title placeholder (used by Outline view, PDF bookmarks, and the accessibility checker) |
| `ul.bul` | One text box per list with PowerPoint bullets. Enter adds an item, Tab/Shift+Tab changes the level, and long items push the rest down |
| `table` | PowerPoint table. You can add rows and resize columns |
| Solid-color boxes such as `.card`, `.kpi`, `.note`, `.badge` | Rectangle shapes. Notes and badges hold their text, so it moves with the shape. Change a badge's color with the shape fill |
| Other text | Text boxes with word wrap, as wide as the space up to the next element |
| Stripes, gauges, title bars, and gradients (pseudo-element or gradient decoration) | Slide background picture, which cannot be selected or moved |

If you fix text in PowerPoint, make the PDF from the edited PPTX:

```bash
python scripts/convert.py out/my-deck.pptx
```

Do not convert the HTML again after editing in PowerPoint, or your PowerPoint edits will be overwritten.

Every converted PPTX also carries the HTML's styles in its theme and slide master: brand colors as theme colors, Pretendard as the theme font, and the deck's most common title and bullet styles. Slides you add in PowerPoint with **New Slide** get the same look. Add `--potx path.potx` to also save the theme and master as a PowerPoint template without slides.

## Avoiding AI slop

The skill tells the agent how to remove the patterns that make generated decks feel machine-written, with before/after examples. The full rules are in the "AI 티 없애기" section of [`SKILL.md`](SKILL.md):

- **Slide text is written in Korean bullet style (개조식).** Items end in a noun or nominal form (~함, ~완료, ~예정), with no full-sentence endings (~합니다, ~했다) and no trailing periods, one fact per item. Full sentences belong only in the speaker notes.
- **Titles state the conclusion, not the topic.** For example, "2 of 4 tasks done; 1 on hold for delayed equipment" instead of "Status".
- **Empty buzzwords are deleted or replaced with facts.** Words like "innovative", "optimized", "synergy", and "maximize efficiency" become what, how much, and by when.
- **No stacked noun phrases, no padding to three items, no repeated summaries, no "in conclusion" endings.**
- **Every number has a source** in the slide description. Unsupported estimates and invented example figures are left out.
- **No emoji, decorative icons, stock or AI-generated images, or extra colors.** Use one accent per slide.

Before the final conversion, the agent runs a buzzword and emoji scan, a sentence-ending scan for 개조식, and a titles-only read-through in the browser console. The snippets are in `SKILL.md`.

## Customizing themes

`A_basic` is the source. B through F are generated from it.

1. To change shared structure, the viewer, or scripts, edit `assets/SYSONG_PPT_THEME_A_basic.html` only.
2. To change how B through F look, edit their CSS overrides in `scripts/build_themes.py`.
3. Regenerate the other themes:

```bash
python scripts/build_themes.py
```

Do not edit the B through F files directly. Your changes would be overwritten the next time the script runs.

## Notes

- **Decoration in the PPTX background cannot be edited.** For larger changes, such as adding slides or changing layouts, edit the HTML and convert again. Descriptions are carried over as speaker notes.
- Boxes with rounded corners, gradients, or `::before`/`::after` decoration go into the background picture, so keep boxes you want to edit in PowerPoint to solid colors and borders. Table `colspan`/`rowspan` is not converted.
- PowerPoint lays out text slightly differently from the browser, so line breaks and positions can shift a little. If you lengthen text a lot, check that it still fits its box in the PDF.
- The Pretendard web font is loaded from a CDN. Without internet access, the browser falls back to Malgun Gothic.
- The PPTX text uses Pretendard. On a PC without Pretendard installed, PowerPoint substitutes another font, and weights collapse to regular and bold. Install [Pretendard](https://github.com/orioncactus/pretendard) on the PCs that open the PPTX or make the PDF.
- Design rules for the agent (one message per slide, minimum font sizes, no unconfirmed figures, and so on) are in [`SKILL.md`](SKILL.md).

## Repository layout

```
SKILL.md                  Agent instructions
assets/
  SYSONG_PPT_THEME_*.html Six themes, each with eight sample slides
  compare.html            Side-by-side theme comparison
  SYSONG_PPT_BASIC.potx   PowerPoint template made from theme F
scripts/
  convert.py              HTML → editable PPTX → PDF (PowerPoint)
  base_16x9.pptx          Blank 16:9 PowerPoint file the PPTX is built on
  build_themes.py         Regenerates themes B–F from A
docs/images/              README previews
```
