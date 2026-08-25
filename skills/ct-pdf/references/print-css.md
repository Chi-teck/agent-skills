# Print CSS & Chrome-headless reference

Detailed rules for authoring HTML that renders cleanly to PDF via
`chrome --headless --print-to-pdf`. Consult while building documents; the essentials live in
SKILL.md.

`assets/document.css` is these rules already written down, for a prose document. Start from it
rather than from an empty `<style>` block; this file is why each rule is there and what to reach for
when it is not enough.

## Page geometry (`@page`)

```css
@page { size: A4; margin: 0; }
```

- `size` accepts named sizes (`A4`, `A3`, `A5`, `Letter`, `Legal`) or explicit dimensions:
  `size: 210mm 297mm;`.
- Landscape, whole document: `@page { size: A4 landscape; }`.
- Landscape for **one element** — a wide table, a wide figure — with a named page. Chrome honours
  these, and the element gets its own page automatically:
  ```css
  @page landscape { size: A4 landscape; margin: 15mm; }
  .landscape { page: landscape; }
  ```
- `margin` here is the *printable margin*, and the margin **boxes** paint inside it — see below.

### Margin boxes: running headers, footers, page numbers

Chrome renders `@page` margin boxes, so a header or a page-numbered footer is CSS rather than
markup. It sits in the margin, not in the flow, so nothing has to reserve room for it:

```css
@page { size: A4; margin: 20mm;
  @top-left      { content: url("data:image/svg+xml,…"); }   /* a logo works */
  @top-right     { content: "ACME Ltd"; font: 9pt Helvetica; color: #666; }
  @bottom-center { content: counter(page) " of " counter(pages); font: 9pt Helvetica; } }

/* Page selectors work, so a cover page can drop the chrome. */
@page :first { @top-right { content: none; } @bottom-center { content: none; } }
/* :left / :right for a document printed double-sided. */
@page :left  { @bottom-left  { content: counter(page); } }
```

**What does not work: `string-set` + `content: string(…)`.** A running header that names the current
chapter prints empty. Everything else here works.

This was not always true — Chrome ignored margin boxes for years, and the previous version of this
file said so. Re-check it in one render before trusting either answer:

```bash
cat > /tmp/mb.html <<'EOF'
<style>
@page { size: A4; margin: 20mm;
  @top-center { content: "RUNNING HEADER"; }
  @bottom-right { content: "Page " counter(page) " of " counter(pages); } }
.p { break-after: page; }
</style>
<div class=p>One</div><div class=p>Two</div><div>Three</div>
EOF
scripts/html2pdf.sh /tmp/mb.html /tmp/mb.pdf && pdftotext /tmp/mb.pdf -
```

Three pages, each with the header and its own `Page N of 3`, means margin boxes work.
Verified on `google-chrome-stable` 151.0.7922.173.

**The `position: fixed` fallback**, for anything a margin box cannot express: a fixed element is
painted over the page rather than inside the margin, so reserve its height in the `@page` margin (or
as `body` padding) or it lands on top of the first line of every page.

### Two margin strategies

1. **Let `@page` own the margins** — simplest:
   ```css
   @page { size: A4; margin: 18mm; }
   ```
2. **Zero `@page` margin + a `.page` wrapper** — full edge control, needed for full-bleed coloured
   headers:
   ```css
   @page { size: A4; margin: 0; }
   .page { width: 210mm; min-height: 297mm; padding: 20mm; box-sizing: border-box; }
   ```
   Use `min-height` (not `height`) so content can flow onto extra pages. **Multi-page warning:** the
   wrapper's padding applies only to the first and last page of the fragmented block — pages in
   between print flush against the paper edge. If content may exceed one page, either let `@page`
   own the margins (strategy 1) or split the content into one `.page` wrapper per page.

Prefer physical units for print: `mm`, `cm`, `in`, `pt`. Avoid `vw`/`vh` (viewport units behave
oddly in paged media). `px` is fine for fine detail (1px ≈ 1/96in).

## Colours & backgrounds

Chrome strips background colours/images when printing unless told otherwise:

```css
html { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
```

The property is inherited, so the root element covers the whole document — including the root's own
background, which `body` does not. This is the single most common reason a styled PDF "loses" its
coloured header/total bars. It also governs whether `background-image` prints.

## Page breaks

Modern properties (preferred):

```css
.section   { break-before: page; }   /* start on a fresh page */
.no-split  { break-inside: avoid; }  /* keep this block intact */
h2         { break-after: avoid; }   /* don't strand a heading at page bottom */
h2 + *     { break-before: avoid; }  /* the half that actually makes it stick */
```

Pair them. Chrome does not always honour `break-after: avoid` on the heading on its own; pinning the
element that follows is what keeps the two together, and the pair costs one line.

Legacy aliases still honoured by Chrome: `page-break-before`, `page-break-after`,
`page-break-inside`. Control loose lines with `orphans: 3; widows: 3;`.

## Tables across pages

```css
table { border-collapse: collapse; }
thead { display: table-header-group; }  /* repeat header row on every page */
tfoot { display: table-footer-group; }  /* repeat footer row on every page */
tr    { break-inside: avoid; }          /* don't split a row across pages */
```

`thead`/`tfoot` repetition is automatic when the table spans pages — keep the header markup in
`<thead>`, not a normal `<tr>`.

## Content wider than the page

Paper does not scroll. Anything wider than the text column is clipped at the page edge, silently —
the PDF still looks finished, which is what makes this worth checking every time.

**Code blocks and long URLs.** A log line or a long link runs straight off the right-hand edge:

```css
pre { white-space: pre-wrap; overflow-wrap: anywhere; }
```

`anywhere` is right here: `pre` takes no part in table sizing.

**Table cells take `break-word`, never `anywhere`.** `overflow-wrap: anywhere` participates in
min-content width, so an auto-layout table thinks every column can shrink to one character and
Chrome shreds the cells: `480` prints as `48 0`, `Updated` as `Update d`, `5 700,00` as `5 700,0 0`.
`break-word` does not participate in min-content sizing and wraps only where it must.

```css
th, td { overflow-wrap: break-word; }
```

**Wide tables.** Eight columns or more, in this order: `table { width: 100% }` so the columns share
the text column rather than overflowing it, then a point off the font size (`8.4pt`), then tighter
cell padding. That fits eleven columns into A4's 174 mm of text width. Beyond that, give the table
its own landscape page with a named page (see *Page geometry*) — better than shrinking type nobody
can read.

**Images.** `img, svg { max-width: 100%; height: auto; }` — a photo at its natural pixel size is
routinely wider than the page.

## Fonts

- **System fonts** (`Arial`, `Helvetica`, generic families) always work.
- **Web fonts:** embed them so they are guaranteed loaded before render. Most reliable is a
  `@font-face` with a `file://` (absolute) or `data:` URI:
  ```css
  @font-face { font-family: "Inter"; src: url("file:///abs/path/Inter.woff2"); }
  ```
- Fonts fetched over the network may not finish loading before Chrome prints. `html2pdf.sh` gives
  the page 1500 ms on its own whenever the HTML actually fetches something remote — `src=`,
  `srcset=`, `<link href=`, `url(`, `@import` — and reports that it did. A plain `<a href>` does not
  count, because it fetches nothing at print time. Raise it with `-t 4000` (milliseconds, passed to
  Chrome as `--virtual-time-budget`) if a font still misses the render.

### Coverage, not just loading

Chrome substitutes per character across every font installed on the host, so the family you declare
is rarely what causes tofu (`□□□`) — a script no installed font covers is. Before promising a
document with CJK, Cyrillic, Greek, Arabic, Devanagari or emoji, probe by codepoint:

```bash
fc-list ':charset=4e2d' family    # 中 — CJK
fc-list ':charset=1f600' family   # 😀 — emoji
```

Empty output means nothing on this host can draw it: say so instead of shipping a page of boxes.
Do not probe with `fc-match "Noto Sans CJK SC"`. `fc-match` answers every query with *some* font, so
it names one whether or not you have the family you asked for — a request for a CJK family comes
back as a Latin-only face and reads like a hit. And the preview settles it either way: tofu is
visible.

## Images

- Reference with absolute `file://` paths or `data:` URIs; relative paths often fail under headless.
  Inline SVG is reliable.
- `background-image` obeys `print-color-adjust: exact` (see above).
- For crisp logos prefer SVG or a `data:` URI over a linked PNG.

## Preview resolution

`--preview` rasterises the finished PDF with `pdftoppm`, one PNG per page, so it shows the real
paginated document. The pages go to `<output>-preview/` as `page-1.png`, `page-2.png`, … — a
directory of their own, so nothing of the person's is overwritten and cleanup is one directory.
`-r` sets the resolution; A4 is 210×297mm, so:

| DPI | A4 px (WxH) |
|-----|-------------|
| 72  | 595 × 842   |
| 100 | 827 × 1169  |
| 150 | 1240 × 1754 |
| 300 | 2480 × 3508 |

The default is 100, which is legible without being large. Go up to 150 to read small print, down to
72 when you only need the layout. `--pages N` stops after the first N pages of a long document.

## Chrome flags reference

The script sets these for you; the table is here for when you need to know what a flag of
`html2pdf.sh` actually does, or when you drive Chrome by hand.

| Flag | Purpose |
|------|---------|
| `--headless` | run without a window. Newer Chrome maps this to the modern headless; on older builds use `--headless=new` for accurate CSS. |
| `--print-to-pdf=FILE` | render to PDF using print CSS and `@page`. |
| `--no-pdf-header-footer` | drop Chrome's default date/URL/page-number chrome. |
| `--user-data-dir=DIR` | isolated profile; avoids "profile in use" lock when a Chrome window is open. |
| `--disable-gpu` | avoid GPU init issues in headless. Harmless. |
| `--virtual-time-budget=MS` | wait MS for async resources (web fonts, late images, JS) before capturing. `html2pdf.sh -t MS`, or 1500 on its own when the HTML fetches something remote (`src=`, `srcset=`, `<link href=`, `url(`, `@import` — not a plain `<a href>`). |
| `--no-sandbox` | only if the sandbox refuses to start (e.g. some containers). Avoid otherwise. |

Chrome's `--screenshot` is deliberately not used. It captures continuous media — no `@page`, no
margins, no pagination — so it disagrees with the PDF about the two things worth checking. The
preview comes from poppler instead:

| Command | Purpose |
|---------|---------|
| `pdfinfo FILE` | page count, page size, `Tagged:`. `html2pdf.sh` reports the count. |
| `pdftoppm -png -r DPI -f N -l N -singlefile FILE PREFIX` | rasterise page N to `PREFIX.png`. `html2pdf.sh --preview` does this per page, into `<output>-preview/`. |

## Common failure modes

| Symptom | Cause / fix |
|---------|-------------|
| Coloured bars/headers missing | add `print-color-adjust: exact`. |
| Table cells shredded mid-word — `480` as `48 0`, `Updated` as `Update d` | `overflow-wrap: anywhere` on `th`/`td`; it feeds min-content sizing. Use `break-word`. |
| Long log line or URL clipped at the right edge | `pre` without `white-space: pre-wrap; overflow-wrap: anywhere`. |
| Table runs off the page | `table { width: 100% }`, then `font-size: 8.4pt`, then its own landscape page. |
| Boxes (`□□□`) where CJK, Arabic or emoji should be | no installed font covers the script; check with `fc-list ':charset=…' family`. |
| Heading stranded alone at the foot of a page | `break-after: avoid` on the heading only; add `h2 + * { break-before: avoid }`. |
| Date/URL printed in margins | add `--no-pdf-header-footer`. |
| Running header in a margin box is empty | `content: string(…)` — Chrome does not support it. Fixed text, `counter(page)` and `url(…)` do work. |
| Content spills to a 2nd page unexpectedly | `.page` uses `height` instead of `min-height`, or padding+content exceeds page height. |
| Pages 2+ start at the paper edge (top/bottom margins only on first/last page) | page margins emulated with padding on a single wrapper div; move them to `@page` margin, or use one wrapper per page. |
| Headless exits doing nothing / lock error | another Chrome is running; use `--user-data-dir="$(mktemp -d)"`. |
| Web font not applied | font fetched over network too slowly; embed via `file://`/`data:` or pass `-t`. |
| Images blank | relative path; switch to absolute `file://` or `data:` URI. |
| Wrong paper size | `@page size` defaults to Letter in some locales; set it explicitly. |
