# Print CSS & Chrome-headless reference

Detailed rules for authoring HTML that renders cleanly to PDF via
`chrome --headless --print-to-pdf`. Consult while building documents; the core
essentials live in SKILL.md.

## Page geometry (`@page`)

```css
@page { size: A4; margin: 0; }
```

- `size` accepts named sizes (`A4`, `A3`, `A5`, `Letter`, `Legal`) or explicit
  dimensions: `size: 210mm 297mm;`.
- Landscape: `@page { size: A4 landscape; }`.
- `margin` here is the *printable margin*. Chrome's `--print-to-pdf` ignores
  `@page` margin **boxes** (e.g. `@top-center { content: ... }`), so do not rely
  on CSS-generated running headers/footers — build them into the page flow
  instead, or repeat a `position: fixed` element.

### Two margin strategies

1. **Let `@page` own the margins** — simplest:
   ```css
   @page { size: A4; margin: 18mm; }
   ```
2. **Zero `@page` margin + a `.page` wrapper** — full edge control, needed for
   full-bleed coloured headers:
   ```css
   @page { size: A4; margin: 0; }
   .page { width: 210mm; min-height: 297mm; padding: 20mm; box-sizing: border-box; }
   ```
   Use `min-height` (not `height`) so content can flow onto extra pages.
   **Multi-page warning:** the wrapper's padding applies only to the first and
   last page of the fragmented block — pages in between print flush against the
   paper edge. If content may exceed one page, either let `@page` own the margins
   (strategy 1) or split the content into one `.page` wrapper per page.

Prefer physical units for print: `mm`, `cm`, `in`, `pt`. Avoid `vw`/`vh`
(viewport units behave oddly in paged media). `px` is fine for fine detail
(1px ≈ 1/96in).

## Colours & backgrounds

Chrome strips background colours/images when printing unless told otherwise:

```css
body { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
```

Apply on `body` to cover the whole document, or on specific elements. This is
the single most common reason a styled PDF "loses" its coloured header/total
bars. It also governs whether `background-image` prints.

## Page breaks

Modern properties (preferred):

```css
.section   { break-before: page; }   /* start on a fresh page */
.no-split  { break-inside: avoid; }  /* keep this block intact */
h2         { break-after: avoid; }   /* don't strand a heading at page bottom */
```

Legacy aliases still honored by Chrome: `page-break-before`, `page-break-after`,
`page-break-inside`. Control loose lines with `orphans: 3; widows: 3;`.

## Tables across pages

```css
table { border-collapse: collapse; }
thead { display: table-header-group; }  /* repeat header row on every page */
tfoot { display: table-footer-group; }  /* repeat footer row on every page */
tr    { break-inside: avoid; }          /* don't split a row across pages */
```

`thead`/`tfoot` repetition is automatic when the table spans pages — keep the
header markup in `<thead>`, not a normal `<tr>`.

## Fonts

- **System fonts** (`Arial`, `Helvetica`, generic families) always work.
- **Web fonts:** embed them so they are guaranteed loaded before render. Most
  reliable is a `@font-face` with a `file://` (absolute) or `data:` URI:
  ```css
  @font-face { font-family: "Inter"; src: url("file:///abs/path/Inter.woff2"); }
  ```
- Fonts fetched over the network may not finish loading before Chrome prints.
  If a remote font is unavoidable, give the page time: `html2pdf.sh -t 2000`
  (milliseconds), which passes `--virtual-time-budget` through to Chrome.

## Images

- Reference with absolute `file://` paths or `data:` URIs; relative paths often
  fail under headless. Inline SVG is reliable.
- `background-image` obeys `print-color-adjust: exact` (see above).
- For crisp logos prefer SVG or a `data:` URI over a linked PNG.

## Preview PNG sizing

A4 is 210×297mm. Pixel dimensions depend on DPI:

| DPI | A4 px (WxH) |
|-----|-------------|
| 96  | 794 × 1123  |
| 150 | 1240 × 1754 |
| 300 | 2480 × 3508 |

The `--preview` flag of `html2pdf.sh` defaults to 1240×1754 (150 DPI). Override
with `--size 794x1123` for a lighter preview. Note the preview screenshot is a
viewport capture, not a paginated render — it shows the first page's layout, not
where page breaks land.

## Chrome flags reference

The script sets these for you; the table is here for when you need to know what
a flag of `html2pdf.sh` actually does, or when you drive Chrome by hand.

| Flag | Purpose |
|------|---------|
| `--headless` | run without a window. Newer Chrome maps this to the modern headless; on older builds use `--headless=new` for accurate CSS. |
| `--print-to-pdf=FILE` | render to PDF using print CSS and `@page`. |
| `--no-pdf-header-footer` | drop Chrome's default date/URL/page-number chrome. |
| `--user-data-dir=DIR` | isolated profile; avoids "profile in use" lock when a Chrome window is open. |
| `--disable-gpu` | avoid GPU init issues in headless. Harmless. |
| `--virtual-time-budget=MS` | wait MS for async resources (web fonts, late images, JS) before capturing. `html2pdf.sh -t MS`; not passed at all unless you ask for it. |
| `--screenshot=FILE` + `--window-size=W,H` | render a PNG (note: comma, not `x`). `html2pdf.sh --preview`, sized with `--size WxH`. |
| `--default-background-color=FFFFFFFF` | force white screenshot background (otherwise transparent). |
| `--no-sandbox` | only if the sandbox refuses to start (e.g. some containers). Avoid otherwise. |

## Common failure modes

| Symptom | Cause / fix |
|---------|-------------|
| Coloured bars/headers missing | add `print-color-adjust: exact`. |
| Date/URL printed in margins | add `--no-pdf-header-footer`. |
| Content spills to a 2nd page unexpectedly | `.page` uses `height` instead of `min-height`, or padding+content exceeds page height. |
| Pages 2+ start at the paper edge (top/bottom margins only on first/last page) | page margins emulated with padding on a single wrapper div; move them to `@page` margin, or use one wrapper per page. |
| Headless exits doing nothing / lock error | another Chrome is running; use `--user-data-dir="$(mktemp -d)"`. |
| Web font not applied | font fetched over network too slowly; embed via `file://`/`data:` or pass `-t`. |
| Images blank | relative path; switch to absolute `file://` or `data:` URI. |
| Wrong paper size | `@page size` defaults to Letter in some locales; set it explicitly. |
