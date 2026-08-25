# Print CSS & Chrome-headless reference

Detailed rules for authoring HTML that renders cleanly to PDF via
`chrome --headless --print-to-pdf`. Consult while building documents; the essentials live in
SKILL.md.

## Page geometry (`@page`)

```css
@page { size: A4; margin: 0; }
```

- `size` accepts named sizes (`A4`, `A3`, `A5`, `Letter`, `Legal`) or explicit dimensions:
  `size: 210mm 297mm;`.
- Landscape: `@page { size: A4 landscape; }`.
- `margin` here is the *printable margin*. Chrome's `--print-to-pdf` ignores `@page` margin
  **boxes** (e.g. `@top-center { content: ... }`), so do not rely on CSS-generated running
  headers/footers — build them into the page flow instead, or repeat a `position: fixed` element.
  A fixed element is painted over the page, not inside the margin: reserve its height in the `@page`
  margin (or as `body` padding) or it lands on top of the first line of every page.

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
body { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
```

Apply on `body` to cover the whole document, or on specific elements. This is the single most common
reason a styled PDF "loses" its coloured header/total bars. It also governs whether
`background-image` prints.

## Page breaks

Modern properties (preferred):

```css
.section   { break-before: page; }   /* start on a fresh page */
.no-split  { break-inside: avoid; }  /* keep this block intact */
h2         { break-after: avoid; }   /* don't strand a heading at page bottom */
```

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

## Fonts

- **System fonts** (`Arial`, `Helvetica`, generic families) always work.
- **Web fonts:** embed them so they are guaranteed loaded before render. Most reliable is a
  `@font-face` with a `file://` (absolute) or `data:` URI:
  ```css
  @font-face { font-family: "Inter"; src: url("file:///abs/path/Inter.woff2"); }
  ```
- Fonts fetched over the network may not finish loading before Chrome prints. `html2pdf.sh` gives
  the page 1500 ms on its own whenever it finds a remote `src`, `href` or `url()` in the HTML, and
  reports that it did. Raise it with `-t 4000` (milliseconds, passed to Chrome as
  `--virtual-time-budget`) if a font still misses the render.

## Images

- Reference with absolute `file://` paths or `data:` URIs; relative paths often fail under headless.
  Inline SVG is reliable.
- `background-image` obeys `print-color-adjust: exact` (see above).
- For crisp logos prefer SVG or a `data:` URI over a linked PNG.

## Preview resolution

`--preview` rasterises the finished PDF with `pdftoppm`, one PNG per page, so it shows the real
paginated document. `-r` sets the resolution; A4 is 210×297mm, so:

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
| `--virtual-time-budget=MS` | wait MS for async resources (web fonts, late images, JS) before capturing. `html2pdf.sh -t MS`, or 1500 on its own when the HTML links something remote. |
| `--no-sandbox` | only if the sandbox refuses to start (e.g. some containers). Avoid otherwise. |

Chrome's `--screenshot` is deliberately not used. It captures continuous media — no `@page`, no
margins, no pagination — so it disagrees with the PDF about the two things worth checking. The
preview comes from poppler instead:

| Command | Purpose |
|---------|---------|
| `pdfinfo FILE` | page count, page size, `Tagged:`. `html2pdf.sh` reports the count. |
| `pdftoppm -png -r DPI -f N -l N -singlefile FILE PREFIX` | rasterise page N to `PREFIX.png`. `html2pdf.sh --preview` does this per page. |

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
