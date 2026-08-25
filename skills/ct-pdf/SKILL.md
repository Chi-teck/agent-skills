---
name: ct-pdf
description: >
  Render a PDF locally — invoices, quotes, reports, letters, certificates, CVs. Use whenever a PDF
  is the deliverable, whether from an existing HTML file or from a description alone, and when one
  came out wrong: no margins, wrong paper size, unwanted headers and footers.
compatibility: >
  Requires Bash, google-chrome-stable and poppler-utils (pdfinfo, pdftoppm) on PATH. Chrome renders
  the PDF and nothing else does; poppler counts its pages and rasterises them for --preview.
---

# ct-pdf

One command does all of it:

```bash
scripts/html2pdf.sh <input.html> [output.pdf]
```

Every path here is relative to the skill's own directory; prefix it with wherever your agent keeps
skills.

| Flag                 | What it does                                                          |
|----------------------|-----------------------------------------------------------------------|
| `-p`, `--preview`    | one PNG per page of the finished PDF, in `<output>-preview/`          |
| `-r`, `--dpi N`      | preview resolution (default `100`, which puts A4 at 827×1169 px)      |
| `--pages N`          | with `-p`, only the first N pages — when just the opening matters     |
| `-t`, `--timeout MS` | wait MS for a font, image or script off the network                   |
| `-h`, `--help`       | the same table, from the script                                       |

You rarely need `-t`: the script spots HTML that fetches something remote — `src=`, `srcset=`,
`<link href=`, `url(`, `@import` — and waits 1500 ms on its own, saying so when it does. Pass it
when that is not enough.

Omit the output path and the PDF is named after the input. Either way the script prints where it
landed, how large it is and how many pages it came to.

**The input is a local `.html` file — never a description, never a URL.** If a description is all
you were given, write the HTML first and then run the script on that file. A URL is refused
outright; see *What it cannot do*. So is anything that is not `.html`, `.htm` or `.xhtml`: Chrome
picks its parser off the extension, so a `.md` or a `.txt` renders as the plain text it is and comes
out a page of literal source that looks finished.

## Preparing the HTML yourself

Only when there is no HTML file to start from. One somebody handed you is rendered as is, not
rewritten and not tidied.

**Start from `assets/document.css`.** It is the part that is identical in every document — page
geometry, colour adjustment so backgrounds print at all, heading breaks, repeating table headers,
wrapping code, table sizing — already written and already rendered. Do not re-derive it.

Write a single self-contained HTML file: copy that stylesheet into its one `<style>` block and
override underneath. Do not `<link>` to it, or the HTML stops rendering the day it is moved off this
machine. For an invoice, a certificate or anything with a bespoke layout, take its first three
blocks — geometry, colour, breaks — and write the rest yourself, starting with:

```css
@page { size: A4; margin: 18mm; }
```

**Read `references/print-css.md` when the stylesheet is not enough** — fonts, images, full-bleed
layouts, content wider than the page, landscape, and the failure modes with their one-line fixes.
It is why each of those rules is there, and it is the difference between a document and a
screenshot of one.

**Let `@page` own the page margins.** Never emulate them with padding on a wrapper div: padding on a
block that fragments across pages applies only to its first and last page, so every page in between
prints hard against the paper edge. Reserve the zero-margin-plus-padded-wrapper pattern for
full-bleed designs, and then use one wrapper per page.

**Running headers and page numbers go in `@page` margin boxes.** They print inside the margin on
every page, so nothing in the flow has to make room for them:

```css
@page { size: A4; margin: 20mm;
  @top-right     { content: "ACME Ltd"; font: 9pt Helvetica; color: #666; }
  @bottom-center { content: counter(page) " of " counter(pages); font: 9pt Helvetica; } }
@page :first { @top-right { content: none; } @bottom-center { content: none; } }
```

`counter(pages)` resolves, `:first`/`:left`/`:right` select pages, and `content: url(…)` puts a logo
up there. What does **not** work is a running section title — `string-set` with `content: string(…)`
prints nothing. Verified on Chrome 151; `references/print-css.md` has a file that re-checks all of
this in one render.

Then render it:

```bash
scripts/html2pdf.sh invoice.html invoice.pdf
```

What comes out is tagged, and an `<a href>` stays clickable in it — so write real anchors rather
than flattening a link to the text of its URL.

**If you can look at images, check the result.** Render with `--preview` instead: the script
rasterises the finished PDF into `<output>-preview/`, one PNG per page, so what you are looking at
*is* the document — its real margins, its real page breaks. It prints one path per line.

Up to four pages, open all of them. Longer, open three — the first page, one from the middle, the
last — and say in your reply which ones. The failure worth catching inside a document is a page that
lost its top and bottom margins, and any inner page shows that; twenty image reads buy nothing the
third one did not. Rasterising every page costs disk rather than attention, so let it: `--pages N`
is for when only the opening matters, and it stops early, so the last page is not there to look at.

What you are checking: content fits the page count you intended, nothing overflows or clips,
coloured backgrounds are actually there, and the inner pages kept their margins. Fix and re-render;
three passes is plenty, and if it is still wrong after that, say what is wrong rather than shipping
it quietly.

**If you cannot, skip `--preview`** — a PNG nobody looks at is one more file to delete — and say in
your reply that the document was not checked visually. The page count is still worth quoting: it is
the one thing you can verify blind, and a two-page invoice that should have been one page is usually
the tell.

**Wherever the numbers relate to each other, the arithmetic is yours** — an invoice, a quote or a
receipt most obviously, but equally any table with a total row, any percentage and any figure that
appears twice. Compute every line total, the subtotal, the tax and the grand total, and check they
add up. Do not approximate and do not carry a number over from the request without re-deriving it.
If one you were given does not add up, say so in your reply: do not silently correct it and do not
silently reproduce it. A document that is beautiful and wrong is the worst thing this skill can
produce, because it looks finished.

## Output

Write the PDF where the person can get at it — inside the working directory, or wherever your
harness requires files to live for it to attach them. Then say in one line what it is. No HTML in
the reply, no render logs:

```
Wrote invoice-2026-08.pdf (2 pages). Invoice for August, three line items, £4,120 total.
```

## Clean up

Delete the intermediate files this skill made and keep the PDF. Do it last, so the preview pages are
still on disk while you are checking them.

- The `--preview` directory, if you made one — `invoice-preview/`, pages and all. It is always
  yours, and it is one `rm -r`.
- The HTML **if you wrote it** — whether you wrote it from a description, converted it from
  Markdown, or generated it any other way. What it came from does not matter; that you made it does.

Never delete a file somebody gave you. An HTML file they handed over stays exactly where it was.

## What it cannot do

Say so; do not work around it.

- **A running section title in a margin box.** `string-set` and `content: string(…)` print nothing,
  so a header that has to name the chapter it is on cannot come from CSS. Fixed text, page numbers
  and images all work — see *Preparing the HTML yourself*.
- **Anything to an existing PDF** — no merging, splitting, form filling, encryption or signing. This
  renders one document from one page and stops.
- **Fetching a web page.** The input is a file on disk; a URL is refused. Do not save the page and
  render that instead — without its stylesheets, or without the person's session, it comes out as a
  wreck or as the sign-in screen, and it looks plausible enough that nobody checks.
- **Converting Markdown — or DOCX, or anything else — into HTML.** This renders HTML; nothing here
  turns a `.md` into one, and the script refuses one rather than printing its source. Convert it
  yourself if you must, but then the HTML is yours: *Preparing
  the HTML yourself* applies to it, and so does looking at the result, because converters quietly
  drop raw HTML blocks, `data:` images, table column alignment and the content of `<details>`, and
  the PDF comes out looking finished either way. Reach for `pandoc` first; failing that, `cmark-gfm`
  needs every extension spelled out — `-e table -e footnotes -e strikethrough -e autolink --unsafe`,
  and without `--unsafe` each raw HTML block becomes a comment — and it still renders YAML front
  matter as a heading and `> [!NOTE]` as literal text. Patch those in the HTML, not in the source:
  leave the source file alone.
- **Rendering without google-chrome-stable or poppler-utils.** There is no second renderer here by
  design, and the page count and the preview pages both come from poppler.

## If it fails

The script exits non-zero and prints one `html2pdf: …` line on stderr. Fix what it names and run it
again. If you cannot, stop and tell the person what failed and why, quoting that line — they are the
only one who can fix a host problem, and they can only do it if they know what it is.

Do not reach for another tool and do not hand back something else in place of the PDF. A substitute
deliverable hides the failure instead of reporting it.
