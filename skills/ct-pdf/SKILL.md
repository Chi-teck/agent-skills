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
| `-p`, `--preview`    | also write one PNG per page of the finished PDF                       |
| `-r`, `--dpi N`      | preview resolution (default `100`, which puts A4 at 827×1169 px)      |
| `--pages N`          | preview only the first N pages, for a document too long to open whole |
| `-t`, `--timeout MS` | wait MS for a font, image or script off the network                   |
| `-h`, `--help`       | the same table, from the script                                       |

You rarely need `-t`: the script spots a remote `src`, `href` or `url()` in the HTML and waits 1500
ms on its own, saying so when it does. Pass it when that is not enough.

Omit the output path and the PDF is named after the input. Either way the script prints where it
landed, how large it is and how many pages it came to.

**The input is a local HTML file — never a description, never a URL.** If a description is all you
were given, write the HTML first and then run the script on that file. A URL is refused outright;
see *What it cannot do*.

## Preparing the HTML yourself

Only when there is no HTML file to start from. One somebody handed you is rendered as is, not
rewritten and not tidied.

**Read `references/print-css.md` before writing anything.** The print rules live there — colour
adjustment so backgrounds print at all, page breaks, repeating table headers, fonts, images,
landscape — and they are the difference between a document and a screenshot of one.

Write a single self-contained HTML file with one `<style>` block, and start it with the page
geometry:

```css
@page { size: A4; margin: 18mm; }
```

**Let `@page` own the page margins.** Never emulate them with padding on a wrapper div: padding on a
block that fragments across pages applies only to its first and last page, so every page in between
prints hard against the paper edge. Reserve the zero-margin-plus-padded-wrapper pattern for
full-bleed designs, and then use one wrapper per page.

Then render it:

```bash
scripts/html2pdf.sh invoice.html invoice.pdf
```

What comes out is tagged, and an `<a href>` stays clickable in it — so write real anchors rather
than flattening a link to the text of its URL.

**If you can look at images, check the result.** Render with `--preview` instead: the script
rasterises the finished PDF, one PNG per page, so what you are looking at *is* the document — its
real margins, its real page breaks. It prints the paths; open every one of them. Content fits the
page count you intended, nothing overflows or clips, coloured backgrounds are actually there, and
above all the inner pages kept their top and bottom margins. Fix and re-render; three passes is
plenty, and if it is still wrong after that, say what is wrong rather than shipping it quietly.

On something long, cap it — `--pages 3` — instead of opening twenty images. The script says how many
pages it left out; say so too if you only checked the first few.

**If you cannot, skip `--preview`** — a PNG nobody looks at is one more file to delete — and say in
your reply that the document was not checked visually. The page count is still worth quoting: it is
the one thing you can verify blind, and a two-page invoice that should have been one page is usually
the tell.

**On an invoice, a quote or a receipt, the arithmetic is yours.** Compute every line total, the
subtotal, the tax and the grand total, and check they add up. Do not approximate and do not carry a
number over from the request without re-deriving it — a document that is beautiful and wrong is the
worst thing this skill can produce, because it looks finished.

## Output

Write the PDF where the person can get at it — inside the working directory, or wherever your
harness requires files to live for it to attach them. Then say in one line what it is. No HTML in
the reply, no render logs:

```
Wrote invoice-2026-08.pdf (2 pages). Invoice for August, three line items, £4,120 total.
```

## Clean up

Delete the intermediate files this skill made and keep the PDF. Do it last, so the PNGs are still on
disk while you are checking them.

- The `--preview` PNGs, if you made any — `invoice-1.png`, `invoice-2.png`, one per page. They are
  always yours, including any left over from an earlier pass that ran longer.
- The HTML **only if you wrote it**, i.e. the input was a description.

Never delete an input somebody gave you. An HTML file they handed over stays exactly where it was.

## What it cannot do

Say so; do not work around it.

- **CSS-generated running headers and footers.** Chrome's `--print-to-pdf` ignores `@page` margin
  boxes such as `@top-center`, so a header defined there simply does not appear. Build it into the
  page flow, or repeat a `position: fixed` element — and if you do that, reserve the room for it as
  well, `@page` margin or `body` padding at least the header's own height, or it prints over the
  first line of every page.
- **Anything to an existing PDF** — no merging, splitting, form filling, encryption or signing. This
  renders one document from one page and stops.
- **Fetching a web page.** The input is a file on disk; a URL is refused. Do not save the page and
  render that instead — without its stylesheets, or without the person's session, it comes out as a
  wreck or as the sign-in screen, and it looks plausible enough that nobody checks.
- **Converting Markdown — or DOCX, or anything else — into HTML.** This renders HTML; nothing here
  turns a `.md` into one. Convert it yourself if you must, but then the HTML is yours: *Preparing
  the HTML yourself* applies to it, and so does looking at the result, because converters quietly
  drop raw HTML blocks, `data:` images, table column alignment and the content of `<details>`, and
  the PDF comes out looking finished either way. Leave the source file alone.
- **Rendering without google-chrome-stable or poppler-utils.** There is no second renderer here by
  design, and the page count and the preview pages both come from poppler.

## If it fails

The script exits non-zero and prints one `html2pdf: …` line on stderr. Fix what it names and run it
again. If you cannot, stop and tell the person what failed and why, quoting that line — they are the
only one who can fix a host problem, and they can only do it if they know what it is.

Do not reach for another tool and do not hand back something else in place of the PDF. A substitute
deliverable hides the failure instead of reporting it.
