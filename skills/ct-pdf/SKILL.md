---
name: ct-pdf
description: >
  Render a PDF locally with headless Chrome — invoices, quotes, receipts,
  reports, letters, certificates, tickets, CVs, and anything else meant to be
  printed or sent as a document rather than read in a chat. Use this whenever a
  PDF is the deliverable: turning a local HTML file into one, or writing the
  document first when all you were given is a description of it. Reach for it
  too when a PDF came out wrong — the coloured header printed white, every page
  after the first sat flush against the paper edge with no margins, the paper
  came out Letter instead of A4, or Chrome stamped the date and the URL into the
  margins. Page size, margins, page breaks and repeating table headers are
  controlled by @page and print CSS in the HTML, and the rules for those ship
  with this skill.
compatibility: >
  Requires Bash and google-chrome-stable on PATH; it renders with that and
  nothing else. pdfinfo (poppler-utils) is optional — without it the page count
  is reported as unknown.
---

# ct-pdf

One command does all of it:

```bash
scripts/html2pdf.sh <input.html> [output.pdf]
```

Every path here is relative to the skill's own directory; prefix it with
wherever your agent keeps skills.

| Flag                 | What it does                                                     |
|----------------------|------------------------------------------------------------------|
| `-p`, `--preview`    | also write a PNG of the page next to the PDF                     |
| `-s`, `--size WxH`   | preview size in px (default `1240x1754`, A4 at 150 dpi)          |
| `-t`, `--timeout MS` | wait MS for a font, image or script fetched over the network     |

Omit the output path and the PDF is named after the input. Either way the script
prints where it landed, how large it is and how many pages it came to.

**The input is a local HTML file — never a description, never a URL.** If a
description is all you were given, write the HTML first and then run the script
on that file. A URL is refused outright; see *What it cannot do*.

## Preparing the HTML yourself

Only when there is no HTML file to start from. One somebody handed you is
rendered as it is, not rewritten and not tidied.

**Read `references/print-css.md` before writing anything.** The print rules live
there — colour adjustment so backgrounds print at all, page breaks, repeating
table headers, fonts, images, landscape — and they are the difference between a
document and a screenshot of one.

Write a single self-contained HTML file with one `<style>` block, and start it
with the page geometry:

```css
@page { size: A4; margin: 18mm; }
```

**Let `@page` own the page margins.** Never emulate them with padding on a
wrapper div: padding on a block that fragments across pages applies only to its
first and last page, so every page in between prints hard against the paper
edge. Reserve the zero-margin-plus-padded-wrapper pattern for full-bleed
designs, and then use one wrapper per page.

Then render it:

```bash
scripts/html2pdf.sh invoice.html invoice.pdf
```

**If you can look at images, check the result.** Render with `--preview` instead
and open the PNG: content fits the page count you intended, nothing overflows or
clips, coloured backgrounds are actually there. The preview is one viewport shot
of the first page — when the script reports more than one page, open the PDF
itself and check every page, above all that the inner ones kept their top and
bottom margins. Fix and re-render; three passes is plenty, and if it is still
wrong after that, say what is wrong rather than shipping it quietly.

**If you cannot, skip `--preview`** — a PNG nobody looks at is one more file to
delete — and say in your reply that the document was not checked visually. The
page count is still worth quoting: it is the one thing you can verify blind, and
a two-page invoice that should have been one page is usually the tell.

**On an invoice, a quote or a receipt, the arithmetic is yours.** Compute every
line total, the subtotal, the tax and the grand total, and check they add up. Do
not approximate and do not carry a number over from the request without
re-deriving it — a document that is beautiful and wrong is the worst thing this
skill can produce, because it looks finished.

## Output

Write the PDF where the person can get at it — inside the working directory, or
wherever your harness needs files to live to attach them. Then say in one line
what it is. No HTML in the reply, no render logs:

```
Wrote invoice-2026-08.pdf (2 pages). Invoice for August, three line items, £4,120 total.
```

## Clean up

Delete the intermediate files this skill made and keep the PDF. Do it last, so
the `.png` is still on disk while you are checking it.

- The `--preview` `.png`, if you made one — it is always yours.
- The HTML **only if you wrote it**, i.e. the input was a description.

Never delete an input somebody gave you. An HTML file they handed over stays
exactly where it was.

## What it cannot do

Say so; do not work around it.

- **CSS-generated running headers and footers.** Chrome's `--print-to-pdf`
  ignores `@page` margin boxes such as `@top-center`, so a header defined there
  simply does not appear. Build it into the page flow, or repeat a
  `position: fixed` element.
- **Anything to an existing PDF** — no merging, splitting, form filling,
  encryption or signing. This renders one document from one page and stops.
- **Fetching a web page.** The input is a file on disk; a URL is refused. Do not
  save the page and render that instead — without its stylesheets, or without
  the person's session, it comes out as a wreck or as the sign-in screen, and it
  looks plausible enough that nobody checks.
- **Rendering without google-chrome-stable.** There is no second renderer here
  by design.

## If it fails

The script exits non-zero and prints one `html2pdf: …` line on stderr. Fix what
it names and run it again. If you cannot, stop and tell the person what failed
and why, quoting that line — they are the only one who can fix a host problem,
and they can only do it if they know what it is.

Do not reach for another tool and do not hand back something else in place of
the PDF. A substitute deliverable hides the failure instead of reporting it.
