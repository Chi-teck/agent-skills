---
name: ct-pdf
description: 'Make a PDF: a report, an invoice, a quote, a letter or any other document, from a brief, a text, a Markdown file or a ready HTML file. Use whenever a PDF is the deliverable, and when one came out wrong: no margins, wrong paper size, unwanted headers and footers.'
compatibility: Needs Bash and google-chrome-stable, and pdftoppm from poppler-utils for --preview alone.
---

# ct-pdf

`<skill>` below stands for the directory of this file.

1. Read `<skill>/assets/template.html`, the bare frame of a page, and write the document in it with
   those of the parts below that its content needs.
2. Render it. The script prints the PDF's path, size and page count:

   ```bash
   <skill>/scripts/html2pdf.sh report.html report.pdf
   ```

3. Answer with the path, the page count and a line on what it is.

**An HTML file somebody handed you is rendered as it is:** step 2 alone, with no change to the file.

## How to work

- **The design is settled.** The template's stylesheet, which the script finds by its link, sets the
  fonts, colors, margins, page numbers and page breaks. Do not open it, copy it or plan a layout:
  choose a part for each piece of the content. Only where no part fits, add a `<style>` after the
  link.
- **Write the page straight to its file,** whole and without a draft, in a temporary directory. A
  later change is an edit to it and another run.
- **The wording of a source is not yours.** Carry over all of it, unchanged to the last character;
  only the layout, `&nbsp;` included, is your choice.
- **From a brief, write only what it says,** and each fact once: add no terms or notes of your own.
- **Sums are yours when you work from a brief:** compute each line, the tax and the total with a
  command. Sums in a source are its wording: if they do not add up, keep them and say so in the answer.
- **Do not look at the PDF** unless you added styles or were asked for a check. Then look once, fix
  what is wrong, render again and stop. Open it with a tool that shows PDFs, or render with
  `--preview`, which writes a PNG of each page. Write no scripts to check it. If you did not look,
  do not say you did.

## The parts

**Title block:** the template's `header`, with the `h1` alone unless the source or the brief gives
more: a `<p class="kicker">` above it for a company or a kind of document the title does not name, a
`<p class="subtitle">` under it, then the details, as below. Set the page's `lang` and `title` too.

**Sections:** a `section` for each part of the document, with an `h2`, then `h3` and `h4` inside it.
Nothing is numbered for you, so write the numbers of headings, tables and figures where the source
has them, and link to a section by its `id`.

**Details:** labels with short values, such as the parties and date of an invoice. The label drops
its colon:

```html
<dl class="details"><dt>Customer</dt><dd>Example Ltd</dd><dt>Date</dt><dd>30&nbsp;November 2026</dd></dl>
```

**Table:** `num` goes on every cell of a number column, its header included. Total rows end the
`tbody`, never a `tfoot`: a `th` label makes the row bold, a `td` leaves it plain. The first total
adds up the column above it, so a discount goes into the lines or into the totals, never into both.
The `caption` is optional.

```html
<table>
  <caption>Work in November</caption>
  <thead><tr><th>Item</th><th class="num">Hours</th><th class="num">Sum, €</th></tr></thead>
  <tbody>
    <tr><td>Support</td><td class="num">12</td><td class="num">4 200</td></tr>
    <tr class="total"><td colspan="2">VAT 20 %</td><td class="num">840</td></tr>
    <tr class="total"><th colspan="2">Total</th><td class="num">5 040</td></tr>
  </tbody>
</table>
```

**Callout:** what the reader must not miss, a paragraph or two. A quote that opens with a word like
"Important" is one; any other quote is a `blockquote`.

```html
<div class="note"><b>Important.</b> The figures for May are estimates.</div>
```

**Lists:** `ul` and `ol`, nested where the source nests them. A checklist has no bullets:

```html
<ul class="checklist"><li class="done">Rates agreed</li><li>Letter sent</li></ul>
```

**Figure:** a picture by its path from the page, or an inline `svg`:

```html
<figure><img src="chart.png" alt="Sales by month"><figcaption>Sales by month</figcaption></figure>
```

**Code:** `code` in a line, `<pre><code>…</code></pre>` for a block, starting right after the tag.
Long lines wrap. Write `<`, `>` and `&` as `&lt;`, `&gt;` and `&amp;`.

**Footnotes:** collected at the end of the document, with no heading:

```html
<p>All sums include VAT<sup><a href="#note-1">1</a></sup>.</p>

<ol class="notes"><li id="note-1">Except in section&nbsp;3.</li></ol>
```

**Signature:** who signs and, if known, their name; the line between them is drawn for you.

```html
<p class="signature"><span>Director</span><span>A. Example</span></p>
```

**Closing line:** a `footer` at the very end, for a contact or "For internal use".

**Keeping text on one line:** put `&nbsp;` between a number and its sign or unit, as in `№&nbsp;42`,
`5&nbsp;%` and `20&nbsp;December`. Number cells need none.

**Keeping blocks on one page:** headings, table rows, callouts, code and figures already hold
together. Wrap others that must in `<div class="keep">`. `new-page` on a block starts a page with it,
and `landscape` on a `div` turns its page, for a table of more than eight columns.

## Limits

- The input is a local HTML file: no URL, and nothing is converted from Markdown or DOCX for you.
- An existing PDF cannot be merged, split, filled in or signed.
- A line at the top of every page is fixed text, never the current section's title:
  `@page { @top-right { content: "Draft"; font: 9pt var(--sans); } }`.
- A page that loads something from the network may need `--timeout MS`.

**When the script fails,** it prints one `html2pdf: …` line. Fix what it names and run it again. If
you cannot, answer with that line, and hand over no other file in place of the PDF.
