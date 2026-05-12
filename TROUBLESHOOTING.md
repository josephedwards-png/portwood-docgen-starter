# Troubleshooting Portwood DocGen Templates

A working collection of Portwood DocGen rendering gotchas — things that look fine in Microsoft Word but render unexpectedly in the PDF output, plus other behaviors worth knowing about when authoring templates.

This list grows as more is learned. PRs welcome.

---

## Tables and column widths

### Symptom: tables look identical in Word, but one renders with misaligned columns in the PDF

**Cause:** Microsoft Word treats table column widths as suggestions, not absolutes. Operations like dragging a column boundary, pasting a table, or using "Distribute Columns Evenly" can produce slightly different rounding in the underlying `<w:gridCol w:w="..."/>` values. Word's screen renderer quietly reconciles those differences, so the tables *look* identical in Word. Flying Saucer (Portwood's PDF renderer) honors the grid as written and renders the discrepancy.

**Programmatic mitigation:** Define every column width as a derivative of a single page-width constant. Use the same units (twips, DXA) consistently. Don't mix percent widths with absolute widths in the same template.

**Diagnostic:** Unzip the `.docx` and inspect `word/document.xml`. Compare:
- `<w:tblGrid>` and its `<w:gridCol w:w="..."/>` values across the tables
- `<w:tblW w:type="..." w:w="..."/>` on each table
- `<w:tblLayout w:type="..."/>` (autofit vs fixed)
- First-row `<w:tcW>` values

One of those almost always differs on the misbehaving table.

### Symptom: a table's right edge clips or extends past the page margin

**Cause:** The sum of column widths exceeds the available page width (page width minus left/right margins), or cell margins/padding push the total beyond what's available. Word may shrink to fit; Flying Saucer doesn't.

**Mitigation:** Keep total column widths at or just under `(page_width − left_margin − right_margin)`. Account for cell internal margins explicitly.

### Symptom: nested-table borders appear clipped or doubled

**Cause:** Flying Saucer has limitations rendering tables inside table cells, particularly around border collapse and inner-table widths. The inner table's borders can render outside or overlap the outer cell's borders.

**Mitigation:** Use the "stacked nested loop" pattern (see `examples/03_stacked_nested_loop.js`). Instead of nesting one table inside another, place the outer loop tags on standalone paragraphs that bracket independent sibling tables.

---

## Loops

### Symptom: a loop renders only the first record, or duplicates the header row

**Cause:** Loop open/close tag placement. Portwood is sensitive to where `{#Loop}` and `{/Loop}` appear relative to the table row that should repeat.

**Correct pattern for a row-per-record table:**
- Open tag (`{#Items}`) goes at the start of the first cell's content in the data row
- Close tag (`{/Items}`) goes at the end of the last cell's content in the same row
- The header row is OUTSIDE the loop and renders once

### Symptom: a loop tag appears in the rendered output as literal text instead of being processed

**Cause:** The tag is split across XML formatting runs. If you bolded just the `{` character, or applied a different font to part of the tag, Word stores that as separate `<w:r>` elements with different `<w:rPr>` properties, and Portwood may fail to recognize the tag.

**Programmatic mitigation:** Write merge tags as single `TextRun` objects with no internal formatting changes. The linter (`docgen-template-lint.js`) catches many of these.

**Word mitigation:** Select the entire tag including braces and reapply consistent formatting (font, size, weight, style).

### Symptom: "Apex heap size too large" error on documents with deeply nested loops and many records

**Cause:** Portwood's loop processing accumulates context per iteration. Multi-level nested loops over large datasets can exhaust the Apex heap.

**Mitigation:** Reduce nesting depth where possible. Pre-filter the data before passing it to Portwood. Consider splitting one large template into multiple smaller ones generated separately.

---

## Conditionals and truthiness

### Symptom: a conditional block intended to hide when a field is empty still renders

**Cause:** Portwood's truthy/falsy evaluation does not treat all empty-like values identically. Empty strings, null, `false`, and `0` may not all be handled symmetrically, and behavior can differ between scalar checks and existence checks on related collections.

**Mitigation:** Be explicit. If you need to suppress a section when a field is blank, test against the specific values your data may contain. When in doubt, normalize the data upstream (in a formula field or Apex) before referencing it from the template.

---

## Text and characters

### Symptom: apostrophes or quotation marks render as HTML entities (`&apos;`, `&#39;`, `&quot;`)

**Cause:** Some text fields pass through HTML decoding pathways inconsistently, leaving entities un-decoded in the final PDF.

**Mitigation:** Test fields known to contain apostrophes early. If entities appear in output, raise the specific scenario with the package maintainer — the fix is usually on the rendering side.

### Symptom: right-to-left (RTL) scripts (Arabic, Hebrew) render with incorrect character order or directionality

**Cause:** Flying Saucer has limited RTL support. Bidirectional text rules and complex shaping for Arabic letterforms are not fully implemented.

**Mitigation:** This is a renderer limitation, not a template-authoring problem. Document the limitation for affected users; consider Word-only output for RTL templates if PDF fidelity is required.

---

## Images

### Symptom: an image renders with a stretched or squashed aspect ratio

**Cause:** Historical bug in image-sizing logic for certain image-tag forms. Resolved in recent package versions; verify yours.

**Mitigation:** Stay current on the package version. When sizing images programmatically, set both width and height explicitly using the source image's true aspect ratio.

### Symptom: an image tag renders as literal text

**Cause:** Same as loop tags — tag is split across formatting runs, or the field referenced doesn't return image-compatible data.

**Mitigation:** Keep the image tag as a single, uniformly-formatted run. Verify the source field returns content Portwood can resolve as image data.

---

## Headers, footers, and page setup

### Symptom: CSS appears as visible text in the rendered PDF

**Cause:** Older `renderAs` PDF paths could leak intermediate CSS into the rendered output. Resolved when using the Spring '26 `Blob.toPdf()` Release Update.

**Mitigation:** Enable the Release Update and verify the package version uses the supported rendering path.

### Symptom: repeating header/footer content doesn't appear on every page

**Cause:** Headers and footers in `.docx` are page-level constructs handled by Word's section properties and Flying Saucer's `@page` margin boxes. Different docx-js section configurations produce different XML, and not all combinations are honored by Flying Saucer.

**Mitigation:** Use docx-js `headers` and `footers` properties on the section, with `default` for normal pages. Test in PDF early — Word will show headers/footers reliably even when the PDF path does not.

---

## Working with the generated .docx

### Tip: inspect the XML

A `.docx` is just a zip file. Unzip it (`unzip -d unzipped template.docx`) and look at `word/document.xml`. When something renders unexpectedly, comparing your XML to a known-good template often reveals the cause faster than guessing.

### Tip: don't edit the .docx in Word and save it back

If you save changes to the generated `.docx` from Word, you've forked your template away from the build script. Word's save will:
- Renormalize whitespace and formatting
- Possibly merge or split `<w:r>` runs in ways that affect merge tag recognition
- Introduce its own column-width rounding

Make changes in the build script and re-generate. The `.docx` is a build artifact.

### Tip: keep build scripts reproducible

Pin the docx-js version in `package.json`. Different versions of docx-js can produce subtly different OOXML for the same input, which can change PDF rendering behavior unexpectedly.
