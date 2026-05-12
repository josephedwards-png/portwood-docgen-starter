# Portwood DocGen Template Starter Kit

A programmatic approach to authoring [Portwood DocGen](https://portwoodglobalsolutions.com/) templates for Salesforce — using Node.js and [docx-js](https://docx.js.org/) instead of hand-editing `.docx` files in Microsoft Word.

## Why this exists

Portwood DocGen templates are `.docx` files, and most people author them in Microsoft Word. That works, but Portwood renders to PDF via Flying Saucer, which interprets the underlying OOXML literally. Word's authoring UI hides a lot of state — rounded column widths, inherited layout modes, paste artifacts, implicit grid definitions — that doesn't matter on screen but absolutely matters in the final PDF.

The result: templates that look perfect in Word can render with misaligned tables, clipped borders, or odd spacing in the generated PDF.

This starter kit demonstrates a different approach: **build your Portwood templates programmatically.** You write a Node script that constructs the document explicitly — every table width, every border, every merge tag placement — and run it to produce a clean `.docx`. The template becomes source code: diffable, version-controlled, reproducible, and predictable in both Word and PDF output.

## What you get from this approach

1. **Predictable PDF output.** Tables align. Borders don't clip. Nested loops behave. The "looks fine in Word, broken in PDF" class of bugs largely disappears.
2. **Version control.** The template is a JavaScript file, not a binary blob. Diff it, branch it, code-review it like any other source file.
3. **Reproducibility.** Anyone with the script and Node can rebuild the exact same `.docx`. No "which version of Word did you use" or "did you remember to set fixed column widths."
4. **Easy iteration.** Change a value, re-run the script, upload — no clicking through Word dialogs to find that one cell margin override.

## Prerequisites

- [Node.js](https://nodejs.org/) 18 or higher
- Basic comfort editing JavaScript (you don't need to be a developer — the scripts are mostly declarative)
- A Salesforce org with Portwood DocGen installed

## Quick start

```bash
# Clone or download this repo, then:
cd portwood-docgen-starter
npm install

# Generate the starter template:
node build_template.js

# Output: ./output/template.docx
```

Upload the generated `.docx` to Salesforce as a Portwood DocGen template, configure it against your object, and run it. To make changes, edit `build_template.js` and re-run.

## How it works

Portwood DocGen scans `.docx` files for **merge tags** — plain text patterns like:

- `{FieldName}` — a single field merge
- `{#LoopName}...{/LoopName}` — a loop over a related collection
- `{%ImageField}` — an image merge
- Conditionals, formatters, and other tag variants (see Portwood's documentation)

Because these tags are just plain text in the document, docx-js doesn't need to know anything about them. You write them as strings in paragraphs and table cells. At runtime, Portwood reads the `.docx`, finds the tags, and replaces them with Salesforce data.

The docx-js library handles the OOXML construction — paragraphs, tables, sections, headers, footers, images, styling. You compose the document in JavaScript, then write it to a `.docx` file.

## Repository contents

- **`build_template.js`** — A starter script showing the common patterns: a header with a title, a parent-detail field section, a simple loop table, and a nested loop. Generic field names throughout — swap in whatever your Salesforce schema uses.
- **`examples/`** — Smaller, focused scripts demonstrating individual patterns:
  - `01_basic_fields.js` — single-field merges in paragraphs
  - `02_simple_loop.js` — a loop over a child collection rendered as a table
  - `03_stacked_nested_loop.js` — the "stacked nested loop" pattern for parent-with-child-table layouts
  - `04_with_image.js` — embedding an image and an image merge tag
- **`docgen-template-lint.js`** — A preflight linter that scans a generated `.docx` for common Portwood gotchas (unclosed loops, mismatched tags, suspicious table structures).
- **`TROUBLESHOOTING.md`** — Portwood-specific rendering gotchas collected from real-world template work: column-width drift, nested table border clipping, falsy logic asymmetry, apostrophe decoding, RTL limitations, and others.

## Workflow

1. Write or edit a `build_template.js` script that constructs your document
2. Embed Portwood merge tags as plain text wherever you need merge fields, loops, or images
3. Run `node build_template.js` → produces a `.docx` file in `./output/`
4. (Optional) Run `node docgen-template-lint.js ./output/template.docx` to catch common issues before upload
5. Upload the `.docx` to Salesforce as a Portwood DocGen template
6. To change the template, edit the script and re-run — never touch the `.docx` directly

## A note on Word

You can still open the generated `.docx` in Microsoft Word to preview it. Just don't *save* changes from Word back into your repo — that defeats the purpose. The script is the source of truth; the `.docx` is a build artifact.

If you need to tweak something visual and you're not sure how to express it in docx-js, the docx-js [documentation](https://docx.js.org/) is good, and reading the OOXML inside a `.docx` (it's just a zip of XML files) is often the fastest way to figure out what property name you need.

## License

MIT. Use it, fork it, adapt it, contribute back.

## Contributing

Issues and pull requests welcome — especially additional patterns, additional gotchas for `TROUBLESHOOTING.md`, and improvements to the linter.

## Acknowledgments

Built and refined through real-world Portwood DocGen template work, with significant help from Claude (Anthropic) for iterative debugging of OOXML quirks and Flying Saucer rendering behavior. The barrier to entry for this approach is intentionally low: if you can run `node` and edit a JavaScript file, you can use it.
