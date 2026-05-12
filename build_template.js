/**
 * build_template.js
 *
 * Starter script for a Portwood DocGen template.
 *
 * This builds a generic "parent record with child collections" template that
 * exercises the most common Portwood DocGen patterns:
 *   - A header with title and a parent-record field
 *   - A two-column field-grid for parent fields
 *   - A simple loop over a child collection rendered as a table
 *   - A stacked nested loop (parent header row, then a child detail table)
 *
 * Replace the generic field names ({RecordName}, {ParentField1}, etc.) with
 * the actual field API names from your Salesforce object schema.
 *
 * Run:  node build_template.js
 * Out:  ./output/template.docx
 */

const fs = require('fs');
const path = require('path');
const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  HeadingLevel,
  AlignmentType,
  Table,
  TableRow,
  TableCell,
  WidthType,
  BorderStyle,
  ShadingType,
  PageOrientation,
} = require('docx');

// ---------------------------------------------------------------------------
// Layout constants
// ---------------------------------------------------------------------------
// All widths are in twips (1/1440 inch). Letter-size page with 0.75" margins:
//   8.5" page - 1.5" margins = 7.0" usable width = 10080 twips
// Defining every column width as a derivative of PAGE_WIDTH_TWIPS keeps tables
// visually consistent and avoids the "Word silently rounded a column" problem
// that breaks PDF rendering.

const PAGE_WIDTH_TWIPS = 10080;
const HALF_WIDTH = PAGE_WIDTH_TWIPS / 2;

const BORDER_THIN = {
  style: BorderStyle.SINGLE,
  size: 4, // 1/2 point
  color: '888888',
};

const HEADER_SHADING = {
  type: ShadingType.CLEAR,
  color: 'auto',
  fill: 'E8E8E8',
};

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

/** Standard cell with consistent margins and borders. */
function cell({ text, width, bold = false, shaded = false, alignment }) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    shading: shaded ? HEADER_SHADING : undefined,
    borders: {
      top: BORDER_THIN,
      bottom: BORDER_THIN,
      left: BORDER_THIN,
      right: BORDER_THIN,
    },
    children: [
      new Paragraph({
        alignment,
        children: [new TextRun({ text, bold })],
      }),
    ],
  });
}

/** A blank spacer paragraph. */
function spacer() {
  return new Paragraph({ children: [new TextRun({ text: '' })] });
}

// ---------------------------------------------------------------------------
// Document sections
// ---------------------------------------------------------------------------

function buildTitle() {
  return [
    new Paragraph({
      heading: HeadingLevel.HEADING_1,
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text: 'Record Summary: {RecordName}', bold: true, size: 32 })],
    }),
    spacer(),
  ];
}

/**
 * A two-column field grid for parent record fields.
 * Each row: [Label, {MergeTag}]
 */
function buildFieldGrid() {
  const labelWidth = HALF_WIDTH * 0.35;
  const valueWidth = HALF_WIDTH * 0.65;

  const rows = [
    ['Field 1', '{ParentField1}'],
    ['Field 2', '{ParentField2}'],
    ['Field 3', '{ParentField3}'],
    ['Field 4', '{ParentField4}'],
  ].map(
    ([label, tag]) =>
      new TableRow({
        children: [
          cell({ text: label, width: labelWidth, bold: true, shaded: true }),
          cell({ text: tag, width: valueWidth }),
        ],
      }),
  );

  return new Table({
    width: { size: HALF_WIDTH, type: WidthType.DXA },
    columnWidths: [labelWidth, valueWidth],
    rows,
  });
}

/**
 * A simple loop: iterate over a child collection and render each item as a row.
 *
 * Portwood loop syntax:
 *   {#ChildCollectionName}
 *     ... fields from each child record ...
 *   {/ChildCollectionName}
 *
 * The loop tags go in their own table rows above/below the data row.
 * The data row itself contains the merge tags for fields on each child record.
 */
function buildSimpleLoopTable() {
  const colA = PAGE_WIDTH_TWIPS * 0.4;
  const colB = PAGE_WIDTH_TWIPS * 0.3;
  const colC = PAGE_WIDTH_TWIPS * 0.3;

  return new Table({
    width: { size: PAGE_WIDTH_TWIPS, type: WidthType.DXA },
    columnWidths: [colA, colB, colC],
    rows: [
      // Header row
      new TableRow({
        tableHeader: true,
        children: [
          cell({ text: 'Item Name', width: colA, bold: true, shaded: true }),
          cell({ text: 'Quantity', width: colB, bold: true, shaded: true, alignment: AlignmentType.RIGHT }),
          cell({ text: 'Amount', width: colC, bold: true, shaded: true, alignment: AlignmentType.RIGHT }),
        ],
      }),
      // Loop open row — the {#ChildItems} tag lives in cell content
      new TableRow({
        children: [
          cell({ text: '{#ChildItems}{ChildName}', width: colA }),
          cell({ text: '{ChildQuantity}', width: colB, alignment: AlignmentType.RIGHT }),
          cell({ text: '{ChildAmount}{/ChildItems}', width: colC, alignment: AlignmentType.RIGHT }),
        ],
      }),
    ],
  });
}

/**
 * Stacked nested loop pattern.
 *
 * Use this when you want: "For each parent child, show its header info, then
 * a table of that child's own children." Common Portwood layout: a parent
 * record header row spanning the full width, then a detail table beneath it,
 * repeated for each parent child.
 *
 * The trick is that the outer loop tags go on standalone paragraphs *between*
 * the inner table(s), not inside table cells. This avoids the nested-table
 * border-clipping issues you get when both loops are inside the same table.
 */
function buildStackedNestedLoop() {
  const result = [];

  // Outer loop opens on its own paragraph
  result.push(
    new Paragraph({
      children: [new TextRun({ text: '{#ParentChildren}', bold: false })],
    }),
  );

  // Header bar for each parent-child record (full-width single-cell table)
  result.push(
    new Table({
      width: { size: PAGE_WIDTH_TWIPS, type: WidthType.DXA },
      columnWidths: [PAGE_WIDTH_TWIPS],
      rows: [
        new TableRow({
          children: [
            cell({
              text: '{ParentChildName} — {ParentChildStatus}',
              width: PAGE_WIDTH_TWIPS,
              bold: true,
              shaded: true,
            }),
          ],
        }),
      ],
    }),
  );

  // Inner detail table — loops over GrandchildItems for the current parent child
  const colA = PAGE_WIDTH_TWIPS * 0.5;
  const colB = PAGE_WIDTH_TWIPS * 0.25;
  const colC = PAGE_WIDTH_TWIPS * 0.25;

  result.push(
    new Table({
      width: { size: PAGE_WIDTH_TWIPS, type: WidthType.DXA },
      columnWidths: [colA, colB, colC],
      rows: [
        new TableRow({
          tableHeader: true,
          children: [
            cell({ text: 'Detail', width: colA, bold: true, shaded: true }),
            cell({ text: 'Value', width: colB, bold: true, shaded: true, alignment: AlignmentType.RIGHT }),
            cell({ text: 'Notes', width: colC, bold: true, shaded: true }),
          ],
        }),
        new TableRow({
          children: [
            cell({ text: '{#GrandchildItems}{GrandchildName}', width: colA }),
            cell({ text: '{GrandchildValue}', width: colB, alignment: AlignmentType.RIGHT }),
            cell({ text: '{GrandchildNotes}{/GrandchildItems}', width: colC }),
          ],
        }),
      ],
    }),
  );

  result.push(spacer());

  // Outer loop closes on its own paragraph
  result.push(
    new Paragraph({
      children: [new TextRun({ text: '{/ParentChildren}' })],
    }),
  );

  return result;
}

function sectionHeading(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    children: [new TextRun({ text, bold: true })],
    spacing: { before: 240, after: 120 },
  });
}

// ---------------------------------------------------------------------------
// Assemble the document
// ---------------------------------------------------------------------------

const doc = new Document({
  creator: 'Portwood DocGen Template Starter',
  title: 'Record Summary Template',
  styles: {
    default: {
      document: {
        run: { font: 'Calibri', size: 22 }, // 11pt
      },
    },
  },
  sections: [
    {
      properties: {
        page: {
          margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 }, // 0.75"
          size: { orientation: PageOrientation.PORTRAIT },
        },
      },
      children: [
        ...buildTitle(),
        sectionHeading('Record Details'),
        buildFieldGrid(),
        sectionHeading('Line Items'),
        buildSimpleLoopTable(),
        sectionHeading('Related Items by Category'),
        ...buildStackedNestedLoop(),
      ],
    },
  ],
});

// ---------------------------------------------------------------------------
// Write output
// ---------------------------------------------------------------------------

const outDir = path.join(__dirname, 'output');
if (!fs.existsSync(outDir)) fs.mkdirSync(outDir, { recursive: true });

const outPath = path.join(outDir, 'template.docx');

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(outPath, buf);
  console.log(`Wrote ${outPath}`);
  console.log('Upload this file to Salesforce as a Portwood DocGen template.');
});
