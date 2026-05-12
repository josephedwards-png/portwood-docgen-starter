/**
 * 03_stacked_nested_loop.js
 *
 * The "stacked nested loop" pattern: for each parent-child record, render a
 * header bar followed by a detail table of that record's own children.
 *
 * The key insight: don't try to nest loops inside a single table. Flying Saucer
 * (Portwood's PDF renderer) has known problems with nested-table border
 * clipping and column alignment when both loops live in one table structure.
 *
 * Instead, "stack" the layout:
 *   - The OUTER loop tags live on STANDALONE PARAGRAPHS between separate tables
 *   - The INNER loop lives entirely inside its own detail table
 *
 * The outer loop repeats the whole {header table + detail table} block for each
 * parent-child record. Each detail table is a fresh, independent table — no
 * nested-table edge cases.
 *
 * Run:  node examples/03_stacked_nested_loop.js
 * Out:  ./output/03_stacked_nested_loop.docx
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
} = require('docx');

const PAGE_WIDTH = 10080;
const BORDER = { style: BorderStyle.SINGLE, size: 4, color: '888888' };
const BORDERS = { top: BORDER, bottom: BORDER, left: BORDER, right: BORDER };
const HEADER_SHADE = { type: ShadingType.CLEAR, color: 'auto', fill: 'E8E8E8' };
const PARENT_SHADE = { type: ShadingType.CLEAR, color: 'auto', fill: 'CFD8DC' };

function cell({ text, width, bold = false, shading, alignment }) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    shading,
    borders: BORDERS,
    children: [new Paragraph({ alignment, children: [new TextRun({ text, bold })] })],
  });
}

// Header bar for each parent-child record
function parentHeaderTable() {
  return new Table({
    width: { size: PAGE_WIDTH, type: WidthType.DXA },
    columnWidths: [PAGE_WIDTH],
    rows: [
      new TableRow({
        children: [
          cell({
            text: '{ParentChildName} — {ParentChildStatus}',
            width: PAGE_WIDTH,
            bold: true,
            shading: PARENT_SHADE,
          }),
        ],
      }),
    ],
  });
}

// Detail table — inner loop over GrandchildItems
function grandchildDetailTable() {
  const colA = PAGE_WIDTH * 0.5;
  const colB = PAGE_WIDTH * 0.25;
  const colC = PAGE_WIDTH * 0.25;

  return new Table({
    width: { size: PAGE_WIDTH, type: WidthType.DXA },
    columnWidths: [colA, colB, colC],
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          cell({ text: 'Detail', width: colA, bold: true, shading: HEADER_SHADE }),
          cell({ text: 'Value', width: colB, bold: true, shading: HEADER_SHADE, alignment: AlignmentType.RIGHT }),
          cell({ text: 'Notes', width: colC, bold: true, shading: HEADER_SHADE }),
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
  });
}

const doc = new Document({
  styles: { default: { document: { run: { font: 'Calibri', size: 22 } } } },
  sections: [
    {
      properties: { page: { margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 } } },
      children: [
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          alignment: AlignmentType.CENTER,
          children: [new TextRun({ text: '{RecordName} — Detail Report', bold: true })],
        }),
        new Paragraph({ children: [new TextRun('')] }),

        // OUTER loop opens on a standalone paragraph
        new Paragraph({ children: [new TextRun('{#ParentChildren}')] }),

        // Per-iteration content: header bar + detail table
        parentHeaderTable(),
        grandchildDetailTable(),

        // Spacer between iterations
        new Paragraph({ children: [new TextRun('')] }),

        // OUTER loop closes on a standalone paragraph
        new Paragraph({ children: [new TextRun('{/ParentChildren}')] }),
      ],
    },
  ],
});

const outDir = path.join(__dirname, '..', 'output');
if (!fs.existsSync(outDir)) fs.mkdirSync(outDir, { recursive: true });
const outPath = path.join(outDir, '03_stacked_nested_loop.docx');

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(outPath, buf);
  console.log(`Wrote ${outPath}`);
});
