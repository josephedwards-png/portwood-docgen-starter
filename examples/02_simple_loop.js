/**
 * 02_simple_loop.js
 *
 * A loop over a child collection rendered as a table. This is the most common
 * Portwood DocGen pattern: a parent record with a related list rendered as
 * tabular rows.
 *
 * Loop tag placement notes:
 *   - {#ChildItems} opens the loop, {/ChildItems} closes it
 *   - The opening tag goes at the START of the FIRST CELL of the data row
 *   - The closing tag goes at the END of the LAST CELL of the same data row
 *   - Portwood will repeat the entire row for each child record in the collection
 *
 * Run:  node examples/02_simple_loop.js
 * Out:  ./output/02_simple_loop.docx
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

const PAGE_WIDTH = 10080; // 7.0" in twips
const COL_NAME = PAGE_WIDTH * 0.5;
const COL_QTY = PAGE_WIDTH * 0.25;
const COL_AMT = PAGE_WIDTH * 0.25;

const BORDER = { style: BorderStyle.SINGLE, size: 4, color: '888888' };
const BORDERS = { top: BORDER, bottom: BORDER, left: BORDER, right: BORDER };
const HEADER_SHADE = { type: ShadingType.CLEAR, color: 'auto', fill: 'E8E8E8' };

function cell({ text, width, bold = false, shaded = false, alignment }) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    shading: shaded ? HEADER_SHADE : undefined,
    borders: BORDERS,
    children: [new Paragraph({ alignment, children: [new TextRun({ text, bold })] })],
  });
}

const lineItemsTable = new Table({
  width: { size: PAGE_WIDTH, type: WidthType.DXA },
  columnWidths: [COL_NAME, COL_QTY, COL_AMT],
  rows: [
    new TableRow({
      tableHeader: true,
      children: [
        cell({ text: 'Item', width: COL_NAME, bold: true, shaded: true }),
        cell({ text: 'Qty', width: COL_QTY, bold: true, shaded: true, alignment: AlignmentType.RIGHT }),
        cell({ text: 'Amount', width: COL_AMT, bold: true, shaded: true, alignment: AlignmentType.RIGHT }),
      ],
    }),
    // The data row — note the loop open at the start of the first cell
    // and the loop close at the end of the last cell.
    new TableRow({
      children: [
        cell({ text: '{#LineItems}{ItemName}', width: COL_NAME }),
        cell({ text: '{Quantity}', width: COL_QTY, alignment: AlignmentType.RIGHT }),
        cell({ text: '{Amount}{/LineItems}', width: COL_AMT, alignment: AlignmentType.RIGHT }),
      ],
    }),
  ],
});

const doc = new Document({
  styles: { default: { document: { run: { font: 'Calibri', size: 22 } } } },
  sections: [
    {
      properties: { page: { margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 } } },
      children: [
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          alignment: AlignmentType.CENTER,
          children: [new TextRun({ text: 'Order {OrderNumber}', bold: true })],
        }),
        new Paragraph({ children: [new TextRun('')] }),
        new Paragraph({
          heading: HeadingLevel.HEADING_2,
          children: [new TextRun({ text: 'Line Items', bold: true })],
        }),
        lineItemsTable,
      ],
    },
  ],
});

const outDir = path.join(__dirname, '..', 'output');
if (!fs.existsSync(outDir)) fs.mkdirSync(outDir, { recursive: true });
const outPath = path.join(outDir, '02_simple_loop.docx');

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(outPath, buf);
  console.log(`Wrote ${outPath}`);
});
