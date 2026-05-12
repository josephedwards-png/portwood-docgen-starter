/**
 * 01_basic_fields.js
 *
 * The simplest possible Portwood DocGen template: a few paragraphs containing
 * field merge tags. No tables, no loops, no images.
 *
 * Use this pattern for: cover letters, simple acknowledgments, single-record
 * summary docs.
 *
 * Run:  node examples/01_basic_fields.js
 * Out:  ./output/01_basic_fields.docx
 */

const fs = require('fs');
const path = require('path');
const { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType } = require('docx');

const doc = new Document({
  styles: {
    default: { document: { run: { font: 'Calibri', size: 22 } } },
  },
  sections: [
    {
      properties: { page: { margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 } } },
      children: [
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          alignment: AlignmentType.CENTER,
          children: [new TextRun({ text: 'Hello, {RecordName}', bold: true })],
        }),
        new Paragraph({ children: [new TextRun('')] }),
        new Paragraph({
          children: [
            new TextRun('This document was generated on '),
            new TextRun({ text: '{TodayDate}', bold: true }),
            new TextRun(' for record '),
            new TextRun({ text: '{RecordId}', bold: true }),
            new TextRun('.'),
          ],
        }),
        new Paragraph({ children: [new TextRun('')] }),
        new Paragraph({
          children: [
            new TextRun('Status: '),
            new TextRun({ text: '{Status}', bold: true }),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun('Owner: '),
            new TextRun({ text: '{OwnerName}', bold: true }),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun('Description: '),
            new TextRun('{Description}'),
          ],
        }),
      ],
    },
  ],
});

const outDir = path.join(__dirname, '..', 'output');
if (!fs.existsSync(outDir)) fs.mkdirSync(outDir, { recursive: true });
const outPath = path.join(outDir, '01_basic_fields.docx');

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(outPath, buf);
  console.log(`Wrote ${outPath}`);
});
