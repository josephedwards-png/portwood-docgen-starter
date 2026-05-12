/**
 * 04_with_image.js
 *
 * Two image patterns:
 *
 *   1. STATIC IMAGE — a logo or other graphic embedded directly in the template.
 *      docx-js embeds the raw image bytes; Portwood passes it through unchanged.
 *
 *   2. DYNAMIC IMAGE — a Portwood image merge tag of the form {%FieldName}.
 *      At runtime, Portwood replaces the tag with image data from the
 *      referenced Salesforce field (e.g., a ContentDocumentLink or a custom
 *      Image URL field, per Portwood's image-tag rules).
 *
 * Provide your own logo at ./assets/logo.png to use the static-image section.
 * The script will skip it gracefully if the file is missing.
 *
 * Run:  node examples/04_with_image.js
 * Out:  ./output/04_with_image.docx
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
  ImageRun,
} = require('docx');

const children = [
  new Paragraph({
    heading: HeadingLevel.HEADING_1,
    alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: 'Report for {RecordName}', bold: true })],
  }),
  new Paragraph({ children: [new TextRun('')] }),
];

// --- Static image (logo embedded in the template) ---
const logoPath = path.join(__dirname, '..', 'assets', 'logo.png');
if (fs.existsSync(logoPath)) {
  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [
        new ImageRun({
          data: fs.readFileSync(logoPath),
          transformation: { width: 200, height: 60 },
        }),
      ],
    }),
  );
  children.push(new Paragraph({ children: [new TextRun('')] }));
} else {
  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text: '[Place your logo at ./assets/logo.png to embed it here]', italics: true })],
    }),
  );
  children.push(new Paragraph({ children: [new TextRun('')] }));
}

// --- Dynamic image merge tag ---
children.push(
  new Paragraph({
    heading: HeadingLevel.HEADING_2,
    children: [new TextRun({ text: 'Attached Photo', bold: true })],
  }),
);
children.push(
  new Paragraph({
    children: [
      new TextRun(
        'The Portwood image tag below will be replaced with the image referenced ' +
          'by the SignaturePhoto field on the record at generation time:',
      ),
    ],
  }),
);
children.push(new Paragraph({ children: [new TextRun('')] }));
children.push(
  new Paragraph({
    children: [new TextRun('{%SignaturePhoto}')],
  }),
);

const doc = new Document({
  styles: { default: { document: { run: { font: 'Calibri', size: 22 } } } },
  sections: [
    {
      properties: { page: { margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 } } },
      children,
    },
  ],
});

const outDir = path.join(__dirname, '..', 'output');
if (!fs.existsSync(outDir)) fs.mkdirSync(outDir, { recursive: true });
const outPath = path.join(outDir, '04_with_image.docx');

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(outPath, buf);
  console.log(`Wrote ${outPath}`);
});
