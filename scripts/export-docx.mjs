import { readFile, writeFile } from 'node:fs/promises';
import { Document, Packer, Paragraph, HeadingLevel, TextRun, Table, TableCell, TableRow, WidthType, AlignmentType, BorderStyle } from 'docx';

const [inputPath, outputPath] = process.argv.slice(2);

if (!inputPath || !outputPath) {
  console.error('Usage: npm run export:docx <input.json> <output.docx>');
  process.exit(1);
}

const raw = await readFile(inputPath, 'utf8');
const data = JSON.parse(raw);
const items = Array.isArray(data.items) ? data.items : [];

const rows = [
  new TableRow({
    children: [
      new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: 'Area', bold: true })] })], width: { size: 20, type: WidthType.PERCENTAGE } }),
      new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: 'Category', bold: true })] })], width: { size: 20, type: WidthType.PERCENTAGE } }),
      new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: 'Description', bold: true })] })], width: { size: 40, type: WidthType.PERCENTAGE } }),
      new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: 'Status', bold: true })] })], width: { size: 20, type: WidthType.PERCENTAGE } })
    ]
  })
];

items.forEach((item) => {
  rows.push(new TableRow({
    children: [
      new TableCell({ children: [new Paragraph(item.area || 'N/A')] }),
      new TableCell({ children: [new Paragraph(item.category || 'N/A')] }),
      new TableCell({ children: [new Paragraph(item.description || '')] }),
      new TableCell({ children: [new Paragraph(item.status || 'N/A')] })
    ]
  }));
});

const doc = new Document({
  sections: [{
    properties: {},
    children: [
      new Paragraph({ text: 'EHS & Fire Safety Inspection Report', heading: HeadingLevel.HEADING_1, alignment: AlignmentType.CENTER }),
      new Paragraph({ children: [new TextRun({ text: `Date: ${data.date || 'N/A'} | Inspector: ${data.inspector || 'N/A'}` })] }),
      new Paragraph({ text: '' }),
      new Table({
        rows,
        width: { size: 100, type: WidthType.PERCENTAGE },
        borders: {
          top: { style: BorderStyle.SINGLE, size: 1, color: '000000' },
          bottom: { style: BorderStyle.SINGLE, size: 1, color: '000000' },
          left: { style: BorderStyle.SINGLE, size: 1, color: '000000' },
          right: { style: BorderStyle.SINGLE, size: 1, color: '000000' },
          insideHorizontal: { style: BorderStyle.SINGLE, size: 1, color: '000000' },
          insideVertical: { style: BorderStyle.SINGLE, size: 1, color: '000000' }
        }
      })
    ]
  }]
});

const buffer = await Packer.toBuffer(doc);
await writeFile(outputPath, buffer);
console.log(`Created ${outputPath}`);
