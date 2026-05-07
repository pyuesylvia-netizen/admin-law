// Shared helpers for building the admin law notes
const { Paragraph, TextRun, HeadingLevel, AlignmentType, Table, TableRow, TableCell,
        BorderStyle, WidthType, ShadingType, LevelFormat, PageBreak } = require('docx');

const border = { style: BorderStyle.SINGLE, size: 4, color: "999999" };
const borders = { top: border, bottom: border, left: border, right: border };

// Heading helpers
const H1 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_1,
  children: [new TextRun({ text, bold: true, size: 36, color: "1F3864" })],
  spacing: { before: 360, after: 200 }
});

const H2 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_2,
  children: [new TextRun({ text, bold: true, size: 30, color: "2E74B5" })],
  spacing: { before: 280, after: 160 }
});

const H3 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_3,
  children: [new TextRun({ text, bold: true, size: 26, color: "2E74B5" })],
  spacing: { before: 220, after: 120 }
});

const H4 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_4,
  children: [new TextRun({ text, bold: true, italics: true, size: 24, color: "404040" })],
  spacing: { before: 180, after: 100 }
});

// Paragraph with mixed styled text
const P = (...runs) => new Paragraph({
  children: runs,
  spacing: { after: 120 },
  alignment: AlignmentType.JUSTIFIED
});

// Plain text run
const T = (text, opts = {}) => new TextRun({ text, ...opts });

// Bold
const B = (text) => new TextRun({ text, bold: true });

// Italic (cases)
const I = (text) => new TextRun({ text, italics: true });

// Bold + italic
const BI = (text) => new TextRun({ text, bold: true, italics: true });

// Highlighted/colored text
const C = (text, color = "C00000") => new TextRun({ text, bold: true, color });

// Underline
const U = (text) => new TextRun({ text, underline: {} });

// Bullet point
const BUL = (...runs) => new Paragraph({
  numbering: { reference: "bullets", level: 0 },
  children: runs,
  spacing: { after: 80 }
});

// Sub-bullet
const SUB = (...runs) => new Paragraph({
  numbering: { reference: "bullets", level: 1 },
  children: runs,
  spacing: { after: 60 }
});

// Numbered
const NUM = (...runs) => new Paragraph({
  numbering: { reference: "numbers", level: 0 },
  children: runs,
  spacing: { after: 80 }
});

// IRAC label paragraph
const IRAC = (label, ...runs) => new Paragraph({
  children: [
    new TextRun({ text: label + ": ", bold: true, color: "C00000" }),
    ...runs
  ],
  spacing: { after: 100 },
  alignment: AlignmentType.JUSTIFIED
});

// Block quote
const QUOTE = (text) => new Paragraph({
  children: [new TextRun({ text, italics: true, color: "595959" })],
  indent: { left: 720 },
  spacing: { after: 120 }
});

// Page break
const PB = () => new Paragraph({ children: [new PageBreak()] });

// 2-column table for case rows
const caseRow = (label, content) => new TableRow({
  children: [
    new TableCell({
      borders, width: { size: 1800, type: WidthType.DXA },
      shading: { fill: "DEEAF6", type: ShadingType.CLEAR },
      margins: { top: 80, bottom: 80, left: 120, right: 120 },
      children: [new Paragraph({ children: [new TextRun({ text: label, bold: true })] })]
    }),
    new TableCell({
      borders, width: { size: 7560, type: WidthType.DXA },
      margins: { top: 80, bottom: 80, left: 120, right: 120 },
      children: [new Paragraph({ children: [new TextRun({ text: content })] })]
    })
  ]
});

// Case box - structured display
const caseBox = (caseName, citation, facts, principle, held) => {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [1800, 7560],
    rows: [
      new TableRow({
        children: [
          new TableCell({
            borders, width: { size: 9360, type: WidthType.DXA },
            shading: { fill: "1F3864", type: ShadingType.CLEAR },
            margins: { top: 80, bottom: 80, left: 120, right: 120 },
            columnSpan: 2,
            children: [new Paragraph({ children: [
              new TextRun({ text: caseName + " ", bold: true, italics: true, color: "FFFFFF", size: 24 }),
              new TextRun({ text: citation, color: "FFFFFF", size: 22 })
            ]})]
          })
        ]
      }),
      caseRow("FACTS", facts),
      caseRow("PRINCIPLE", principle),
      caseRow("HELD", held)
    ]
  });
};

// Distinguishing/comparison row helper
const distinguishBox = (text) => new Paragraph({
  children: [
    new TextRun({ text: "⚖ DISTINGUISH/COMPARE: ", bold: true, color: "C00000" }),
    new TextRun({ text, italics: true })
  ],
  shading: { fill: "FFF2CC", type: ShadingType.CLEAR },
  spacing: { after: 100 },
  indent: { left: 360, right: 360 }
});

// Tip box
const tipBox = (text) => new Paragraph({
  children: [
    new TextRun({ text: "★ A+ TIP: ", bold: true, color: "00B050" }),
    new TextRun({ text, italics: true })
  ],
  shading: { fill: "E2EFDA", type: ShadingType.CLEAR },
  spacing: { after: 100 },
  indent: { left: 360, right: 360 }
});

module.exports = {
  H1, H2, H3, H4, P, T, B, I, BI, C, U,
  BUL, SUB, NUM, IRAC, QUOTE, PB,
  caseBox, caseRow, distinguishBox, tipBox,
  border, borders
};
