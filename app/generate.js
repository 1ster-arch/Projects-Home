const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  HeadingLevel, AlignmentType, BorderStyle, WidthType, ShadingType,
  VerticalAlign
} = require("docx");
const fs = require("fs");

const dataPath = process.argv[2];
const outPath = process.argv[3];
const d = JSON.parse(fs.readFileSync(dataPath, "utf8"));

const BLUE = "1F4E79";
const LIGHT_BLUE = "D6E4F0";
const GRAY = "F2F2F2";

const border = { style: BorderStyle.SINGLE, size: 1, color: "AAAAAA" };
const borders = { top: border, bottom: border, left: border, right: border };

function headerCell(text, width) {
  return new TableCell({
    borders,
    width: { size: width, type: WidthType.DXA },
    shading: { fill: LIGHT_BLUE, type: ShadingType.CLEAR },
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    children: [new Paragraph({
      children: [new TextRun({ text, bold: true, size: 20, color: BLUE })]
    })]
  });
}

function dataCell(text, width) {
  return new TableCell({
    borders,
    width: { size: width, type: WidthType.DXA },
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    children: [new Paragraph({
      children: [new TextRun({ text: text || "—", size: 20 })]
    })]
  });
}

function sectionHeading(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 240, after: 120 },
    children: [new TextRun({ text, bold: true, size: 24, color: BLUE })]
  });
}

function infoTable(rows) {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [2800, 6560],
    rows: rows.map(([label, value]) => new TableRow({
      children: [
        headerCell(label, 2800),
        dataCell(value, 6560)
      ]
    }))
  });
}

const severityColor = { Critical: "C00000", High: "E26B0A", Medium: "BF9000", Low: "375623", Informational: "404040" };
const sev = d.severity || "Medium";

const doc = new Document({
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, font: "Arial", color: BLUE },
        paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 24, bold: true, font: "Arial", color: BLUE },
        paragraph: { spacing: { before: 200, after: 100 }, outlineLevel: 1 } },
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 }
      }
    },
    children: [
      // Title
      new Paragraph({
        heading: HeadingLevel.HEADING_1,
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 60 },
        children: [new TextRun({ text: "VAPT ISO 27001 Compliance Report", bold: true, size: 36, color: BLUE })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 360 },
        children: [new TextRun({ text: "Vulnerability Assessment and Penetration Testing Finding Record", size: 20, color: "555555" })]
      }),

      // ── Section 1: Engagement Details ──
      sectionHeading("1. Engagement Details"),
      infoTable([
        ["Organization", d.org],
        ["Lead Assessor", d.assessor],
        ["Assessment Date", d.date],
        ["Scope / Target", d.scope],
      ]),

      new Paragraph({ spacing: { before: 240, after: 0 }, children: [] }),

      // ── Section 2: Finding Identification ──
      sectionHeading("2. Finding Identification"),
      infoTable([
        ["Finding ID", d.finding_id],
        ["System / Asset", d.system],
        ["ISO 27001 Control", d.iso_control],
        ["Severity", sev],
        ["CVSS Score", d.cvss],
      ]),

      new Paragraph({ spacing: { before: 240, after: 0 }, children: [] }),

      // ── Section 3: Description ──
      sectionHeading("3. Vulnerability Description"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [9360],
        rows: [new TableRow({
          children: [new TableCell({
            borders,
            width: { size: 9360, type: WidthType.DXA },
            margins: { top: 120, bottom: 120, left: 160, right: 160 },
            children: [new Paragraph({
              children: [new TextRun({ text: d.description || "No description provided.", size: 20 })]
            })]
          })]
        })]
      }),

      new Paragraph({ spacing: { before: 240, after: 0 }, children: [] }),

      // ── Section 4: Remediation ──
      sectionHeading("4. Remediation Details"),
      infoTable([
        ["Remediation Owner", d.remediation_owner],
        ["Target Completion", d.target_date],
        ["Current Status", d.status],
      ]),

      new Paragraph({ spacing: { before: 240, after: 0 }, children: [] }),

      // ── Section 5: Evidence ──
      sectionHeading("5. Compliance Evidence"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [9360],
        rows: [new TableRow({
          children: [new TableCell({
            borders,
            width: { size: 9360, type: WidthType.DXA },
            margins: { top: 120, bottom: 120, left: 160, right: 160 },
            children: [new Paragraph({
              children: [new TextRun({ text: d.evidence || "No evidence noted.", size: 20 })]
            })]
          })]
        })]
      }),

      new Paragraph({ spacing: { before: 400, after: 0 }, children: [] }),

      // Footer line
      new Paragraph({
        border: { top: { style: BorderStyle.SINGLE, size: 4, color: BLUE, space: 1 } },
        spacing: { before: 80, after: 80 },
        alignment: AlignmentType.CENTER,
        children: [new TextRun({
          text: `Classification: Confidential – Internal Use Only  |  ISO 27001 Reference: A.12.6.1, A.14.2.1, A.14.2.5`,
          size: 16, color: "777777"
        })]
      }),
    ]
  }]
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(outPath, buf);
  console.log("Done:", outPath);
}).catch(err => {
  console.error(err);
  process.exit(1);
});
