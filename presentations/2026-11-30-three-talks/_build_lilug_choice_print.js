const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, BorderStyle, WidthType, ShadingType,
  VerticalAlign, PageNumber } = require("docx");
const fs = require("fs");
const path = require("path");

const NAVY = "1B2A4A";
const GOLD = "C9A84C";
const CREAM = "FFFDF9";
const CHAR = "1A1A1A";
const MUTE = "5C584F";
const RULE = { style: BorderStyle.SINGLE, size: 4, color: "E4D7B0" };
const NONE = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const PAGE = 9360;

function p(text, opts = {}) {
  const { size = 22, font = "Calibri", color = CHAR, bold = false, italics = false, before = 0, after = 80, align } = opts;
  return new Paragraph({
    alignment: align,
    spacing: { before, after, line: 276 },
    children: [new TextRun({ text, font, size, color, bold, italics })],
  });
}

function cell(width, children, fill, borders, align) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    shading: { fill, type: ShadingType.CLEAR },
    margins: { top: 80, bottom: 80, left: 100, right: 100 },
    borders,
    verticalAlign: align || VerticalAlign.CENTER,
    children,
  });
}

function choiceRow(title, body) {
  const rowBorders = { top: RULE, bottom: RULE, left: NONE, right: NONE };
  return new TableRow({
    cantSplit: true,
    children: [
      cell(PAGE, [
        new Paragraph({
          spacing: { before: 80, after: 40 },
          children: [
            new TextRun({ text: "[  ]   ", font: "Calibri", size: 24, color: NAVY, bold: true }),
            new TextRun({ text: title, font: "Georgia", size: 24, color: NAVY, bold: true }),
          ],
        }),
        p(body, { size: 21, color: CHAR, before: 0, after: 60 }),
      ], CREAM, rowBorders, VerticalAlign.TOP),
    ],
  });
}

const doc = new Document({
  styles: {
    default: { document: { run: { font: "Calibri", size: 22 } } },
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 900, right: 1080, bottom: 900, left: 1080 },
      },
    },
    headers: {
      default: new Header({
        children: [new Paragraph({
          border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: GOLD, space: 1 } },
          spacing: { after: 120 },
          children: [
            new TextRun({ text: "LILUG", font: "Calibri", size: 18, color: GOLD, bold: true }),
            new TextRun({ text: "   ·   Pick one talk", font: "Calibri", size: 18, color: MUTE }),
          ],
        })],
      }),
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          border: { top: { style: BorderStyle.SINGLE, size: 8, color: GOLD, space: 8 } },
          spacing: { before: 80 },
          children: [
            new TextRun({ text: "Jack Frasier   ·   ", font: "Calibri", size: 16, color: MUTE }),
            new TextRun({ text: "Page ", font: "Calibri", size: 16, color: MUTE }),
            new TextRun({ children: [PageNumber.CURRENT], font: "Calibri", size: 16, color: MUTE }),
          ],
        })],
      }),
    },
    children: [
      p("Which talk do you want?", { size: 40, font: "Georgia", color: NAVY, bold: true, before: 80, after: 40 }),
      new Paragraph({
        border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: GOLD, space: 1 } },
        spacing: { after: 160 },
        children: [new TextRun({ text: "Tuesday, December 8, 2026  ·  8pm  ·  Digital Ballpark, Plainview", font: "Calibri", size: 20, color: MUTE })],
      }),
      p("Three talks are ready. I only want to bring one. Mark the one you want.", { size: 22, before: 80, after: 160 }),
      new Table({
        width: { size: PAGE, type: WidthType.DXA },
        columnWidths: [PAGE],
        rows: [
          choiceRow(
            "Build the Boulder",
            "Twelve to fifteen minutes. A talk, not a product. The old riddle, turned on the person who builds. Ready to give as it stands."
          ),
          choiceRow(
            "Club Club",
            "A proposal to build with you. Officers, the roll, dues, events, and a meeting that leaves a record. One Long Island club first. The screens are not shot yet."
          ),
          choiceRow(
            "Parallel Park",
            "A proposal with the game running. Built in Unity. The code is C#. A dollar practice app, then the rest of the drive. This is the one just finished."
          ),
        ],
      }),
      p("A note you can send", { size: 28, font: "Georgia", color: NAVY, bold: true, before: 280, after: 80 }),
      p("Subject: Three talks. Which one do you want?", { size: 22, italics: true, color: NAVY, before: 40, after: 80 }),
      p("Hi,", { before: 40, after: 40 }),
      p("I have three talks ready for the December meeting. I only want to bring one. Tell me which you want.", { before: 40, after: 40 }),
      p("1. Build the Boulder. Twelve to fifteen minutes. A talk, not a product.", { before: 40, after: 20 }),
      p("2. Club Club. A proposal to build a club tool with you. One Long Island club first.", { before: 20, after: 20 }),
      p("3. Parallel Park. A driving game I can show running. Built in Unity. I want you in the build.", { before: 20, after: 40 }),
      p("Jack", { before: 40, after: 80 }),
      p("The group’s standing night is the second Tuesday, 8pm, at the Digital Ballpark, 100 Terminal Drive, Plainview. The public site was still showing July, so confirm the December night with the list before you send this.", { size: 18, italics: true, color: MUTE, before: 80, after: 0 }),
    ],
  }],
});

Packer.toBuffer(doc).then((buf) => {
  const out = path.join(__dirname, "LILUG-CHOICE-PRINT.docx");
  fs.writeFileSync(out, buf);
  console.log("wrote", out, buf.length);
});
