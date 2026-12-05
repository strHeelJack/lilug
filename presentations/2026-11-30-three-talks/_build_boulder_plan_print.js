const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, BorderStyle, WidthType, ShadingType,
  VerticalAlign, PageNumber } = require("../../WEBSITES/PRINT-CHECKLISTS/_builders/node_modules/docx");
const fs = require("fs");
const path = require("path");

const NAVY = "1B2A4A";
const GOLD = "C9A84C";
const CREAM = "FFFDF9";
const CHAR = "1A1A1A";
const MUTE = "5C584F";
const RULE = { style: BorderStyle.SINGLE, size: 4, color: "E4D7B0" };
const NONE = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const PAGE = 10080;

function p(text, opts = {}) {
  const { size = 22, font = "Calibri", color = CHAR, bold = false, italics = false, before = 0, after = 80 } = opts;
  return new Paragraph({
    spacing: { before, after, line: 276 },
    children: [new TextRun({ text, font, size, color, bold, italics })],
  });
}

function h(text) {
  return new Paragraph({
    border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: GOLD, space: 1 } },
    spacing: { before: 280, after: 120 },
    children: [new TextRun({ text, font: "Georgia", size: 28, color: NAVY, bold: true })],
  });
}

function cell(width, text, opts = {}) {
  const { fill = CREAM, bold = false, color = CHAR, font = "Calibri", size = 18 } = opts;
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    shading: { fill, type: ShadingType.CLEAR },
    margins: { top: 60, bottom: 60, left: 80, right: 80 },
    borders: { top: RULE, bottom: RULE, left: NONE, right: NONE },
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({
      spacing: { before: 20, after: 20 },
      children: [new TextRun({ text, font, size, color, bold })],
    })],
  });
}

function headerRow(labels, widths) {
  return new TableRow({
    cantSplit: true,
    tableHeader: true,
    children: labels.map((label, i) => cell(widths[i], label, { fill: NAVY, bold: true, color: "FFFDF9", size: 18 })),
  });
}

function dataRow(values, widths) {
  return new TableRow({
    cantSplit: true,
    children: values.map((value, i) => cell(widths[i], value)),
  });
}

function table(labels, rows, widths) {
  return new Table({
    width: { size: PAGE, type: WidthType.DXA },
    columnWidths: widths,
    rows: [headerRow(labels, widths), ...rows.map((row) => dataRow(row, widths))],
  });
}

function tick(title, body) {
  return new Paragraph({
    spacing: { before: 60, after: 40, line: 276 },
    children: [
      new TextRun({ text: "[  ]  ", font: "Calibri", size: 22, color: NAVY, bold: true }),
      new TextRun({ text: title, font: "Calibri", size: 22, color: NAVY, bold: true }),
      new TextRun({ text: "   " + body, font: "Calibri", size: 22, color: CHAR }),
    ],
  });
}

const W2 = [2880, 7200];

const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 22 } } } },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 860, right: 1080, bottom: 860, left: 1080 },
      },
    },
    headers: {
      default: new Header({
        children: [new Paragraph({
          border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: GOLD, space: 1 } },
          spacing: { after: 80 },
          children: [
            new TextRun({ text: "BUILD THE BOULDER", font: "Calibri", size: 18, color: GOLD, bold: true }),
            new TextRun({ text: "   ·   The plan", font: "Calibri", size: 18, color: MUTE }),
          ],
        })],
      }),
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          border: { top: { style: BorderStyle.SINGLE, size: 8, color: GOLD, space: 8 } },
          spacing: { before: 60 },
          children: [
            new TextRun({ text: "Complexity talk   ·   Page ", font: "Calibri", size: 16, color: MUTE }),
            new TextRun({ children: [PageNumber.CURRENT], font: "Calibri", size: 16, color: MUTE }),
          ],
        })],
      }),
    },
    children: [
      p("The complexity plan", { size: 40, font: "Georgia", color: NAVY, bold: true, before: 40, after: 40 }),
      p("Twelve to fifteen minutes. Open cold. The first line is spoken. The ideas flow, and they grow with the AI, on a framework of your own making.", { size: 22, color: MUTE, before: 40, after: 160 }),

      h("The spine"),
      table(
        ["Beat", "What the room hears"],
        [
          ["The question", "Can God make a boulder so heavy he can't lift it? Then: can I build something so big I can't carry it?"],
          ["The answer", "Yes. I lift it anyway, because I stopped lifting it alone."],
          ["The field", "Overwhelm is ideas with no walls. Complexity is the playground."],
          ["Three moves", "State the real goal. Let the ideas flow and grow them with the AI. Build the pipeline that lets them all run."],
          ["The ideascape", "The sprawl is where the plot is born, grows, and lives."],
          ["The close", "The boulder was the syllabus. Every day's a big day. I like it that way."],
        ],
        W2
      ),

      h("How the ideas grow"),
      p("Let the ideas flow. Work with the AI to grow all of them. Natural growth, on a framework of your own creation. Your ideas, your parameters, and your limitations stay in."),
      p("Then take that sprawling ideascape and let it be the ground. The plot is born there. It grows there. It lives there. One door at a time."),
      table(
        ["Place", "What it is for"],
        [
          ["A world", "Vast enough for a series, an app, or a whole shelf of books."],
          ["A playground", "Where a line, a plate, or a song gets tried until one lands."],
          ["A sandbox", "One work. Its own walls. Nothing else crosses them."],
        ],
        W2
      ),
      p("Inside those places: books, creative works, apps, and the things that do not have a name yet. A book gets a city and decades. A creative work gets the bit, the plate, or the song. An app is a tool someone else can hold. Club Club and the parking game stay out of this talk. Those are other nights.", { before: 140 }),

      h("Visuals still to add"),
      p("The words are on the slides. The pictures come next. One picture for each place, from the real work, when we have it. A world. A playground. A sandbox. Leave the gold and the near-black page as it is. Add the picture beside the words. Do not cover the line the room has to read."),
      p("Other pictures can wait until a slide is asking for one. The open stays a bare question. The last line stays bare."),

      h("Music"),
      p("Yes. A track can be baked into the PowerPoint file. It can be set to start with the title, hide the speaker icon, and keep playing under the slides."),
      p("For this talk, play your own music from a separate player. The deck is shown in LibreOffice, and later from a phone. Those two drop a hidden soundtrack more often than they play it. A track you start yourself keeps going when the slides change, and you can lower it for the last line."),
      p("Start it under the title, quiet enough that the first spoken line is clear. Let it sit under the talk. Pull it down before \"Every day's a big day,\" so the room hears that line."),

      h("Mark the work"),
      tick("Places.", "World, playground, and sandbox are on the slides."),
      tick("What you make.", "Books, creative works, apps, and the unnamed things."),
      tick("A picture of a world.", "Still open."),
      tick("A picture of a playground.", "Still open."),
      tick("A picture of a sandbox.", "Still open."),
      tick("Music.", "Your own player, under the title, down for the last line."),
    ],
  }],
});

const out = path.join(__dirname, "BUILD-THE-BOULDER-PLAN-PRINT.docx");
Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(out, buf);
  console.log(out, buf.length);
});
