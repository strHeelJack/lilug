const pptxgen = require("pptxgenjs");
const sizeOf = require("image-size");
const path = require("path");
const fs = require("fs");

const SHOT_DIR = "C:\\Users\\str.Heel(Jack)\\Desktop\\Parallel Parkmaster Screenshots";

const BG = "111111";
const CREAM = "F4F1EA";
const MUTE = "B7B1A6";
const GOLD = "C4A35A";
const CARD = "1E1E1E";
const LINE = "3A3A3A";

function deck(title) {
  const pres = new pptxgen();
  pres.defineLayout({ name: "LAYOUT_16x9", width: 10, height: 5.625 });
  pres.layout = "LAYOUT_16x9";
  pres.author = "Jack Frasier";
  pres.title = title;
  pres.subject = "LILUG-style 16:9 deck. Calibri on near-black, same family as the Complexity talk.";
  return pres;
}

function rail(slide, pres, accent = GOLD) {
  slide.background = { color: BG };
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 0.08, h: 5.625,
    fill: { color: accent },
  });
}

function foot(slide, label) {
  slide.addText(label, {
    x: 0.48, y: 5.22, w: 9.0, h: 0.24,
    fontFace: "Calibri", fontSize: 12, color: MUTE, margin: 0,
  });
}

function kicker(slide, text, accent = GOLD) {
  slide.addText(text, {
    x: 0.48, y: 0.32, w: 9.0, h: 0.28,
    fontFace: "Calibri", fontSize: 13, color: accent, margin: 0, charSpacing: 1.2,
  });
}

function h1(slide, text, y) {
  slide.addText(text, {
    x: 0.48, y: y, w: 9.0, h: 1.15,
    fontFace: "Calibri Light", fontSize: 36, color: CREAM, margin: 0,
  });
}

function card(slide, pres, x, y, w, h) {
  slide.addShape(pres.shapes.RECTANGLE, {
    x, y, w, h,
    fill: { color: CARD },
    line: { color: LINE, width: 1 },
  });
}

function shotFile(name) {
  return path.join(SHOT_DIR, name);
}

function addShot(slide, file, x, y, w) {
  const dim = sizeOf(file);
  const h = w * (dim.height / dim.width);
  slide.addImage({ path: file, x, y, w, h });
  return h;
}

function shotCap(slide, text, x, y, w) {
  slide.addText(text, {
    x, y, w, h: 0.36,
    fontFace: "Calibri", fontSize: 14, color: CREAM, margin: 0,
  });
}

function buildBoulder() {
  const pres = deck("Build the Boulder");
  const footLabel = "Jack Frasier   ·   Gordo Edits AI";

  {
    const s = pres.addSlide();
    rail(s, pres);
    s.addText("A TALK", {
      x: 0.48, y: 1.35, w: 8.5, h: 0.3,
      fontFace: "Calibri", fontSize: 14, color: GOLD, margin: 0, charSpacing: 1.6,
    });
    s.addText("Build the Boulder", {
      x: 0.48, y: 1.75, w: 9.0, h: 1.1,
      fontFace: "Calibri Light", fontSize: 48, color: CREAM, margin: 0,
    });
    s.addText("Twelve to fifteen minutes. Open cold. The first line is spoken, not read.", {
      x: 0.48, y: 3.1, w: 8.2, h: 0.45,
      fontFace: "Calibri", fontSize: 16, color: MUTE, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("Hold this slide in silence for a breath, then speak the open with no click. Can God make a boulder so heavy he can't lift it? Slow. Then: you stopped asking it about God. You asked it about yourself.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres);
    kicker(s, "THE OLD QUESTION");
    s.addText("Can God make a boulder so heavy he can't lift it?", {
      x: 0.48, y: 1.5, w: 9.0, h: 2.2,
      fontFace: "Calibri Light", fontSize: 36, color: CREAM, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("You've heard it. The oldest trick question in philosophy. For most of your life you treated it like a riddle with no answer. A dead end people use to poke at faith. Then one day you stopped asking it about God.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres);
    kicker(s, "THE REAL QUESTION");
    s.addText("Can I build something so big I can't carry it?", {
      x: 0.48, y: 1.7, w: 9.0, h: 1.8,
      fontFace: "Calibri Light", fontSize: 36, color: CREAM, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("Pause. Let the room sit with it. Then: Yes. And I can lift it anyway. Not because I'm stronger than the boulder. Because I stopped trying to lift it alone.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres);
    kicker(s, "THE ANSWER");
    s.addText("Yes.", {
      x: 0.48, y: 1.15, w: 9.0, h: 0.9,
      fontFace: "Calibri Light", fontSize: 54, color: GOLD, margin: 0,
    });
    s.addText("I lift it anyway.\nNot because I am stronger.\nBecause I stopped lifting it alone.", {
      x: 0.48, y: 2.25, w: 8.6, h: 1.8,
      fontFace: "Calibri", fontSize: 24, color: CREAM, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("This is the turn of the open. Do not rush into the confession. One beat after 'alone.'");
  }

  {
    const s = pres.addSlide();
    rail(s, pres);
    kicker(s, "ACT ONE");
    h1(s, "Overwhelm is ideas with no walls.", 1.15);
    s.addText("Not too many ideas. Ideas that were never given a place to climb.", {
      x: 0.48, y: 2.6, w: 8.6, h: 0.8,
      fontFace: "Calibri", fontSize: 22, color: MUTE, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("Confession. Comedy, a crime series, a cooking channel, six languages, a PC, a morning machine, land, a locksmith card, a bus license. Each one felt urgent. Each one sat half-finished. You used to think that pile was failure. It was not.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres);
    kicker(s, "ACT ONE");
    h1(s, "Complexity is the playground.", 1.2);
    s.addText("The people who moved did not have fewer ideas.\nThey gave every idea a wall.", {
      x: 0.48, y: 2.6, w: 8.8, h: 1.2,
      fontFace: "Calibri", fontSize: 22, color: CREAM, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("The ones who built real things, real fast, were not the ones who wanted less. They were the ones who put a wall on every idea. Complexity was not the enemy. Here, playground means the whole field. In a few slides you name the three places you actually build in: a world, a playground, a sandbox.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres);
    kicker(s, "ACT TWO  ·  THE WHOLE SYSTEM");
    s.addText("Three moves.", {
      x: 0.48, y: 0.85, w: 9.0, h: 0.6,
      fontFace: "Calibri Light", fontSize: 32, color: CREAM, margin: 0,
    });
    const moves = [
      ["01", "State a goal so large it feels insulting."],
      ["02", "Let the ideas flow, and grow them with the AI."],
      ["03", "Build the machine that lets them all run."],
    ];
    moves.forEach((m, i) => {
      const y = 1.7 + i * 1.05;
      card(s, pres, 0.48, y, 9.0, 0.9);
      s.addText(m[0], {
        x: 0.68, y: y + 0.18, w: 0.8, h: 0.54,
        fontFace: "Calibri", fontSize: 20, color: GOLD, margin: 0, valign: "middle",
      });
      s.addText(m[1], {
        x: 1.6, y: y + 0.18, w: 7.5, h: 0.54,
        fontFace: "Calibri", fontSize: 20, color: CREAM, margin: 0, valign: "middle",
      });
    });
    foot(s, footLabel);
    s.addNotes("This is the spine. Pause after each move. The second move is the method. The ideas were already yours. You let them flow, and you grew them with the AI, on a framework you made. Your parameters. Your limits. Name the three, then take a slide each.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres);
    kicker(s, "MOVE ONE");
    h1(s, "Say the insulting version.", 0.85);
    card(s, pres, 0.48, 2.3, 4.3, 2.2);
    card(s, pres, 5.05, 2.3, 4.45, 2.2);
    s.addText("THE SMALL ONE", {
      x: 0.7, y: 2.48, w: 3.9, h: 0.3,
      fontFace: "Calibri", fontSize: 13, color: MUTE, margin: 0,
    });
    s.addText("I want to write a book.", {
      x: 0.7, y: 2.95, w: 3.9, h: 1.1,
      fontFace: "Calibri Light", fontSize: 22, color: MUTE, margin: 0,
    });
    s.addText("THE REAL ONE", {
      x: 5.27, y: 2.48, w: 4.0, h: 0.3,
      fontFace: "Calibri", fontSize: 13, color: GOLD, margin: 0,
    });
    s.addText("Five books. Detectives. A city. Decades.", {
      x: 5.27, y: 2.95, w: 4.0, h: 1.1,
      fontFace: "Calibri Light", fontSize: 22, color: CREAM, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("The insulting version is the real version. The small version is fear wearing a realistic costume. Use the crime series as the example. Do not list every project yet.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres);
    kicker(s, "MOVE TWO");
    h1(s, "Let the ideas flow.", 0.9);
    s.addText("Grow all of them with the machine.\nOn a framework you made.\nYour ideas. Your parameters. Your limits.", {
      x: 0.48, y: 2.4, w: 8.8, h: 1.8,
      fontFace: "Calibri", fontSize: 22, color: CREAM, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("Slow. You let your ideas flow. You worked with the AI to grow all of them. Natural growth. The framework is your own. Every idea you already had, every parameter, every limit, stays in. You are growing a field, on ground you laid.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres);
    kicker(s, "THE IDEASCAPE");
    h1(s, "The sprawl is where the plot lives.", 0.95);
    s.addText("Born there.\nIt grows there.\nIt lives there.", {
      x: 0.48, y: 2.5, w: 8.8, h: 1.5,
      fontFace: "Calibri", fontSize: 24, color: CREAM, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("Pause. You take that sprawling ideascape and let it be the place. The plot is born there. It grows there. It lives there. Natural growth, on the framework you made.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres);
    kicker(s, "THREE KINDS OF GROUND");
    s.addText("Worlds. Playgrounds. Sandboxes.", {
      x: 0.48, y: 0.78, w: 9.0, h: 0.55,
      fontFace: "Calibri Light", fontSize: 28, color: CREAM, margin: 0,
    });
    const grounds = [
      ["A world", "Vast enough for a series, an app, or a whole shelf of books."],
      ["A playground", "Where a line, a plate, or a song gets tried until one lands."],
      ["A sandbox", "One work. Its own walls. Nothing else crosses them."],
    ];
    grounds.forEach((g, i) => {
      const x = 0.48 + i * 3.1;
      card(s, pres, x, 1.65, 2.95, 2.9);
      s.addText(g[0], {
        x: x + 0.18, y: 1.88, w: 2.58, h: 0.55,
        fontFace: "Calibri", fontSize: 18, color: GOLD, margin: 0,
      });
      s.addText(g[1], {
        x: x + 0.18, y: 2.6, w: 2.58, h: 1.55,
        fontFace: "Calibri", fontSize: 16, color: CREAM, margin: 0,
      });
    });
    foot(s, footLabel);
    s.addNotes("Name them slowly. These places grow inside the ideascape, on the framework you made, with your parameters and your limits included. A world holds a series, an app, a shelf. A playground is where you try the bit, the plate, the song. A sandbox is one book, one city, its own rules. You do not drag another story across that wall. You create inside the place the ideas grew.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres);
    kicker(s, "WHAT YOU MAKE THERE");
    const made = [
      ["Books", "A city. Decades. The people who live there."],
      ["Creative works", "The bit. The plate. The song."],
      ["Apps", "A tool someone else can hold and use."],
    ];
    made.forEach((g, i) => {
      const y = 0.78 + i * 1.18;
      card(s, pres, 0.48, y, 9.0, 1.05);
      s.addText(g[0], {
        x: 0.72, y: y + 0.22, w: 2.7, h: 0.6,
        fontFace: "Calibri", fontSize: 20, color: GOLD, margin: 0, valign: "middle",
      });
      s.addText(g[1], {
        x: 3.5, y: y + 0.22, w: 5.7, h: 0.6,
        fontFace: "Calibri", fontSize: 20, color: CREAM, margin: 0, valign: "middle",
      });
    });
    s.addText("And the things that do not have a name yet.", {
      x: 0.48, y: 4.42, w: 9.0, h: 0.4,
      fontFace: "Calibri", fontSize: 18, color: CREAM, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("Books, creative works, apps, and the things that do not have a name yet. Same quarry. One door at a time. The crime series is a sandbox. Comedy and cooking are playgrounds. An app is a world other people can walk into. Do not pitch Club Club or the parking game here. Those are other nights. This night is the method.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres);
    kicker(s, "MOVE THREE");
    h1(s, "Do not pick the best one.", 0.95);
    s.addText("Build the pipeline that feeds all of them.\nFocus matters after parallel is possible.", {
      x: 0.48, y: 2.4, w: 8.8, h: 1.3,
      fontFace: "Calibri", fontSize: 24, color: CREAM, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("Everybody is told to narrow down. The sprawl is the ideascape. The plot is born there, grows there, and lives there. Focus matters after that ground exists: the worlds, the playgrounds, the sandboxes, and the machine that keeps them. The video setup, the note bots, the email, the manifests, the folders, the taxonomy. The sprawl was the map. You could not read it until you built the legend.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres);
    kicker(s, "THE LEGEND");
    h1(s, "The sprawl was the map.", 1.45);
    s.addText("You just could not read it yet.", {
      x: 0.48, y: 2.85, w: 8.5, h: 0.5,
      fontFace: "Calibri", fontSize: 22, color: MUTE, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("One sentence. Then click into the receipts. Act three is rapid. Do not linger on any line.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres);
    kicker(s, "ACT THREE  ·  WHAT IS LOAD-BEARING");
    const items = [
      ["Comedy", "One image. One beat."],
      ["Cooking", "The story with the plate."],
      ["The books", "Several, feeding each other."],
      ["Languages", "Lenses on the same life."],
      ["The machine", "Files, money, the morning."],
      ["The bus", "The next rung on the ladder."],
    ];
    items.forEach((item, i) => {
      const col = i % 3;
      const row = Math.floor(i / 3);
      const x = 0.48 + col * 3.1;
      const y = 0.9 + row * 1.95;
      card(s, pres, x, y, 2.95, 1.75);
      s.addText(item[0], {
        x: x + 0.18, y: y + 0.28, w: 2.6, h: 0.45,
        fontFace: "Calibri", fontSize: 18, color: GOLD, margin: 0,
      });
      s.addText(item[1], {
        x: x + 0.18, y: y + 0.85, w: 2.6, h: 0.6,
        fontFace: "Calibri", fontSize: 16, color: CREAM, margin: 0,
      });
    });
    foot(s, footLabel);
    s.addNotes("Rapid fire. Comedy: premise bank, one-liners, the closer is four words, Every day's a big day, I like it that way. Cooking: hands, Dishcomfort, I sell the story with the plate. Writing: several books in parallel. Languages: six, each tied to a thing you already do. Tech: the morning quote, the bots, the PC. Business: Clean-Cut Docs. Under it, the bus. Each one started as 'that's too much.' Each one is now load-bearing. Do not read dollar figures off this slide.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres);
    kicker(s, "CLOSE");
    s.addText("The boulder was the syllabus.", {
      x: 0.48, y: 1.55, w: 9.0, h: 1.3,
      fontFace: "Calibri Light", fontSize: 36, color: CREAM, margin: 0,
    });
    s.addText("Natural growth, on a framework you made.\nThen you climb, because that is how you see the map.", {
      x: 0.48, y: 3.1, w: 8.6, h: 0.9,
      fontFace: "Calibri", fontSize: 18, color: MUTE, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("Quiet. The boulder was the syllabus. The ideas flowed. You grew them with the AI, inside your own limits. The sprawl became the place where the plot is born, grows, and lives. You quarry a world, a playground, or a sandbox inside that ideascape. Most people spend their lives avoiding the boulder. You spent yours learning to quarry it.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres);
    s.addText("Every day's a big day.", {
      x: 0.48, y: 1.85, w: 9.0, h: 0.9,
      fontFace: "Calibri Light", fontSize: 36, color: CREAM, margin: 0,
    });
    s.addText("I like it that way.", {
      x: 0.48, y: 2.85, w: 9.0, h: 0.7,
      fontFace: "Calibri Light", fontSize: 32, color: GOLD, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("Almost a whisper. Stop. Do not add a thank-you until the room has had the line.");
  }

  return pres.writeFile({
    fileName: path.join(__dirname, "BUILD-THE-BOULDER.pptx"),
  });
}

function buildClub() {
  const pres = deck("Club Club — a LILUG build");
  const A = "C4A8FF";
  const footLabel = "LILUG build proposal   ·   Club Club";
  const clubRoot = path.join(__dirname, "..", "..", "ClubClub");
  const shotDir = path.join(clubRoot, "prototype", "shots");
  const icon = path.join(clubRoot, "assets", "CLUB-CLUB-ICON.png");

  function phoneSlide(kickerText, title, lines, file, notes) {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, kickerText, A);
    const h = 4.08;
    const w = h * (390 / 844);
    const x = 0.42;
    const y = 0.74;
    s.addImage({ path: file, x, y, w, h });
    const tx = x + w + 0.38;
    s.addText(title, {
      x: tx, y: 1.35, w: 9.55 - tx, h: 1.15,
      fontFace: "Calibri Light", fontSize: 28, color: CREAM, margin: 0,
    });
    lines.forEach((line, i) => {
      s.addText(line, {
        x: tx, y: 2.7 + i * 0.55, w: 9.55 - tx, h: 0.48,
        fontFace: "Calibri", fontSize: 18, color: CREAM, margin: 0,
      });
    });
    foot(s, footLabel);
    s.addNotes(notes);
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    s.addText("A BUILD FOR LILUG", {
      x: 0.48, y: 1.25, w: 8.5, h: 0.3,
      fontFace: "Calibri", fontSize: 14, color: A, margin: 0, charSpacing: 1.4,
    });
    s.addText("Club Club", {
      x: 0.48, y: 1.7, w: 7.3, h: 0.95,
      fontFace: "Calibri Light", fontSize: 48, color: CREAM, margin: 0,
    });
    s.addImage({ path: icon, x: 8.15, y: 1.55, w: 1.35, h: 1.35 });
    s.addText("Officers. Members. Dues. Events. A meeting that leaves a record.", {
      x: 0.48, y: 2.85, w: 7.4, h: 0.7,
      fontFace: "Calibri", fontSize: 20, color: MUTE, margin: 0,
    });
    s.addText("Open it in a browser. The prototype is one HTML file.", {
      x: 0.48, y: 3.7, w: 8.6, h: 0.36,
      fontFace: "Calibri", fontSize: 18, color: A, margin: 0,
    });
    s.addText("Tuesday, December 8, 2026  ·  8:00  ·  Digital Ballpark, Plainview", {
      x: 0.48, y: 4.55, w: 9.0, h: 0.36,
      fontFace: "Calibri", fontSize: 16, color: MUTE, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("Tuesday, December 8, 2026. Eight o'clock. Digital Ballpark, 100 Terminal Drive, Plainview. The calendar entry is still tentative. The public site was still showing July. The standing night is the second Tuesday. Open by naming the room. This is a proposal to build with LILUG. The shots are a real prototype, Harbor Club, and the people in it are invented. The icon, said once: a club suit with a superscript 2. Do not spend the talk on the icon. The show screen can be the phone. Open the prototype in the phone browser: ClubClub, prototype, index.html, from the folder that also holds this deck. A USB-C to HDMI cable, or the TV cast, puts that phone on the TV. USB tethering and Bluetooth tethering only share internet. They do not show the picture. If Harbor Club is not on the screen, Settings, Put Harbor Club back. Do not open Unity Hub. Do not name a price. Stripe is later.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "THE PROBLEM", A);
    h1(s, "The club still lives in someone's head.", 0.8);
    const lines = [
      ["01", "The roll is an index card."],
      ["02", "The dues are a memory."],
      ["03", "The officers are whoever showed up."],
      ["04", "Robert's Rules are a binder nobody opens."],
    ];
    lines.forEach((line, i) => {
      const y = 2.15 + i * 0.68;
      s.addText(line[0], {
        x: 0.48, y, w: 0.7, h: 0.5,
        fontFace: "Calibri", fontSize: 18, color: A, margin: 0,
      });
      s.addText(line[1], {
        x: 1.3, y, w: 8.0, h: 0.5,
        fontFace: "Calibri", fontSize: 22, color: CREAM, margin: 0,
      });
    });
    foot(s, footLabel);
    s.addNotes("Long-running clubs, lodges included, still run on paper ledgers and tribal knowledge. Generic project tools do not know what a lodge is. Single-purpose tools only know one kind of club.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "THE PROTOTYPE", A);
    s.addText("Try it before the next part.", {
      x: 0.48, y: 0.78, w: 9.0, h: 0.55,
      fontFace: "Calibri Light", fontSize: 28, color: CREAM, margin: 0,
    });
    const benches = [
      ["01", "Browser", "Edge or Chrome. Open the HTML file. Harbor Club is the sample."],
      ["02", "Phone and desk", "Same account. A change on one shows on the other."],
      ["03", "Unity Hub", "The other bench, beside Parallel Park, when a part is ready to test."],
    ];
    benches.forEach((row, i) => {
      const y = 1.55 + i * 1.05;
      s.addText(row[0], {
        x: 0.48, y, w: 0.7, h: 0.4,
        fontFace: "Calibri", fontSize: 18, color: A, margin: 0,
      });
      s.addText(row[1], {
        x: 1.3, y, w: 8.0, h: 0.36,
        fontFace: "Calibri", fontSize: 20, color: A, margin: 0,
      });
      s.addText(row[2], {
        x: 1.3, y: y + 0.38, w: 8.0, h: 0.4,
        fontFace: "Calibri", fontSize: 18, color: CREAM, margin: 0,
      });
    });
    foot(s, footLabel);
    s.addText("ClubClub  \\  prototype  \\  index.html", {
      x: 1.3, y: 4.62, w: 8.0, h: 0.32,
      fontFace: "Calibri", fontSize: 16, color: MUTE, margin: 0,
    });
    s.addNotes("The shots that follow are this prototype, not a mockup. Harbor Club. The people are invented. The file is already open: Desktop, Projects, Club Club, prototype, index.html. Phone and Desk are on that page. Unity Hub does not open the HTML. It is the bench Parallel Park already uses, for when a part is ready to test in the editor. Say that plainly. Then show the screens. Tuesday night the laptop is the show.");
  }

  phoneSlide(
    "OFFICERS",
    "Who holds the chair.",
    [
      "Helen Ward opens the meeting.",
      "Owen Price opens if she is away.",
      "Elected chairs, and one appointed.",
    ],
    path.join(shotDir, "officers.png"),
    "This is the Officers screen. Helen is president and opens. If she is away, the secretary opens. Carl is appointed sergeant at arms. Plain club pack, four offices checked. The people are invented."
  );

  phoneSlide(
    "THE ROLL",
    "Good, remitted, arrears.",
    [
      "Paid through June 2027, or not.",
      "Ida is excused and still in good standing.",
      "Sam owes the local dues.",
    ],
    path.join(shotDir, "roll.png"),
    "This is the roll. Green means good standing. Gold is a past-president badge, and also Ida, whose dues were remitted. Sam is in arrears. Do not linger on the names. They are a sample."
  );

  phoneSlide(
    "DUES",
    "A receipt the club can hold.",
    [
      "Sixty dollars, local dues.",
      "Pay by card, or mark cash.",
      "Helen's receipt is HC-1042.",
    ],
    path.join(shotDir, "dues.png"),
    "Local dues only. A parent body, Toastmasters or a grand lodge, stays on that body's own site. The treasurer can take a card or mark cash. The receipt shows the name, the club, and the paid-through date. Stripe is the later part. This screen is the shape."
  );

  phoneSlide(
    "AN EVENT",
    "The night, the room, the guests.",
    [
      "Winter supper. The Reading Room.",
      "Members coming are on the roll.",
      "Guests stay off the roll.",
    ],
    path.join(shotDir, "event.png"),
    "An event has a time and a place. Members coming are members. Nina and Leo are guests. Say that guests do not become rows on the roll by walking in."
  );

  phoneSlide(
    "THE MEETING",
    "A night that leaves a record.",
    [
      "Chair, minutes, and the door.",
      "Six of eight. Quorum is five.",
      "The minutes stay with the meeting.",
    ],
    path.join(shotDir, "meeting.png"),
    "This is the phone at the meeting. Duties for tonight, attendance, and the minutes. Six are here. Quorum is five, so the meeting can open. The minutes name who saved them."
  );

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "THE DESK", A);
    s.addText("The wide page. The same account.", {
      x: 0.48, y: 0.64, w: 9.0, h: 0.38,
      fontFace: "Calibri Light", fontSize: 26, color: CREAM, margin: 0,
    });
    const desk = path.join(shotDir, "desk.png");
    const dh = 3.35;
    const dw = dh * (1200 / 800);
    const dx = (10 - dw) / 2;
    const dy = 1.14;
    s.addImage({ path: desk, x: dx, y: dy, w: dw, h: dh });
    shotCap(s, "The desk prepares the night. The phone runs it.", dx, dy + dh + 0.08, dw);
    foot(s, footLabel);
    s.addNotes("Show the desk. Same Harbor Club, same meeting, wider. Duties on one side, attendance on the other, minutes in full. Several phones can be signed in with this. A weak signal at the hall keeps the attendance until the phone can reach the account again. Unity Hub is not this screen. This screen is the browser, on the desk.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "PART BY PART", A);
    s.addText("We build these in this order.", {
      x: 0.48, y: 0.72, w: 9.0, h: 0.45,
      fontFace: "Calibri Light", fontSize: 28, color: CREAM, margin: 0,
    });
    const parts = [
      ["1", "Officers."],
      ["2", "The roll."],
      ["3", "Dues, and the receipt."],
      ["4", "An event."],
      ["5", "The meeting."],
    ];
    parts.forEach((part, i) => {
      const y = 1.32 + i * 0.52;
      s.addText(part[0], {
        x: 0.48, y, w: 0.5, h: 0.4,
        fontFace: "Calibri", fontSize: 20, color: A, margin: 0,
      });
      s.addText(part[1], {
        x: 1.15, y, w: 8.0, h: 0.4,
        fontFace: "Calibri", fontSize: 22, color: CREAM, margin: 0,
      });
    });
    s.addText("The desk stays with these five parts.", {
      x: 0.48, y: 4.05, w: 9.0, h: 0.32,
      fontFace: "Calibri", fontSize: 16, color: MUTE, margin: 0,
    });
    s.addText("One Long Island club first. A lodge is the hard case, not the first night.", {
      x: 0.48, y: 4.42, w: 9.0, h: 0.36,
      fontFace: "Calibri", fontSize: 16, color: MUTE, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("After the shots, say the order. We build part by part, starting with officers. The desk stays in step with the same five parts. One club uses it before a second. The lodge is why the record has to be serious. It is not the first build. Price is not on this slide. The browser is how we test each part. Unity Hub is the other bench when a part is ready for the editor.");
  }
  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "THE ASK", A);
    h1(s, "You from LILUG.", 1.35);
    s.addText("I want you to be a part of building this.", {
      x: 0.48, y: 2.8, w: 8.6, h: 0.6,
      fontFace: "Calibri", fontSize: 22, color: MUTE, margin: 0,
    });
    s.addText("github.com/strHeelJack/clubclub", {
      x: 0.48, y: 3.6, w: 9.0, h: 0.4,
      fontFace: "Calibri", fontSize: 20, color: A, margin: 0,
      hyperlink: { url: "https://github.com/strHeelJack/clubclub" },
    });
    foot(s, footLabel);
    s.addNotes("Stop. Look at the room. You want the people from LILUG to be a part of building Club Club. The repo is github.com/strHeelJack/clubclub. The prototype is already open in a browser. We build the five parts in order, starting with officers. One Long Island club first.");
  }

  return pres.writeFile({
    fileName: process.env.CLUB_OUT || path.join(__dirname, "CLUB-CLUB-PROPOSAL.pptx"),
  });
}

function buildPark() {
  const pres = deck("Parallel Park — a LILUG build");
  const A = "7DDE9A";
  const footLabel = "LILUG build proposal   ·   Parallel Park";

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    s.addText("A BUILD FOR LILUG", {
      x: 0.48, y: 1.15, w: 8.5, h: 0.3,
      fontFace: "Calibri", fontSize: 14, color: A, margin: 0, charSpacing: 1.4,
    });
    s.addText("Parallel Park", {
      x: 0.48, y: 1.6, w: 9.0, h: 0.9,
      fontFace: "Calibri Light", fontSize: 48, color: CREAM, margin: 0,
    });
    s.addText("A game for a regular driver.\nA trainer for someone who has to pass it.", {
      x: 0.48, y: 2.75, w: 8.4, h: 1.0,
      fontFace: "Calibri", fontSize: 22, color: MUTE, margin: 0,
    });
    s.addText("Built in Unity. The code is C#.", {
      x: 0.48, y: 3.9, w: 8.4, h: 0.4,
      fontFace: "Calibri", fontSize: 18, color: A, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("Two audiences in one sentence. The person parking on a city street, and the student who has to pass the same kind of maneuver. This talk is only this product. Say it first: we are building it in Unity, and the code is C#. The shots are that project. Parallel park is the first maneuver. The rest of the test comes later in the deck.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "TWO PLAYERS", A);
    card(s, pres, 0.48, 1.15, 4.35, 3.35);
    card(s, pres, 5.1, 1.15, 4.4, 3.35);
    s.addText("THE GAME", {
      x: 0.7, y: 1.4, w: 3.9, h: 0.35,
      fontFace: "Calibri", fontSize: 14, color: A, margin: 0,
    });
    s.addText("A regular player learns the move until it feels fair.", {
      x: 0.7, y: 2.05, w: 3.9, h: 1.6,
      fontFace: "Calibri", fontSize: 22, color: CREAM, margin: 0,
    });
    s.addText("THE TEST", {
      x: 5.32, y: 1.4, w: 3.9, h: 0.35,
      fontFace: "Calibri", fontSize: 14, color: A, margin: 0,
    });
    s.addText("The in-game instructor scores it like the real test, then more.", {
      x: 5.32, y: 2.05, w: 3.9, h: 1.6,
      fontFace: "Calibri", fontSize: 22, color: CREAM, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("Same maneuver. Two reasons to care. The player comes first so the room understands the game. The test is why a school would pay. Practice lessons and road tests use the same scoring as the real tests, then more, to over-prepare the student. In the game, that voice is the in-game instructor.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "WHY THIS SPEC IS REAL", A);
    const lines = [
      ["01", "Years of teaching at Bell Auto School."],
      ["02", "CDL training now, on the passenger and school-bus path."],
      ["03", "A seat inside a bus company's training world."],
      ["04", "A clear eye for where a game stops matching the lot."],
    ];
    lines.forEach((line, i) => {
      const y = 1.15 + i * 0.9;
      s.addText(line[0], {
        x: 0.48, y, w: 0.7, h: 0.55,
        fontFace: "Calibri", fontSize: 20, color: A, margin: 0,
      });
      s.addText(line[1], {
        x: 1.35, y, w: 8.0, h: 0.7,
        fontFace: "Calibri", fontSize: 22, color: CREAM, margin: 0,
      });
    });
    foot(s, footLabel);
    s.addNotes("Bell Auto: Class E and a motorcycle endorsement, long time teaching. CDL is in training, not a finished license to wave around. The bus job is the way in to a company that already trains people. In the game, he is the in-game instructor. He knows the failure modes the real tests drill, and the game scores past them so the student is over-prepared.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "FIRST BUILD", A);
    s.addText("One vehicle. One parallel park.", {
      x: 0.48, y: 0.85, w: 9.0, h: 0.65,
      fontFace: "Calibri Light", fontSize: 30, color: CREAM, margin: 0,
    });
    const bits = [
      ["Turn", "The radius has to behave."],
      ["Space", "The gap is the puzzle."],
      ["Score", "Real test scores. Then more."],
      ["Instructor", "The in-game instructor."],
    ];
    bits.forEach((bit, i) => {
      const col = i % 2;
      const row = Math.floor(i / 2);
      const x = 0.48 + col * 4.7;
      const y = 1.85 + row * 1.45;
      card(s, pres, x, y, 4.45, 1.28);
      s.addText(bit[0], {
        x: x + 0.22, y: y + 0.18, w: 4.0, h: 0.35,
        fontFace: "Calibri", fontSize: 16, color: A, margin: 0,
      });
      s.addText(bit[1], {
        x: x + 0.22, y: y + 0.58, w: 4.0, h: 0.45,
        fontFace: "Calibri", fontSize: 18, color: CREAM, margin: 0,
      });
    });
    foot(s, footLabel);
    s.addNotes("MVP is one maneuver, one vehicle, one test scenario. The car in the shots is the Unity project. We build on that code. The in-game instructor scores practice lessons and road tests the same way as the real tests, then more, to over-prepare the student. Perpendicular, angle, and backing come after the parallel park feels honest.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "THE GAME WE HAVE", A);
    s.addText("Pick a car.", {
      x: 0.48, y: 0.62, w: 9.0, h: 0.32,
      fontFace: "Calibri Light", fontSize: 22, color: CREAM, margin: 0,
    });
    s.addText("Based on Spy Hunter, the classic arcade game.", {
      x: 0.48, y: 0.96, w: 9.0, h: 0.28,
      fontFace: "Calibri", fontSize: 15, color: A, margin: 0,
    });
    const file = shotFile("Car Select Screenshot.jpg");
    const w = 6.15;
    const x = (10 - w) / 2;
    const h = addShot(s, file, x, 1.32, w);
    shotCap(s, "Four cars. Click one.", x, 1.32 + h + 0.06, w);
    foot(s, footLabel);
    s.addNotes("This is ParkMania, already running in Unity. The cars are based on Spy Hunter, the classic arcade game. Say that once. Four cars. You click one and you are on the lot. The group builds on this C# codebase. Do not apologize for the pixel look. That is the game.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "THE LOT", A);
    s.addText("One space. One car already parked.", {
      x: 0.48, y: 0.64, w: 9.0, h: 0.36,
      fontFace: "Calibri Light", fontSize: 22, color: CREAM, margin: 0,
    });
    const file = shotFile("Yel Red Start Screenshot.jpg");
    const w = 6.55;
    const x = (10 - w) / 2;
    const h = addShot(s, file, x, 1.12, w);
    shotCap(s, "Yellow is you. Red is the lead. Green is the bay.", x, 1.12 + h + 0.08, w);
    foot(s, footLabel);
    s.addNotes("Yellow is the player. Red is the car you have to park behind. The green box is the only space that counts. That is the whole puzzle.");
  }

  {
    const steps = [
      [shotFile("Yel Truck Corner Screenshot.jpg"), "Line up.", "Beside the orange truck.", "First of three pages. You line up beside the orange truck. The green bay is ahead. The next page is the swing."],
      [shotFile("Yel Truck Corner 2 Screenshot.jpg"), "Swing in.", "The wheel comes over.", "Second step. The wheel comes over and the car takes the arc. The radius is the puzzle."],
      [path.join(__dirname, "shots", "yel-truck-corner-3-game.jpg"), "Straighten.", "Into the bay.", "Third step. You straighten into the bay. The purple arc is the radius the car actually took. The next slide keeps all three steps on one page, in a longer car."],
    ];
    steps.forEach((step) => {
      const s = pres.addSlide();
      rail(s, pres, A);
      kicker(s, "THE TURN", A);
      s.addText(step[1], {
        x: 0.48, y: 0.64, w: 9.0, h: 0.36,
        fontFace: "Calibri Light", fontSize: 22, color: CREAM, margin: 0,
      });
      const w = 6.55;
      const x = (10 - w) / 2;
      const h = addShot(s, step[0], x, 1.12, w);
      shotCap(s, step[2], x, 1.12 + h + 0.08, w);
      foot(s, footLabel);
      s.addNotes(step[3]);
    });
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "A LONGER CAR", A);
    s.addText("Same bay. Less room.", {
      x: 0.48, y: 0.64, w: 9.0, h: 0.36,
      fontFace: "Calibri Light", fontSize: 22, color: CREAM, margin: 0,
    });
    const frames = [
      [shotFile("Prpl Truck Corner 1 Screenshot.jpg"), "Line up"],
      [shotFile("Prpl Truck Corner 2 Screenshot.jpg"), "Full lock"],
      [shotFile("Prpl Truck Corner 3 Screenshot.jpg"), "Nose in"],
    ];
    const iw = 2.92;
    const gap = 0.16;
    const x0 = (10 - (iw * 3 + gap * 2)) / 2;
    let shown = 0;
    frames.forEach((frame, i) => {
      const x = x0 + i * (iw + gap);
      shown = addShot(s, frame[0], x, 1.18, iw);
      shotCap(s, frame[1], x, 1.18 + shown + 0.08, iw);
    });
    s.addText("The move does not change. The car does.", {
      x: 0.48, y: 1.18 + shown + 0.52, w: 9.0, h: 0.36,
      fontFace: "Calibri", fontSize: 16, color: MUTE, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("This page keeps all three steps together. Same maneuver in a longer purple car. The space gets tighter. That is how difficulty shows up before we add a second kind of park.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "WHEN TO STOP", A);
    s.addText("In the bay, and stopped.", {
      x: 0.48, y: 0.64, w: 9.0, h: 0.36,
      fontFace: "Calibri Light", fontSize: 22, color: CREAM, margin: 0,
    });
    const file = shotFile("Yel Truck Parked Screenshot.jpg");
    const w = 6.55;
    const x = (10 - w) / 2;
    const h = addShot(s, file, x, 1.12, w);
    shotCap(s, "Then it asks for park.", x, 1.12 + h + 0.08, w);
    foot(s, footLabel);
    s.addNotes("You do not win by drifting through the box. The car has to be in the space and stopped. Then the game asks for park. P, or the park button.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "PARKED", A);
    s.addText("Over-prepare. Same scores as the real tests.", {
      x: 0.48, y: 0.64, w: 9.0, h: 0.36,
      fontFace: "Calibri Light", fontSize: 22, color: CREAM, margin: 0,
    });
    const frames = [
      [shotFile("Parked Screenshot.jpg"), "Perfect. +991"],
      [shotFile("Prpl Truck Win Screenshot.jpg"), "Purple car. +961"],
    ];
    const iw = 4.35;
    const gap = 0.22;
    const x0 = (10 - (iw * 2 + gap)) / 2;
    let shown = 0;
    frames.forEach((frame, i) => {
      const x = x0 + i * (iw + gap);
      shown = addShot(s, frame[0], x, 1.14, iw);
      shotCap(s, frame[1], x, 1.14 + shown + 0.08, iw);
    });
    foot(s, footLabel);
    s.addNotes("Read the score, not the buttons. Practice lessons and road tests use the same scoring as the real tests, then more, so the student is over-prepared. The line on the win is the in-game instructor. Two cars, same kind of park.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "A MISS", A);
    s.addText("Two ways to lose the space.", {
      x: 0.48, y: 0.64, w: 9.0, h: 0.36,
      fontFace: "Calibri Light", fontSize: 22, color: CREAM, margin: 0,
    });
    const frames = [
      [shotFile("car crash 1 Screenshot.jpg"), "Hit the lead"],
      [shotFile("Lose 1 Life Screenshot.jpg"), "Curb. One life."],
    ];
    const iw = 4.35;
    const gap = 0.22;
    const x0 = (10 - (iw * 2 + gap)) / 2;
    let shown = 0;
    frames.forEach((frame, i) => {
      const x = x0 + i * (iw + gap);
      shown = addShot(s, frame[0], x, 1.14, iw);
      shotCap(s, frame[1], x, 1.14 + shown + 0.08, iw);
    });
    foot(s, footLabel);
    s.addNotes("Two fails. You hit the car in front, or you kiss the curb and lose a life. Then you try the same level again. Lives left means the lesson stays. Lives gone means you pick a car and start over.");
  }

  {
    const clips = [
      ["01-title.mp4", "The title.", "ParallelParkMaster Mania.", "This starts on its own in the slideshow. The editing view stays on the cover. Say the name, then move on."],
      ["02-car-select.mp4", "Pick a car.", "Four cars. Click one.", "This starts on its own in the slideshow. The cars are based on Spy Hunter. Four cars. You click one and you are on the lot."],
      ["03-park.mp4", "The park.", "Line up, swing, and a score.", "This starts on its own in the slideshow. One full park. It ends on PARKED and a score. This is the working model."],
      ["04-curb.mp4", "The curb.", "One life. Same level.", "This starts on its own in the slideshow. The curb takes a life. The lesson stays on the same level."],
      ["05-crash.mp4", "The crash.", "Hit the lead.", "This starts on its own in the slideshow. The car hits the lead. Aim the bay, not the bumper."],
    ];
    clips.forEach((clip) => {
      const s = pres.addSlide();
      rail(s, pres, A);
      kicker(s, "IN MOTION", A);
      s.addText(clip[1], {
        x: 0.48, y: 0.64, w: 9.0, h: 0.36,
        fontFace: "Calibri Light", fontSize: 22, color: CREAM, margin: 0,
      });
      const w = 6.55;
      const x = (10 - w) / 2;
      const h = w * (556 / 1078);
      const poster = fs.readFileSync(path.join(__dirname, "clips", "posters", clip[0].replace(".mp4", ".jpg")));
      s.addMedia({
        type: "video",
        path: path.join(__dirname, "clips", clip[0]),
        cover: "data:image/jpeg;base64," + poster.toString("base64"),
        x, y: 1.12, w, h,
      });
      shotCap(s, clip[2], x, 1.12 + h + 0.08, w);
      foot(s, footLabel);
      s.addNotes(clip[3]);
    });
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "WHO MIGHT PAY", A);
    const rows = [
      ["A student", "A $1 game to prep for real driving."],
      ["A driving school", "A supplement to the lot, not a replacement for it."],
      ["A bus company", "Practice before a new driver meets the real bus."],
      ["The first call", "The company the in-game instructor trains with."],
    ];
    rows.forEach((row, i) => {
      const y = 0.74 + i * 1.08;
      card(s, pres, 0.48, y, 9.0, 0.96);
      s.addText(row[0], {
        x: 0.7, y: y + 0.2, w: 2.7, h: 0.56,
        fontFace: "Calibri", fontSize: 16, color: A, margin: 0, valign: "middle",
      });
      s.addText(row[1], {
        x: 3.5, y: y + 0.2, w: 5.7, h: 0.56,
        fontFace: "Calibri", fontSize: 16, color: CREAM, margin: 0, valign: "middle",
      });
    });
    foot(s, footLabel);
    s.addNotes("Lead with the student. A dollar game to learn the basics and prep for real driving. Schools and a bus company are the other buyers. First conversation is still WE Transport, where the in-game instructor is in the training pipeline. The next slide is what they buy. Do not promise a sale.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "WHAT THEY BUY", A);
    s.addText("A dollar game. Packs after that.", {
      x: 0.48, y: 0.72, w: 9.0, h: 0.42,
      fontFace: "Calibri Light", fontSize: 26, color: CREAM, margin: 0,
    });
    const buys = [
      ["$1 app", "Driving basics, before the real car."],
      ["Skill packs", "Add-ons. The next skill when they want it."],
      ["CDL", "Air brakes, tractor-trailer parking, bus skills."],
    ];
    buys.forEach((row, i) => {
      const y = 1.35 + i * 1.15;
      card(s, pres, 0.48, y, 9.0, 1.02);
      s.addText(row[0], {
        x: 0.7, y: y + 0.24, w: 2.5, h: 0.55,
        fontFace: "Calibri", fontSize: 18, color: A, margin: 0, valign: "middle",
      });
      s.addText(row[1], {
        x: 3.3, y: y + 0.24, w: 5.9, h: 0.55,
        fontFace: "Calibri", fontSize: 18, color: CREAM, margin: 0, valign: "middle",
      });
    });
    foot(s, footLabel);
    s.addNotes("The student starts with a one-dollar game and learns driving basics. Skill packs are add-ons on that game. CDL is far more involved: air brakes, tractor-trailer parking and driving, bus driving, and more. That is a bigger product than the dollar app.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "NEXT TRAINERS", A);
    s.addText("Same student. The rest of the written test.", {
      x: 0.48, y: 0.72, w: 9.0, h: 0.42,
      fontFace: "Calibri Light", fontSize: 26, color: CREAM, margin: 0,
    });
    const rows = [
      ["Permit", "The questions, until you can pass them cold."],
      ["Air brakes", "The check, in the order the examiner uses."],
      ["CDL", "Passenger and school bus. The harder book."],
    ];
    rows.forEach((row, i) => {
      const y = 1.35 + i * 1.15;
      card(s, pres, 0.48, y, 9.0, 1.02);
      s.addText(row[0], {
        x: 0.7, y: y + 0.24, w: 2.5, h: 0.55,
        fontFace: "Calibri", fontSize: 18, color: A, margin: 0, valign: "middle",
      });
      s.addText(row[1], {
        x: 3.3, y: y + 0.24, w: 5.9, h: 0.55,
        fontFace: "Calibri", fontSize: 18, color: CREAM, margin: 0, valign: "middle",
      });
    });
    foot(s, footLabel);
    s.addNotes("Parallel park is the maneuver we can already show. The next trainers are the written ones a student still has to pass. Permit first. Air brakes next. CDL is the same kind of trainer with the passenger and school-bus book. Do not promise all three are built. Name them as the next steps.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "ON THE ROAD", A);
    s.addText("And more than a parallel park.", {
      x: 0.48, y: 0.72, w: 9.0, h: 0.42,
      fontFace: "Calibri Light", fontSize: 26, color: CREAM, margin: 0,
    });
    const moves = [
      ["Highway", "Speed, space, and a clean mirror check."],
      ["Lane change", "Signal, look, move, settle."],
      ["3-point turn", "A turnaround the test still asks for."],
      ["Lot spaces", "A marked stall. Nose in. Back in."],
    ];
    moves.forEach((bit, i) => {
      const col = i % 2;
      const row = Math.floor(i / 2);
      const x = 0.48 + col * 4.7;
      const y = 1.4 + row * 1.55;
      card(s, pres, x, y, 4.45, 1.4);
      s.addText(bit[0], {
        x: x + 0.22, y: y + 0.22, w: 4.0, h: 0.35,
        fontFace: "Calibri", fontSize: 16, color: A, margin: 0,
      });
      s.addText(bit[1], {
        x: x + 0.22, y: y + 0.66, w: 4.0, h: 0.5,
        fontFace: "Calibri", fontSize: 18, color: CREAM, margin: 0,
      });
    });
    foot(s, footLabel);
    s.addNotes("These are the next maneuvers, not a finished list. Highway driving. Lane changes. A 3-point turn. Parking-lot spaces, nose-in and back-in. Say 'and more' out loud. The road test still has pieces we have not named tonight. Parallel park is the one on the screen.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "ORDER OF WORK", A);
    const steps = [
      ["01", "Parallel park. Real-test scores, then more."],
      ["02", "Permit, then air brakes, then the CDL book."],
      ["03", "Highway, lane changes, 3-point turns, lot spaces."],
      ["04", "The in-game instructor leads. The group builds in Unity."],
    ];
    steps.forEach((step, i) => {
      const y = 1.05 + i * 0.95;
      s.addText(step[0], {
        x: 0.48, y, w: 0.7, h: 0.55,
        fontFace: "Calibri", fontSize: 20, color: A, margin: 0,
      });
      s.addText(step[1], {
        x: 1.4, y, w: 8.0, h: 0.6,
        fontFace: "Calibri", fontSize: 22, color: CREAM, margin: 0,
      });
    });
    foot(s, footLabel);
    s.addNotes("This product has its own order. Finish the parallel park until the score is honest. Then the written trainers: permit, air brakes, CDL. Then the road: highway, lane changes, a 3-point turn, a marked space in a lot, and more after that. The in-game instructor holds the driving. The room builds in Unity, on the code we already have.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "LISTNET", A);
    h1(s, "Time and money are welcome.", 1.2);
    s.addText("A resource for investors,\nand for intellectual property protection.", {
      x: 0.48, y: 2.7, w: 8.8, h: 1.2,
      fontFace: "Calibri", fontSize: 20, color: CREAM, margin: 0,
    });
    foot(s, footLabel);
    s.addNotes("Time and money are welcome on this build. ListNet does not write the terms. They are a resource for investors, and a resource for intellectual property protection.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "GOALS", A);
    const goals = [
      ["01", "A working model already runs on the PC."],
      ["02", "A phone app, ready to show and ready to play."],
      ["03", "One parallel park. Real scores, then more."],
      ["04", "Then permit, air brakes, CDL, and the rest of the road."],
    ];
    goals.forEach((g, i) => {
      const y = 0.9 + i * 1.0;
      s.addText(g[0], {
        x: 0.48, y, w: 0.7, h: 0.55,
        fontFace: "Calibri", fontSize: 20, color: A, margin: 0,
      });
      s.addText(g[1], {
        x: 1.35, y, w: 8.1, h: 0.7,
        fontFace: "Calibri", fontSize: 18, color: CREAM, margin: 0,
      });
    });
    foot(s, footLabel);
    s.addNotes("The working model is already on the PC. The goal is a phone app someone can hold, show, and play. Parallel park is that first playable. Practice and the road test are scored like the real tests, then more, to over-prepare. Permit, air brakes, CDL, and the rest of the road come after the phone can be played.");
  }

  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "THE PLAN", A);
    const steps = [
      ["1", "The PC model runs. The room has seen it."],
      ["2", "Built in Unity. The code is C#."],
      ["3", "Next: permit, air brakes, then the CDL book."],
      ["4", "Then highway, lanes, 3-point turns, lot spaces, and more."],
      ["5", "A $1 app. ListNet helps with investors and IP."],
    ];
    steps.forEach((step, i) => {
      const y = 0.9 + i * 0.8;
      s.addText(step[0], {
        x: 0.48, y, w: 0.5, h: 0.5,
        fontFace: "Calibri", fontSize: 20, color: A, margin: 0,
      });
      s.addText(step[1], {
        x: 1.15, y, w: 8.2, h: 0.6,
        fontFace: "Calibri", fontSize: 18, color: CREAM, margin: 0,
      });
    });
    foot(s, footLabel);
    s.addNotes("The shots are already behind you. This build is the parking trainer, on its own. Say it again: Unity, and the code is C#. A dollar app is how a student starts. ListNet does not write the terms. They are a resource for investors and for intellectual property protection.");
  }
  {
    const s = pres.addSlide();
    rail(s, pres, A);
    kicker(s, "THE ASK", A);
    h1(s, "You from LILUG.", 1.35);
    s.addText("I want you to be a part of building this game.", {
      x: 0.48, y: 2.8, w: 8.6, h: 0.6,
      fontFace: "Calibri", fontSize: 22, color: MUTE, margin: 0,
    });
    s.addText("github.com/strHeelJack/parallel-parkmaster", {
      x: 0.48, y: 3.6, w: 9.0, h: 0.4,
      fontFace: "Calibri", fontSize: 20, color: A, margin: 0,
      hyperlink: { url: "https://github.com/strHeelJack/parallel-parkmaster" },
    });
    foot(s, footLabel);
    s.addNotes("Stop. Look at the room. You want the people from LILUG to be a part of building this game. The repo is github.com/strHeelJack/parallel-parkmaster. Parallel park is the first piece. Then the rest of the drive.");
  }

  const fileName = process.env.PARK_OUT || path.join(__dirname, "PARALLEL-PARK-PROPOSAL.pptx");
  return pres.writeFile({ fileName }).then(() => wireParkVideoAutoplay(fileName));
}

// Impress shows the cover until a slide animation says play. pptxgenjs never writes that.
function autoplayTiming(spid, durMs) {
  // Play sits beside the click sequence, not inside it. A play step in mainSeq
  // eats Next for the whole clip, so the slideshow cannot leave the slide.
  return (
    `<p:timing><p:tnLst><p:par>` +
    `<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>` +
    `<p:seq concurrent="1" nextAc="seek">` +
    `<p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst/></p:cTn>` +
    `<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>` +
    `<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>` +
    `</p:seq>` +
    `<p:par><p:cTn id="3" fill="hold" nodeType="withEffect">` +
    `<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>` +
    `<p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr>` +
    `<p:cTn id="4" dur="${durMs}" fill="hold"/>` +
    `<p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>` +
    `</p:cBhvr></p:cmd>` +
    `</p:childTnLst></p:cTn></p:par>` +
    `</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`
  );
}

async function wireParkVideoAutoplay(fileName) {
  const JSZip = require("jszip");
  const zip = await JSZip.loadAsync(fs.readFileSync(fileName));
  for (let i = 0; i < 5; i++) {
    const name = `ppt/slides/slide${14 + i}.xml`;
    const file = zip.file(name);
    if (!file) throw new Error("missing " + name);
    let xml = await file.async("string");
    const from = '<p:cNvPr id="3" name="Media 0">';
    const to = '<p:cNvPr id="40" name="Media 0">';
    if (!xml.includes(from)) throw new Error("media shape not found on " + name);
    if (xml.includes("<p:timing>")) throw new Error("timing already present on " + name);
    xml = xml.replace(from, to);
    xml = xml.replace(
      '<p:cNvPr id="40" name="Media 0"><a:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr>',
      '<p:cNvPr id="40" name="Media 0"/>'
    );
    xml = xml.replace("</p:sld>", autoplayTiming(40, clipsDurMs(i)) + "</p:sld>");
    zip.file(name, xml);
  }
  const out = await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
  fs.writeFileSync(fileName, out);
}

function clipsDurMs(i) {
  return [9510, 4100, 30000, 6900, 18800][i];
}

const only = (process.argv[2] || "").toLowerCase();
const jobs = [];
if (!only || only === "boulder") jobs.push(buildBoulder());
if (!only || only === "club") jobs.push(buildClub());
if (!only || only === "park") jobs.push(buildPark());
Promise.all(jobs)
  .then(() => {
    console.log(only ? "wrote " + only : "wrote three pptx files");
  })
  .catch((err) => {
    console.error(err);
    process.exit(1);
  });

