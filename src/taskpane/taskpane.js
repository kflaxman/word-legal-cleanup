/* global Word, Office */

Office.onReady((info) => {
  if (info.host === Office.HostType.Word) {
    document.getElementById("cleanup-btn").onclick = runCleanup;
    document.getElementById("pleading-btn").onclick = applyPleadingPaper;
    document.getElementById("select-all").onclick = () => setAllCheckboxes(true);
    document.getElementById("select-none").onclick = () => setAllCheckboxes(false);
  }
});

function setAllCheckboxes(checked) {
  document.querySelectorAll('input[type="checkbox"]').forEach(cb => cb.checked = checked);
}

function isChecked(id) {
  return document.getElementById(id).checked;
}

// Clean a single Body object (main body, footnote body, or endnote body)
async function cleanBody(bodyObj, context) {
  let totalReplacements = 0;

  async function replaceAll(find, replace) {
    const results = bodyObj.search(find, { matchWildcards: false });
    results.load("items");
    await context.sync();
    for (const range of results.items) {
      range.insertText(replace, Word.InsertLocation.replace);
    }
    totalReplacements += results.items.length;
    await context.sync();
    return results.items.length;
  }

  async function replaceAllRepeated(find, replace) {
    let count;
    do {
      count = await replaceAll(find, replace);
    } while (count > 0);
  }

  const NBSP = "\u00A0";

  // === SYMBOLS (run first so ... becomes … before double-period check) ===

  if (isChecked("ellipsis")) {
    await replaceAll("...", "\u2026");
  }

  if (isChecked("copyright")) {
    await replaceAll("(c)", "\u00A9");
    await replaceAll("(C)", "\u00A9");
  }

  if (isChecked("registered")) {
    await replaceAll("(r)", "\u00AE");
    await replaceAll("(R)", "\u00AE");
  }

  if (isChecked("trademark")) {
    await replaceAll("(tm)", "\u2122");
    await replaceAll("(TM)", "\u2122");
  }

  // === SPACING ===

  if (isChecked("doubleSpaces")) {
    await replaceAllRepeated("  ", " ");
  }

  if (isChecked("spaceBeforePeriod")) {
    await replaceAll(" .", ".");
  }

  if (isChecked("spaceBeforeComma")) {
    await replaceAll(" ,", ",");
  }

  if (isChecked("spaceBeforeSemicolon")) {
    await replaceAll(" ;", ";");
  }

  if (isChecked("spaceBeforeColon")) {
    await replaceAll(" :", ":");
  }

  if (isChecked("leadingSpaces")) {
    const paras = bodyObj.paragraphs;
    paras.load("items");
    await context.sync();
    for (const p of paras.items) p.load("text");
    await context.sync();

    // Queue searches for first non-space character in each paragraph with leading spaces
    const candidates = [];
    for (const para of paras.items) {
      if (para.text.startsWith(" ")) {
        const nonSpace = para.search("[! ]", { matchWildcards: true });
        nonSpace.load("items");
        candidates.push({ para, nonSpace });
      }
    }

    if (candidates.length > 0) {
      await context.sync();
      // Delete range from paragraph start to first non-space character (preserves formatting)
      for (const { para, nonSpace } of candidates) {
        if (nonSpace.items.length > 0) {
          para.getRange(Word.RangeLocation.start)
            .expandTo(nonSpace.items[0].getRange(Word.RangeLocation.start))
            .delete();
          totalReplacements++;
        }
      }
      await context.sync();
    }
  }

  // === NON-BREAKING SPACES ===

  if (isChecked("nbspSection")) {
    await replaceAll("\u00A7\u00A7 ", "\u00A7\u00A7" + NBSP);
    await replaceAll("\u00A7 ", "\u00A7" + NBSP);
  }

  if (isChecked("nbspPilcrow")) {
    await replaceAll("\u00B6 ", "\u00B6" + NBSP);
  }

  if (isChecked("nbspVersus")) {
    await replaceAll("v. ", "v." + NBSP);
  }

  if (isChecked("nbspNumber")) {
    await replaceAll("No. ", "No." + NBSP);
  }

  if (isChecked("nbspPages")) {
    await replaceAll("pp. ", "pp." + NBSP);
    await replaceAll("p. ", "p." + NBSP);
  }

  if (isChecked("nbspReporters")) {
    // Federal Reporters
    await replaceAll("F.4th ", "F.4th" + NBSP);
    await replaceAll("F.3d ", "F.3d" + NBSP);
    await replaceAll("F.2d ", "F.2d" + NBSP);
    await replaceAll("F. Supp. 3d ", "F. Supp. 3d" + NBSP);
    await replaceAll("F. Supp. 2d ", "F. Supp. 2d" + NBSP);
    await replaceAll("F. Supp. ", "F. Supp." + NBSP);
    await replaceAll("S. Ct. ", "S. Ct." + NBSP);
    await replaceAll("U.S. ", "U.S." + NBSP);
    await replaceAll("L. Ed. 2d ", "L. Ed. 2d" + NBSP);
    await replaceAll("L. Ed. ", "L. Ed." + NBSP);
    await replaceAll("Fed. Appx. ", "Fed. Appx." + NBSP);

    // Illinois Reporters
    await replaceAll("Ill. 2d ", "Ill. 2d" + NBSP);
    await replaceAll("Ill. App. 3d ", "Ill. App. 3d" + NBSP);
    await replaceAll("Ill. App. 2d ", "Ill. App. 2d" + NBSP);
    await replaceAll("Ill. Dec. ", "Ill. Dec." + NBSP);

    // Illinois Public Domain Citations (Appellate)
    await replaceAll("IL App (1st) ", "IL App (1st)" + NBSP);
    await replaceAll("IL App (2d) ", "IL App (2d)" + NBSP);
    await replaceAll("IL App (3d) ", "IL App (3d)" + NBSP);
    await replaceAll("IL App (4th) ", "IL App (4th)" + NBSP);
    await replaceAll("IL App (5th) ", "IL App (5th)" + NBSP);

    // Regional Reporters
    await replaceAll("N.E.3d ", "N.E.3d" + NBSP);
    await replaceAll("N.E.2d ", "N.E.2d" + NBSP);

    // Bankruptcy
    await replaceAll("B.R. ", "B.R." + NBSP);
  }

  if (isChecked("nbspHonorifics")) {
    await replaceAll("Mr. ", "Mr." + NBSP);
    await replaceAll("Ms. ", "Ms." + NBSP);
    await replaceAll("Mrs. ", "Mrs." + NBSP);
    await replaceAll("Dr. ", "Dr." + NBSP);
    await replaceAll("Jr. ", "Jr." + NBSP);
    await replaceAll("Sr. ", "Sr." + NBSP);
    await replaceAll("Hon. ", "Hon." + NBSP);
    await replaceAll("Prof. ", "Prof." + NBSP);
  }

  // === DASHES ===

  if (isChecked("doubleHyphen")) {
    await replaceAll("--", "\u2014");
  }

  if (isChecked("spacedHyphen")) {
    await replaceAll(" - ", "\u2014");
  }

  if (isChecked("numberRange")) {
    const results = bodyObj.search("([0-9]{1,})-([0-9]{1,})", { matchWildcards: true });
    results.load("items");
    await context.sync();
    for (const range of results.items) {
      const text = range.text;
      const m = text.match(/^(\d+)-(\d+)$/);
      if (m) {
        range.insertText(m[1] + "\u2013" + m[2], Word.InsertLocation.replace);
      }
    }
    totalReplacements += results.items.length;
    await context.sync();
  }

  // === PUNCTUATION TYPOS ===

  if (isChecked("doublePeriods")) {
    await replaceAllRepeated("..", ".");
  }

  if (isChecked("periodComma")) {
    await replaceAll(".,", ".");
  }

  if (isChecked("commaPeriod")) {
    await replaceAll(",.", ".");
  }

  if (isChecked("doubleCommas")) {
    await replaceAllRepeated(",,", ",");
  }

  if (isChecked("repeatedWords")) {
    // Skip legitimately doubled words.
    // "that that" / "had had" are common in legal writing without punctuation between them.
    // "is, is" / "was, was" have a comma so our regex won't match them — no need to skip.
    const skip = new Set([
      "that", "had",
      "bye", "ha", "no", "so", "boo", "aye", "hear",
      "there", "now", "go", "blah", "tut", "chop", "rah",
    ]);

    // Use JS regex on body text — handles case-insensitive backreferences natively
    // (Word's wildcard \1 is case-sensitive, so "The the" was missed)
    bodyObj.load("text");
    await context.sync();
    const text = bodyObj.text;

    const seen = new Set();
    const regex = /\b([a-z]+)\s+\1\b/gi;
    let m;
    while ((m = regex.exec(text)) !== null) {
      const word = m[1].toLowerCase();
      if (!skip.has(word) && !seen.has(m[0])) {
        seen.add(m[0]);
      }
    }

    // Search and replace each unique repeated pair in Word
    for (const pair of seen) {
      const firstWord = pair.split(/\s+/)[0];
      const results = bodyObj.search(pair, { matchCase: true, matchWildcards: false });
      results.load("items");
      await context.sync();
      for (const range of results.items) {
        range.insertText(firstWord, Word.InsertLocation.replace);
        totalReplacements++;
      }
      await context.sync();
    }
  }

  // === PASTE CLEANUP ===

  if (isChecked("smartQuotes")) {
    const dqResults = bodyObj.search('"', { matchWildcards: false });
    dqResults.load("items");
    await context.sync();

    for (let i = 0; i < dqResults.items.length; i++) {
      dqResults.items[i].insertText(
        i % 2 === 0 ? "\u201C" : "\u201D",
        Word.InsertLocation.replace
      );
    }
    totalReplacements += dqResults.items.length;
    await context.sync();

    const sqResults = bodyObj.search("'", { matchWildcards: false });
    sqResults.load("items");
    await context.sync();

    for (const range of sqResults.items) {
      range.insertText("\u2019", Word.InsertLocation.replace);
      totalReplacements++;
    }
    await context.sync();
  }

  if (isChecked("removeUnderline")) {
    bodyObj.font.underline = Word.UnderlineType.none;
    totalReplacements++;
    await context.sync();
  }

  if (isChecked("fontColorBlack")) {
    bodyObj.font.color = "#000000";
    totalReplacements++;
    await context.sync();
  }

  if (isChecked("removeHyperlinks")) {
    const ooxmlResult = bodyObj.getOoxml();
    await context.sync();
    let xml = ooxmlResult.value;

    const hyperlinkCount = (xml.match(/<w:hyperlink/g) || []).length;
    if (hyperlinkCount > 0) {
      xml = xml.replace(/<w:hyperlink[^>]*>/g, "");
      xml = xml.replace(/<\/w:hyperlink>/g, "");
      xml = xml.replace(/<w:rStyle w:val="Hyperlink"\/>/g, "");
      bodyObj.insertOoxml(xml, Word.InsertLocation.replace);
      totalReplacements += hyperlinkCount;
      await context.sync();
    }
  }

  return totalReplacements;
}

async function runCleanup() {
  const statusEl = document.getElementById("status");
  statusEl.textContent = "Working...";

  try {
    await Word.run(async (context) => {
      let totalReplacements = 0;

      // Clean main body
      totalReplacements += await cleanBody(context.document.body, context);

      // Clean footnotes (requires WordApi 1.5+)
      try {
        const footnotes = context.document.body.footnotes;
        footnotes.load("items");
        await context.sync();
        for (const fn of footnotes.items) {
          totalReplacements += await cleanBody(fn.body, context);
        }
      } catch (e) {
        console.warn("Footnotes not available:", e.message);
      }

      // Clean endnotes (requires WordApi 1.5+)
      try {
        const endnotes = context.document.body.endnotes;
        endnotes.load("items");
        await context.sync();
        for (const en of endnotes.items) {
          totalReplacements += await cleanBody(en.body, context);
        }
      } catch (e) {
        console.warn("Endnotes not available:", e.message);
      }

      statusEl.textContent = `Done! Made ${totalReplacements} replacements.`;
    });
  } catch (error) {
    statusEl.textContent = "Error: " + error.message;
    console.error(error);
  }
}

// Build flat OPC OOXML with VML shapes for pleading paper header:
// - A v:rect text box containing right-aligned line numbers using Word's "Double" spacing
// - Three thin v:rect vertical lines (two left, one right)
// All shapes use mso-position-vertical-relative:margin so they align with the
// body text area (top margin to bottom margin) rather than the page edge.
// Line numbers use lineRule="auto" with line="480" (2× multiplier) so Word computes
// the actual spacing from the font metrics — matching body text at the same font/size.
function buildPleadingOoxml(config) {
  const printableHeight = config.printableHeightPt;
  const fontSizeHalf = Math.round(config.fontSizePt * 2); // w:sz uses half-points
  const fontName = config.fontName;

  // All lines use lineRule="auto" with line="480" — Word's "Double" spacing.
  // This matches body text double spacing for the same font and size.
  let numberParas = '';
  for (let i = 1; i <= config.numLines; i++) {
    const fontRpr =
        '<w:rFonts w:ascii="' + fontName + '" w:hAnsi="' + fontName + '"/>' +
        '<w:sz w:val="' + fontSizeHalf + '"/><w:szCs w:val="' + fontSizeHalf + '"/>';
    numberParas +=
      '<w:p><w:pPr>' +
        '<w:spacing w:line="480" w:lineRule="auto" w:before="0" w:after="0"/>' +
        '<w:jc w:val="right"/>' +
        '<w:rPr>' + fontRpr + '</w:rPr>' +
      '</w:pPr><w:r><w:rPr>' + fontRpr + '</w:rPr>' +
        '<w:t>' + i + '</w:t>' +
      '</w:r></w:p>';
  }

  // Text box positioned at margin top, clipped to printable height
  const textBox =
    '<w:r><w:rPr><w:noProof/></w:rPr><w:pict>' +
      '<v:rect id="PleadingNumbers" ' +
        'style="position:absolute;' +
          'left:' + config.numberLeftPt + 'pt;' +
          'top:0pt;' +
          'width:' + config.numberWidthPt + 'pt;' +
          'height:' + printableHeight + 'pt;' +
          'z-index:251658240;' +
          'mso-position-horizontal-relative:page;' +
          'mso-position-vertical-relative:margin" ' +
        'o:allowincell="f" filled="f" stroked="f">' +
        '<v:textbox inset="0,0,0,0" style="overflow:hidden">' +
          '<w:txbxContent>' + numberParas + '</w:txbxContent>' +
        '</v:textbox>' +
      '</v:rect>' +
    '</w:pict></w:r>';

  // Vertical lines as thin filled rectangles — margin-relative vertical positioning
  const lines = [
    { x: config.leftLine1XPt, name: 'PleadingLeft1' },
    { x: config.leftLine2XPt, name: 'PleadingLeft2' },
    { x: config.rightLineXPt, name: 'PleadingRight' },
  ];

  let lineShapes = '';
  for (let i = 0; i < lines.length; i++) {
    lineShapes +=
      '<w:r><w:rPr><w:noProof/></w:rPr><w:pict>' +
        '<v:rect id="' + lines[i].name + '" ' +
          'style="position:absolute;' +
            'left:' + lines[i].x + 'pt;' +
            'top:0pt;' +
            'width:' + config.lineWeightPt + 'pt;' +
            'height:' + printableHeight + 'pt;' +
            'z-index:' + (251658241 + i) + ';' +
            'mso-position-horizontal-relative:page;' +
            'mso-position-vertical-relative:margin" ' +
          'o:allowincell="f" fillcolor="#000000" stroked="f"/>' +
      '</w:pict></w:r>';
  }

  // Wrap in flat OPC package
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<?mso-application progid="Word.Document"?>' +
    '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
      '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
        '<pkg:xmlData>' +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
          '</Relationships>' +
        '</pkg:xmlData>' +
      '</pkg:part>' +
      '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
        '<pkg:xmlData>' +
          '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
            'xmlns:v="urn:schemas-microsoft-com:vml" ' +
            'xmlns:o="urn:schemas-microsoft-com:office:office">' +
            '<w:body>' +
              '<w:p>' +
                '<w:pPr><w:spacing w:line="20" w:lineRule="exact" w:before="0" w:after="0"/><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr>' +
                textBox + lineShapes +
              '</w:p>' +
            '</w:body>' +
          '</w:document>' +
        '</pkg:xmlData>' +
      '</pkg:part>' +
    '</pkg:package>';
}

async function applyPleadingPaper() {
  const statusEl = document.getElementById("pleading-status");
  statusEl.textContent = "Applying pleading paper format...";

  if (!Office.context.requirements.isSetSupported('WordApiDesktop', '1.1')) {
    statusEl.textContent = "Error: Pleading paper requires Word for Desktop (Microsoft 365).";
    return;
  }

  // Read config — all dimensions in points
  const numLines = parseInt(document.getElementById("pleadingLines").value) || 28;
  const fontName = document.getElementById("pleadingFontName").value || "Century Expanded LT Std";
  const fontSizePt = parseFloat(document.getElementById("pleadingFontSize").value) || 13;
  const doubleSpace = document.getElementById("pleadingDoubleSpace").checked;
  const numberPosPt = parseFloat(document.getElementById("pleadingNumPos").value) || 72;
  const lineOffsetPt = parseFloat(document.getElementById("pleadingLineOffset").value) || 12;
  const lineGapPt = parseFloat(document.getElementById("pleadingLineGap").value) || 2;
  const rightLinePt = parseFloat(document.getElementById("pleadingRightPos").value) || 60;
  const lineWeightPt = parseFloat(document.getElementById("pleadingLineWeight").value) || 1.0;

  // Derived positions — shapes are decorative overlays, margins are fixed
  const numberWidthPt = 72;                          // wide enough for 2-digit numbers at any font
  const numberLeftPt = numberPosPt - numberWidthPt;
  const leftLine1XPt = numberPosPt + lineOffsetPt;
  const leftLine2XPt = numberPosPt + lineOffsetPt + lineGapPt;
  const rightLineXPt = 612 - rightLinePt;            // 612pt = 8.5" page width

  // Fixed margins — text box overflow:hidden clips lines that don't fit
  const topMarginPt = 72;
  const bottomMarginPt = 72;
  const leftMarginPt = 98;                           // fixed ~1.36" (independent of number position)
  const rightMarginPt = 72;                          // fixed 1" (independent of right line)
  const printableHeightPt = 792 - topMarginPt - bottomMarginPt;

  // Build OOXML outside Word.run (pure string construction)
  const ooxml = buildPleadingOoxml({
    numLines,
    fontName,
    fontSizePt,
    numberLeftPt,
    numberWidthPt,
    leftLine1XPt,
    leftLine2XPt,
    rightLineXPt,
    printableHeightPt,
    lineWeightPt,
  });

  try {
    await Word.run(async (context) => {
      // All property changes queued then committed in a single sync = one undo step
      const section = context.document.sections.getFirst();

      // Fixed margins — shape positions don't affect text width
      section.pageSetup.topMargin = topMarginPt;
      section.pageSetup.bottomMargin = bottomMarginPt;
      section.pageSetup.leftMargin = leftMarginPt;
      section.pageSetup.rightMargin = rightMarginPt;

      // Turn off Word's built-in line numbering
      section.pageSetup.lineNumbering.isActive = false;

      // Insert VML shapes into both Primary and FirstPage headers
      section.getHeader("Primary").insertOoxml(ooxml, Word.InsertLocation.replace);
      section.getHeader("FirstPage").insertOoxml(ooxml, Word.InsertLocation.replace);

      // Optional: double-space all body paragraphs
      if (doubleSpace) {
        const paragraphs = context.document.body.paragraphs;
        paragraphs.load("items");
        await context.sync();
        for (const para of paragraphs.items) {
          para.lineSpacing = 24;
          para.spaceAfter = 0;
          para.spaceBefore = 0;
        }
      }

      await context.sync();
      statusEl.textContent = "Done! " + numLines + " lines, " + fontSizePt + "pt " + fontName + ".";
    });
  } catch (error) {
    statusEl.textContent = "Error: " + error.message;
    console.error(error);
  }
}
