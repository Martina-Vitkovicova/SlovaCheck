const assert = require("node:assert/strict");
const { test } = require("node:test");
const {
  preventIsolatedLines,
  standardiseIndentation,
} = require("../src/taskpane/paragraphRules.ts");

function paragraph(text, properties = {}) {
  return {
    text,
    styleBuiltIn: "Normal",
    style: "Normal",
    alignment: "Left",
    isListItem: false,
    firstLineIndent: 12,
    spaceBefore: 4,
    spaceAfter: 6,
    ...properties,
  };
}

function createParagraphContext(items, formats = new Map()) {
  const stylesRequested = [];
  return {
    stylesRequested,
    document: {
      body: { paragraphs: { items, load() {} } },
      getStyles() {
        return {
          getByName(name) {
            stylesRequested.push(name);
            assert.ok(formats.has(name), `Unexpected style ${name}`);
            return { paragraphFormat: formats.get(name) };
          },
        };
      },
    },
    async sync() {},
  };
}

test("indents subsequent prose and resets after headings and scene breaks", async () => {
  const first = paragraph("Prvý odsek.");
  const second = paragraph("Druhý odsek.", { styleBuiltIn: "NoSpacing", alignment: "Justified" });
  const heading = paragraph("Druhá kapitola", { styleBuiltIn: "Heading2" });
  const blank = paragraph("  ");
  const list = paragraph("Položka zoznamu.", { isListItem: true });
  const afterHeading = paragraph("Za nadpisom.");
  const separator = paragraph("* * *");
  const afterSeparator = paragraph("Ďalšia scéna.");
  const last = paragraph("Posledný odsek.");
  const preserved = [heading, blank, list, separator];
  const originalPreserved = preserved.map(item => ({ ...item }));
  const context = createParagraphContext([
    first, second, heading, blank, list, afterHeading, separator, afterSeparator, last,
  ]);
  const oneInchInCm = 2.54;

  assert.equal(await standardiseIndentation(context, oneInchInCm), 5);
  assert.deepEqual([first, second, afterHeading, afterSeparator, last].map(item => item.firstLineIndent), [
    0, 72, 0, 0, 72,
  ]);
  for (const item of [first, second, afterHeading, afterSeparator, last]) {
    assert.equal(item.spaceBefore, 0);
    assert.equal(item.spaceAfter, 0);
  }
  assert.deepEqual(preserved, originalPreserved);
  assert.equal(await standardiseIndentation(context, oneInchInCm), 0);
});

test("preserves other paragraph styles and alignments when removing prose indents", async () => {
  const customStyle = paragraph("Citát.", { styleBuiltIn: "Quote" });
  const centered = paragraph("Na stred.", { alignment: "Centered" });
  const rightAligned = paragraph("Vpravo.", { alignment: "Right" });
  const first = paragraph("Prvý odsek.", { firstLineIndent: 0, spaceBefore: 0, spaceAfter: 0 });
  const second = paragraph("Druhý odsek.");
  const preserved = [customStyle, centered, rightAligned, first];
  const originalPreserved = preserved.map(item => ({ ...item }));
  const context = createParagraphContext([...preserved, second]);

  assert.equal(await standardiseIndentation(context, 0), 1);
  assert.deepEqual(preserved, originalPreserved);
  assert.deepEqual(second, paragraph("Druhý odsek.", { firstLineIndent: 0, spaceBefore: 0, spaceAfter: 0 }));
});

function mockWordApiSupport(t, supported) {
  globalThis.Office = {
    context: {
      requirements: {
        isSetSupported(name, version) {
          assert.equal(name, "WordApi");
          assert.equal(version, "1.5");
          return supported;
        },
      },
    },
  };
  t.after(() => { delete globalThis.Office; });
}

test("enables widow and orphan control once per used body-text style", async t => {
  mockWordApiSupport(t, true);
  const normal = { widowControl: false, load() {} };
  const noSpacing = { widowControl: true, load() {} };
  const context = createParagraphContext([
    paragraph("Prvý odsek.", { style: "Normálny" }),
    paragraph("Druhý odsek.", { style: "Normálny" }),
    paragraph("Bez medzier.", { styleBuiltIn: "NoSpacing", style: "Bez medzier" }),
    paragraph("  ", { style: "Unused style" }),
    paragraph("Nadpis", { styleBuiltIn: "Heading1", style: "Nadpis 1" }),
  ], new Map([["Normálny", normal], ["Bez medzier", noSpacing]]));

  assert.equal(await preventIsolatedLines(context), 1);
  assert.equal(normal.widowControl, true);
  assert.equal(noSpacing.widowControl, true);
  assert.deepEqual(context.stylesRequested, ["Normálny", "Bez medzier"]);
  assert.equal(await preventIsolatedLines(context), 0);
});

test("skips widow and orphan control when there is no body text", async t => {
  mockWordApiSupport(t, true);
  const context = createParagraphContext([
    paragraph("  "),
    paragraph("Nadpis", { styleBuiltIn: "Heading1" }),
  ]);
  assert.equal(await preventIsolatedLines(context), 0);
  assert.deepEqual(context.stylesRequested, []);
});

test("reports unsupported Word API versions before loading paragraphs", async t => {
  mockWordApiSupport(t, false);
  const context = createParagraphContext([]);
  context.document.body.paragraphs.load = () => assert.fail("Paragraphs should not be loaded");
  await assert.rejects(preventIsolatedLines(context), /nie je podporovaná/);
});
