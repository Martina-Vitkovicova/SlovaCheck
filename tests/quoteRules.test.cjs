const assert = require("node:assert/strict");
const { test } = require("node:test");
const { fixQuotationMarks, getQuoteEdits } = require("../src/taskpane/quoteRules.ts");
const { createMockWordContext, wordApi } = require("./helpers/mockWord.cjs");

function assertCorrectedQuotes(text, expected) {
  const characters = text.split("");
  for (const { index, original, replacement } of getQuoteEdits(text)) {
    assert.equal(characters[index], original);
    characters[index] = replacement;
  }
  assert.equal(characters.join(""), expected);
}

test("converts straight and guillemet pairs to Slovak quotes", () => {
  assertCorrectedQuotes('Povedal "áno" a potom «nie».', "Povedal „áno“ a potom „nie“.");
});

test("converts nested quotes and preserves the apostrophe in a name", () => {
  assertCorrectedQuotes(`"Pán O'Connor povedal 'áno'."`, "„Pán O'Connor povedal ‚áno‘.“");
});

test("already-correct Slovak quotes require no edits", () => {
  assert.deepEqual(getQuoteEdits("Povedal „áno“."), []);
});

test("leaves an isolated inch mark and an empty quotation alone", () => {
  assert.deepEqual(getQuoteEdits('Monitor 24"'), []);
  assert.deepEqual(getQuoteEdits('Napísal "". '), []);
});

test("corrects a quotation after an inch mark", () => {
  assertCorrectedQuotes('Monitor 24" a povedal "áno".', 'Monitor 24" a povedal „áno“.');
});

test("preserves inch marks inside a quotation", () => {
  const slovak = '„Monitor 24" je veľký.“';
  assert.deepEqual(getQuoteEdits(slovak), []);
  assertCorrectedQuotes('"Monitor 24" je veľký."', slovak);
  assertCorrectedQuotes('«Rozmery 24" a 27"»', '„Rozmery 24" a 27"“');
});

test("corrects closing quotes after digits in separate quotations", () => {
  assertCorrectedQuotes('Povedal "model 24" a potom "model 27".', 'Povedal „model 24“ a potom „model 27“.');
});

test("preserves an inch mark after a quotation ending in digits", () => {
  assertCorrectedQuotes('Povedal "model 24" a kúpil monitor 27".', 'Povedal „model 24“ a kúpil monitor 27".');
});

test("corrects a complete pair alongside an unmatched quote", () => {
  assertCorrectedQuotes('"Áno" a potom "nedokončená veta', '„Áno“ a potom "nedokončená veta');
});

test("preserves each quote's character formatting when replacing it", async t => {
  globalThis.Word = wordApi;
  t.after(() => { delete globalThis.Word; });

  const input = 'Povedal "áno".';
  const context = createMockWordContext(input);
  const openingFormat = {
    name: "Georgia",
    size: 12,
    color: "#123456",
    bold: true,
    italic: false,
    underline: "Single",
    strikeThrough: false,
    subscript: false,
    superscript: true,
  };
  const closingFormat = {
    name: "Arial",
    size: 14,
    color: "#654321",
    bold: false,
    italic: true,
    underline: "None",
    strikeThrough: true,
    subscript: true,
    superscript: false,
  };
  const originalFormats = new Map([
    [input.indexOf('"'), openingFormat],
    [input.lastIndexOf('"'), closingFormat],
  ]);
  const restoredFormats = new Map();
  const [paragraph] = context.document.body.paragraphs.items;
  const search = paragraph.search;
  paragraph.search = (needle, options) => {
    const results = search(needle, options);
    for (const range of results.items) {
      range.font = { ...originalFormats.get(range.start), load() {} };
      const insertText = range.insertText.bind(range);
      range.insertText = (replacement, location) => {
        assert.equal(location, wordApi.InsertLocation.replace);
        insertText(replacement, location);
        return { font: { set: formatting => restoredFormats.set(range.start, formatting) } };
      };
    }
    return results;
  };

  assert.equal(await fixQuotationMarks(context), 2);
  assert.equal(context.text, "Povedal „áno“.");
  assert.deepEqual(restoredFormats, originalFormats);
  assert.equal(await fixQuotationMarks(context), 0);
});
