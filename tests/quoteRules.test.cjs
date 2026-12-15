const assert = require("node:assert/strict");
const { test } = require("node:test");
const { getQuoteEdits } = require("../src/taskpane/quoteRules.ts");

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

test("corrects a quotation after an inch mark", { todo: "Inch marks affect quote pairing" }, () => {
  assertCorrectedQuotes('Monitor 24" a povedal "áno".', 'Monitor 24" a povedal „áno“.');
});

test("corrects a complete pair alongside an unmatched quote", { todo: "Odd quote counts skip the paragraph" }, () => {
  assertCorrectedQuotes('"Áno" a potom "nedokončená veta', '„Áno“ a potom "nedokončená veta');
});
