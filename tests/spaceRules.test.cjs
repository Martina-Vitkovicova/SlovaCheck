const assert = require("node:assert/strict");
const { before, after, test } = require("node:test");
const { removeRedundantSpaces } = require("../src/taskpane/spaceRules.ts");

const { createMockWordContext, wordApi } = require("./helpers/mockWord.cjs");

before(() => {
  globalThis.Word = wordApi;
});

after(() => {
  delete globalThis.Word;
});

async function assertCleanedSpaces(input, expected, removed) {
  const context = createMockWordContext(input);
  assert.equal(await removeRedundantSpaces(context), removed);
  assert.equal(context.text, expected);
  assert.equal(await removeRedundantSpaces(context), 0);
}

test("collapses repeated spaces and removes spaces before punctuation", async () => {
  await assertCleanedSpaces("Dnes  prší , ale zajtra bude pekne !", "Dnes prší, ale zajtra bude pekne!", 3);
});

test("preserves a nonbreaking space when collapsing a run", async () => {
  await assertCleanedSpaces("Bývam v \u00a0meste.", "Bývam v\u00a0meste.", 1);
});

test("trims leading and trailing spaces", async () => {
  await assertCleanedSpaces("  Dnes je pekne.  ", "Dnes je pekne.", 4);
});

test("cleans both gaps when search matches overlap", { todo: "Literal matches share a letter" }, async () => {
  await assertCleanedSpaces("Mama  a  aj otec prišli.", "Mama a aj otec prišli.", 2);
});

test("preserves tabs used for leading indentation", { todo: "Leading tabs are currently trimmed" }, async () => {
  await assertCleanedSpaces("\t Dnes je pekne.", "\tDnes je pekne.", 1);
});
