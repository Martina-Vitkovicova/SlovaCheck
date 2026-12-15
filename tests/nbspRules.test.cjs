const assert = require("node:assert/strict");
const { registerHooks } = require("node:module");
const { after, before, test } = require("node:test");
const { createMockWordContext, wordApi } = require("./helpers/mockWord.cjs");

// Match Webpack's extensionless TypeScript resolution for this import.
const resolveTypeScript = registerHooks({
  resolve(specifier, context, nextResolve) {
    return nextResolve(specifier === "./spaceRules" ? "./spaceRules.ts" : specifier, context);
  },
});
const { insertNonBreakingSpaces } = require("../src/taskpane/nbspRules.ts");
resolveTypeScript.deregister();

before(() => {
  globalThis.Word = wordApi;
});

after(() => {
  delete globalThis.Word;
});

function createNbspContext(input, wildcardMatches) {
  const context = createMockWordContext(input);
  const body = context.document.body;
  const [paragraph] = body.paragraphs.items;
  const matches = new Map(wildcardMatches);
  body.search = (pattern, options) => {
    assert.equal(options.matchWildcards, true);
    // Supply ranges that Word would return for the wildcard queries in this fixture.
    const literal = matches.get(pattern);
    return literal ? paragraph.search(literal) : { items: [], load() {} };
  };
  return context;
}

test("respects the configured maximum length for short words", async () => {
  const matches = [
    ["<[vV]> ", "V "],
    ["<[dD][oO]> ", "do "],
    ["<[pP][rR][iI]> ", "pri "],
  ];
  const input = "V lese do rána pri ohni.";
  const expected = [
    input,
    "V\u00a0lese do rána pri ohni.",
    "V\u00a0lese do\u00a0rána pri ohni.",
    "V\u00a0lese do\u00a0rána pri\u00a0ohni.",
  ];
  for (const [maxLength, text] of expected.entries()) {
    const context = createNbspContext(input, matches);
    assert.equal(await insertNonBreakingSpaces(context, maxLength), maxLength);
    assert.equal(context.text, text);
  }
});

test("ties thousands, units, dates, titles, and abbreviations together", async () => {
  const context = createNbspContext("Ing. Eva, PhD. má 1 250 000 kg. Dňa 2. mája číta s. r. o.", [
    ["<Ing. ", "Ing. "],
    [", PhD.", ", PhD."],
    ["[0-9] kg>", "0 kg"],
    ["[0-9]. [mM][áÁ][jJ][aA]>", "2. mája"],
    ["[sS]. [rR]. [oO].", "s. r. o."],
  ]);
  assert.equal(await insertNonBreakingSpaces(context, 0), 8);
  assert.equal(context.text, "Ing.\u00a0Eva,\u00a0PhD. má 1\u00a0250\u00a0000\u00a0kg. Dňa 2.\u00a0mája číta s.\u00a0r.\u00a0o.");
  assert.equal(await insertNonBreakingSpaces(context, 0), 0);
});

test("replaces only the space before each dash and preserves existing nonbreaking spaces", async () => {
  const context = createNbspContext("Áno – možno — nie a 5\u00a0kg.", [
    [" – ", " – "],
    [" — ", " — "],
    ["[0-9] kg>", "5 kg"],
  ]);
  assert.equal(await insertNonBreakingSpaces(context, 0), 2);
  assert.equal(context.text, "Áno\u00a0– možno\u00a0— nie a 5\u00a0kg.");
  assert.equal(await insertNonBreakingSpaces(context, 0), 0);
});

test("leaves ordinal numbers and initials alone", async () => {
  const input = "3. miesto: Ľ. Novák";
  const context = createNbspContext(input, [
    ["[0-9]. [a-záäčďéíĺľňóôŕšťúýž]", "3. m"],
    ["<[A-ZÁÄČĎÉÍĹĽŇÓÔŔŠŤÚÝŽ]. [A-ZÁÄČĎÉÍĹĽŇÓÔŔŠŤÚÝŽ]", "Ľ. N"],
  ]);
  assert.equal(await insertNonBreakingSpaces(context, 3), 0);
  assert.equal(context.text, input);
});
