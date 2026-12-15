const assert = require("node:assert/strict");
const { readFileSync } = require("node:fs");
const { registerHooks } = require("node:module");
const { after, before, test } = require("node:test");
const { DOMParser, XMLSerializer } = require("@xmldom/xmldom");
const ts = require("typescript");
const { wordApi } = require("./helpers/mockWord.cjs");

// The Slovak dictionary uses a CommonJS directory entry point.
const hyphenationModule = require.resolve("../src/taskpane/hyphenationRules.ts");
const transpile = registerHooks({
  load(url, context, nextLoad) {
    if (!url.endsWith("/src/taskpane/hyphenationRules.ts")) return nextLoad(url, context);
    const { outputText } = ts.transpileModule(readFileSync(hyphenationModule, "utf8"), {
      compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 },
    });
    return { format: "commonjs", source: outputText, shortCircuit: true };
  },
});
const {
  getHyphenationPositions,
  insertSoftHyphens,
  protectParagraphEndings,
  removeSoftHyphens,
} = require(hyphenationModule);
transpile.deregister();

const wordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

class WordXmlParser extends DOMParser {
  parseFromString(...args) {
    const doc = super.parseFromString(...args);
    // xmldom 0.8 exposes childNodes, while browsers also expose Element.children.
    for (const element of Array.from(doc.getElementsByTagName("*"))) {
      Object.defineProperty(element, "children", {
        get: () => Array.from(element.childNodes).filter(node => node.nodeType === 1),
      });
    }
    return doc;
  }
}

before(() => {
  Object.assign(globalThis, { Word: wordApi, DOMParser: WordXmlParser, XMLSerializer });
});

after(() => {
  delete globalThis.Word;
  delete globalThis.DOMParser;
  delete globalThis.XMLSerializer;
});

function createXmlContext(paragraphXml, text, properties = {}) {
  return createXmlDocument([{ paragraphXml, text, properties }]);
}

function documentXml(paragraphsXml) {
  return `<w:document xmlns:w="${wordNamespace}"><w:body>${paragraphsXml.join("")}</w:body></w:document>`;
}

function createXmlDocument(fixtures) {
  const paragraphsXml = fixtures.map(({ paragraphXml }) => `<w:p>${paragraphXml}</w:p>`);
  const pending = [];
  const reads = [];
  const writes = [];

  function range(start, end = start + 1) {
    return {
      end,
      expandTo(other) { return range(start, other.end); },
      getOoxml() {
        const result = {};
        pending.push(() => {
          result.value = documentXml(paragraphsXml.slice(start, end));
          reads.push([start, end]);
        });
        return result;
      },
      insertOoxml(xml, location) {
        assert.equal(location, wordApi.InsertLocation.replace);
        pending.push(() => {
          const doc = new WordXmlParser().parseFromString(xml, "application/xml");
          const [body] = Array.from(doc.getElementsByTagNameNS(wordNamespace, "body"));
          const updated = Array.from(body.children, paragraph => new XMLSerializer().serializeToString(paragraph));
          assert.equal(updated.length, end - start);
          paragraphsXml.splice(start, end - start, ...updated.map(paragraph =>
            paragraph.replace(` xmlns:w="${wordNamespace}"`, "")
          ));
          writes.push([start, end]);
        });
      },
    };
  }

  const items = fixtures.map(({ text, properties }, index) => ({
    ...range(index),
    text,
    styleBuiltIn: "Normal",
    isListItem: false,
    tableNestingLevel: 0,
    ...properties,
    getRange(location) {
      assert.equal(location, wordApi.RangeLocation.whole);
      return range(index);
    },
  }));

  return {
    document: { body: { paragraphs: { items, load() {} } } },
    get xml() { return documentXml(paragraphsXml); },
    get imports() { return writes.length; },
    reads,
    writes,
    async sync() {
      for (const apply of pending.splice(0)) apply();
    },
  };
}

test("finds Slovak break positions in words with and without diacritics", () => {
  assert.deepEqual(getHyphenationPositions("slovenčina"), [3, 6, 8]);
  assert.deepEqual(getHyphenationPositions("Bratislava"), [3, 5, 8]);
});

test("skips short words and words containing a soft hyphen", () => {
  assert.deepEqual(getHyphenationPositions("program"), []);
  assert.deepEqual(getHyphenationPositions("slo\u00advenčina"), []);
});

test("inserts soft hyphens across runs and preserves formatting and spaces", async () => {
  const context = createXmlContext(
    '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> Bra</w:t></w:r>' +
    "<w:r><w:t>tislava.</w:t></w:r>",
    " Bratislava."
  );
  assert.equal(await insertSoftHyphens(context), 3);
  assert.ok(context.xml.includes(
    '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> Bra</w:t><w:softHyphen/></w:r>' +
    "<w:r><w:t>ti</w:t><w:softHyphen/><w:t>sla</w:t><w:softHyphen/><w:t>va.</w:t></w:r>"
  ));
  assert.equal(await insertSoftHyphens(context), 0);
  assert.equal(context.imports, 1);
});

test("skips headings, lists, and paragraphs with fields when inserting", async () => {
  const cases = [
    createXmlContext("<w:r><w:t>Bratislava</w:t></w:r>", "Bratislava", { styleBuiltIn: "Heading1" }),
    createXmlContext("<w:r><w:t>Bratislava</w:t></w:r>", "Bratislava", { isListItem: true }),
    createXmlContext("<w:r><w:fldChar/><w:t>Bratislava</w:t></w:r>", "Bratislava"),
  ];
  for (const context of cases) {
    assert.equal(await insertSoftHyphens(context), 0);
    assert.equal(context.imports, 0);
  }
});

const bratislava = { text: "Bratislava.", paragraphXml: "<w:r><w:t>Bratislava.</w:t></w:r>" };
const slovak = { text: "Slovenčina!", paragraphXml: "<w:r><w:t>Slovenčina!</w:t></w:r>" };
const field = {
  text: "Bratislava",
  paragraphXml: '<w:fldSimple w:instr=" DOCPROPERTY Title "><w:r><w:t>Bratislava</w:t></w:r></w:fldSimple>',
};
const hyphenatedBratislava =
  "<w:r><w:t>Bra</w:t><w:softHyphen/><w:t>ti</w:t><w:softHyphen/><w:t>sla</w:t><w:softHyphen/><w:t>va.</w:t></w:r>";
const hyphenatedSlovak =
  "<w:r><w:t>Slo</w:t><w:softHyphen/><w:t>ven</w:t><w:softHyphen/><w:t>či</w:t><w:softHyphen/><w:t>na!</w:t></w:r>";

test("falls back to individual paragraphs on either side of a field", async () => {
  const context = createXmlDocument([bratislava, field, slovak]);

  assert.equal(await insertSoftHyphens(context), 6);
  assert.deepEqual(context.reads, [[0, 3], [2, 3], [1, 2], [0, 1]]);
  assert.deepEqual(context.writes, [[2, 3], [0, 1]]);
  assert.equal(context.xml, documentXml(
    [hyphenatedBratislava, field.paragraphXml, hyphenatedSlovak].map(xml => `<w:p>${xml}</w:p>`)
  ));
});

test("keeps adjacent safe paragraphs in one replacement after falling back around a field", async () => {
  const context = createXmlDocument([bratislava, field, slovak, bratislava]);

  assert.equal(await insertSoftHyphens(context), 9);
  assert.deepEqual(context.reads, [[0, 4], [2, 4], [0, 1]]);
  assert.deepEqual(context.writes, [[2, 4], [0, 1]]);
  assert.equal(context.xml, documentXml(
    [hyphenatedBratislava, field.paragraphXml, hyphenatedSlovak, hyphenatedBratislava].map(xml => `<w:p>${xml}</w:p>`)
  ));
  assert.equal(await insertSoftHyphens(context), 0);
  assert.equal(context.imports, 2);
});

test("leaves URLs, codes, uppercase words, and hard-hyphenated words alone", async () => {
  const text = "https://bratislava.sk bratislava123 BRATISLAVA Bratislava-okolie";
  const context = createXmlContext(`<w:r><w:t>${text}</w:t></w:r>`, text);
  assert.equal(await insertSoftHyphens(context), 0);
  assert.equal(context.imports, 0);
});

test("removes OOXML and literal soft hyphens while preserving hard hyphens", async () => {
  const context = createXmlContext(
    "<w:r><w:t>Bra</w:t><w:softHyphen/><w:t>ti\u00adslava-okolie</w:t><w:noBreakHyphen/></w:r>",
    "Bra\u00adti\u00adslava-okolie\u2011",
    { styleBuiltIn: "Heading1" }
  );
  assert.equal(await removeSoftHyphens(context), 2);
  assert.ok(context.xml.includes("<w:t>Bra</w:t><w:t>tislava-okolie</w:t><w:noBreakHyphen/>"));
  assert.equal(await removeSoftHyphens(context), 0);
  assert.equal(context.imports, 1);
});

test("ties a short final word to the previous word", async () => {
  const context = createXmlContext("<w:r><w:t>Potvrdil to.</w:t></w:r>", "Potvrdil to.");
  assert.equal(await protectParagraphEndings(context), 1);
  assert.ok(context.xml.includes("<w:t>Potvrdil\u00a0to.</w:t>"));
  assert.equal(await protectParagraphEndings(context), 0);
  assert.equal(context.imports, 1);
});

test("removes existing breaks before the final two letters, preserving earlier breaks", async () => {
  const context = createXmlContext(
    "<w:r><w:t>Bra\u00adti</w:t><w:softHyphen/><w:t>sla\u00adva.</w:t></w:r>",
    "Bra\u00adti\u00adsla\u00adva."
  );
  assert.equal(await protectParagraphEndings(context), 1);
  assert.ok(context.xml.includes("<w:t>Bra\u00adti</w:t><w:softHyphen/><w:t>slava.</w:t>"));
});

test("blocks a new break before the final two letters when protecting endings", async () => {
  const context = createXmlContext("<w:r><w:t>Bratislava.</w:t></w:r>", "Bratislava.");
  assert.equal(await insertSoftHyphens(context, undefined, true), 2);
  assert.ok(context.xml.includes("<w:t>Bra</w:t><w:softHyphen/><w:t>ti</w:t><w:softHyphen/><w:t>slava.</w:t>"));
});
