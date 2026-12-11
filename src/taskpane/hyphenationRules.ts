
import { hyphenateSync } from "hyphen/sk";

const SOFT_HYPHEN = "\u00AD";
const MIN_WORD_LENGTH = 4;
const MIN_PART_LENGTH = 2;

const DEBUG = true;

const WORD_NS =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

const SEARCH_OPTIONS = {
  matchWildcards: false,
  matchCase: true,
  ignoreSpace: false,
  ignorePunct: false,
};


// Calculate allowed hyphenation positions.

export function getHyphenationPositions(
  word: string
): number[] {
  if (word.length < MIN_WORD_LENGTH) return [];
  if (word.includes(SOFT_HYPHEN)) return [];

  const hyphenated = hyphenateSync(word, {
    hyphenChar: SOFT_HYPHEN,
    minWordLength: MIN_WORD_LENGTH,
    html: false,
  });

  if (
    hyphenated.replace(/\u00AD/g, "") !== word
  ) {
    return [];
  }

  const positions: number[] = [];
  let index = 0;

  for (const char of hyphenated) {
    if (char === SOFT_HYPHEN) {
      if (
        index >= MIN_PART_LENGTH &&
        word.length - index >= MIN_PART_LENGTH
      ) {
        positions.push(index);
      }
    } else {
      index += char.length;
    }
  }

  return positions;
}


// Read text including soft hyphens from OOXML.

function readOoxmlText(xml: string): string {
  const document = new DOMParser().parseFromString(
    xml,
    "application/xml"
  );

  if (document.getElementsByTagName("parsererror").length) {
    throw new Error("Nepodarilo sa prečítať XML dokumentu.");
  }

  const paragraphs = Array.from(
    document.getElementsByTagNameNS(WORD_NS, "p")
  );

  return paragraphs.map(paragraph => {
    let text = "";

    const elements = Array.from(
      paragraph.getElementsByTagNameNS(WORD_NS, "*")
    );

    for (const element of elements) {
      switch (element.localName) {
        case "t":
          text += element.textContent ?? "";
          break;

        case "softHyphen":
          text += SOFT_HYPHEN;
          break;

        case "noBreakHyphen":
          text += "\u2011";
          break;

        case "tab":
          text += "\t";
          break;

        case "br":
          text += "\n";
          break;
      }
    }

    return text;
  }).join("\n");
}


// Count stored soft hyphens.

function countSoftHyphens(text: string): number {
  return (text.match(/\u00AD/g) || []).length;
}


// Print the actual document content.

async function debugDocument(
  context: Word.RequestContext
): Promise<void> {
  const xml = context.document.body.getOoxml();

  await context.sync();

  const text = readOoxmlText(xml.value);

  console.log(
    "DOCUMENT OOXML:\n" +
    text.replace(/\u00AD/g, "|")
  );

  console.log(
    "Actual soft hyphen count:",
    countSoftHyphens(text)
  );
}


// Extract suitable words.

function getWords(text: string): string[] {
  const words = new Set<string>();

  for (const token of text.split(/\s+/u)) {
    // Skip numbers, links, email addresses
    // and existing hyphenated compounds.
    if (/[\d@/\\\-\u00AD\u2011]/u.test(token)) {
      continue;
    }

    const word = token
      .replace(/^[„“"'‚‘(]+/u, "")
      .replace(/[„“"'‚‘).,;:!?…]+$/u, "");

    if (
      word.length >= MIN_WORD_LENGTH &&
      /^\p{L}+$/u.test(word) &&
      word !== word.toUpperCase()
    ) {
      words.add(word);
    }
  }

  return Array.from(words);
}


// Insert soft hyphens.

export async function insertSoftHyphens(
  context: Word.RequestContext
): Promise<number> {
  const paragraphs = context.document.body.paragraphs;

  paragraphs.load(
    "items/text,items/styleBuiltIn,items/isListItem"
  );

  await context.sync();

  let totalCount = 0;

  for (const paragraph of paragraphs.items) {
    if (!paragraph.text.trim()) continue;
    if (paragraph.isListItem) continue;

    if (
      paragraph.styleBuiltIn !== "Normal" &&
      paragraph.styleBuiltIn !== "NoSpacing"
    ) {
      continue;
    }

    // Read the original XML representation.
    const beforeXml = paragraph.getOoxml();

    await context.sync();

    const beforeText = readOoxmlText(beforeXml.value);

    // Temporarily skip paragraphs with existing
    // soft hyphens to avoid duplicate insertion.
    if (beforeText.includes(SOFT_HYPHEN)) {
      if (DEBUG) {
        console.log(
          "Skipping already hyphenated paragraph"
        );
      }

      continue;
    }

    const words = getWords(paragraph.text);

    for (const word of words) {
      const positions =
        getHyphenationPositions(word);

      if (!positions.length) continue;

      const matches = paragraph.search(word, {
        ...SEARCH_OPTIONS,
        matchWholeWord: false,
      });

      matches.load("items/text");

      await context.sync();

      console.log(
        "WORD SEARCH:",
        word,
        matches.items.map(range => range.text)
      );

      const exactMatches = matches.items.filter(
        range => range.text === word
      );

      // Process matching words from right to left.
      for (const range of exactMatches.reverse()) {

        const sortedPositions = [...positions].sort(
          (a, b) => b - a
        );

        for (const position of sortedPositions) {
          const prefix = word.slice(0, position);

          const prefixes = range.search(
            prefix,
            SEARCH_OPTIONS
          );

          prefixes.load("items/text");

          await context.sync();

          const first = prefixes.items.find(
            match => match.text === prefix
          );

          if (!first) {
            if (DEBUG) {
              console.warn(
                "Prefix not found:",
                word,
                prefix
              );
            }

            continue;
          }

          // Create an explicit insertion point.
          const insertionPoint = first.getRange(
            Word.RangeLocation.end
          );

          insertionPoint.insertText(
            SOFT_HYPHEN,
            Word.InsertLocation.start
          );

          // Apply each insertion separately.
          await context.sync();

          if (DEBUG) {
            console.log(
              "Inserted after:",
              prefix,
              "in",
              word
            );
          }
        }
      }
    }

    // Verify the actual stored characters.
    const afterXml = paragraph.getOoxml();

    await context.sync();

    const afterText = readOoxmlText(afterXml.value);

    const added =
      countSoftHyphens(afterText) -
      countSoftHyphens(beforeText);

    totalCount += added;

    if (DEBUG) {
      console.log(
        "Paragraph before:",
        beforeText.replace(/\u00AD/g, "|")
      );

      console.log(
        "Paragraph after:",
        afterText.replace(/\u00AD/g, "|")
      );

      console.log(
        "Verified insertions:",
        added
      );
    }

    // Verify that the original text was not changed.
    if (
      afterText.replace(/\u00AD/g, "") !==
      beforeText.replace(/\u00AD/g, "")
    ) {
      throw new Error(
        "Pri delení slov sa zmenil pôvodný text."
      );
    }
  }

  if (DEBUG) {
    await debugDocument(context);
  }

  return totalCount;
}


// Remove existing soft hyphens.

export async function removeSoftHyphens(
  context: Word.RequestContext
): Promise<number> {
  const body = context.document.body;

  const beforeXml = body.getOoxml();

  await context.sync();

  const beforeCount = countSoftHyphens(
    readOoxmlText(beforeXml.value)
  );

  const results = body.search(
    SOFT_HYPHEN,
    SEARCH_OPTIONS
  );

  results.load("items/text");

  await context.sync();

  for (const range of results.items.reverse()) {
    if (range.text !== SOFT_HYPHEN) continue;

    range.delete();
  }

  await context.sync();

  const afterXml = body.getOoxml();

  await context.sync();

  const afterCount = countSoftHyphens(
    readOoxmlText(afterXml.value)
  );

  if (DEBUG) {
    console.log("Before removal:", beforeCount);
    console.log("After removal:", afterCount);

    await debugDocument(context);
  }

  if (afterCount > 0) {
    console.warn(
      "Some soft hyphens could not be removed."
    );
  }

  return beforeCount - afterCount;
}
