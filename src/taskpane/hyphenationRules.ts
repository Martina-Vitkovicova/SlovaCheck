
import { hyphenateSync } from "hyphen/sk";

const SOFT_HYPHEN = "\u00AD";
const MIN_WORD_LENGTH = 8;
const HAS_LONG_WORD = new RegExp(`\\p{L}{${MIN_WORD_LENGTH},}`, "u");
const MIN_PART_LENGTH = 2;

// Aim for one import for ordinary prose. Limit larger ranges by their text size.
const MAX_BLOCK_PARAGRAPHS = 64;
const MAX_BLOCK_CHARS = 32_000;
const BATCH_SIZE = 8;

const WORD_NS =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

const XML_NS =
  "http://www.w3.org/XML/1998/namespace";

type Mode = "insert" | "remove" | "endings";

interface XmlEdit {
  xml: string;
  count: number;
  endings: number;
}

interface BlockInspection {
  safeParagraphs?: boolean[];
  reason?: string;
}


// Calculate valid hyphenation positions.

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

  // Verify that the original letters are unchanged.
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


// Cache positions for repeated words.

function getCachedPositions(
  word: string,
  cache: Map<string, number[]>
): number[] {
  const cached = cache.get(word);

  if (cached !== undefined) {
    return cached;
  }

  const positions = getHyphenationPositions(word);

  cache.set(word, positions);

  return positions;
}


// Parse a Word OOXML package.

function parseOoxml(xml: string): Document {
  const doc = new DOMParser().parseFromString(
    xml,
    "application/xml"
  );

  if (doc.getElementsByTagName("parsererror").length) {
    throw new Error(
      "Nepodarilo sa prečítať XML dokumentu."
    );
  }

  return doc;
}


// Get the main document body.

function getDocumentBody(
  doc: Document
): Element | null {
  return doc.getElementsByTagNameNS(
    WORD_NS,
    "body"
  )[0] ?? null;
}


// Only process structurally simple paragraphs.

function isSafeParagraph(
  paragraph: Element
): boolean {
  const allowedParagraphChildren = new Set([
    "pPr",
    "r",
    "hyperlink",
    "proofErr",
    "bookmarkStart",
    "bookmarkEnd",
  ]);

  const allowedRunChildren = new Set([
    "rPr",
    "t",
    "softHyphen",
    "noBreakHyphen",
    "tab",
    "br",
    "cr",
  ]);

  for (const child of Array.from(paragraph.children)) {
    if (
      child.namespaceURI !== WORD_NS ||
      !allowedParagraphChildren.has(child.localName)
    ) {
      return false;
    }

    if (child.localName === "hyperlink" && Array.from(child.children).some(
      node => node.namespaceURI !== WORD_NS ||
        !["r", "proofErr", "bookmarkStart", "bookmarkEnd"].includes(node.localName)
    )) {
      return false;
    }
  }

  for (const run of paragraphRuns(paragraph)) {
    for (const element of Array.from(run.children)) {
      if (element.namespaceURI !== WORD_NS || !allowedRunChildren.has(element.localName)) {
        return false;
      }
    }
  }

  // Preserve special paragraph properties.
  const protectedElements = [
    "sectPr",
    "pPrChange",
    "rPrChange",
    "pBdr",
    "ins",
    "del",
    "moveFrom",
    "moveTo",
    "framePr",
  ];

  return !protectedElements.some(
    name =>
      paragraph.getElementsByTagNameNS(
        WORD_NS,
        name
      ).length > 0
  );
}


// Keep link labels in document order without touching hyperlink relationships.
function paragraphRuns(paragraph: Element): Element[] {
  const runs: Element[] = [];
  for (const child of Array.from(paragraph.children)) {
    if (child.localName === "r") {
      runs.push(child);
    } else if (child.localName === "hyperlink") {
      for (const node of Array.from(child.children)) {
        if (node.localName === "r") runs.push(node);
      }
    }
  }
  return runs;
}

// Read text including existing soft hyphens.

function readParagraphText(
  paragraph: Element
): string {
  let text = "";

  for (const run of paragraphRuns(paragraph)) {
    for (const element of Array.from(run.children)) {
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
        case "cr":
          text += "\n";
          break;
      }
    }
  }

  return text;
}


// Count soft hyphens.

function countSoftHyphens(text: string): number {
  return (text.match(/\u00AD/g) || []).length;
}


// Find absolute insertion positions in paragraph text.

function getParagraphPositions(
  text: string,
  cache: Map<string, number[]>
): Set<number> {
  const positions = new Set<number>();

  for (const match of text.matchAll(/\S+/gu)) {
    const token = match[0];
    const tokenStart = match.index!;

    // Skip links, numbers, existing hyphens,
    // and already hyphenated words.
    if (/[\d@/\\\-\u00AD\u2011]/u.test(token)) {
      continue;
    }

    const leading =
      token.match(/^[„“"'‚‘(]+/u)?.[0] ?? "";

    const word = token
      .slice(leading.length)
      .replace(/[„“"'‚‘).,;:!?…]+$/u, "");

    if (word.length < MIN_WORD_LENGTH) continue;

    if (!/^\p{L}+$/u.test(word)) continue;

    // Skip uppercase abbreviations.
    if (word === word.toUpperCase()) continue;

    const wordStart =
      tokenStart + leading.length;

    const wordPositions =
      getCachedPositions(word, cache);

    for (const position of wordPositions) {
      positions.add(wordStart + position);
    }
  }

  return positions;
}


// Create a text element preserving spaces.

function createTextElement(
  doc: Document,
  text: string
): Element {
  const element = doc.createElementNS(
    WORD_NS,
    "w:t"
  );

  // Word needs xml:space only when a fragment starts or ends in whitespace.
  if (/^\s|\s$/u.test(text)) {
    element.setAttributeNS(XML_NS, "xml:space", "preserve");
  }

  element.textContent = text;

  return element;
}


// Insert hyphens into existing text runs.
// Run properties and paragraph properties
// remain unchanged.

function insertIntoParagraph(
  doc: Document,
  paragraph: Element,
  positions: Set<number>
): number {
  let offset = 0;
  let count = 0;

  for (const run of paragraphRuns(paragraph)) {
    // Snapshot the original children before editing.
    const children = Array.from(run.children);

    for (const node of children) {
      if (node.localName === "rPr") {
        continue;
      }

      if (node.localName !== "t") {
        // Tabs, breaks and existing hyphens
        // each contribute one character.
        offset++;
        continue;
      }

      const text = node.textContent ?? "";

      let chunkStart = 0;

      let fragment: DocumentFragment | undefined;

      for (let i = 1; i <= text.length; i++) {
        const absolutePosition = offset + i;

        if (!positions.has(absolutePosition)) {
          continue;
        }

        fragment ??= doc.createDocumentFragment();

        const chunk = text.slice(chunkStart, i);

        if (chunk) {
          fragment.appendChild(
            createTextElement(doc, chunk)
          );
        }

        const hyphen = doc.createElementNS(
          WORD_NS,
          "w:softHyphen"
        );

        fragment.appendChild(hyphen);

        chunkStart = i;
        count++;
      }

      if (fragment) {
        const remaining = text.slice(chunkStart);

        if (remaining) {
          fragment.appendChild(
            createTextElement(doc, remaining)
          );
        }

        run.replaceChild(fragment, node);
      }

      offset += text.length;
    }
  }

  return count;
}


// Remove soft hyphens from existing runs.

function removeFromParagraph(
  paragraph: Element
): number {
  let count = 0;

  const hyphens = Array.from(
    paragraph.getElementsByTagNameNS(
      WORD_NS,
      "softHyphen"
    )
  );

  for (const element of hyphens) {
    element.parentNode?.removeChild(element);
    count++;
  }

  // Also handle literal Unicode soft hyphens
  // inside text elements.
  const textNodes = Array.from(
    paragraph.getElementsByTagNameNS(
      WORD_NS,
      "t"
    )
  );

  for (const element of textNodes) {
    const original = element.textContent ?? "";

    if (original.includes(SOFT_HYPHEN)) {
      count += countSoftHyphens(original);
      element.textContent = original.replace(/\u00AD/g, "");
    }
  }

  return count;
}


// Protect the final word even when Word later reflows the paragraph.
function endingProtection(text: string) {
  const match = /(?:^|\s)([\p{L}\u00ad]+)[.,!?:;…“”’»")\]]*[^\S\r\n]*$/u.exec(text);
  const replacements = new Map<number, string>();
  const blocked = new Set<number>();
  if (!match) return { replacements, blocked };

  const word = match[1];
  const start = match.index + (/^\s/u.test(match[0]) ? 1 : 0);
  let letters = 0;
  for (let i = word.length - 1; i >= 0; i--) {
    if (word[i] === SOFT_HYPHEN) {
      if (letters <= 2) replacements.set(start + i, "");
    } else {
      letters++;
      if (letters <= 2) blocked.add(start + i);
    }
  }
  if (letters && letters <= 2 && start >= 2 &&
      text[start - 1] === " " && /\S/u.test(text[start - 2])) {
    replacements.set(start - 1, "\u00a0");
  }
  return { replacements, blocked };
}

function protectEnding(paragraph: Element, replacements: Map<number, string>): void {
  if (!replacements.size) return;
  let offset = 0;
  for (const run of paragraphRuns(paragraph)) {
    for (const node of Array.from(run.children)) {
      if (node.localName === "rPr") continue;
      if (node.localName === "t") {
        const text = node.textContent ?? "";
        const updated = text.replace(/[ \u00ad]/g,
          (char, index) => replacements.get(offset + index) ?? char);
        if (updated !== text) node.textContent = updated;
        offset += text.length;
      } else {
        if (node.localName === "softHyphen" && replacements.has(offset)) {
          run.removeChild(node);
        }
        offset++;
      }
    }
  }
}

function editParagraph(
  doc: Document,
  paragraph: Element,
  mode: Mode,
  cache: Map<string, number[]>,
  blocked?: Set<number>
): number {
  const before = readParagraphText(paragraph);

  let count = 0;

  if (mode === "insert") {
    const positions = getParagraphPositions(
      before,
      cache
    );
    blocked?.forEach(position => positions.delete(position));

    if (!positions.size) return 0;

    count = insertIntoParagraph(
      doc,
      paragraph,
      positions
    );
  } else {
    count = removeFromParagraph(paragraph);
  }

  if (!count) return 0;

  const after = readParagraphText(paragraph);

  // Verify that the original text is unchanged.
  if (
    before.replace(/\u00AD/g, "") !==
    after.replace(/\u00AD/g, "")
  ) {
    throw new Error(
      "Pri delení slov sa zmenil pôvodný text."
    );
  }

  // Verify the exact number of modifications.
  const difference =
    countSoftHyphens(after) -
    countSoftHyphens(before);

  const expected =
    mode === "insert" ? count : -count;

  if (difference !== expected) {
    throw new Error(
      "Nesprávny počet mäkkých spojovníkov."
    );
  }

  return count;
}


function editParagraphXml(
  xml: string,
  mode: Mode,
  cache: Map<string, number[]>,
  expectedParagraphs = 1,
  inspection?: BlockInspection,
  protectEndings = false
): XmlEdit | null {
  const doc = parseOoxml(xml);
  const body = getDocumentBody(doc);
  if (!body) {
    if (inspection) inspection.reason = "chýba telo dokumentu";
    return null;
  }

  const children = Array.from(body.children);
  // Word may append section metadata to the exported range package.
  const last = children[children.length - 1];
  if (last?.namespaceURI === WORD_NS && last.localName === "sectPr") {
    children.pop();
  }

  const paragraphs = children.filter(
    node => node.namespaceURI === WORD_NS && node.localName === "p"
  );
  if (
    paragraphs.length !== expectedParagraphs ||
    (expectedParagraphs > 1 && paragraphs.length !== children.length)
  ) {
    if (inspection) inspection.reason = `štruktúra rozsahu (${paragraphs.length}/${expectedParagraphs} odsekov)`;
    return null;
  }

  const safe = paragraphs.map(isSafeParagraph);
  if (safe.includes(false)) {
    if (inspection) {
      inspection.safeParagraphs = safe;
      inspection.reason = "zložitý obsah odseku";
    }
    return null;
  }

  let count = 0;
  let endings = 0;
  for (const paragraph of paragraphs) {
    let blocked: Set<number> | undefined;
    if (protectEndings) {
      const protection = endingProtection(readParagraphText(paragraph));
      protectEnding(paragraph, protection.replacements);
      endings += protection.replacements.size;
      blocked = protection.replacements.size
        ? endingProtection(readParagraphText(paragraph)).blocked
        : protection.blocked;
    }
    if (mode !== "endings") count += editParagraph(doc, paragraph, mode, cache, blocked);
  }

  return {
    xml: count || endings ? new XMLSerializer().serializeToString(doc) : "",
    count,
    endings,
  };
}


// Process paragraphs in batches.

async function processHyphenation(
  context: Word.RequestContext,
  mode: Mode,
  report?: (summary: string) => void,
  protectEndings = mode === "endings"
): Promise<number> {
  const started = performance.now();
  const timings = { load: 0, read: 0, write: 0 };
  let syncs = 0;
  let blockFallbacks = 0;
  const fallbackReasons = new Set<string>();
  let importedChars = 0;
  async function sync(stage: keyof typeof timings): Promise<void> {
    const start = performance.now();
    await context.sync();
    timings[stage] += performance.now() - start;
    syncs++;
  }

  const paragraphs =
    context.document.body.paragraphs;

  paragraphs.load(
    "items/text,items/styleBuiltIn,items/isListItem,items/tableNestingLevel"
  );

  await sync("load");

  const candidates = paragraphs.items
    .map((paragraph, index) => ({ paragraph, index }))
    .filter(({ paragraph }) => {
      if (mode === "remove") {
        return true;
      }

      if (paragraph.isListItem) return false;

      return (
        paragraph.styleBuiltIn === "Normal" ||
        paragraph.styleBuiltIn === "NoSpacing"
      );
    });

  const cache = new Map<string, number[]>();

  let totalCount = 0;
  let totalEndings = 0;
  let imports = 0;

  async function processBatch(batch: Word.Paragraph[]): Promise<void> {
    // Keep adjacent paragraphs together for a single import, but skip a whole
    // block before requesting OOXML when none of its words can qualify.
    const needsXml = mode === "remove" || protectEndings
      ? batch
      : batch.filter(paragraph => HAS_LONG_WORD.test(paragraph.text));
    if (!needsXml.length) return;

    if (needsXml.length > 1 && batch.every(paragraph => paragraph.tableNestingLevel === 0)) {
      const range = batch[0].getRange(Word.RangeLocation.whole).expandTo(
        batch[batch.length - 1].getRange(Word.RangeLocation.whole)
      );
      const source = range.getOoxml();
      await sync("read");

      const inspection: BlockInspection = {};
      const edit = editParagraphXml(source.value, mode, cache, batch.length, inspection, protectEndings);
      if (edit) {
        if (edit.xml) {
          range.insertOoxml(edit.xml, Word.InsertLocation.replace);
          await sync("write");
          importedChars += edit.xml.length;
          totalCount += edit.count;
          totalEndings += edit.endings;
          imports++;
        }
        return;
      }
      blockFallbacks++;
      if (inspection.reason) fallbackReasons.add(inspection.reason);

      // We know which Word paragraphs correspond to these XML elements.
      // Keep consecutive editable paragraphs in one native Word range.
      const safe = inspection.safeParagraphs;
      if (safe && safe.some((editable, i) => editable && safe[i - 1])) {
        let end = batch.length;
        while (end > 0) {
          if (!safe[end - 1]) {
            end--;
            continue;
          }
          let start = end - 1;
          while (start > 0 && safe[start - 1]) start--;
          await processBatch(batch.slice(start, end));
          end = start;
        }
        return;
      }
    }

    // Keep individual exports bounded when a large range contains complex XML.
    if (batch.length > BATCH_SIZE && needsXml.length > 1) {
      for (let end = batch.length; end > 0; end -= BATCH_SIZE) {
        await processBatch(batch.slice(Math.max(0, end - BATCH_SIZE), end));
      }
      return;
    }

    // Fall back to the existing paragraph-level edits for complex blocks.
    const sources = needsXml.reverse().map(paragraph => ({
      paragraph,
      xml: paragraph.getOoxml(),
    }));

    await sync("read");

    const edits = sources.map(source => ({
      paragraph: source.paragraph,
      edit: editParagraphXml(
        source.xml.value,
        mode,
        cache, 1, undefined, protectEndings
      ),
    }));

    let batchCount = 0;
    let batchParagraphs = 0;

    // Write only changed paragraphs.
    for (const { paragraph, edit } of edits) {
      if (!edit?.xml) continue;

      paragraph.insertOoxml(
        edit.xml,
        Word.InsertLocation.replace
      );

      batchCount += edit.count;
      totalEndings += edit.endings;
      batchParagraphs++;
      importedChars += edit.xml.length;
    }

    if (batchParagraphs > 0) {
      await sync("write");

      totalCount += batchCount;
      imports += batchParagraphs;
    }
  }

  // Process backwards and stop at ineligible paragraphs and table boundaries.
  let end = candidates.length;
  while (end > 0) {
    let start = end - 1;
    const last = candidates[start].paragraph;
    let chars = last.text.length;
    const limit = last.tableNestingLevel === 0 ? MAX_BLOCK_PARAGRAPHS : BATCH_SIZE;
    while (start > 0 && end - start < limit) {
      const previous = candidates[start - 1];
      if (previous.index + 1 !== candidates[start].index ||
          previous.paragraph.tableNestingLevel !== last.tableNestingLevel ||
          chars + previous.paragraph.text.length > MAX_BLOCK_CHARS) break;
      chars += previous.paragraph.text.length;
      start--;
    }
    await processBatch(candidates.slice(start, end).map(({ paragraph }) => paragraph));
    end = start;
  }

  const elapsed = performance.now() - started;
  const local = elapsed - timings.load - timings.read - timings.write;
  const seconds = (ms: number) => (ms / 1000).toFixed(2);
  const reason = Array.from(fallbackReasons).join(", ");
  report?.(`Delenie slov (s) — načítanie odsekov ${seconds(timings.load)}, čítanie XML ${seconds(timings.read)}, spracovanie ${seconds(local)}, zápis do Wordu ${seconds(timings.write)}. Importy: ${imports}, synchronizácie: ${syncs}, návraty k odsekom: ${blockFallbacks}${reason ? ` (${reason})` : ""}, veľkosť zápisu: ${importedChars} znakov XML.`);

  console.log("Hyphenation completed:", {
    mode,
    paragraphs: candidates.length,
    imports,
    cachedWords: cache.size,
    softHyphens: totalCount,
    seconds: seconds(elapsed),
    timingsMs: timings,
    localMs: local,
    importedChars,
    syncs,
    blockFallbacks,
  });

  return mode === "endings" ? totalEndings : totalCount;
}


// Public functions used by word.ts.

export async function insertSoftHyphens(
  context: Word.RequestContext,
  report?: (summary: string) => void,
  protectEndings = false
): Promise<number> {
  return processHyphenation(context, "insert", report, protectEndings);
}

export async function protectParagraphEndings(context: Word.RequestContext): Promise<number> {
  return processHyphenation(context, "endings");
}


export async function removeSoftHyphens(
  context: Word.RequestContext,
  report?: (summary: string) => void
): Promise<number> {
  return processHyphenation(context, "remove", report);
}
