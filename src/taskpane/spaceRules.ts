
interface SpaceEdit {
  start: number;
  original: string;
  replacement: string;
}

async function applySpaceEdits(
  context: Word.RequestContext,
  paragraph: Word.Paragraph,
  edits: SpaceEdit[]
): Promise<number> {
  if (!edits.length) return 0;

  // Match each whitespace character by its occurrence in the paragraph.
  // Adjacent edits can share a neighboring letter without sharing a range.
  const ranges = new Map<number, Word.Range>();
  const characters = new Set(edits.flatMap(edit => Array.from(edit.original)));
  const searches = Array.from(characters, character => {
    const results = paragraph.search(character, {
      matchWildcards: false,
      ignoreSpace: false,
    });
    results.load("items/text");
    return { character, results };
  });

  await context.sync();

  for (const { character, results } of searches) {
    const indices = Array.from(paragraph.text.matchAll(
      new RegExp(character, "gu")
    ), match => match.index!);
    const matches = results.items.filter(range => range.text === character);
    if (matches.length !== indices.length) continue;
    indices.forEach((index, i) => ranges.set(index, matches[i]));
  }

  const targets = edits.flatMap(edit => {
    const first = ranges.get(edit.start);
    const last = ranges.get(edit.start + edit.original.length - 1);
    if (!first || !last) return [];
    const range = first === last ? first : first.expandTo(last);
    range.load("text");
    return [{ ...edit, range }];
  });
  if (!targets.length) return 0;

  await context.sync();

  let count = 0;
  for (const { original, replacement, range } of targets.reverse()) {
    if (range.text !== original) continue;
    if (replacement) {
      range.insertText(replacement, Word.InsertLocation.replace);
    } else {
      range.delete();
    }
    count += original.length - replacement.length || 1;
  }
  if (count) await context.sync();
  return count;
}

export async function insertThousandsSpaces(
  context: Word.RequestContext
): Promise<number> {
  const paragraphs = context.document.body.paragraphs;
  paragraphs.load("items/text");
  await context.sync();

  let count = 0;
  for (const paragraph of paragraphs.items) {
    // Look ahead at the next group without consuming the digit needed by
    // the following separator in a number such as 1 234 567.
    const edits = Array.from(
      paragraph.text.matchAll(/[0-9] (?=[0-9]{3}(?![\p{L}\p{N}\p{M}]))/gu),
      match => ({ start: match.index! + 1, original: " ", replacement: "\u00A0" })
    );
    count += await applySpaceEdits(context, paragraph, edits);
  }
  return count;
}

export async function removeRedundantSpaces(
  context: Word.RequestContext
): Promise<number> {
  const paragraphs = context.document.body.paragraphs;
  paragraphs.load("items/text");
  await context.sync();

  let count = 0;
  for (const paragraph of paragraphs.items) {
    const text = paragraph.text;
    const edits: SpaceEdit[] = [];
    for (const match of text.matchAll(/\S([ \u00A0\u202F]+)(?=\S)/gu)) {
      const spaces = match[1];
      const right = text.charAt(match.index! + match[0].length);
      const beforePunctuation = /[,.;:!?\u2026]/u.test(right);
      if (spaces.length < 2 && !beforePunctuation) continue;

      const replacement = beforePunctuation
        ? ""
        : spaces.includes("\u00A0")
          ? "\u00A0"
          : spaces.includes("\u202F")
            ? "\u202F"
            : " ";
      edits.push({ start: match.index! + 1, original: spaces, replacement });
    }
    count += await applySpaceEdits(context, paragraph, edits);
  }

  return count + await removeParagraphEdgeSpaces(context);
}


async function removeParagraphEdgeSpaces(
  context: Word.RequestContext
): Promise<number> {
  const paragraphs = context.document.body.paragraphs;

  paragraphs.load("items/text");
  await context.sync();

  let count = 0;

  for (const paragraph of paragraphs.items) {
    const text = paragraph.text;

    // Preserve empty paragraphs and scene breaks.
    if (!text.trim()) continue;

    const leading =
      text.match(/^[ \u00A0\u202F\t]+/)?.[0] ?? "";
    // Remove each run of spaces between indentation tabs independently.
    const leadingEdits = Array.from(
      leading.matchAll(/[ \u00A0\u202F]+/gu),
      match => ({ start: match.index!, original: match[0], replacement: "" })
    );
    count += await applySpaceEdits(context, paragraph, leadingEdits);

    const trailing =
      text.match(/[ \u00A0\u202F\t]+$/)?.[0] ?? "";

    if (!trailing) continue;

    // Find the last non-whitespace character.
    const lastChar = text.charAt(text.length - trailing.length - 1);
    const matches = paragraph.search(lastChar, {
      matchWildcards: false,
      matchCase: true,
      ignoreSpace: false,
      ignorePunct: false,
    });
    matches.load("items/text");
    await context.sync();

    const exact = matches.items.filter(range => range.text === lastChar);
    const last = exact[exact.length - 1];
    if (!last) continue;

    const content = paragraph.getRange(Word.RangeLocation.content);
    const range = last.getRange(Word.RangeLocation.end).expandTo(
      content.getRange(Word.RangeLocation.end)
    );
    range.load("text");
    await context.sync();

    if (range.text !== trailing) continue;
    range.delete();
    count += trailing.length;
    await context.sync();
  }

  return count;
}

