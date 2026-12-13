
interface QuoteEdit {
  index: number;
  original: string;
  replacement: string;
}

const DOUBLE_QUOTES = /["„“”«»]/g;
const SINGLE_QUOTES = /['‚‘’]/g;

function findQuotePairs(
  text: string,
  pattern: RegExp
): [RegExpMatchArray, RegExpMatchArray][] {
  const pairs: [RegExpMatchArray, RegExpMatchArray][] = [];
  let opening: RegExpMatchArray | undefined;

  for (const quote of text.matchAll(pattern)) {
    const index = quote.index!;
    const mark = quote[0];
    const before = text.charAt(index - 1);
    const after = text.charAt(index + 1);

    // Apostrophes inside words do not delimit quotations.
    if (/['‘’]/u.test(mark) && /[\p{L}\p{N}]/u.test(before) &&
        /[\p{L}\p{N}]/u.test(after)) continue;

    const opens = Boolean(after) && !/\s/u.test(after) &&
      (!before || /[\s([{—–,:;!?]/u.test(before));
    const closes = Boolean(before) && !/\s/u.test(before) &&
      (!after || /[\s)\]},.!?:;…—–]/u.test(after));

    if (/[„«‚]/u.test(mark) || (opens && !closes && !/[”»’]/u.test(mark))) {
      // A clear new opener supersedes an earlier unmatched opener.
      opening = quote;
      continue;
    }

    if (!opening || (!closes && !/[”»’]/u.test(mark))) continue;
    if (text.slice(opening.index! + 1, index).trim()) {
      pairs.push([opening, quote]);
    }
    opening = undefined;
  }

  return pairs;
}

export function getQuoteEdits(text: string): QuoteEdit[] {
  const edits: QuoteEdit[] = [];

  for (const [opening, closing] of findQuotePairs(text, DOUBLE_QUOTES)) {
    const start = opening.index!;
    const end = closing.index!;

    const content = text.slice(start + 1, end);

    // Correct opening quotation mark.
    if (opening[0] !== "„") {
      edits.push({
        index: start,
        original: opening[0],
        replacement: "„",
      });
    }

    // Correct closing quotation mark.
    if (closing[0] !== "“") {
      edits.push({
        index: end,
        original: closing[0],
        replacement: "“",
      });
    }

    for (const [nestedOpening, nestedClosing] of findQuotePairs(content, SINGLE_QUOTES)) {
      if (nestedOpening[0] !== "‚") {
        edits.push({
          index: start + 1 + nestedOpening.index!,
          original: nestedOpening[0],
          replacement: "‚",
        });
      }
      if (nestedClosing[0] !== "‘") {
        edits.push({
          index: start + 1 + nestedClosing.index!,
          original: nestedClosing[0],
          replacement: "‘",
        });
      }
    }
  }

  return edits.sort((a, b) => a.index - b.index);
}


export async function fixQuotationMarks(
  context: Word.RequestContext
): Promise<number> {
  const paragraphs = context.document.body.paragraphs;

  paragraphs.load("items/text");
  await context.sync();

  let count = 0;

  for (const paragraph of paragraphs.items) {
    const text = paragraph.text;
    const edits = getQuoteEdits(text);

    if (edits.length === 0) continue;

    const characters = [
      ...new Set(edits.map(edit => edit.original)),
    ];

    const searches = characters.map(character => {
      const results = paragraph.search(character, {
        matchWildcards: false,
        matchCase: true,
        ignorePunct: false,
        ignoreSpace: false,
      });

      results.load("items/text");

      return { character, results };
    });

    await context.sync();

    const targets: {
      range: Word.Range;
      edit: QuoteEdit;
    }[] = [];

    for (const { character, results } of searches) {
      // Word may return equivalent quotation marks.
      // Keep only exact Unicode matches.
      const exactMatches = results.items.filter(
        range => range.text === character
      );

      const positions: number[] = [];

      for (let i = 0; i < text.length; i++) {
        if (text[i] === character) {
          positions.push(i);
        }
      }

      // Verify that all occurrences were found.
      if (exactMatches.length !== positions.length) {
        console.warn("Quotation search mismatch:", {
          character,
          expected: positions.length,
          found: exactMatches.length,
        });

        continue;
      }

      for (const edit of edits) {
        if (edit.original !== character) continue;

        const occurrence = positions.indexOf(edit.index);

        if (occurrence !== -1) {
          const range = exactMatches[occurrence];

          // Save the original character formatting.
          range.font.load(
            "name,size,color,bold,italic,underline," +
            "strikeThrough,subscript,superscript"
          );

          targets.push({ range, edit });
        }
      }
    }

    if (targets.length === 0) continue;

    await context.sync();

    // Apply corrections from right to left.
    targets.sort((a, b) => b.edit.index - a.edit.index);

    for (const { range, edit } of targets) {
      const originalFont = range.font;

      const formatting = {
        name: originalFont.name,
        size: originalFont.size,
        color: originalFont.color,
        bold: originalFont.bold,
        italic: originalFont.italic,
        underline: originalFont.underline,
        strikeThrough: originalFont.strikeThrough,
        subscript: originalFont.subscript,
        superscript: originalFont.superscript,
      };

      const inserted = range.insertText(
        edit.replacement,
        Word.InsertLocation.replace
      );

      // Restore original character formatting.
      inserted.font.set(formatting);

      count++;
    }

    await context.sync();
  }

  return count;
}
