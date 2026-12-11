
interface QuoteEdit {
  index: number;
  original: string;
  replacement: string;
}

const DOUBLE_QUOTES = /["„“”«»]/g;
const SINGLE_QUOTES = /['‚‘’]/g;

export function getQuoteEdits(text: string): QuoteEdit[] {
  const edits: QuoteEdit[] = [];

  const quotes = [...text.matchAll(DOUBLE_QUOTES)];

  // Skip paragraphs with unpaired double quotation marks.
  if (quotes.length % 2 !== 0) {
    return edits;
  }

  for (let i = 0; i < quotes.length; i += 2) {
    const opening = quotes[i];
    const closing = quotes[i + 1];

    const start = opening.index!;
    const end = closing.index!;

    // Avoid empty quotations and likely measurement symbols.
    const content = text.slice(start + 1, end);

    if (!content.trim()) continue;

    if (
      opening[0] === '"' &&
      /\d/.test(text.charAt(start - 1))
    ) {
      continue;
    }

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

    // Find nested single quotation marks.
    const nested = [...content.matchAll(SINGLE_QUOTES)]
      .filter(match => {
        const pos = match.index!;

        const before = content.charAt(pos - 1);
        const after = content.charAt(pos + 1);

        // Preserve apostrophes inside words.
        return !(
          /[\p{L}\p{N}]/u.test(before) &&
          /[\p{L}\p{N}]/u.test(after)
        );
      });

    // Correct only paired nested quotations.
    if (nested.length % 2 !== 0) continue;

    nested.forEach((match, j) => {
      const replacement = j % 2 === 0 ? "‚" : "‘";

      if (match[0] !== replacement) {
        edits.push({
          index: start + 1 + match.index!,
          original: match[0],
          replacement,
        });
      }
    });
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
