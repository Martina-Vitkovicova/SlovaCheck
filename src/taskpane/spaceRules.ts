
export async function removeRedundantSpaces(
  context: Word.RequestContext
): Promise<number> {
  const body = context.document.body;
  const paragraphs = body.paragraphs;

  paragraphs.load("items/text");
  await context.sync();

  let count = 0;

  for (const paragraph of paragraphs.items) {
    const text = paragraph.text;

    // Find spaces between non-whitespace characters.
    const regex = /(\S)([ \u00A0\u202F]+)(?=\S)/gu;

    const searches = [];

    for (const match of text.matchAll(regex)) {
      const left = match[1];
      const spaces = match[2];
      const right = text.charAt(
        match.index! + match[0].length
      );

      // Remove spaces before punctuation.
      const beforePunctuation =
        /[,.;:!?…]/.test(right);

      if (spaces.length < 2 && !beforePunctuation) {
        continue;
      }

      // Preserve an existing non-breaking space.
      const replacement = beforePunctuation
        ? ""
        : spaces.includes("\u00A0")
          ? "\u00A0"
          : spaces.includes("\u202F")
            ? "\u202F"
            : " ";

      const original = left + spaces + right;

      // Avoid applying the same search twice.
      if (searches.some(s => s.original === original)) {
        continue;
      }

      const results = paragraph.search(original, {
        matchWildcards: false,
        matchCase: true,
        ignoreSpace: false,
        ignorePunct: false,
      });

      results.load("items/text");

      searches.push({
        original,
        left,
        right,
        spaces,
        replacement,
        results,
      });
    }

    if (searches.length === 0) continue;

    await context.sync();

    const targets = [];

    for (const search of searches) {
      for (const range of search.results.items) {
        // Verify the exact text before editing.
        if (range.text !== search.original) continue;

        const leftMatches = range.search(search.left, {
          matchWildcards: false,
          matchCase: true,
        });

        const rightMatches = range.search(search.right, {
          matchWildcards: false,
          matchCase: true,
        });

        leftMatches.load("items/text");
        rightMatches.load("items/text");

        targets.push({
          ...search,
          leftMatches,
          rightMatches,
        });
      }
    }

    await context.sync();

    const edits = [];

    for (const target of targets) {
      const left = target.leftMatches.items[0];
      const right = target.rightMatches.items.at(-1);

      if (!left || !right) continue;

      const spaceRange = left
        .getRange(Word.RangeLocation.end)
        .expandTo(
          right.getRange(Word.RangeLocation.start)
        );

      spaceRange.load("text");

      edits.push({
        range: spaceRange,
        original: target.spaces,
        replacement: target.replacement,
      });
    }

    await context.sync();

    for (const edit of edits) {
      // Never replace anything except the expected spaces.
      if (edit.range.text !== edit.original) continue;

      if (edit.replacement === "") {
        edit.range.delete();
      } else {
        edit.range.insertText(
          edit.replacement,
          Word.InsertLocation.replace
        );
      }

      count +=
        edit.original.length - edit.replacement.length;
    }

    await context.sync();
  }

  console.log("Removed spaces:", count);

  count += await removeParagraphEdgeSpaces(context);

  return count;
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

    const trailing =
      text.match(/[ \u00A0\u202F\t]+$/)?.[0] ?? "";

    if (!leading && !trailing) continue;

    const content = paragraph.getRange(
      Word.RangeLocation.content
    );

    const edits: {
      range: Word.Range;
      expected: string;
    }[] = [];

    const options = {
      matchWildcards: false,
      matchCase: true,
      ignoreSpace: false,
      ignorePunct: false,
    };

    // Find the first non-whitespace character.
    if (leading) {
      const firstChar = text.charAt(leading.length);

      const matches = paragraph.search(
        firstChar,
        options
      );

      matches.load("items/text");
      await context.sync();

      const first = matches.items.find(
        range => range.text === firstChar
      );

      if (first) {
        const range = content
          .getRange(Word.RangeLocation.start)
          .expandTo(
            first.getRange(Word.RangeLocation.start)
          );

        range.load("text");

        edits.push({
          range,
          expected: leading,
        });
      }
    }

    // Find the last non-whitespace character.
    if (trailing) {
      const lastChar = text.charAt(
        text.length - trailing.length - 1
      );

      const matches = paragraph.search(
        lastChar,
        options
      );

      matches.load("items/text");
      await context.sync();

      const exact = matches.items.filter(
        range => range.text === lastChar
      );

      const last = exact[exact.length - 1];

      if (last) {
        const range = last
          .getRange(Word.RangeLocation.end)
          .expandTo(
            content.getRange(Word.RangeLocation.end)
          );

        range.load("text");

        edits.push({
          range,
          expected: trailing,
        });
      }
    }

    if (!edits.length) continue;

    await context.sync();

    for (const edit of edits.reverse()) {
      // Delete only verified whitespace.
      if (edit.range.text !== edit.expected) {
        continue;
      }

      edit.range.delete();
      count += edit.expected.length;
    }

    await context.sync();
  }

  return count;
}

