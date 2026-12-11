
export async function standardiseIndentation(
  context: Word.RequestContext,
  indentCm: number
): Promise<number> {
  const paragraphs = context.document.body.paragraphs;

  paragraphs.load(
    "items/text," +
    "items/styleBuiltIn," +
    "items/isListItem," +
    "items/firstLineIndent," +
    "items/alignment," +
    "items/spaceBefore," +
    "items/spaceAfter"
  );

  await context.sync();

  const indentPoints = indentCm * 72 / 2.54;

  let count = 0;
  let afterHeading = true;

  for (const paragraph of paragraphs.items) {
    const text = paragraph.text.trim();
    const style = paragraph.styleBuiltIn;

    // Preserve empty paragraphs.
    if (!text) continue;

    // Preserve headings and titles.
    if (
      style.startsWith("Heading") ||
      style === "Title" ||
      style === "Subtitle"
    ) {
      afterHeading = true;
      continue;
    }

    // Preserve scene separators.
    if (/^(?:[*\s]+|[—–\-\s]+)$/.test(text)) {
      afterHeading = true;
      continue;
    }

    // Preserve lists.
    if (paragraph.isListItem) continue;

    // Only process standard body paragraphs.
    if (
      style !== "Normal" &&
      style !== "NoSpacing"
    ) {
      continue;
    }

    // Preserve centred and right-aligned text.
    if (
      paragraph.alignment !== "Left" &&
      paragraph.alignment !== "Justified"
    ) {
      continue;
    }

    // Do not indent the first paragraph of a section.
    const desiredIndent = afterHeading
      ? 0
      : indentPoints;

    afterHeading = false;

    // Check whether formatting needs to change.
    const needsUpdate =
      Math.abs(
        paragraph.firstLineIndent - desiredIndent
      ) >= 0.1 ||
      paragraph.spaceBefore !== 0 ||
      paragraph.spaceAfter !== 0;

    if (!needsUpdate) continue;

    // Apply traditional prose formatting.
    paragraph.firstLineIndent = desiredIndent;
    paragraph.spaceBefore = 0;
    paragraph.spaceAfter = 0;

    count++;
  }

  await context.sync();

  return count;
}


export async function preventIsolatedLines(
  context: Word.RequestContext
): Promise<number> {
  // Verify API compatibility.
  if (!Office.context.requirements.isSetSupported(
    "WordApi", "1.5"
  )) {
    throw new Error(
      "Kontrola osamotených riadkov nie je podporovaná."
    );
  }

  const paragraphs = context.document.body.paragraphs;

  paragraphs.load("items/text,items/style,items/styleBuiltIn");
  await context.sync();

  // Identify body-text styles used in the document.
  const styleNames = new Set<string>();

  for (const paragraph of paragraphs.items) {
    if (!paragraph.text.trim()) continue;

    if (
      paragraph.styleBuiltIn === "Normal" ||
      paragraph.styleBuiltIn === "NoSpacing"
    ) {
      styleNames.add(paragraph.style);
    }
  }

  if (styleNames.size === 0) return 0;

  const styles = context.document.getStyles();

  const targets = Array.from(styleNames).map(name => {
    const style = styles.getByName(name);
    const format = style.paragraphFormat;

    format.load("widowControl");

    return format;
  });

  await context.sync();

  let count = 0;

  for (const format of targets) {
    if (format.widowControl !== true) {
      format.widowControl = true;
      count++;
    }
  }

  await context.sync();

  return count;
}
