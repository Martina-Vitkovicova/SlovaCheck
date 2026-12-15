const wordApi = {
  RangeLocation: { start: "Start", end: "End", content: "Content", whole: "Whole" },
  InsertLocation: { replace: "Replace" },
};

function createMockWordContext(initialText) {
  let text = initialText;
  const pendingEdits = [];

  function range(start, end) {
    return {
      start,
      end,
      get text() { return text.slice(start, end); },
      load() {},
      search(needle) {
        const items = [];
        let index = text.indexOf(needle, start);
        while (index !== -1 && index + needle.length <= end) {
          items.push(range(index, index + needle.length));
          index = text.indexOf(needle, index + needle.length);
        }
        return { items, load() {} };
      },
      getRange(location) {
        if (location === "Content") return this;
        const offset = location === "Start" ? start : end;
        return range(offset, offset);
      },
      expandTo(other) { return range(start, other.end); },
      insertText(replacement) { pendingEdits.push({ start, end, replacement }); },
      delete() { this.insertText(""); },
    };
  }

  const paragraph = {
    get text() { return text; },
    search(needle) { return range(0, text.length).search(needle); },
    getRange() { return range(0, text.length); },
  };

  return {
    document: { body: { paragraphs: { items: [paragraph], load() {} } } },
    get text() { return text; },
    async sync() {
      // Apply queued edits at their original offsets.
      for (const edit of pendingEdits.sort((a, b) => b.start - a.start)) {
        text = text.slice(0, edit.start) + edit.replacement + text.slice(edit.end);
      }
      pendingEdits.length = 0;
    },
  };
}

module.exports = { createMockWordContext, wordApi };
