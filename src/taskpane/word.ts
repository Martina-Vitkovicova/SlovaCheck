
import { NBSP_RULES } from "./nbspRules";
import { insertThousandsSpaces, removeRedundantSpaces } from "./spaceRules";
import { fixQuotationMarks } from "./quoteRules";

import {
  standardiseIndentation,
  preventIsolatedLines,
} from "./paragraphRules";

import {
  insertSoftHyphens,
  protectParagraphEndings,
  removeSoftHyphens,
} from "./hyphenationRules";


// UI elements

function getCheckbox(id: string): HTMLInputElement {
  return document.getElementById(id) as HTMLInputElement;
}

function getSelect(id: string): HTMLSelectElement {
  return document.getElementById(id) as HTMLSelectElement;
}

function getRunButton(): HTMLButtonElement {
  return document.getElementById("run") as HTMLButtonElement;
}

function getSettings(): HTMLFieldSetElement {
  return document.getElementById("settings") as HTMLFieldSetElement;
}


// Application state

let isRunning = false;

const actionIds = [
  "nbsp-enabled",
  "remove-spaces",
  "fix-quotes",
  "fix-indent",
  "fix-widows",
  "fix-hyphenation",
];


// Initialisation

Office.onReady((info) => {
  if (info.host !== Office.HostType.Word) {
    return;
  }

  document.getElementById("sideload-msg")!.hidden = true;
  document.getElementById("app-body")!.hidden = false;

  setupExpandableOptions(
    "nbsp-enabled",
    "nbsp-toggle",
    "nbsp-options"
  );

  setupExpandableOptions(
    "fix-indent",
    "indent-toggle",
    "indent-options"
  );

  setupExpandableOptions(
    "fix-hyphenation",
    "hyphen-toggle",
    "hyphen-options"
  );

  for (const id of actionIds) {
    getCheckbox(id).addEventListener(
      "change",
      updateRunButton
    );
  }

  getRunButton().addEventListener("click", runWord);

  updateRunButton();
});


// Expandable settings

function setupExpandableOptions(
  checkboxId: string,
  toggleId: string,
  optionsId: string
): void {
  const checkbox = getCheckbox(checkboxId);

  const toggle = document.getElementById(
    toggleId
  ) as HTMLButtonElement;

  const options = document.getElementById(
    optionsId
  ) as HTMLElement;

  function setExpanded(expanded: boolean): void {
    options.hidden = !expanded;

    toggle.setAttribute(
      "aria-expanded",
      String(expanded)
    );
  }

  // Always start collapsed.
  setExpanded(false);

  toggle.hidden = !checkbox.checked;

  checkbox.addEventListener("change", () => {
    toggle.hidden = !checkbox.checked;
    setExpanded(false);
  });

  toggle.addEventListener("click", () => {
    if (!checkbox.checked || isRunning) return;

    setExpanded(options.hidden);
  });
}


// Run button state

function updateRunButton(): void {
  const hasSelection = actionIds.some(
    id => getCheckbox(id).checked
  );

  getRunButton().disabled =
    isRunning || !hasSelection;
}


// Status messages

type StatusKind = "busy" | "success" | "error";

function showStatus(
  message: string,
  kind: StatusKind
): void {
  const status = document.getElementById("status");

  if (!status) return;

  status.textContent = message;
  status.dataset.kind = kind;
  status.hidden = false;
}


// Non-breaking spaces

async function insertNonBreakingSpaces(
  context: Word.RequestContext,
  maxLength: number
): Promise<number> {
  const body = context.document.body;

  const enabledRules = NBSP_RULES.filter(rule => {
    switch (rule.checkboxId) {
      case "nbsp-one":
        return maxLength >= 1;

      case "nbsp-two":
        return maxLength >= 2;

      case "nbsp-three":
        return maxLength >= 3;

      case "nbsp-ordinals":
      case "nbsp-initials":
        return false;

      default:
        return true;
    }
  });

  let totalCount = 0;

  for (const rule of enabledRules) {
    const matches = rule.patterns.map(pattern => {
      const results = body.search(pattern, {
        matchWildcards: true,
      });

      results.load("items/text");

      return results;
    });

    await context.sync();

    const spaceResults = matches
      .flatMap(results => results.items)
      .map(range => {
        const spaces = range.search(" ", {
          matchWildcards: false,
        });

        spaces.load("items/text");

        return spaces;
      });

    await context.sync();

    let ruleCount = 0;

    for (const spaces of spaceResults) {
      const targets =
        rule.checkboxId === "nbsp-dashes"
          ? spaces.items.slice(0, 1)
          : spaces.items;

      for (const space of targets) {
        if (space.text !== " ") continue;

        space.insertText(
          "\u00A0",
          Word.InsertLocation.replace
        );

        ruleCount++;
      }
    }

    await context.sync();

    totalCount += ruleCount;

    console.log(
      `${rule.checkboxId}: ${ruleCount}`
    );
  }

  return totalCount + await insertThousandsSpaces(context);
}


// Main processing function

export async function runWord(): Promise<void> {
  if (isRunning) return;

  const nbspEnabled =
    getCheckbox("nbsp-enabled").checked;

  const removeSpacesEnabled =
    getCheckbox("remove-spaces").checked;

  const fixQuotesEnabled =
    getCheckbox("fix-quotes").checked;

  const fixIndentEnabled =
    getCheckbox("fix-indent").checked;

  const fixWidowsEnabled =
    getCheckbox("fix-widows").checked;

  const fixHyphenationEnabled =
    getCheckbox("fix-hyphenation").checked;

  const maxLength = Number(
    getSelect("nbsp-length").value
  );

  const indentSize = Number(
    getSelect("indent-size").value
  );

  const hyphenMode =
    getSelect("hyphen-mode").value;

  const results: string[] = [];
  let hyphenationTiming = "";
  const started = performance.now();

  isRunning = true;

  getSettings().disabled = true;
  getRunButton().textContent = "Upravujem…";

  updateRunButton();

  showStatus("Spracúvam dokument…", "busy");

  try {
    await Word.run(async (context) => {

      // 1. Quotation marks.
      if (fixQuotesEnabled) {
        showStatus(
          "Opravujem úvodzovky…",
          "busy"
        );

        const count =
          await fixQuotationMarks(context);

        results.push(
          `Opravené úvodzovky: ${count}`
        );
      }

      // 2. Redundant spaces.
      if (removeSpacesEnabled) {
        showStatus(
          "Odstraňujem zbytočné medzery…",
          "busy"
        );

        const count =
          await removeRedundantSpaces(context);

        results.push(
          `Odstránené medzery: ${count}`
        );
      }

      // 3. Paragraph formatting.
      if (fixIndentEnabled) {
        showStatus(
          "Upravujem odseky…",
          "busy"
        );

        const count =
          await standardiseIndentation(
            context,
            indentSize
          );

        results.push(
          `Upravené odseky: ${count}`
        );
      }

      // 4. Widow and orphan control.
      if (fixWidowsEnabled) {
        showStatus(
          "Nastavujem kontrolu osamotených riadkov…",
          "busy"
        );

        await preventIsolatedLines(context);

        results.push(
          "Kontrola osamotených riadkov: vykonaná"
        );
      }

      // 5. Hyphenation.
      if (fixHyphenationEnabled) {
        const recordTiming = (summary: string) => { hyphenationTiming = summary; };
        if (hyphenMode === "remove") {
          showStatus(
            "Odstraňujem delenie slov…",
            "busy"
          );

          const count =
            await removeSoftHyphens(context, recordTiming);

          results.push(
            `Odstránené miesta delenia slov: ${count}`
          );

        } else {
          showStatus(
            "Upravujem delenie slov…",
            "busy"
          );

          const count =
            await insertSoftHyphens(context, recordTiming, fixWidowsEnabled);

          results.push(
            `Pridané miesta delenia slov: ${count}`
          );
        }
      }
      if (fixWidowsEnabled && (!fixHyphenationEnabled || hyphenMode === "remove")) {
        const count = await protectParagraphEndings(context);
        results.push(`Úpravy krátkych koncov odsekov: ${count}`);
      }

      // Apply spaces to the final Word ranges after all OOXML replacements.
      if (nbspEnabled) {
        showStatus("Pridávam pevné medzery…", "busy");
        const count = await insertNonBreakingSpaces(context, maxLength);
        results.push(`Pridané pevné medzery: ${count}`);
      }
    });

    if (hyphenationTiming) {
      results.push(hyphenationTiming, `Celkový čas úprav: ${((performance.now() - started) / 1000).toFixed(2)} s.`);
    }

    showStatus(
      ["Vykonané úpravy:", ...results].join("\n"),
      "success"
    );

  } catch (error) {
    console.error(error);

    if (error instanceof OfficeExtension.Error) {
      console.error(
        "Debug info:",
        JSON.stringify(error.debugInfo, null, 2)
      );
    }

    const message =
      error instanceof Error
        ? error.message
        : String(error);

    const completed = results.length
      ? "\n\nDokončené kroky:\n" + results.join("\n")
      : "";

    showStatus(
      `Úpravy sa nepodarilo dokončiť.\n${message}${completed}`,
      "error"
    );

  } finally {
    isRunning = false;

    getSettings().disabled = false;
    getRunButton().textContent = "Upraviť dokument";

    updateRunButton();
  }
}
