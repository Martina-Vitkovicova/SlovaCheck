export interface NbspRule {
  checkboxId: string;
  patterns: string[];
}

// Generate explicit uppercase and lowercase alternatives.
function casePattern(word: string): string {
  return word
    .split("")
    .map(char =>
      char.toLowerCase() === char.toUpperCase()
        ? char
        : `[${char.toLowerCase()}${char.toUpperCase()}]`
    )
    .join("");
}

const PREPOSITIONS = {
  one: ["a", "i", "k", "o", "s", "u", "v", "z"],
  two: ["do", "ku", "na", "od", "po", "so", "vo", "za", "zo"],
  three: ["bez", "cez", "nad", "pod", "pre", "pri"],
};

const UNITS = [
  "mm", "cm", "dm", "m", "km",
  "mg", "g", "kg", "t",
  "ml", "cl", "dl", "l",
  "ms", "s", "min", "h",
  "ha", "W", "kW", "MW",
  "V", "mV", "A", "mA",
  "Hz", "kHz", "MHz", "GHz",
  "Pa", "kPa", "MPa", "bar",
  "J", "kJ", "kWh",
  "B", "kB", "MB", "GB", "TB",
  "EUR", "USD", "CZK", "CHF", "GBP",
];

const MONTHS = [
  "januára", "februára", "marca", "apríla",
  "mája", "júna", "júla", "augusta",
  "septembra", "októbra", "novembra", "decembra",
];

const TITLES = [
  "Bc.", "Mgr.", "Ing.", "MUDr.", "MDDr.",
  "MVDr.", "JUDr.", "PhDr.", "RNDr.",
  "PaedDr.", "PharmDr.", "ThDr.",
  "doc.", "prof.", "Dr.",
];

const POST_TITLES = [
  "PhD.", "CSc.", "DrSc.", "MBA", "DiS.",
];

const ABBREVIATIONS = [
  "t. j.",
  "t. č.",
  "a. s.",
  "s. r. o.",
  "n. l.",
  "p. n. l.",
  "v. r.",
  "o. i.",
];

export const NBSP_RULES: NbspRule[] = [
  {
    checkboxId: "nbsp-one",
    patterns: PREPOSITIONS.one.map(
      word => `<${casePattern(word)}> `
    ),
  },
  {
    checkboxId: "nbsp-two",
    patterns: PREPOSITIONS.two.map(
      word => `<${casePattern(word)}> `
    ),
  },
  {
    checkboxId: "nbsp-three",
    patterns: PREPOSITIONS.three.map(
      word => `<${casePattern(word)}> `
    ),
  },
  {
    checkboxId: "nbsp-units",
    patterns: [
      ...UNITS.map(unit => `[0-9] ${unit}>`),
      "[0-9] %",
      "[0-9] ‰",
      "[0-9] €",
      "[0-9] $",
      "[0-9] £",
      "[0-9] °C",
      "[0-9] °F",
      "[0-9] m²",
      "[0-9] m³",
      "[0-9] cm²",
      "[0-9] cm³",
      "[0-9] km²",
      "[0-9] hod.",
    ],
  },
  {
    checkboxId: "nbsp-thousands",
    patterns: [
      "[0-9] [0-9][0-9][0-9]>",
    ],
  },
  {
    checkboxId: "nbsp-dates",
    patterns: [
      "[0-9]. [0-9]{1,2}.",
      "[0-9]. [0-9]{4}>",
      ...MONTHS.map(
        month => `[0-9]. ${casePattern(month)}>`
      ),
    ],
  },
  {
    checkboxId: "nbsp-ordinals",
    patterns: [
      "[0-9]. [a-záäčďéíĺľňóôŕšťúýž]",
    ],
  },
  {
    checkboxId: "nbsp-titles",
    patterns: [
      ...TITLES.map(title => `<${title} `),
      ...POST_TITLES.map(title => `, ${title}`),
    ],
  },
  {
    checkboxId: "nbsp-initials",
    patterns: [
      "<[A-ZÁÄČĎÉÍĹĽŇÓÔŔŠŤÚÝŽ]. [A-ZÁÄČĎÉÍĹĽŇÓÔŔŠŤÚÝŽ]",
    ],
  },
  {
    checkboxId: "nbsp-abbreviations",
    patterns: [
      ...ABBREVIATIONS.map(casePattern),
      "<č. [0-9]",
      "<str. [0-9]",
      "<obr. [0-9]",
      "<ods. [0-9]",
      "<kap. [0-9]",
      "§ [0-9]",
    ],
  },
  {
    checkboxId: "nbsp-dashes",
    patterns: [
      " – ",
      " — ",
    ],
  },
];
