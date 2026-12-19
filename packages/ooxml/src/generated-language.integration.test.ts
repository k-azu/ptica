// Export writes text without a style of its own, such as chart text, speaker notes and empty placeholders, in the language of the document.
import { type ChartElement, createChart } from "@ptica/extension-chart";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  createTextStyle,
  type Deck,
} from "@ptica/extension-office/model";
import { describe, expect, it } from "vitest";
import { exportPptxParts } from "../../../tests/fixtures/office-sdk.ts";
import { documentLanguage } from "./language.ts";

const chart = () =>
  createChart("chart", createFrame(0, 0, 4000000, 3000000), {
    kind: "bar",
    title: "Sales",
    categories: ["A", "B"],
    series: [{ name: "2026", values: [1, 2], color: { kind: "theme", value: "accent1" } }],
    valueAxis: { title: "Units" },
    dataLabels: { value: true, category: false, percent: false },
  } as ChartElement["data"]);
const text = (id: string, role: "title" | "subtitle" | "body", lang: string, endLang = lang) =>
  createTextBox(
    id,
    createFrame(0, 0, 4000000, 1000000),
    createTextBody([createParagraph([createTextRun("Text", { lang })], { endStyle: createTextStyle({ lang: endLang }) })]),
    { role },
  );
/** Two slides with different generated layouts, so that the master gets placeholders too, a chart and speaker notes. */
function deck(lang?: string, endLang?: string): Deck {
  const deck = createEmptyDeck();
  const texts = (...items: Parameters<typeof text>[]) => (lang ? items.map((item) => text(...item)) : []);
  deck.slides.push(
    {
      ...createSlide("cover", texts(["title", "title", lang!, endLang], ["subtitle", "subtitle", lang!, endLang])),
      notes: "Speaker notes",
    },
    createSlide("content", [...texts(["heading", "title", lang!, endLang], ["body", "body", lang!, endLang]), chart()]),
  );
  return deck;
}
/** Every language written into the package: lang attributes and the chart's c:lang. */
async function languages(deck: Deck) {
  const found = new Map<string, Set<string>>();
  for (const [path, data] of (await exportPptxParts(deck)).data) {
    if (typeof data !== "string") continue;
    for (const [, lang] of data.matchAll(/(?:\blang="|<c:lang val=")([^"]*)"/g)) {
      if (!found.has(path)) found.set(path, new Set());
      found.get(path)!.add(lang!);
    }
  }
  return found;
}
const generated = (found: Map<string, Set<string>>) =>
  Object.fromEntries(
    [...found]
      .filter(([path]) => /charts\/|notesSlides\/|slideMasters\/|slideLayouts\//.test(path))
      .map(([path, langs]) => [path, [...langs]]),
  );

describe("the language of generated text", () => {
  it("is the language of an en-US deck in the chart, notes, master and layout placeholders", async () => {
    const found = generated(await languages(deck("en-US")));
    expect(Object.keys(found)).toEqual(
      expect.arrayContaining([
        "ppt/charts/chart1.xml",
        "ppt/notesSlides/notesSlide1.xml",
        "ppt/slideMasters/slideMaster1.xml",
        // Layout 1 is the blank layout, which has no placeholders.
        "ppt/slideLayouts/slideLayout2.xml",
        "ppt/slideLayouts/slideLayout3.xml",
      ]),
    );
    for (const langs of Object.values(found)) expect(langs).toEqual(["en-US"]);
  });

  it("is ja-JP for a deck without text", async () => {
    const found = generated(await languages(deck()));
    expect(Object.keys(found)).toEqual(expect.arrayContaining(["ppt/charts/chart1.xml", "ppt/notesSlides/notesSlide1.xml"]));
    for (const langs of Object.values(found)) expect(langs).toEqual(["ja-JP"]);
  });

  it("is the language of the runs when each paragraph keeps the default ja-JP end style", async () => {
    for (const langs of Object.values(generated(await languages(deck("en-US", "ja-JP"))))) expect(langs).toEqual(["en-US"]);
  });
});

describe("documentLanguage", () => {
  const body = (...langs: string[]) => createTextBody(langs.map((lang) => createParagraph([], { endStyle: createTextStyle({ lang }) })));
  const surface = (id: string, ...langs: string[]) =>
    createSlide(id, [createTextBox(`${id}-text`, createFrame(0, 0, 1, 1), body(...langs))]);

  it("takes the language of most text styles across slides, masters and layouts", () => {
    const deck = { slides: [surface("s", "en-US")], masters: [{ ...surface("m", "fr-FR"), name: "Master" }], masterLayouts: [] };
    expect(documentLanguage(deck as unknown as Deck)).toBe("en-US");
    deck.masterLayouts = [{ ...surface("l", "fr-FR"), name: "Layout", masterId: "m" }] as never;
    expect(documentLanguage(deck as unknown as Deck)).toBe("fr-FR");
  });

  it("breaks a tie with the language found first, counting slides before masters and layouts", () => {
    expect(documentLanguage({ slides: [surface("a", "en-US", "ja-JP")] })).toBe("en-US");
    expect(documentLanguage({ slides: [surface("a", "ja-JP", "en-US")] })).toBe("ja-JP");
    expect(documentLanguage({ slides: [surface("a", "de-DE")], masters: [{ ...surface("m", "en-US"), name: "Master" }] as never })).toBe(
      "de-DE",
    );
  });

  it("is ja-JP without text", () => {
    expect(documentLanguage({ slides: [createSlide("empty", [])] })).toBe("ja-JP");
  });
});
