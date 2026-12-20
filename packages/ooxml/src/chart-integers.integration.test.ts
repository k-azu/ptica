// The point counts and indexes of a chart cache are xsd:unsignedInt. Import reads a value that is not an integer, such
// as "2e0" or "0x1", as it reads any other invalid count or index, instead of as the number JavaScript makes of it.
import { type ChartElement, createChart } from "@ptica/extension-chart";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptxParts, importPptx } from "../../../tests/fixtures/office-sdk.ts";

async function categories(change: (xml: string) => string): Promise<string[] | undefined> {
  const deck = createEmptyDeck();
  const chart = createChart("chart", createFrame(0, 0, 4000000, 3000000), {
    kind: "bar",
    title: "Title",
    categories: ["A", "B"],
    series: [{ name: "Series", values: [1, 2], color: { kind: "theme", value: "accent1" } }],
  } as ChartElement["data"]);
  deck.slides.push(createSlide("s", [chart]));
  const parts = Object.fromEntries((await exportPptxParts(deck)).data) as Record<string, string | Uint8Array>;
  const xml = parts["ppt/charts/chart1.xml"] as string;
  const cache = xml.match(/<c:cat>.*?<\/c:cat>/)![0];
  parts["ppt/charts/chart1.xml"] = xml.replace(cache, change(cache));
  const bytes = zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v])));
  const imported = importPptx(bytes).deck.slides[0]!.elements[0] as ChartElement;
  return imported.data.categories;
}

it("reads the category names of a chart cache", async () => {
  expect(await categories((xml) => xml)).toEqual(["A", "B"]);
});

it.each([
  ["a point count in exponent notation", (xml: string) => xml.replace('<c:ptCount val="2"/>', '<c:ptCount val="2e0"/>'), ["1", "2"]],
  ["a point index in hexadecimal", (xml: string) => xml.replace('<c:pt idx="1">', '<c:pt idx="0x1">'), ["A", "2"]],
  ["an empty point index", (xml: string) => xml.replace('<c:pt idx="0">', '<c:pt idx="">'), ["1", "B"]],
])("ignores %s, as it ignores any other invalid one", async (_, change, expected) => {
  expect(await categories(change)).toEqual(expected);
});
