// Names in a PPTX are data. An element or attribute named like a property of every object, such as constructor, must
// import as any other unknown name does. Each test compares such names with an unknown name in the same place.
import { createChart, isChartElement } from "@ptica/extension-chart";
import { createEmptyDeck, createFrame, createShape, createSlide } from "@ptica/extension-office/model";
import { strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptxParts, importPptx } from "../../../../tests/fixtures/office-sdk.ts";

const NAMES = ["constructor", "toString", "__proto__"];
const CONTROL = "unknownName";

async function importEdited(deck: ReturnType<typeof createEmptyDeck>, part: RegExp, edit: (xml: string) => string) {
  const parts = Object.fromEntries((await exportPptxParts(deck)).data);
  const name = Object.keys(parts).find((path) => part.test(path))!;
  const xml = String(parts[name]);
  parts[name] = edit(xml);
  expect(parts[name]).not.toBe(xml);
  const result = importPptx(
    zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v]))),
  );
  return {
    element: result.deck.slides[0]!.elements[0]!,
    notes: result.deck.slides[0]!.notes,
    codes: result.diagnostics.map((d) => d.code),
  };
}

it("imports a chart whose plot area holds an unknown element named like an object property", async () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createChart("chart", createFrame(0, 0, 4000000, 3000000), {
        kind: "bar",
        title: "Sales",
        categories: ["A", "B"],
        series: [{ name: "East", values: [1, 2], color: { kind: "theme", value: "accent1" } }],
      }),
    ]),
  );
  const chart = /^ppt\/charts\/chart\d+\.xml$/;
  const before = (name: string) => importEdited(deck, chart, (xml) => xml.replace("<c:barChart>", `<c:${name}/><c:barChart>`));
  const after = (name: string) => importEdited(deck, chart, (xml) => xml.replace("</c:barChart>", `</c:barChart><c:${name}/>`));
  const control = { before: await before(CONTROL), after: await after(CONTROL) };
  expect(isChartElement(control.before.element) && control.before.element.data.kind).toBe("bar");
  for (const name of NAMES) {
    expect(await before(name), name).toEqual(control.before);
    expect(await after(name), name).toEqual(control.after);
  }
});

it("imports speaker notes whose run properties hold an unknown attribute named like an object property", async () => {
  const deck = createEmptyDeck();
  deck.slides.push({ ...createSlide("s", [createShape("box", "rect", createFrame(0, 0, 2000000, 1000000))]), notes: "hello" });
  const notes = /^ppt\/notesSlides\/notesSlide\d+\.xml$/;
  const edited = (name: string) =>
    importEdited(deck, notes, (xml) =>
      xml.replace(/<a:r><a:rPr\b/, `<a:r><a:rPr ${name}="1"`).replace(/<a:r>(?!<a:rPr)/, `<a:r><a:rPr ${name}="1"/>`),
    );
  const control = await edited(CONTROL);
  expect(control).toMatchObject({ notes: "hello", codes: ["unsupported-notes-formatting"] });
  for (const name of NAMES) expect(await edited(name), name).toEqual(control);
});
