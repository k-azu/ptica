import { unzipSync } from "fflate";
import { expect, it } from "vitest";
import { importPptx } from "../fixtures/office-sdk.ts";
import { verifyPublishedImport, verifyRoundTrip } from "./conversion-check.ts";
import { generateFixture, manifest, verifyBytes } from "./fixtures.ts";
import { generate } from "./generate.ts";

for (const fixture of (await manifest()).filter((input) => input.functional)) {
  it(`preserves the pinned ${fixture.id} content through edit and re-export`, async () => {
    const bytes = await generateFixture(fixture.source);
    verifyBytes(fixture, bytes);
    await verifyRoundTrip(fixture, bytes);
  });
}

it("detects lost cell paragraphs even when the slide's text shape survives", async () => {
  const bytes = await generate({ slides: 1, media: "shared", table: true, compact: true });
  const result = importPptx(bytes);
  const slide = result.deck.slides[0]!;
  slide.elements = slide.elements.filter((element) => element.type !== "table");
  expect(() => verifyPublishedImport("missing-table", 1, bytes, result)).toThrow("missing source paragraph on slide 1");
});

for (const media of ["shared", "unique"] as const) {
  for (const table of [false, true]) {
    it(`keeps each slide's image and cell text with ${media} media, table=${table}`, async () => {
      // Two slides distinguish reuse from swapping or collapsing independent images.
      const bytes = await generate({ slides: 2, media, table, compact: true });
      const files = unzipSync(bytes, { filter: (f) => f.name.startsWith("ppt/media/") });
      const result = importPptx(bytes);
      const parts = media === "shared" ? 1 : 2;
      await verifyRoundTrip(
        {
          id: `${media}-table-${table}`,
          expected: { slides: 2, pictures: 2, shapes: 2, tables: table ? 2 : 0, cells: table ? 8 : 0 },
          media: { parts, bytes: Object.values(files).reduce((n, file) => n + file.length, 0), logicalPixels: 4 * parts },
        },
        bytes,
      );
      for (const [index, slide] of result.deck.slides.entries()) {
        const image = slide.elements.find((e) => e.type === "image")!;
        expect(result.images[image.assetId]).toEqual(files[`ppt/media/image${media === "shared" ? 1 : index + 1}.png`]);
        const cells = slide.elements.find((e) => e.type === "table")?.cells ?? [];
        expect(cells.map((c) => [c.row, c.column, c.text.paragraphs[0]!.inlines[0]])).toMatchObject(
          table
            ? [
                [0, 0, { text: "1,1" }],
                [0, 1, { text: "1,2" }],
                [1, 0, { text: "2,1" }],
                [1, 1, { text: "2,2" }],
              ]
            : [],
        );
      }
    });
  }
}
