import { type CustomElement, createEmptyDeck, createFrame, createShape, createSlide, ExtensionRegistry } from "@ptica/core/app-api";
import { JsonValue } from "@ptica/core/schema";
import { expect, it } from "vitest";
import { writePptx } from "./export.ts";
import { PackageBuilder, REL } from "./package.ts";
import { corePropsXml } from "./templates.ts";

it("rejects case-insensitive duplicate OPC parts and builds valid root-level .rels paths", () => {
  const pkg = new PackageBuilder();
  pkg.addPart("ppt/slides/slide1.xml", "application/xml", "<a/>");
  expect(() => pkg.addPart("ppt/slides/Slide1.xml", "application/xml", "<b/>")).toThrow(/Duplicate part/);

  pkg.addPart("root.xml", "application/xml", "<r/>", [{ id: "rId1", type: REL.slide, target: "ppt/slides/slide1.xml" }]);
  const files = pkg.files();
  expect(files.has("_rels/root.xml.rels")).toBe(true);
});

it("sanitizes illegal XML 1.0 characters in core.xml title and rejects invalid created dates", () => {
  const xml = corePropsXml({ title: `Hello\u0000\u0008\uD800World\uFFFE!` });
  expect(xml).toContain("<dc:title>HelloWorld!</dc:title>");
  expect(() => corePropsXml({ created: new Date("not-a-date") })).toThrow(/Invalid created date/);
});

it("converts a custom element with the toNative of the profile's extension model in writePptx", () => {
  const extensions = new ExtensionRegistry({
    elements: [
      {
        id: "test:badge",
        version: 1,
        schema: JsonValue,
        toNative: (el) => [createShape(`${el.id}-native`, "rect", el.frame)],
      },
    ],
  });
  const custom: CustomElement = {
    type: "custom",
    id: "badge-1",
    name: "Badge",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000000, 1000000),
    extension: "test:badge",
    dataVersion: 1,
    data: { text: "ok" },
    references: { assets: {}, elements: {} },
  };
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1", [custom]));
  const result = writePptx(deck, {}, { extensions });
  expect(result.data.length).toBeGreaterThan(0);
});
