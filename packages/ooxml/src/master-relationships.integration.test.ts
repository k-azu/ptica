import { posix } from "node:path";
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { XMLParser } from "fast-xml-parser";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx } from "../../../tests/fixtures/office-sdk.ts";
import { masterDeck } from "../examples/master-deck.ts";
import { REL } from "./package.ts";

const parser = new XMLParser({ ignoreAttributes: false, attributeNamePrefix: "", isArray: (name) => name === "Relationship" });
type Rel = { Id: string; Type: string; Target: string; TargetMode?: string };

it.each(
  ["既定", "独自", "混在"].flatMap((kind) =>
    [false, true].flatMap((explicitTheme) => [false, true].map((notes) => ({ kind, explicitTheme, notes }))),
  ),
)("$kind / 独自配色=$explicitTheme / ノート=$notes のマスター参照が独立している", async ({ kind, explicitTheme, notes }) => {
  const deck = structuredClone(kind === "既定" ? createEmptyDeck() : masterDeck());
  if (kind !== "独自") deck.slides.push(createSlide("plain"));
  if (explicitTheme) for (const master of deck.masters ?? []) master.theme = structuredClone(deck.theme);
  if (notes) for (const [i, slide] of deck.slides.entries()) slide.notes = `説明 ${i + 1} & <確認>\n日本語 😀`;
  const parts = (await exportPptxParts(deck)).data;
  const rels = (source: string): Rel[] =>
    parser.parse(parts.get(posix.join(posix.dirname(source), "_rels", `${posix.basename(source)}.rels`))!).Relationships.Relationship;
  const target = (source: string, rel: Rel) => posix.normalize(posix.join(posix.dirname(source), rel.Target));
  const related = (source: string, type: string) =>
    rels(source)
      .filter((rel) => rel.Type === type)
      .map((rel) => target(source, rel));

  // XSDだけでは参照先の共有を検出できないため、パッケージの関係も確認する。
  for (const [path, xml] of parts) {
    if (!path.endsWith(".rels")) continue;
    const entries: Rel[] = parser.parse(xml).Relationships.Relationship;
    expect(new Set(entries.map((rel) => rel.Id)).size).toBe(entries.length);
    const dir = posix.dirname(posix.dirname(path));
    for (const rel of entries)
      if (rel.TargetMode !== "External") expect(parts.has(posix.normalize(posix.join(dir, rel.Target)))).toBe(true);
  }
  const presentation = "ppt/presentation.xml";
  const slideMasters = related(presentation, REL.slideMaster);
  const notesMasters = related(presentation, REL.notesMaster);
  expect(slideMasters).toHaveLength((deck.masters?.length ?? 0) + (kind === "独自" ? 0 : 1));
  expect(notesMasters).toHaveLength(notes ? 1 : 0);
  const themes = [...slideMasters, ...notesMasters].map((master) => {
    const targets = related(master, REL.theme);
    expect(targets).toHaveLength(1);
    return targets[0]!;
  });
  expect(new Set(themes).size).toBe(themes.length);
  for (const master of slideMasters) expect(parts.get(master)).toContain("<p:sldMaster ");
  for (const master of notesMasters) expect(parts.get(master)).toContain("<p:notesMaster ");
  const xml = parser.parse(parts.get(presentation)!)["p:presentation"];
  const notesId = xml["p:notesMasterIdLst"]?.["p:notesMasterId"]?.["r:id"];
  expect(notesId).toBe(rels(presentation).find((rel) => rel.Type === REL.notesMaster)?.Id);
  for (const [i, slide] of related(presentation, REL.slide).entries()) {
    const noteParts = related(slide, REL.notesSlide);
    expect(noteParts).toHaveLength(notes ? 1 : 0);
    for (const note of noteParts) {
      expect(related(note, REL.notesMaster)).toEqual(notesMasters);
      expect(related(note, REL.slide)).toEqual([slide]);
      expect(parts.get(note)).toContain(`説明 ${i + 1} &amp; &lt;確認&gt;`);
      expect(parts.get(note)).toContain("日本語 😀");
    }
  }
  const exported = await exportPptx(deck);
  expect(exported.data).toEqual((await exportPptx(deck)).data);
});

it("links layouts to masters case-insensitively when OPC relationship targets differ only in case", async () => {
  const exported = (await exportPptx(masterDeck())).data;
  const files = unzipSync(exported);
  const layoutRel = "ppt/slideLayouts/_rels/slideLayout1.xml.rels";
  files[layoutRel] = strToU8(strFromU8(files[layoutRel]!).replace("slideMaster1.xml", "SlideMaster1.xml"));
  const imported = importPptx(zipSync(files));
  expect(imported.deck.masters).toHaveLength(masterDeck().masters!.length);
  expect(imported.deck.masterLayouts).toHaveLength(masterDeck().masterLayouts!.length);
  expect(imported.deck.slides[0]!.masterLayoutId).toBeDefined();
  expect(imported.diagnostics.some((d) => d.code === "missing-master")).toBe(false);
});
