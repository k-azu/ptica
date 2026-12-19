import { type CustomElement, createDeck, createFrame, createSlide, type Deck } from "@ptica/extension-office/model";
import { createVegaLite, sampleVegaLiteSpec, VEGA_LITE_ID } from "@ptica/extension-vega-lite";
import { vegaLiteRenderExtension } from "@ptica/extension-vega-lite/renderer";
import { CustomRendererRegistry } from "@ptica/renderer";
import { prepareCustomAssets } from "@ptica/renderer/adapter";
import { StaticImageCache } from "@ptica/renderer/engine";

/**
 * Edits a document step by step, and after each step exports with a cache filled ahead and without one. Returns, for
 * each step and chart, whether the two images are the same and whether the step changed the image.
 */
export async function run() {
  const base = vegaLiteRenderExtension.renderers.get(VEGA_LITE_ID)!;
  let draws = 0;
  const customRenderers = new CustomRendererRegistry([
    {
      ...base,
      static: {
        ...base.static!,
        render: (element, context) => {
          draws++;
          return base.static!.render(element, context);
        },
      },
    },
  ]);
  const options = { document, customRenderers };
  const chart = (id: string) => createVegaLite(id, createFrame(400000, 400000, 4000000, 2500000), structuredClone(sampleVegaLiteSpec));
  const start = createDeck();
  const dark = structuredClone(start.masters![0]!);
  dark.id = "dark";
  dark.elements = [];
  dark.theme = structuredClone({ ...start.theme, colors: { ...start.theme.colors, accent1: "1F3864" } });
  start.masters!.push(dark);
  start.masterLayouts!.push({ ...structuredClone(start.masterLayouts![0]!), id: "dark-layout", masterId: "dark", elements: [] });
  start.slides.push(createSlide("plain", [chart("a")]), { ...createSlide("themed", [chart("b")]), masterLayoutId: "dark-layout" });
  const edit = (deck: Deck, change: (next: Deck, find: (id: string) => CustomElement) => void) => {
    const next = structuredClone(deck);
    const find = (id: string) => next.slides.flatMap((slide) => slide.elements).find((element) => element.id === id) as CustomElement;
    change(next, find);
    return next;
  };
  const steps: [string, Deck][] = [["start", start]];
  const add = (name: string, change: Parameters<typeof edit>[1]) => steps.push([name, edit(steps.at(-1)![1], change)]);
  add("data", (_, find) => {
    (find("a").data as { spec: { data: { values: { value: number }[] } } }).spec.data.values[0]!.value = 5;
  });
  add("size", (_, find) => {
    find("a").frame.cx = 3000000;
  });
  add("document theme", (next) => {
    next.theme = { ...next.theme, colors: { ...next.theme.colors, accent1: "C00000" } };
  });
  add("master theme", (next) => {
    next.masters!.find((master) => master.id === "dark")!.theme!.fonts.minor.latin = "Courier New";
  });
  add("move to master", (next) => {
    next.slides.find((slide) => slide.id === "plain")!.masterLayoutId = "dark-layout";
  });
  steps.push(["undo all", structuredClone(start)]);

  const cache = new StaticImageCache();
  const imageOf = (prepared: Awaited<ReturnType<typeof prepareCustomAssets>>, id: string) => {
    const element = prepared.deck.slides.flatMap((slide) => slide.elements).find((entry) => entry.id === id);
    if (element?.type !== "image") throw new Error(`The chart is not an image: ${id}`);
    return Array.from(prepared.images[element.assetId]!).join(",");
  };
  const report = [];
  let previous: Record<string, string> | undefined;
  for (const [name, deck] of steps) {
    await cache.fill(deck, options);
    const before = draws;
    const cached = await cache.draw(deck, {}, options);
    const cachedDraws = draws - before;
    const fresh = await prepareCustomAssets(deck, {}, options);
    const images: Record<string, string> = {};
    const charts = ["a", "b"].map((id) => {
      images[id] = imageOf(fresh, id);
      return { id, same: imageOf(cached, id) === images[id], changed: previous ? previous[id] !== images[id] : undefined };
    });
    report.push({ name, cachedDraws, charts });
    previous = images;
  }
  return report;
}
