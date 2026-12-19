import {
  type CustomElement,
  createDeck,
  createFrame,
  createSlide,
  Editor,
  type JsonValue,
  locateElement,
} from "@ptica/extension-office/app-api";
import type { CustomRenderContext } from "@ptica/renderer";
import { Window } from "happy-dom";
import Value from "typebox/value";
import { View } from "vega";
import { afterEach, describe, expect, it, vi } from "vitest";
import { createVegaLite, createVegaLiteExtensions, VEGA_LITE_ID, VegaLiteData } from "./index.ts";
import { svgSize } from "./layout.ts";
import { vegaLiteRenderExtension } from "./renderer.ts";

const PT = 12700,
  PX = 9525;
const vegaLiteRenderer = vegaLiteRenderExtension.renderers.get(VEGA_LITE_ID)!;
/** The specification of a chart, to change it in place. */
function specOf(element: CustomElement) {
  if (!Value.Check(VegaLiteData, element.data)) throw new Error("Not the data of a Vega-Lite chart.");
  return element.data.spec;
}
const heatmap = {
  data: { values: Array.from({ length: 30 }, (_, i) => ({ 時刻: `${i % 6}時`, 地点: `地点${Math.floor(i / 6)}`, 値: i })) },
  mark: "rect",
  encoding: {
    x: { field: "時刻", type: "ordinal" },
    y: { field: "地点", type: "ordinal" },
    color: { field: "値", type: "quantitative", title: "観測値" },
  },
  width: 336,
  height: 278,
};
/** 子グラフの寸法を調整していない、hconcatとfacetの再現用の仕様。 */
const specs: Record<string, Record<string, JsonValue>> = {
  hconcat: { hconcat: [heatmap, heatmap] },
  facet: {
    data: { values: Array.from({ length: 60 }, (_, i) => ({ 系列: `系列${i % 6}`, 時点: Math.floor(i / 6), 値: Math.sin(i) })) },
    facet: { field: "系列", type: "nominal" },
    columns: 3,
    spec: {
      mark: "line",
      encoding: { x: { field: "時点", type: "quantitative" }, y: { field: "値", type: "quantitative" } },
      width: 250,
      height: 129,
    },
  },
};
/** 横長（再現条件の874×346pt）と縦長の枠。 */
const frames = { 横長: [874, 346], 縦長: [300, 700] } as const;

function context(document: Document): CustomRenderContext & { pixelRatio: number } {
  const deck = createDeck();
  return {
    document,
    deck,
    theme: deck.theme,
    scale: 1 / PX,
    viewId: "test",
    interactive: false,
    reportError: (error) => {
      throw error;
    },
    pixelRatio: 2,
  };
}
const document = () => {
  const doc = new Window().document as unknown as Document;
  Object.defineProperty(doc, "fonts", { value: { ready: Promise.resolve(), status: "loaded" } });
  return doc;
};
/** 余白の差と枠からのはみ出しを、描画時の丸め誤差（tolerance）の範囲で検査する。 */
function expectCentered(frameWidth: number, frameHeight: number, x: number, y: number, width: number, height: number, tolerance = 0.01) {
  const right = frameWidth - x - width,
    bottom = frameHeight - y - height;
  expect(Math.min(x, y, right, bottom)).toBeGreaterThan(-tolerance);
  expect(Math.abs(x - right)).toBeLessThan(tolerance);
  expect(Math.abs(y - bottom)).toBeLessThan(tolerance);
  // 余る方向の反対側は枠いっぱいに合わせる。
  expect(Math.min(x + right, y + bottom)).toBeLessThan(tolerance);
}

afterEach(() => vi.restoreAllMocks());

describe("複合図の静止画像", () => {
  for (const [name, spec] of Object.entries(specs))
    for (const [label, [w, h]] of Object.entries(frames))
      it(`${name}を${label}の枠と同じ縦横比のPNGへ中央配置する`, async () => {
        const doc = document();
        const drawn: number[][] = [];
        const filled: { style: unknown; rect: number[] }[] = [];
        const encoded = Uint8Array.of(1, 2, 3);
        const createElement = doc.createElement.bind(doc);
        vi.spyOn(doc, "createElement").mockImplementation(((tag: string) => {
          if (tag !== "canvas") return createElement(tag);
          const g = {
            fillStyle: "" as unknown,
            fillRect: (...rect: number[]) => filled.push({ style: g.fillStyle, rect }),
            drawImage: (_image: unknown, ...rect: number[]) => drawn.push(rect),
          };
          return {
            width: 0,
            height: 0,
            ownerDocument: doc,
            getContext: () => g,
            toBlob: (callback: BlobCallback) => callback(new Blob([encoded])),
          };
        }) as typeof doc.createElement);
        // PNG符号化だけを置き換え、レイアウトの計算と寸法の測定はVegaの実装を使う。
        // 描いたキャンバスはVegaと同じく、図全体の寸法に解像度を掛けた整数の大きさにする。
        const ratios: number[] = [];
        vi.spyOn(View.prototype, "toCanvas").mockImplementation(async function (this: View, ratio) {
          ratios.push(ratio ?? 1);
          const size = svgSize(await this.toSVG());
          return { width: Math.ceil(size.width * ratio!), height: Math.ceil(size.height * ratio!) } as HTMLCanvasElement;
        });
        const element = createVegaLite("chart", createFrame(0, 0, w * PT, h * PT), spec);
        const result = await vegaLiteRenderer.static!.render(element, context(doc));
        const frameWidth = (w * PT * 2) / PX,
          frameHeight = (h * PT * 2) / PX;
        expect(result.pixelWidth).toBe(Math.round(frameWidth));
        expect(result.pixelHeight).toBe(Math.round(frameHeight));
        expect(drawn).toHaveLength(1);
        const [x, y, width, height] = drawn[0]!;
        // 描いた解像度のまま整数の位置へ置き、再標本化でぼかさない。
        // 位置の丸め（0.5px）と描いたキャンバスの切り上げ（1px未満）で、左右・上下の余白の差は2px未満になる。
        expect([x, y].every(Number.isInteger)).toBe(true);
        expectCentered(result.pixelWidth, result.pixelHeight, x!, y!, width!, height!, 2);
        // 画素比に拡大率を掛けた解像度で描く。
        expect(ratios).toHaveLength(1);
        expect(width! / ratios[0]!).toBeCloseTo(await svgWidth(element), 0);
        // 単一ビューと同じく、余白も図の背景（Vega-Liteの既定は白）で塗る。
        expect(filled).toEqual([{ style: "white", rect: [0, 0, result.pixelWidth, result.pixelHeight] }]);
      });

  it("単一ビューとlayerは従来どおりfitで枠の寸法に描く", async () => {
    const doc = document();
    const createElement = vi.spyOn(doc, "createElement");
    const ratios: number[] = [];
    vi.spyOn(View.prototype, "toCanvas").mockImplementation(async (ratio) => {
      ratios.push(ratio ?? 1);
      return {
        width: 10,
        height: 10,
        ownerDocument: doc,
        toBlob: (callback: BlobCallback) => callback(new Blob([Uint8Array.of(1)])),
      } as HTMLCanvasElement;
    });
    for (const spec of [heatmap, { data: heatmap.data, layer: [{ mark: "rect", encoding: heatmap.encoding }] }]) {
      const element = createVegaLite("chart", createFrame(0, 0, 874 * PT, 346 * PT), spec as Record<string, JsonValue>);
      await vegaLiteRenderer.static!.render(element, context(doc));
    }
    expect(ratios).toEqual([2, 2]);
    expect(createElement).not.toHaveBeenCalledWith("canvas");
  });
});

/** 静止画像の経路と独立に、同じ仕様をVegaでSVGにした図全体の幅。 */
async function svgWidth(element: ReturnType<typeof createVegaLite>): Promise<number> {
  const doc = document();
  const instance = vegaLiteRenderer.create!(element, { ...context(doc), scale: 1 / PX });
  await waitReady(instance.element);
  const width = Number(instance.element.querySelector("svg")!.getAttribute("width"));
  instance.dispose();
  return width;
}
async function waitReady(host: HTMLElement) {
  for (let i = 0; i < 200 && host.dataset.vegaReady !== "true"; i++) await new Promise((resolve) => setTimeout(resolve, 5));
  expect(host.dataset.vegaReady).toBe("true");
}

describe("複合図の編集画面", () => {
  for (const [name, spec] of Object.entries(specs))
    it(`${name}の描画後の寸法で拡縮し、枠の中央に置く`, async () => {
      const doc = document();
      const element = createVegaLite("chart", createFrame(0, 0, 874 * PT, 346 * PT), spec);
      const instance = vegaLiteRenderer.create!(element, context(doc));
      await waitReady(instance.element);
      const svg = instance.element.querySelector("svg")!;
      const plot = svg.parentElement!;
      const match = /translate\(([-\d.e]+)px, ([-\d.e]+)px\) scale\(([-\d.e]+)\)/.exec(plot.style.transform)!;
      expect(match).not.toBeNull();
      const [x, y, scale] = match.slice(1).map(Number) as [number, number, number];
      const width = Number(svg.getAttribute("width")) * scale,
        height = Number(svg.getAttribute("height")) * scale;
      expectCentered((874 * PT) / PX, (346 * PT) / PX, x, y, width, height);
      // A tall frame is measured again. The new drawing replaces the old one.
      const tall = { ...element, frame: createFrame(0, 0, 300 * PT, 700 * PT) };
      instance.update(tall, context(doc));
      await waitReady(instance.element);
      const resized = instance.element.querySelector("svg")!;
      const next = /translate\(([-\d.e]+)px, ([-\d.e]+)px\) scale\(([-\d.e]+)\)/.exec(resized.parentElement!.style.transform)!;
      const [nx, ny, ns] = next.slice(1).map(Number) as [number, number, number];
      expectCentered(
        (300 * PT) / PX,
        (700 * PT) / PX,
        nx,
        ny,
        Number(resized.getAttribute("width")) * ns,
        Number(resized.getAttribute("height")) * ns,
      );
      instance.dispose();
    });

  it("単一ビューは拡縮せず、fitで枠の寸法に描く", async () => {
    const doc = document();
    const element = createVegaLite("chart", createFrame(0, 0, 874 * PT, 346 * PT), heatmap as Record<string, JsonValue>);
    const instance = vegaLiteRenderer.create!(element, context(doc));
    await waitReady(instance.element);
    const svg = instance.element.querySelector("svg")!;
    expect(svg.parentElement!.style.transform).toBe("");
    expect(Number(svg.getAttribute("width"))).toBe(Math.round((874 * PT) / PX));
    instance.dispose();
  });
});

describe("編集画面のフォントと寸法の変化", () => {
  it("使うフォントを読み込んでから描き、待つ間の表示倍率の変更を上書きしない", async () => {
    const doc = new Window().document as unknown as Document;
    let loaded!: () => void;
    const ready = new Promise<void>((resolve) => {
      loaded = resolve;
    });
    const load = vi.fn((_font: string) => ready.then(() => []));
    Object.defineProperty(doc, "fonts", { value: { status: "loading", ready, load } });
    const deck = createDeck();
    const element = createVegaLite("chart", createFrame(0, 0, 874 * PT, 346 * PT), specs.hconcat!);
    const instance = vegaLiteRenderer.create!(element, { ...context(doc), theme: deck.theme });
    // 描画で初めて使われるフォントも、描く前に読み込みを始める。
    expect(load.mock.calls.map(([font]) => font)).toEqual(
      expect.arrayContaining([`16px "${deck.theme.fonts.minor.latin}"`, `16px "${deck.theme.fonts.major.latin}"`]),
    );
    await new Promise((resolve) => setTimeout(resolve, 20));
    expect(instance.element.querySelector("svg")).toBeNull();
    // 読み込みを待つ間に表示倍率だけを変える。
    instance.update(element, { ...context(doc), theme: deck.theme, scale: 2 / PX });
    const chart = instance.element.firstElementChild as HTMLElement;
    expect(chart.style.transform).toBe("scale(2)");
    loaded();
    await waitReady(instance.element);
    expect(chart.style.transform).toBe("scale(2)");
    expect(instance.element.querySelectorAll("svg")).toHaveLength(1);
    instance.dispose();
  });

  it("描画後に図の寸法が変わると配置し直し、余白に図の背景を出す", async () => {
    const doc = document();
    const element = createVegaLite("chart", createFrame(0, 0, 874 * PT, 346 * PT), specs.hconcat!);
    const instance = vegaLiteRenderer.create!(element, context(doc));
    await waitReady(instance.element);
    const svg = instance.element.querySelector("svg")!;
    const plot = svg.parentElement!;
    expect((instance.element.firstElementChild as HTMLElement).style.background).toBe("white");
    // 操作による絞り込みなどで、Vegaが図全体の幅を半分にした場合。
    const width = Number(svg.getAttribute("width")) / 2,
      height = Number(svg.getAttribute("height"));
    svg.setAttribute("width", String(width));
    await new Promise((resolve) => setTimeout(resolve, 0));
    const match = /translate\(([-\d.e]+)px, ([-\d.e]+)px\) scale\(([-\d.e]+)\)/.exec(plot.style.transform)!;
    const [x, y, scale] = match.slice(1).map(Number) as [number, number, number];
    expectCentered((874 * PT) / PX, (346 * PT) / PX, x, y, width * scale, height * scale);
    instance.dispose();
  });
});

describe("redrawing in the editor", () => {
  it("draws a chart again only when its data or size changes", async () => {
    const doc = document();
    const deck = createDeck();
    deck.slides.push(
      createSlide("s", [createVegaLite("chart", createFrame(0, 0, 874 * PT, 346 * PT), heatmap as Record<string, JsonValue>)]),
    );
    // The Editor freezes its document, as in the editor views.
    const editor = new Editor(deck, { extensions: createVegaLiteExtensions() });
    const chart = () => locateElement(editor.deck, "chart")!.element as CustomElement;
    const instance = vegaLiteRenderer.create!(chart(), context(doc));
    await waitReady(instance.element);
    let drawn = instance.element.querySelector("svg");
    const redrawn = async (element: CustomElement) => {
      instance.update(element, context(doc));
      await waitReady(instance.element);
      const next = instance.element.querySelector("svg");
      const changed = next !== drawn;
      drawn = next;
      return changed;
    };
    // Moving keeps the data, which is not written out again.
    const move = (frame: ReturnType<typeof createFrame>) =>
      editor.transact({ operations: [{ type: "setElementProps", elementId: "chart", props: { frame } }] }).ok;
    expect(move(createFrame(PT, PT, 874 * PT, 346 * PT))).toBe(true);
    const stringify = vi.spyOn(JSON, "stringify");
    instance.update(chart(), context(doc));
    const data = chart().data;
    expect(stringify.mock.calls.some(([value]) => value === data || (Array.isArray(value) && value.includes(data)))).toBe(false);
    stringify.mockRestore();
    expect(instance.element.querySelector("svg")).toBe(drawn);
    // Resizing draws it again.
    expect(move(createFrame(PT, PT, 600 * PT, 346 * PT))).toBe(true);
    expect(await redrawn(chart())).toBe(true);
    // Data changed in place is drawn again.
    const mutable = structuredClone(chart());
    expect(await redrawn(mutable)).toBe(false);
    specOf(mutable).mark = "point";
    expect(await redrawn(mutable)).toBe(true);
    // Data frozen only at the top can still change inside. Each case starts from a copy of the data on screen, which is
    // not drawn again.
    const shallow = structuredClone(mutable);
    Object.freeze(shallow.data);
    expect(await redrawn(shallow)).toBe(false);
    specOf(shallow).mark = "square";
    expect(await redrawn(shallow)).toBe(true);
    // Data shown before it was frozen can have changed before freezing.
    const later = structuredClone(shallow);
    expect(await redrawn(later)).toBe(false);
    specOf(later).mark = "circle";
    const freeze = (value: unknown): void => {
      if (value === null || typeof value !== "object") return;
      Object.values(value).forEach(freeze);
      Object.freeze(value);
    };
    freeze(later.data);
    expect(await redrawn(later)).toBe(true);
    instance.dispose();
  });

  it("stretches the drawing while its frame is resized, and draws it once for the final size", async () => {
    // A drag resizes the frame in many steps. Drawing a large map again for each step took a quarter of a second.
    const doc = document();
    const frame = (cx: number) => createFrame(0, 0, cx * PT, 346 * PT);
    const element = createVegaLite("chart", frame(874), heatmap as Record<string, JsonValue>);
    const instance = vegaLiteRenderer.create!(element, context(doc));
    await waitReady(instance.element);
    const chart = instance.element.firstElementChild as HTMLElement;
    const drawn = instance.element.querySelector("svg");
    // Vega initializes a view again when it changes its renderer, so count the views.
    const initialize = vi.spyOn(View.prototype, "initialize");
    const views = () => new Set(initialize.mock.contexts).size;
    try {
      for (const cx of [900, 950, 1000]) instance.update({ ...element, frame: frame(cx) }, context(doc));
      expect(instance.element.querySelector("svg")).toBe(drawn);
      expect(instance.element.dataset.vegaReady).toBe("false");
      const stretch = /^scale\(([\d.]+), ([\d.]+)\)$/.exec(chart.style.transform)!;
      expect(Number(stretch[1])).toBeCloseTo(1000 / 874, 5);
      expect(Number(stretch[2])).toBe(1);
      expect(Number.parseFloat(chart.style.width)).toBeCloseTo((874 * PT) / PX, 5);
      await waitReady(instance.element);
      expect(views()).toBe(1);
      expect(instance.element.querySelector("svg")).not.toBe(drawn);
      expect(Number.parseFloat(chart.style.width)).toBeCloseTo((1000 * PT) / PX, 5);
      expect(chart.style.transform).toBe("scale(1)");
      // Returning to the drawn size keeps the drawing.
      const resized = instance.element.querySelector("svg");
      instance.update({ ...element, frame: frame(1100) }, context(doc));
      instance.update({ ...element, frame: frame(1000) }, context(doc));
      expect(instance.element.dataset.vegaReady).toBe("true");
      await new Promise((resolve) => setTimeout(resolve, 300));
      expect(views()).toBe(1);
      expect(instance.element.querySelector("svg")).toBe(resized);
      // Other data is drawn at once, and the drawing on screen stays until the new one is done.
      instance.update({ ...element, frame: frame(1000), data: { spec: { ...heatmap, mark: "point" } } }, context(doc));
      expect(instance.element.querySelector("svg")).toBe(resized);
      await waitReady(instance.element);
      expect(views()).toBe(2);
      expect(instance.element.querySelector("svg")).not.toBe(resized);
    } finally {
      initialize.mockRestore();
      instance.dispose();
    }
  });

  it("does not draw a chart that failed again until it changes", async () => {
    const doc = document();
    const errors: unknown[] = [];
    const ctx = { ...context(doc), reportError: (error: unknown) => void errors.push(error) };
    const frame = (x: number, cx = 400) => createFrame(x * PT, 0, cx * PT, 300 * PT);
    // Data from a URL is refused when the chart is drawn. Creating such a chart is refused too, so the data is set here.
    const spec = { data: { url: "https://example.com/data.json" }, mark: "point" };
    const element = { ...createVegaLite("chart", frame(0), heatmap as Record<string, JsonValue>), data: { spec } };
    const instance = vegaLiteRenderer.create!(element, ctx);
    try {
      await vi.waitFor(() => expect(errors).toHaveLength(1));
      // An edit elsewhere updates every chart with an equal element.
      for (let x = 1; x <= 3; x++) instance.update({ ...element, frame: frame(x) }, ctx);
      await new Promise((resolve) => setTimeout(resolve, 200));
      expect(errors).toHaveLength(1);
      // Another size is drawn again.
      instance.update({ ...element, frame: frame(0, 500) }, ctx);
      await vi.waitFor(() => expect(errors).toHaveLength(2));
    } finally {
      instance.dispose();
    }
  });

  /** Hold each run of a view until it is released, to change the element while a drawing is being made. */
  function holdRuns() {
    const run = View.prototype.runAsync;
    const held: (() => void)[] = [];
    let holding = true;
    const spy = vi.spyOn(View.prototype, "runAsync").mockImplementation(async function (this: View) {
      if (holding) await new Promise<void>((resolve) => held.push(resolve));
      return run.call(this);
    });
    return {
      held,
      /** Let the first held run go on, and hold later runs. */
      resume: () => held.shift()!(),
      release() {
        holding = false;
        for (const resume of held.splice(0)) resume();
      },
      restore: () => spy.mockRestore(),
    };
  }

  it("keeps the drawing on screen when an undo returns to it while another drawing is being made", async () => {
    const doc = document();
    const frame = (cx: number) => createFrame(0, 0, cx * PT, 346 * PT);
    const element = createVegaLite("chart", frame(874), heatmap as Record<string, JsonValue>);
    const instance = vegaLiteRenderer.create!(element, context(doc));
    await waitReady(instance.element);
    const drawn = instance.element.querySelector("svg");
    const runs = holdRuns();
    try {
      // The size settles, and the chart is being drawn for it.
      instance.update({ ...element, frame: frame(1000) }, context(doc));
      await vi.waitFor(() => expect(runs.held).toHaveLength(1));
      instance.update({ ...element, frame: frame(874) }, context(doc));
      expect(instance.element.dataset.vegaReady).toBe("true");
      runs.release();
      await new Promise((resolve) => setTimeout(resolve, 200));
      expect(instance.element.querySelector("svg")).toBe(drawn);
      expect(instance.element.dataset.vegaReady).toBe("true");
    } finally {
      runs.restore();
      instance.dispose();
    }
  });

  it("draws a chart again when its interaction stops and starts before the drawing is done", async () => {
    // Restoring the saved state stops and starts the interaction, to discard the state that was not saved.
    const doc = document();
    const interactive = { ...context(doc), interactive: true };
    const element = createVegaLite("chart", createFrame(0, 0, 874 * PT, 346 * PT), heatmap as Record<string, JsonValue>);
    const instance = vegaLiteRenderer.create!(element, interactive);
    await waitReady(instance.element);
    const drawn = instance.element.querySelector("svg");
    const runs = holdRuns();
    try {
      instance.update(element, context(doc));
      await vi.waitFor(() => expect(runs.held).toHaveLength(1));
      instance.update(element, interactive);
      expect(instance.element.dataset.vegaReady).toBe("false");
      runs.release();
      await waitReady(instance.element);
      expect(instance.element.querySelector("svg")).not.toBe(drawn);
    } finally {
      runs.restore();
      instance.dispose();
    }
  });

  it("draws a resized chart once its size settles, while other edits update it", async () => {
    const doc = document();
    const frame = (cx: number) => createFrame(0, 0, cx * PT, 346 * PT);
    const element = createVegaLite("chart", frame(874), heatmap as Record<string, JsonValue>);
    const instance = vegaLiteRenderer.create!(element, context(doc));
    await waitReady(instance.element);
    const initialize = vi.spyOn(View.prototype, "initialize");
    try {
      // An edit elsewhere every 100 ms updates the chart at its new size.
      for (let i = 0; i < 4; i++) {
        instance.update({ ...element, frame: frame(1000) }, context(doc));
        await new Promise((resolve) => setTimeout(resolve, 100));
      }
      expect(initialize).toHaveBeenCalled();
      await waitReady(instance.element);
      expect(new Set(initialize.mock.contexts).size).toBe(1);
    } finally {
      initialize.mockRestore();
      instance.dispose();
    }
  });

  it("reads the state of the drawing for the current element", async () => {
    const doc = document();
    const ctx = context(doc);
    const element = createVegaLite("chart", createFrame(0, 0, 874 * PT, 346 * PT), heatmap as Record<string, JsonValue>);
    const instance = vegaLiteRenderer.create!(element, ctx);
    await waitReady(instance.element);
    const runs = holdRuns();
    try {
      instance.update({ ...element, data: { spec: { ...heatmap, mark: "point" } } }, ctx);
      await vi.waitFor(() => expect(runs.held).toHaveLength(1));
      const captured = instance.captureData!();
      // The awaited drawing is replaced by one for a chart with a parameter, which the first drawing does not have.
      const params = [{ name: "minimum", value: 7 }];
      const spec = { ...heatmap, mark: "square", params };
      instance.update({ ...element, data: { spec } }, ctx);
      await vi.waitFor(() => expect(runs.held).toHaveLength(2));
      // The awaited drawing ends without being shown, before the drawing that replaces it.
      runs.resume();
      await new Promise((resolve) => setTimeout(resolve, 50));
      runs.release();
      await expect(captured).resolves.toMatchObject({ spec: { mark: "square", params: [{ name: "minimum", value: 7 }] } });
    } finally {
      runs.restore();
      instance.dispose();
    }
  });
});
