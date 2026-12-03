import type { CustomElement, JsonValue } from "@ptica/core";
import { type CustomRenderContext, type CustomRenderer, CustomRendererRegistry } from "@ptica/renderer";
import { loader, logger, parse, View } from "vega";
import { expressionInterpreter } from "vega-interpreter";
import { compile, type TopLevelSpec } from "vega-lite";
import { isDeeplyFrozen } from "./frozen.ts";
import { VEGA_LITE_ID, VEGA_LITE_RENDER_REVISION, type VegaLiteData, validateVegaLite } from "./index.ts";
import { fitPlacement, mayBeComposite, svgSize, usedFonts } from "./layout.ts";
import { captureVegaLiteData } from "./state.ts";

type Theme = NonNullable<CustomRenderContext["theme"]>;
const isObject = (v: unknown): v is Record<string, unknown> => Boolean(v) && typeof v === "object" && !Array.isArray(v);
/** baseにoverを重ねる。仕様に書かれた値をテーマの既定より優先する。 */
function merge(base: Record<string, unknown>, over: Record<string, unknown>): Record<string, unknown> {
  const out = { ...base };
  for (const [key, value] of Object.entries(over)) out[key] = isObject(value) && isObject(out[key]) ? merge(out[key], value) : value;
  return out;
}
/**
 * スライドのテーマを、Vega-Liteの既定（系列の色・文字の色・フォント）にする。
 * 色を指定しない系列は資料の配色に揃い、テーマを変えれば描き直しで追従する。
 */
export function themeConfig(theme: Theme | undefined): Record<string, unknown> {
  if (!theme) return {};
  const c = theme.colors;
  const accents = [c.accent1, c.accent2, c.accent3, c.accent4, c.accent5, c.accent6].map((v) => `#${v}`);
  const text = `#${c.dk1}`,
    body = theme.fonts.minor.latin,
    heading = theme.fonts.major.latin;
  return {
    range: { category: accents },
    mark: { color: accents[0] },
    font: body,
    title: { font: heading, color: text },
    axis: { labelFont: body, titleFont: body, labelColor: text, titleColor: text },
    legend: { labelFont: body, titleFont: body, labelColor: text, titleColor: text },
  };
}
function runtime(element: CustomElement, interactive: boolean, theme?: Theme) {
  const errors = validateVegaLite(element.data);
  if (errors.length) throw new Error(errors.join(" / "));
  const spec = structuredClone((element.data as unknown as VegaLiteData).spec);
  const config = merge(themeConfig(theme), isObject(spec.config) ? (spec.config as Record<string, unknown>) : {});
  if (Object.keys(config).length) spec.config = config as unknown as NonNullable<typeof spec.config>;
  let warnings: string[] = [];
  const log = logger();
  log.warn = (...args: unknown[]) => {
    warnings.push(args.join(" "));
    return log;
  };
  log.error = (...args: unknown[]) => {
    throw new Error(args.join(" "));
  };
  const build = (next: typeof spec) => {
    warnings = [];
    return compile(next as unknown as TopLevelSpec, { logger: log }).spec;
  };
  // Vega-Liteのfitは単一ビューとlayerだけに効く。concat・facet・repeat（encodingのrow/columnを含む）は
  // コンパイル結果にlayoutを持つので、子グラフの寸法で描き、描画後の図全体を枠内へ中央配置する。
  // 単一ビューを毎回2度コンパイルしないよう、複合図になり得る形の仕様だけを試しにコンパイルする。
  let compiled: ReturnType<typeof build> | undefined;
  if (mayBeComposite(spec))
    try {
      const probe = build({ ...spec, autosize: { type: "pad", contains: "padding" } });
      if ("layout" in probe) compiled = probe;
    } catch {
      // 試しのコンパイルだけの誤りで単一ビューを表示できなくしない。誤りは本来の設定でのコンパイルで報告する。
    }
  const composite = compiled !== undefined;
  if (!compiled)
    compiled = build({
      ...spec,
      width: Math.max(1, Math.round(element.frame.cx / 9525)),
      height: Math.max(1, Math.round(element.frame.cy / 9525)),
      autosize: { type: "fit", contains: "padding", resize: true },
    });
  // 出力寸法に入力ウィジェットを含めず、保存された初期値から同じ図を生成する。
  const dataLoader = loader();
  dataLoader.load = async () => {
    throw new Error("Vega-Lite cannot fetch external data.");
  };
  dataLoader.sanitize = async () => {
    throw new Error("Vega-Lite cannot access external URLs.");
  };
  const parsed = parse(compiled, undefined, { ast: true });
  parsed.eventConfig = {
    ...parsed.eventConfig,
    view: interactive,
    window: interactive,
    selector: false,
    timer: false,
    container: false,
    bind: interactive ? "container" : "none",
  };
  return { parsed, dataLoader, warnings, composite };
}
/**
 * 使うフォントの読み込みを始め、読み込み中のフォントがなくなるまで待つ。
 * ブラウザはフォントを文字の描画時に初めて読み込むため、描く前にstatusを見るだけでは測り直しの機会を逃す。
 */
async function loadFonts(document: Document, element: CustomElement, theme: Theme | undefined): Promise<void> {
  const fonts = document.fonts as FontFaceSet | undefined;
  if (!fonts) return;
  const spec = (element.data as unknown as VegaLiteData).spec;
  if (typeof fonts.load === "function")
    await Promise.all(usedFonts(spec, theme).map((name) => fonts.load(`16px "${name.replaceAll('"', '\\"')}"`).catch(() => [])));
  await fonts.ready;
}
function createView(element: CustomElement, container?: HTMLElement, bindings?: HTMLElement, interactive = false, theme?: Theme) {
  const { parsed, dataLoader, warnings, composite } = runtime(element, interactive, theme);
  const view = new View(parsed, { renderer: "svg", expr: expressionInterpreter, loader: dataLoader, logLevel: 1 });
  if (container) view.initialize(container, bindings).hover();
  return { view, warnings, composite };
}
/** How long the frame size of a chart stays unchanged before the chart is drawn again for it. */
const RESIZE_SETTLE_MS = 150;
/** 要素枠（CSS px）に対する図の配置。編集画面と静止画像で同じ計算を使う。 */
const placement = (element: CustomElement, size: { width: number; height: number }) =>
  fitPlacement(element.frame.cx / 9525, element.frame.cy / 9525, size.width, size.height);

export const vegaLiteRenderer: CustomRenderer = {
  id: VEGA_LITE_ID,
  version: 1,
  interactive: true,
  static: {
    revision: VEGA_LITE_RENDER_REVISION,
    async render(element, context) {
      if ((Math.max(element.frame.cx, element.frame.cy) / 9525) * context.pixelRatio > 8192)
        throw new Error("Each chart image dimension must be at most 8192 pixels.");
      await loadFonts(context.document, element, context.theme);
      const { view, warnings, composite } = createView(element, undefined, undefined, false, context.theme);
      try {
        for (const warning of warnings) context.reportWarning?.(`Vega-Lite: ${warning}`);
        await view.runAsync();
        let canvas: HTMLCanvasElement;
        if (!composite) canvas = await view.toCanvas(context.pixelRatio);
        else {
          // 枠と同じ縦横比のキャンバスへ、拡大率を掛けた解像度で描いた図を中央に置く。
          const size = svgSize(await view.toSVG());
          const p = placement(element, size),
            ratio = context.pixelRatio;
          const plot = await view.toCanvas(ratio * p.scale);
          canvas = context.document.createElement("canvas");
          canvas.width = Math.max(1, Math.round((element.frame.cx / 9525) * ratio));
          canvas.height = Math.max(1, Math.round((element.frame.cy / 9525) * ratio));
          const g = canvas.getContext("2d");
          if (!g) throw new Error("Cannot render chart as PNG.");
          // 単一ビューと同じく、余白も図の背景で塗る。背景のない図は透明のまま残す。
          const background = view.background();
          if (background) {
            g.fillStyle = background;
            g.fillRect(0, 0, canvas.width, canvas.height);
          }
          // 描いた解像度のまま整数の位置へ置き、再標本化でぼかさない。
          g.drawImage(plot, Math.round(p.x * ratio), Math.round(p.y * ratio), plot.width, plot.height);
        }
        const blob = await new Promise<Blob>((resolve, reject) =>
          canvas.toBlob((blob) => (blob ? resolve(blob) : reject(new Error("Cannot render chart as PNG."))), "image/png"),
        );
        return { data: new Uint8Array(await blob.arrayBuffer()), pixelWidth: canvas.width, pixelHeight: canvas.height };
      } finally {
        view.finalize();
      }
    },
  },
  create(element, context) {
    const host = context.document.createElement("div");
    const chart = context.document.createElement("div");
    // 複合図は描画後の寸法で拡縮・中央配置する。Vegaは画面座標をgetScreenCTMで戻すため、拡縮後も操作が対応する。
    let plot = context.document.createElement("div");
    plot.style.transformOrigin = "0 0";
    chart.append(plot);
    const bindings = context.document.createElement("div");
    const tooltip = context.document.createElement("div");
    host.append(chart, bindings, tooltip);
    host.tabIndex = 0;
    host.id = `${context.viewId}-${element.id}`;
    host.setAttribute("aria-label", "Vega-Liteグラフの内部操作");
    Object.assign(host.style, { position: "relative", width: "100%", height: "100%", overflow: "visible" });
    Object.assign(bindings.style, { position: "absolute", top: "100%", left: "0", background: "white", color: "black", zIndex: "10" });
    Object.assign(tooltip.style, {
      position: "absolute",
      top: "0",
      right: "0",
      background: "#fff",
      color: "#111",
      padding: "4px",
      pointerEvents: "none",
      zIndex: "11",
      display: "none",
    });
    let view: View | undefined;
    let current = element,
      latest = context;
    let disposed = false,
      generation = 0,
      shownData: unknown,
      dataKey = "";
    // The drawing on screen, and the drawing being made. Each records the settings, data and frame size it is drawn for.
    type Drawing = { key: string; dataKey: string; cx: number; cy: number };
    let shown: Drawing | undefined, requested: Drawing | undefined;
    let settle: ReturnType<typeof setTimeout> | undefined;
    // フォントの読み込みを待つ間に取得を求められたら、描画を待ってから状態を返す。
    let pending: Promise<void> = Promise.resolve();
    let resized: MutationObserver | undefined;
    /** Lay out the drawing on screen, drawn for the frame size `size`, stretched to fill `frame`. */
    const layout = (frame: { cx: number; cy: number }, size = frame) => {
      const scale = 9525 * latest.scale;
      Object.assign(chart.style, {
        width: `${size.cx / 9525}px`,
        height: `${size.cy / 9525}px`,
        transformOrigin: "0 0",
        transform:
          size.cx === frame.cx && size.cy === frame.cy
            ? `scale(${scale})`
            : `scale(${(scale * frame.cx) / size.cx}, ${(scale * frame.cy) / size.cy})`,
      });
    };
    const update = (next: CustomElement, ctx: CustomRenderContext) => {
      current = next;
      latest = ctx;
      layout(next.frame, shown);
      bindings.hidden = !ctx.interactive;
      if (!ctx.interactive) tooltip.style.display = "none";
      // Writing a large data set took tens of milliseconds for each edit. Data that was shown while frozen all the way
      // down is unchanged.
      const nextDataKey = next.data === shownData ? dataKey : JSON.stringify(next.data);
      shownData = isDeeplyFrozen(next.data) ? next.data : undefined;
      dataKey = nextDataKey;
      const wanted: Drawing = {
        key: JSON.stringify([ctx.interactive, ctx.theme]),
        dataKey: nextDataKey,
        cx: next.frame.cx,
        cy: next.frame.cy,
      };
      const same = (a: Drawing | undefined, size = true) =>
        a?.key === wanted.key && a.dataKey === wanted.dataKey && (!size || (a.cx === wanted.cx && a.cy === wanted.cy));
      if (same(requested)) {
        // Already drawn, or being drawn, for this element.
        if (requested === shown) {
          clearTimeout(settle);
          settle = undefined;
          host.dataset.vegaReady = "true";
        }
        return;
      }
      clearTimeout(settle);
      settle = undefined;
      if (!same(shown, false)) {
        redraw(next);
        return;
      }
      // Drawing a large chart takes up to a second. While its frame is resized, the drawing on screen is stretched, and the
      // chart is drawn again once its size has not changed for a moment.
      generation++;
      requested = shown;
      host.dataset.vegaReady = "false";
      settle = setTimeout(() => {
        settle = undefined;
        if (!disposed) redraw(current);
      }, RESIZE_SETTLE_MS);
    };
    const redraw = (next: CustomElement) => {
      const token = ++generation;
      requested = { key: JSON.stringify([latest.interactive, latest.theme]), dataKey, cx: next.frame.cx, cy: next.frame.cy };
      const drawing = requested;
      host.dataset.vegaReady = "false";
      // 未読込のフォントで測った寸法で配置しないよう、読み込みを待ってから描く。読み込み後に作り直すと操作の状態が消える。
      pending = loadFonts(latest.document, next, latest.theme)
        .then(() => (!disposed && token === generation ? draw(next, token, drawing) : undefined))
        .catch((error: unknown) => {
          if (!disposed && token === generation) fail(error);
        });
    };
    const fail = (error: unknown) => {
      host.dataset.vegaReady = "false";
      shown = requested = undefined;
      view?.finalize();
      view = undefined;
      resized?.disconnect();
      layout(current.frame);
      plot.style.transform = "";
      plot.textContent = `グラフを表示できません: ${String(error)}`;
      bindings.replaceChildren();
      latest.reportError(error);
    };
    /** Draw the chart off screen, and replace the drawing on screen once it is done. */
    const draw = async (next: CustomElement, token: number, drawing: Drawing) => {
      const ctx = latest;
      const target = ctx.document.createElement("div");
      target.style.transformOrigin = "0 0";
      const targetBindings = ctx.document.createElement("div");
      const created = createView(next, target, targetBindings, ctx.interactive, ctx.theme);
      const active = created.view;
      active.tooltip((_handler, _event, _item, value) => {
        tooltip.textContent =
          value == null
            ? ""
            : typeof value === "object"
              ? Object.entries(value)
                  .map(([key, value]) => `${key}: ${String(value)}`)
                  .join(" · ")
              : String(value);
        tooltip.style.display = value == null ? "none" : "block";
      });
      for (const warning of created.warnings) ctx.reportWarning?.(`Vega-Lite: ${warning}`);
      try {
        await active.runAsync();
        if (disposed || token !== generation) {
          active.finalize();
          return;
        }
        if (created.composite) {
          const svg = target.querySelector("svg");
          if (!svg) throw new Error("Cannot measure chart dimensions.");
          // 操作による絞り込みなどで図の寸法が変わったら、配置し直して枠に収める。
          const place = () => {
            const p = placement(next, { width: Number(svg.getAttribute("width")), height: Number(svg.getAttribute("height")) });
            target.style.transform = `translate(${p.x}px, ${p.y}px) scale(${p.scale})`;
          };
          place();
          resized?.disconnect();
          const Observer = ctx.document.defaultView?.MutationObserver;
          if (Observer) {
            resized = new Observer(() => {
              if (!disposed && view === active) place();
            });
            resized.observe(svg, { attributes: true, attributeFilter: ["width", "height"] });
          }
        }
      } catch (error) {
        active.finalize();
        throw error;
      }
      view?.finalize();
      view = active;
      plot.replaceWith(target);
      plot = target;
      bindings.replaceChildren(targetBindings);
      shown = drawing;
      layout(current.frame, shown);
      // 単一ビューと同じく、余白にも図の背景を出す。
      chart.style.background = created.composite ? (active.background() ?? "") : "";
      host.dataset.vegaReady = "true";
    };
    update(element, context);
    return {
      element: host,
      update,
      async captureData() {
        await pending;
        const active = view,
          token = generation;
        if (!active || disposed) throw new Error("Chart is not visible.");
        await active.runAsync();
        if (disposed || generation !== token) throw new Error("The chart changed while reading its state.");
        return captureVegaLiteData(current.data as unknown as VegaLiteData, active) as unknown as JsonValue;
      },
      dispose() {
        disposed = true;
        generation++;
        clearTimeout(settle);
        resized?.disconnect();
        view?.finalize();
        host.remove();
      },
    };
  },
};
export const createVegaLiteRenderers = () => new CustomRendererRegistry([vegaLiteRenderer]);
