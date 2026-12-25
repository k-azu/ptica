import type { CustomElement } from "@ptica/core";
import { isSnapshot, OperationError } from "@ptica/core/app-api";
import { type CustomRenderContext, type CustomRenderer, CustomRendererRegistry } from "@ptica/renderer";
import { EMU_PER_PX, encodePng } from "@ptica/renderer/adapter";
import type { RenderExtension } from "@ptica/sdk/render";
import { loader, logger, parse, View } from "vega";
import { expressionInterpreter } from "vega-interpreter";
import { compile, type TopLevelSpec } from "vega-lite";
import { VEGA_LITE_ID, VEGA_LITE_RENDER_REVISION, type VegaLiteData, validateVegaLite, vegaLiteExtension } from "./index.ts";
import { fitPlacement, mayBeComposite, svgSize, usedFonts } from "./layout.ts";
import { captureVegaLiteData } from "./state.ts";

type Theme = NonNullable<CustomRenderContext["theme"]>;
type VegaLiteElement = CustomElement<VegaLiteData>;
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
function runtime(element: VegaLiteElement, interactive: boolean, theme?: Theme) {
  const errors = validateVegaLite(element.data);
  if (errors.length) throw new OperationError("extension-data", errors.join(" / "));
  const spec = structuredClone(element.data.spec);
  const config = merge(themeConfig(theme), isObject(spec.config) ? (spec.config as Record<string, unknown>) : {});
  if (Object.keys(config).length) spec.config = config as unknown as NonNullable<typeof spec.config>;
  let warnings: string[] = [];
  const log = logger();
  log.warn = (...args: unknown[]) => {
    warnings.push(args.join(" "));
    return log;
  };
  log.error = (...args: unknown[]) => {
    throw new OperationError("render-failed", args.join(" "));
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
      width: Math.max(1, Math.round(element.frame.cx / EMU_PER_PX)),
      height: Math.max(1, Math.round(element.frame.cy / EMU_PER_PX)),
      autosize: { type: "fit", contains: "padding", resize: true },
    });
  // 出力寸法に入力ウィジェットを含めず、保存された初期値から同じ図を生成する。
  const dataLoader = loader();
  dataLoader.load = async () => {
    throw new OperationError("render-failed", "Vega-Lite cannot fetch external data.");
  };
  dataLoader.sanitize = async () => {
    throw new OperationError("render-failed", "Vega-Lite cannot access external URLs.");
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
async function loadFonts(document: Document, element: VegaLiteElement, theme: Theme | undefined): Promise<void> {
  const fonts = document.fonts as FontFaceSet | undefined;
  if (!fonts) return;
  const spec = element.data.spec;
  if (typeof fonts.load === "function")
    await Promise.all(usedFonts(spec, theme).map((name) => fonts.load(`16px "${name.replaceAll('"', '\\"')}"`).catch(() => [])));
  await fonts.ready;
}
function createView(element: VegaLiteElement, container?: HTMLElement, bindings?: HTMLElement, interactive = false, theme?: Theme) {
  const { parsed, dataLoader, warnings, composite } = runtime(element, interactive, theme);
  const view = new View(parsed, { renderer: "svg", expr: expressionInterpreter, loader: dataLoader, logLevel: 1 });
  if (container) view.initialize(container, bindings).hover();
  return { view, warnings, composite };
}
/** How long the frame size of a chart stays unchanged before the chart is drawn again for it. */
const RESIZE_SETTLE_MS = 150;
/** 要素枠（CSS px）に対する図の配置。編集画面と静止画像で同じ計算を使う。 */
const placement = (element: VegaLiteElement, size: { width: number; height: number }) =>
  fitPlacement(element.frame.cx / EMU_PER_PX, element.frame.cy / EMU_PER_PX, size.width, size.height);

/** An error that leaves the renderer names a code. Vega and Vega-Lite throw errors without one, which get render-failed. */
function renderError(error: unknown): OperationError {
  return error instanceof OperationError
    ? error
    : new OperationError("render-failed", error instanceof Error ? error.message : String(error), { cause: error });
}
/** Draw the static image of a chart. Errors from Vega and Vega-Lite name no code, so render gives them one. */
async function drawStatic(element: VegaLiteElement, context: CustomRenderContext & { pixelRatio: number }) {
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
      canvas.width = Math.max(1, Math.round((element.frame.cx / EMU_PER_PX) * ratio));
      canvas.height = Math.max(1, Math.round((element.frame.cy / EMU_PER_PX) * ratio));
      const g = canvas.getContext("2d");
      if (!g) throw new OperationError("render-failed", "Cannot render chart as PNG.");
      // 単一ビューと同じく、余白も図の背景で塗る。背景のない図は透明のまま残す。
      const background = view.background();
      if (background) {
        g.fillStyle = background;
        g.fillRect(0, 0, canvas.width, canvas.height);
      }
      // 描いた解像度のまま整数の位置へ置き、再標本化でぼかさない。
      g.drawImage(plot, Math.round(p.x * ratio), Math.round(p.y * ratio), plot.width, plot.height);
    }
    return { data: await encodePng(canvas), pixelWidth: canvas.width, pixelHeight: canvas.height };
  } finally {
    view.finalize();
  }
}

const vegaLiteRenderer: CustomRenderer<VegaLiteData> = {
  id: VEGA_LITE_ID,
  version: 1,
  interactive: true,
  static: {
    revision: VEGA_LITE_RENDER_REVISION,
    async render(element, context) {
      if ((Math.max(element.frame.cx, element.frame.cy) / EMU_PER_PX) * context.pixelRatio > 8192)
        throw new OperationError("invalid-size", "Each chart image dimension must be at most 8192 pixels.");
      try {
        return await drawStatic(element, context);
      } catch (error) {
        throw renderError(error);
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
    // Each drawing records the settings, data and frame size it is for: the drawing on screen, the drawing being made,
    // the drawing that failed, and the size a resize waits to settle at.
    type Drawing = { key: string; dataKey: string; cx: number; cy: number };
    let shown: Drawing | undefined, requested: Drawing | undefined, failed: Drawing | undefined, waiting: Drawing | undefined;
    // Whether the drawing on screen can be kept when the element returns to it. A drawing that the user interacted with
    // can hold state that was not saved, so once other settings, such as the end of the interaction, ask for another
    // drawing, it is not kept: restoring the saved state stops and starts the interaction to draw the chart again.
    let keepShown = true;
    let settle: ReturnType<typeof setTimeout> | undefined;
    // When the state is asked for while fonts load, it is returned after the drawing.
    let pending: Promise<void> = Promise.resolve();
    let resized: MutationObserver | undefined;
    /** Lay out the drawing on screen, drawn for the frame size `size`, stretched to fill `frame`. */
    const layout = (frame: { cx: number; cy: number }, drawn = frame) => {
      const scale = EMU_PER_PX * latest.scale;
      // A drawing for an empty frame cannot be stretched, so it is shown at the frame size until it is drawn again.
      const size = drawn.cx > 0 && drawn.cy > 0 ? drawn : frame;
      Object.assign(chart.style, {
        width: `${size.cx / EMU_PER_PX}px`,
        height: `${size.cy / EMU_PER_PX}px`,
        transformOrigin: "0 0",
        transform:
          size.cx === frame.cx && size.cy === frame.cy
            ? `scale(${scale})`
            : `scale(${(scale * frame.cx) / size.cx}, ${(scale * frame.cy) / size.cy})`,
      });
    };
    /** Stop the drawing being made and the wait for a resize to settle. */
    const cancel = () => {
      if (requested) {
        generation++;
        requested = undefined;
      }
      clearTimeout(settle);
      settle = waiting = undefined;
    };
    const update = (next: VegaLiteElement, ctx: CustomRenderContext) => {
      current = next;
      latest = ctx;
      layout(next.frame, shown);
      bindings.hidden = !ctx.interactive;
      if (!ctx.interactive) tooltip.style.display = "none";
      // Writing a large data set took tens of milliseconds for each edit. Data that was shown while frozen all the way
      // down is unchanged.
      const nextDataKey = next.data === shownData ? dataKey : JSON.stringify(next.data);
      shownData = isSnapshot(next.data) ? next.data : undefined;
      dataKey = nextDataKey;
      const wanted: Drawing = {
        key: JSON.stringify([ctx.interactive, ctx.theme]),
        dataKey: nextDataKey,
        cx: next.frame.cx,
        cy: next.frame.cy,
      };
      const same = (a: Drawing | undefined, size = true) =>
        a?.key === wanted.key && a.dataKey === wanted.dataKey && (!size || (a.cx === wanted.cx && a.cy === wanted.cy));
      if (shown && shown.key !== wanted.key) keepShown = false;
      const kept = keepShown ? shown : undefined;
      if (same(kept)) {
        // The drawing on screen is right, also after an undo while another drawing was being made.
        cancel();
        host.dataset.vegaReady = "true";
        return;
      }
      // The drawing is being made, failed, or waits for its size to settle. Other edits update every chart.
      if (same(requested) || same(failed) || same(waiting)) return;
      cancel();
      if (!same(kept, false)) {
        redraw(next);
        return;
      }
      // Drawing a large chart takes up to a second. While its frame is resized, the drawing on screen is stretched, and the
      // chart is drawn again once its size has not changed for a moment.
      waiting = wanted;
      host.dataset.vegaReady = "false";
      settle = setTimeout(() => {
        settle = waiting = undefined;
        if (!disposed) redraw(current);
      }, RESIZE_SETTLE_MS);
    };
    const redraw = (next: VegaLiteElement) => {
      const token = ++generation;
      failed = undefined;
      requested = { key: JSON.stringify([latest.interactive, latest.theme]), dataKey, cx: next.frame.cx, cy: next.frame.cy };
      const drawing = requested;
      host.dataset.vegaReady = "false";
      // Wait for fonts, so that the drawing is not measured with fonts that have not loaded. Drawing again after they load
      // would lose the state of the interaction.
      pending = loadFonts(latest.document, next, latest.theme)
        .then(() => (!disposed && token === generation ? draw(next, token, drawing) : undefined))
        .catch((error: unknown) => {
          if (!disposed && token === generation) fail(error, drawing);
        });
    };
    const fail = (error: unknown, drawing: Drawing) => {
      host.dataset.vegaReady = "false";
      shown = requested = undefined;
      failed = drawing;
      view?.finalize();
      view = undefined;
      resized?.disconnect();
      resized = undefined;
      layout(current.frame);
      chart.style.background = "";
      plot.style.transform = "";
      // The editor adds the reason and what to do, which it gets from the error.
      plot.textContent = "グラフを表示できません";
      bindings.replaceChildren();
      latest.reportError(renderError(error));
    };
    /** Draw the chart off screen, and replace the drawing on screen once it is done. */
    const draw = async (next: VegaLiteElement, token: number, drawing: Drawing) => {
      const ctx = latest;
      const target = ctx.document.createElement("div");
      target.style.transformOrigin = "0 0";
      const targetBindings = ctx.document.createElement("div");
      const created = createView(next, target, targetBindings, ctx.interactive, ctx.theme);
      const active = created.view;
      active.tooltip((_handler, _event, _item, value) => {
        // A drawing that is not on screen, such as one cancelled and finalized, leaves the tooltip alone.
        if (view !== active) return;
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
      let observer: MutationObserver | undefined;
      try {
        await active.runAsync();
        if (disposed || token !== generation) {
          active.finalize();
          return;
        }
        if (created.composite) {
          const svg = target.querySelector("svg");
          if (!svg) throw new OperationError("render-failed", "Cannot measure chart dimensions.");
          // When an interaction such as filtering changes the size of the drawing, place it again to fit the frame.
          const place = () => {
            const p = placement(next, { width: Number(svg.getAttribute("width")), height: Number(svg.getAttribute("height")) });
            target.style.transform = `translate(${p.x}px, ${p.y}px) scale(${p.scale})`;
          };
          place();
          const Observer = ctx.document.defaultView?.MutationObserver;
          if (Observer) {
            observer = new Observer(() => {
              if (disposed || view !== active) return;
              try {
                place();
              } catch {
                // Interactive filters can transiently reduce SVG dimensions to 0; keep the last valid placement.
              }
            });
            observer.observe(svg, { attributes: true, attributeFilter: ["width", "height"] });
          }
        }
      } catch (error) {
        active.finalize();
        throw error;
      }
      view?.finalize();
      view = active;
      resized?.disconnect();
      resized = observer;
      plot.replaceWith(target);
      plot = target;
      bindings.replaceChildren(targetBindings);
      shown = drawing;
      keepShown = true;
      requested = undefined;
      layout(current.frame, shown);
      // Show the chart background in the margins too, as a single view does.
      chart.style.background = created.composite ? (active.background() ?? "") : "";
      host.dataset.vegaReady = "true";
    };
    update(element, context);
    return {
      element: host,
      update,
      async captureData() {
        // Read the drawing for the current element. A resize that has not settled is drawn now, and a drawing that is
        // replaced while it is awaited is followed by the next one.
        if (settle) {
          clearTimeout(settle);
          settle = waiting = undefined;
          redraw(current);
        }
        for (let awaited: Promise<void> | undefined; awaited !== pending; ) {
          awaited = pending;
          await awaited;
        }
        const active = view,
          token = generation;
        if (!active || disposed || requested || shown?.dataKey !== dataKey)
          throw new OperationError("view-changed", "Chart is not visible.");
        try {
          await active.runAsync();
          if (disposed || generation !== token || view !== active)
            throw new OperationError("view-changed", "The chart changed while reading its state.");
          return captureVegaLiteData(current.data, active);
        } catch (error) {
          throw renderError(error);
        }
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
/** The Vega-Lite extension for createRenderSdk: vegaLiteExtension with the renderer of Vega-Lite charts. */
export const vegaLiteRenderExtension = {
  ...vegaLiteExtension,
  renderers: new CustomRendererRegistry([vegaLiteRenderer]),
} satisfies RenderExtension;
