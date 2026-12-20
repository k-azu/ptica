// スライドの検査結果を、画面に出す文言と直す操作に変える。どのUIでも使えるよう、DOMに依存しない。
// 検査の基準は inspectSlide（LLM の inspect_slide と同じ）で、文字の計測はホストが渡す。
import { locateElement, OperationError } from "./apply.ts";
import { moveBy } from "./commands.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, TableElement, TextBody } from "./drawing-view.ts";
import { inspectSlide, type SlideIssue } from "./quality.ts";
import type { FlowLayout } from "./schema.ts";
import { tableCellFrame } from "./table.ts";
import { autoFitTextBox, FIT_TOLERANCE, type TextExtent, type TextMeasurer } from "./text-fit.ts";
import { setParagraphStyle } from "./text-format.ts";

/**
 * スライド直下の文字の枠を、計測した文字が収まる大きさまで広げる。縮めず、文字サイズ・自動調整の設定は変えない。
 * 自動拡張と同じ計算（図形の文字領域・縦揃えの基準点を保つ）で求め、配置構造の下では制約の寸法も更新する。
 * elementIds を省くと、スライド直下で文字を持つ全図形を対象にする。
 */
export function expandTextFrames(
  deck: Deck,
  slideId: string,
  elementIds: readonly string[] | undefined,
  measure: TextMeasurer,
): Operation[] {
  const slide = deck.slides.find((s) => s.id === slideId);
  if (!slide) throw new OperationError("not-found", `Slide not found: ${slideId}`);
  const ids = elementIds ?? slide.elements.filter((el) => el.type === "shape" && el.text).map((el) => el.id);
  const operations: Operation[] = [];
  let layout = slide.layout;
  for (const id of ids) {
    const loc = locateElement(deck, id);
    if (!loc || loc.slideIndex !== deck.slides.indexOf(slide) || loc.parentId !== null)
      throw new OperationError("invalid-target", `Specify a top-level slide element: ${id}`);
    const el = loc.element;
    if (el.type !== "shape" || !el.text) throw new OperationError("invalid-target", `Specify a shape containing text: ${id}`);
    // 自動拡張と同じ計算（図形の文字領域・縦揃えの基準点を保つ）で、収まる枠を求める。
    const probe: Deck = {
      ...deck,
      slides: deck.slides.map((s) =>
        s !== slide
          ? s
          : {
              ...s,
              elements: s.elements.map((e) =>
                e.id === id ? { ...el, text: { ...el.text!, autofit: { kind: "resizeShape" as const } } } : e,
              ),
            },
      ),
    };
    const fitted = autoFitTextBox(probe, id, measure)[0];
    if (fitted?.type !== "setElementProps" || !fitted.props.frame) continue;
    const next = fitted.props.frame;
    if (next.cx <= el.frame.cx && next.cy <= el.frame.cy) continue;
    const frame =
      next.cx >= el.frame.cx && next.cy >= el.frame.cy
        ? next
        : { ...el.frame, cx: Math.max(el.frame.cx, next.cx), cy: Math.max(el.frame.cy, next.cy) };
    let managed = false;
    const patch = (node: FlowLayout): FlowLayout => {
      if (node.type !== "element") return { ...node, children: node.children.map(patch) };
      if (node.elementId !== id) return node;
      managed = true;
      return {
        ...node,
        ...(node.width !== undefined ? { width: frame.cx } : {}),
        ...(node.height !== undefined ? { height: frame.cy } : {}),
      };
    };
    if (layout) layout = patch(layout);
    operations.push({ type: "setElementProps", elementId: id, props: { frame }, ...(managed ? { preserveLayout: true } : {}) });
  }
  if (layout !== slide.layout && layout) operations.unshift({ type: "setSlideProps", slideId: slide.id, props: { layout } });
  return operations;
}

/** 検査で見つかった問題と、それを直す操作。操作は呼んだ時点の文書から作る。 */
export interface DescribedIssue {
  key: string;
  severity: "error" | "warning";
  message: string;
  elementId: string;
  cellId?: string;
  issue: SlideIssue;
  fix?: { label: string; operations(deck: Deck): Operation[] };
}

export interface SlideIssueOptions {
  /** 文字の計測（EMU）。省略すると枠の位置だけを検査する。 */
  measure?: (body: TextBody, width: number) => TextExtent;
  /** 指定した要素だけを検査する（選択中の要素など）。 */
  elementIds?: readonly string[];
  /** 表のセルの文字が収まらないときの直し方（行高の調整）。ホストが計測できるときだけ渡す。 */
  fitTableRows?(deck: Deck, table: TableElement): Operation[];
  /**
   * セルごとの必要な高さ（EMU）。渡すとセルの文字はこの値で判定し、セルごとの計測を省く
   * （ホストが行高の調整のために計測・キャッシュしている値を使い回す）。
   */
  tableHeights?(table: TableElement): Record<string, number>;
}

/** スライドの検査の結果。画面の並びは、位置・文字・セルの順で、分割して検査しても変わらない。 */
interface SlideIssueGroups {
  outside: SlideIssue[];
  text: SlideIssue[];
  cells: SlideIssue[];
}

/** 指定した要素を検査する。ids を省くとスライドの全要素が対象になる。 */
function inspectElements(deck: Deck, slideId: string, ids: ReadonlySet<string> | undefined, options: SlideIssueOptions): SlideIssueGroups {
  const target = ids
    ? {
        ...deck,
        slides: deck.slides.map((s) => (s.id === slideId ? { ...s, elements: s.elements.filter((el) => ids.has(el.id)) } : s)),
      }
    : deck;
  if (!options.tableHeights || !options.measure)
    return { outside: inspectSlide(target, slideId, options.measure).issues, text: [], cells: [] };
  // 位置は全要素で、文字は表以外を計測して検査する。表のセルは渡された必要高さで判定する。
  const outside = inspectSlide(target, slideId).issues;
  const withoutTables = {
    ...target,
    slides: target.slides.map((s) => (s.id === slideId ? { ...s, elements: s.elements.filter((el) => el.type !== "table") } : s)),
  };
  const text = inspectSlide(withoutTables, slideId, options.measure).issues.filter(
    (i) => i.code === "text-overflow" || i.code === "text-line-overlap",
  );
  const cells: SlideIssue[] = [];
  for (const el of target.slides.find((s) => s.id === slideId)!.elements) {
    if (el.type !== "table") continue;
    const heights = options.tableHeights(el);
    for (const cell of el.cells) {
      const frame = tableCellFrame(el, cell);
      const required = heights[cell.id] ?? 0;
      if (required > frame.cy + FIT_TOLERANCE / 2)
        cells.push({
          code: "text-overflow",
          elementId: el.id,
          cellId: cell.id,
          message: "Text overflows the frame.",
          available: { width: frame.cx, height: frame.cy },
          required: { width: frame.cx, height: required },
          excess: { width: 0, height: required - frame.cy },
          suggestions: [{ action: "resize-cell", message: "Increase the row height.", height: required }],
        });
    }
  }
  return { outside, text, cells };
}

/**
 * describeSlideIssues を要素の塊ごとに進める。塊を検査するたびに yield し、終わると結果を返す。
 * 文字の計測は要素ごとに強制レイアウトを起こすので、要素の多いスライドではホストが yield の間に
 * 処理を手放し、操作の応答を止めないようにする。結果は describeSlideIssues と同じ。
 */
export function* scanSlideIssues(
  deck: Deck,
  slideId: string,
  options: SlideIssueOptions = {},
  chunkSize = Number.POSITIVE_INFINITY,
): Generator<void, DescribedIssue[], void> {
  const slide = deck.slides.find((s) => s.id === slideId);
  if (!slide) return [];
  const ids = options.elementIds ? new Set(options.elementIds) : undefined;
  const elements = ids ? slide.elements.filter((el) => ids.has(el.id)) : slide.elements;
  const groups: SlideIssueGroups = { outside: [], text: [], cells: [] };
  for (let i = 0; i < elements.length; i += chunkSize) {
    const part = inspectElements(deck, slideId, new Set(elements.slice(i, i + chunkSize).map((el) => el.id)), options);
    groups.outside.push(...part.outside);
    groups.text.push(...part.text);
    groups.cells.push(...part.cells);
    if (i + chunkSize < elements.length) yield;
  }
  return describeIssues(deck, slideId, [...groups.outside, ...groups.text, ...groups.cells], ids, options);
}

/**
 * Core の inspectSlide（LLM の inspect_slide と同じ基準）を、画面に出す文言と直す操作に変える。
 * 文字のはみ出しは計測して枠を広げ、スライド外の要素は内側へ移す。
 */
export function describeSlideIssues(deck: Deck, slideId: string, options: SlideIssueOptions = {}): DescribedIssue[] {
  const scan = scanSlideIssues(deck, slideId, options);
  let step = scan.next();
  while (!step.done) step = scan.next();
  return step.value;
}

function describeIssues(
  deck: Deck,
  slideId: string,
  issues: readonly SlideIssue[],
  ids: ReadonlySet<string> | undefined,
  options: SlideIssueOptions,
): DescribedIssue[] {
  const name = (id: string) => {
    const el = locateElement(deck, id)?.element;
    return el?.name || id;
  };
  const prefix = (id: string) => (ids && ids.size === 1 ? "" : `${name(id)}: `);
  return issues.map((issue, index): DescribedIssue => {
    const key = `${issue.code}:${issue.elementId}:${issue.cellId ?? ""}:${index}`;
    const base = { key, elementId: issue.elementId, ...(issue.cellId ? { cellId: issue.cellId } : {}), issue };
    if (issue.code === "outside-slide") {
      const move = issue.suggestions.find((s) => s.action === "move");
      return {
        ...base,
        severity: "warning",
        message: `${prefix(issue.elementId)}extends beyond the slide`,
        ...(move
          ? { fix: { label: "Move inside slide", operations: (d: Deck) => moveBy(d, [issue.elementId], move.dx ?? 0, move.dy ?? 0) } }
          : {}),
      };
    }
    if (issue.code === "image-distorted") {
      const resize = issue.suggestions.find((s) => s.action === "resize");
      return {
        ...base,
        severity: "warning",
        message: `${prefix(issue.elementId)}image aspect ratio is distorted`,
        ...(resize?.height !== undefined
          ? {
              fix: {
                label: "Restore aspect ratio",
                operations: (d: Deck) => {
                  const current = locateElement(d, issue.elementId)?.element;
                  return current
                    ? [
                        {
                          type: "setElementProps" as const,
                          elementId: issue.elementId,
                          props: { frame: { ...current.frame, cy: resize.height! } },
                        },
                      ]
                    : [];
                },
              },
            }
          : {}),
      };
    }
    if (issue.code === "text-line-overlap")
      return {
        ...base,
        severity: "error",
        message: `${prefix(issue.elementId)}${issue.message}`,
        fix: {
          label: "Restore standard line spacing",
          operations: (d) =>
            setParagraphStyle(
              d,
              { elementId: issue.elementId, ...(issue.cellId ? { cellId: issue.cellId } : {}) },
              {
                lineSpacing: { kind: "percent", value: 100000 },
              },
            ),
        },
      };
    if (issue.cellId) {
      const table = locateElement(deck, issue.elementId)?.element;
      return {
        ...base,
        severity: "error",
        message: `${prefix(issue.elementId)}cell text does not fit`,
        ...(table?.type === "table" && options.fitTableRows
          ? {
              fix: {
                label: "Fit row height",
                operations: (d: Deck) => {
                  const current = locateElement(d, issue.elementId)?.element;
                  return current?.type === "table" ? options.fitTableRows!(d, current) : [];
                },
              },
            }
          : {}),
      };
    }
    const top = locateElement(deck, issue.elementId)?.parentId === null;
    return {
      ...base,
      severity: issue.withinInsets ? "warning" : "error",
      message: `${prefix(issue.elementId)}${issue.withinInsets ? "text extends into the padding" : "text overflows the frame"}`,
      ...(top && options.measure
        ? {
            fix: {
              label: "Expand frame",
              operations: (d: Deck) => expandTextFrames(d, slideId, [issue.elementId], (body, width) => options.measure!(body, width)),
            },
          }
        : {}),
    };
  });
}
