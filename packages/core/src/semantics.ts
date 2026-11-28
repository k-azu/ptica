import { elementAssetIds, fillAssetIds } from "./asset-references.ts";
import type { ModelValidation } from "./check-schemas.ts";
import { connectionPoint, lineEndpoints } from "./connectors.ts";
import type { Deck, Fill, FlowLayout, SlideElement } from "./drawing-view.ts";
import { isConnectionTarget, supportsFlowLayout } from "./element-traits.ts";
import { isLineGeometry, shapeGeometry } from "./preset-geometry.ts";
import type { Diagnostic } from "./validate.ts";

const svgIdSets = new WeakMap<Deck["assets"], ReadonlySet<string>>();
function svgAssetIds(assets: Deck["assets"]): ReadonlySet<string> {
  const collect = () => new Set(assets.filter((asset) => asset.mimeType === "image/svg+xml").map((asset) => asset.id));
  if (!Object.isFrozen(assets)) return collect();
  let ids = svgIdSets.get(assets);
  if (!ids) {
    ids = collect();
    svgIdSets.set(assets, ids);
  }
  return ids;
}

/** アセットのIDの一覧。本文の編集では同じ配列のままなので、入力のたびに作り直さない。 */
const assetIdSets = new WeakMap<Deck["assets"], ReadonlySet<string>>();
function assetIdSet(assets: Deck["assets"]): ReadonlySet<string> {
  // Editorの文書は凍結している。検証の前の組み立て中の文書は、配列が変わるので覚えない。
  if (!Object.isFrozen(assets)) return new Set(assets.map((a) => a.id));
  let ids = assetIdSets.get(assets);
  if (!ids) {
    ids = new Set(assets.map((a) => a.id));
    assetIdSets.set(assets, ids);
  }
  return ids;
}

/**
 * 文書の意味の検査。onlySlides を渡すと、文書全体の検査を省いて指定のスライドだけを調べる。
 * 省いた分の正しさは呼び出し側が保証する（validate.ts の unchangedOutside）。
 */
export function* semanticChecks(deck: Deck, onlySlides?: ReadonlySet<string>, model?: ModelValidation): Generator<Diagnostic[]> {
  let out: Diagnostic[] = [];
  const report = (severity: Diagnostic["severity"], code: string, message: string, path: (string | number)[]) =>
    out.push({ severity, code, message, path });

  const allElements = new Set<string>();
  const collectElements = (elements: SlideElement[]) => {
    for (const el of elements) {
      allElements.add(el.id);
      if (el.type === "group") collectElements(el.children);
    }
  };
  if (!onlySlides)
    for (const surface of [...deck.slides, ...(deck.masters ?? []), ...(deck.masterLayouts ?? [])]) collectElements(surface.elements);
  const ids = new Set<string>();
  const checkId = (id: string, path: (string | number)[]) => {
    if (ids.has(id)) report("error", "duplicate-id", `IDが重複しています: ${id}`, path);
    ids.add(id);
  };

  if (!onlySlides && deck.sections?.length) {
    const actual = deck.sections.flatMap((s) => s.slideIds);
    if (actual.length !== deck.slides.length || actual.some((id, i) => id !== deck.slides[i]?.id))
      report("error", "section-order", "セクションは全スライドを重複なく文書順に分けてください", ["sections"]);
    for (const [i, section] of deck.sections.entries()) checkId(section.id, ["sections", i, "id"]);
  }
  if (!onlySlides) for (const [i, asset] of deck.assets.entries()) checkId(asset.id, ["assets", i, "id"]);
  const assetIds = assetIdSet(deck.assets);

  const svgIds = svgAssetIds(deck.assets);
  // PPTXの塗り・箇条書きはSVGを持てず、代替のPNGもないので、SVGは画像要素の vectorAssetId からだけ使う。
  const reportRasterOnly = (path: (string | number)[]) =>
    report("error", "svg-asset-reference", "SVGのアセットは画像要素のvectorAssetIdでだけ参照できます", path);
  const checkFill = (fill: Fill, path: (number | string)[]) => {
    const focus = fill.kind === "gradient" && fill.path?.focus;
    if (focus && !model?.acceptsFocusArea && (focus.left + focus.right !== 100000 || focus.top + focus.bottom !== 100000))
      report("error", "basic-gradient", "円形グラデーションの焦点を一点で指定してください", path);
  };
  const checkBackground = (fill: Fill, path: (string | number)[]) => {
    checkFill(fill, path);
    for (const id of fillAssetIds(fill)) {
      if (!assetIds.has(id)) report("error", "missing-asset", `アセットが見つかりません: ${id}`, path);
      if (svgIds.has(id)) reportRasterOnly(path);
    }
  };
  const visit = (el: SlideElement, path: (string | number)[], siblings: SlideElement[]) => {
    checkId(el.id, [...path, "id"]);
    if (el.placeholder && (path.length !== 4 || el.type === "group"))
      report("error", "nested-placeholder", "入力枠はグループに入れられません", path);
    if (el.type === "shape" || el.type === "table" || el.type === "custom")
      for (const id of elementAssetIds(el))
        if (!assetIds.has(id)) report("error", "missing-asset", `アセットが見つかりません: ${id}`, path);
    if (el.type === "shape" || el.type === "table") for (const id of elementAssetIds(el)) if (svgIds.has(id)) reportRasterOnly(path);
    if (el.type === "custom")
      for (const body of Object.values(el.textSlots ?? {}))
        for (const p of body.paragraphs) if (p.bullet.kind === "image" && svgIds.has(p.bullet.assetId)) reportRasterOnly(path);
    if (el.type === "custom" && el.fallback && !Object.hasOwn(el.references.assets, el.fallback.assetKey))
      report("error", "missing-fallback-reference", "代替画像の参照キーがありません", path);
    if (el.type === "custom")
      for (const ref of Object.values(el.references.elements))
        if (!allElements.has(ref)) report("error", "missing-element-reference", `独自要素の参照先がありません: ${ref}`, path);
    switch (el.type) {
      case "shape":
        if (el.routing === "auto" && !el.connectorPath) report("error", "invalid-connector-path", "自動折れ線の頂点経路がありません", path);
        if (el.connectorPath) {
          const route = el.connectorPath;
          if (route.points.length < 4 && el.routing !== "auto")
            report("error", "invalid-connector-path", "手動経路は4個以上の頂点で指定してください", path);
          if (!shapeGeometry(el).startsWith("bentConnector") || el.text)
            report("error", "invalid-connector-path", "頂点経路は文字のない折れ線に設定してください", path);
          for (let i = 0; i < route.points.length; i++) {
            const p = route.points[i]!;
            if (p.x < 0 || p.y < 0 || p.x > route.width || p.y > route.height)
              report("error", "invalid-connector-path", "折れ点は経路の座標範囲内にしてください", path);
            if (i) {
              const axis = (i - 1) % 2 === 0 ? route.axis : route.axis === "x" ? "y" : "x",
                normal = axis === "x" ? "y" : "x";
              if (p[normal] !== route.points[i - 1]![normal])
                report("error", "invalid-connector-path", "折れ線の縦辺と横辺は交互に接続してください", path);
            }
          }
        }
        if (model?.checkShape) out.push(...model.checkShape(el, path));
        checkFill(el.fill, [...path, "fill"]);
        if (el.pageNumber && (path.length !== 4 || !el.text || !el.textBox || el.geometry !== "rect"))
          report("error", "page-number-slot", "ページ番号はスライド直下のテキストボックスに設定してください", path);
        if (el.routing && (el.geometry !== "line" || el.text))
          report("error", "invalid-routing", "経路は文字のない線に設定してください", path);
        if (el.connections) {
          if (!isLineGeometry(el.geometry) || el.text)
            report("error", "invalid-connection", "接続は文字のない線・コネクタに設定してください", path);
          for (const side of ["start", "end"] as const) {
            const ref = el.connections[side];
            if (!ref) continue;
            const target = siblings.find((target) => target.id === ref.elementId && isConnectionTarget(target));
            if (!target) report("error", "invalid-connection", "同じ階層の図形に接続してください", path);
            else {
              const expected = connectionPoint(target, ref.side),
                actual = lineEndpoints(el)[side];
              if (Math.abs(expected.x - actual.x) > 1 || Math.abs(expected.y - actual.y) > 1)
                report("error", "connection-position", "線の端点と接続先の位置が一致しません", path);
            }
          }
        }
        if (el.textBox && el.geometry !== "rect") {
          report("error", "textbox-geometry", "テキストボックスの形は rect に限ります", [...path, "geometry"]);
        }
        if (el.dateField && el.placeholder?.kind !== "date")
          report("error", "date-field-slot", "自動の日付は日付の入力枠に設定してください", [...path, "dateField"]);
        if (el.geometry === "line" && el.text) {
          report("warning", "line-with-text", "線にはテキストを表示できません", [...path, "text"]);
        }
        break;
      case "image":
        if (!assetIds.has(el.assetId)) {
          report("error", "missing-asset", `アセットが見つかりません: ${el.assetId}`, [...path, "assetId"]);
        }
        if (svgIds.has(el.assetId)) reportRasterOnly([...path, "assetId"]);
        if (el.vectorAssetId && !svgIds.has(el.vectorAssetId))
          report("error", "missing-asset", `SVGのアセットが見つかりません: ${el.vectorAssetId}`, [...path, "vectorAssetId"]);
        if (el.geometry && isLineGeometry(el.geometry))
          report("error", "invalid-image-geometry", "線の形では画像を切り抜けません", [...path, "geometry"]);
        if (el.crop.left + el.crop.right >= 100000 || el.crop.top + el.crop.bottom >= 100000) {
          report("error", "invalid-crop", "トリミングで画像がすべて削られます", [...path, "crop"]);
        }
        break;
      case "table": {
        for (const [i, row] of el.rows.entries()) checkId(row.id, [...path, "rows", i, "id"]);
        for (const [i, column] of el.columns.entries()) checkId(column.id, [...path, "columns", i, "id"]);
        for (const [i, cell] of el.cells.entries()) {
          checkFill(cell.fill, [...path, "cells", i, "fill"]);
          checkId(cell.id, [...path, "cells", i, "id"]);
        }
        const rows = el.rows.map((r) => r.height).length,
          columns = el.columns.map((c) => c.width).length;
        const occupied = new Set<number>();
        let invalid = false;
        for (const cell of el.cells) {
          if (cell.row + cell.rowSpan > rows || cell.column + cell.columnSpan > columns) {
            invalid = true;
            continue;
          }
          for (let r = cell.row; r < cell.row + cell.rowSpan; r++)
            for (let c = cell.column; c < cell.column + cell.columnSpan; c++) {
              const key = r * columns + c;
              if (occupied.has(key)) invalid = true;
              occupied.add(key);
            }
        }
        if (invalid || occupied.size !== rows * columns)
          report("error", "invalid-table-grid", "セルの重複・欠落または結合範囲のはみ出しがあります", path);
        if (
          el.columns.map((c) => c.width).reduce((a, b) => a + b, 0) !== el.frame.cx ||
          el.rows.map((r) => r.height).reduce((a, b) => a + b, 0) !== el.frame.cy
        )
          report("error", "invalid-table-size", "行列の寸法の合計が表の枠と一致しません", path);
        // graphicFrameには図形と同じ回転・反転を保存できないため、無視せず拒否する。
        if (el.frame.rot || el.frame.flipH || el.frame.flipV)
          report("error", "invalid-table-transform", "表自体の回転・反転は未対応です", path);
        break;
      }
      case "custom":
        if (el.frameConstraint === "axisAligned" && (el.frame.rot || el.frame.flipH || el.frame.flipV))
          report("error", "invalid-element-transform", "この独自要素の枠は回転・反転できません", path);
        break;
      case "group":
        if (el.binding) {
          const children = new Set(el.children.map((child) => child.id));
          for (const [role, id] of Object.entries(el.binding.elements))
            if (!children.has(id))
              report("error", "missing-group-child", "グループの拡張が参照する子がありません", [...path, "binding", "elements", role]);
        }
        for (const [i, child] of el.children.entries()) visit(child, [...path, "children", i], el.children);
        break;
    }
  };

  if (!onlySlides && deck.defaultMasterLayoutId && !deck.masterLayouts?.some((layout) => layout.id === deck.defaultMasterLayoutId))
    report("error", "missing-layout", "追加時の既定レイアウトがありません", ["defaultMasterLayoutId"]);
  for (const [kind, surfaces] of [
    ["masters", onlySlides ? [] : (deck.masters ?? [])],
    ["masterLayouts", onlySlides ? [] : (deck.masterLayouts ?? [])],
  ] as const) {
    for (const [index, surface] of surfaces.entries()) {
      checkId(surface.id, [kind, index, "id"]);
      const master = "masterId" in surface ? deck.masters?.find((m) => m.id === surface.masterId) : undefined;
      if ("masterId" in surface && !master) report("error", "missing-master", "レイアウトのマスターがありません", [kind, index]);
      checkBackground(surface.background, [kind, index, "background"]);
      for (const [ei, el] of surface.elements.entries()) {
        visit(el, [kind, index, "elements", ei], surface.elements);
        if (el.placeholder && (el.type !== "shape" || !el.text))
          report("error", "master-placeholder", "原本の入力枠は文字を持つ図形にしてください", [kind, index, "elements", ei]);
        if (
          el.placeholder?.sourceId &&
          !master?.elements.some((p) => p.id === el.placeholder!.sourceId && p.placeholder?.kind === el.placeholder!.kind)
        )
          report("error", "missing-placeholder", "対応するマスターの入力枠がありません", [kind, index, "elements", ei]);
      }
      if (surface.elements.filter((e) => e.type === "shape" && e.pageNumber).length > 1)
        report("error", "page-number-slot", "番号枠は原本に1つまでです", [kind, index]);
    }
  }
  yield out;
  out = [];
  for (const [si, slide] of deck.slides.entries()) {
    if (onlySlides && !onlySlides.has(slide.id)) continue;
    checkId(slide.id, ["slides", si, "id"]);
    checkBackground(slide.background, ["slides", si, "background"]);
    const design = deck.masterLayouts?.find((l) => l.id === slide.masterLayoutId);
    if (slide.masterLayoutId && !design) report("error", "missing-layout", "スライドのレイアウトがありません", ["slides", si]);
    const sources = new Set<string>();
    for (const el of slide.elements)
      if (el.placeholder?.sourceId) {
        const source = design?.elements.find((p) => p.id === el.placeholder!.sourceId && p.placeholder?.kind === el.placeholder!.kind);
        if (!source || sources.has(el.placeholder.sourceId))
          report("error", "missing-placeholder", "入力枠の原本が存在しないか対応が重複しています", ["slides", si, "elements"]);
        sources.add(el.placeholder.sourceId);
      }
    for (const [ei, el] of slide.elements.entries()) visit(el, ["slides", si, "elements", ei], slide.elements);
    if (slide.elements.filter((el) => el.type === "shape" && el.pageNumber).length > 1)
      report("error", "page-number-slot", "ページ番号枠はスライドに1つまでです", ["slides", si]);
    if (slide.layout) {
      const seen = new Set<string>();
      let count = 0;
      const layoutError = (message: string) => report("error", "invalid-layout", message, ["slides", si, "layout"]);
      const visitLayout = (node: FlowLayout, depth: number, parent?: FlowLayout): void => {
        if (++count > 1000 || depth > 12) {
          layoutError("レイアウトは1000ノード・12階層以内にしてください");
          return;
        }
        if (parent?.type !== "absolute" && (node.x !== undefined || node.y !== undefined))
          layoutError("x・yはabsoluteの子だけに指定できます");
        if (parent?.type === "absolute" && node.width === undefined) layoutError("absoluteの子にはwidthを指定してください");
        if (node.width === 0 || node.height === 0) layoutError("配置の幅・高さは正の整数にしてください");
        if (node.type === "element") {
          const el = slide.elements.find((el) => el.id === node.elementId);
          if (!el || !supportsFlowLayout(el)) layoutError("配置対象は同じスライド直下の図形・画像・独自要素にしてください");
          if (el?.type === "shape" && el.pageNumber) layoutError("ページ番号は本文の自動配置に含められません");
          if (seen.has(node.elementId)) layoutError("同じ要素を配置構造に複数回含めることはできません");
          seen.add(node.elementId);
        } else {
          if (node.widths && (node.type !== "columns" || node.widths.length !== node.children.length))
            layoutError("widthsはcolumnsの子の数に合わせてください");
          if (node.columns !== undefined && node.type !== "grid") layoutError("columnsはgridだけに指定できます");
          for (const child of node.children) visitLayout(child, depth + 1, node);
        }
      };
      visitLayout(slide.layout, 0);
    }
    const titles = slide.elements.filter((el) => el.role === "title").length;
    if (titles > 1) report("warning", "multiple-titles", "タイトルの役割を持つ要素が複数あります", ["slides", si]);
    yield out;
    out = [];
  }
}
