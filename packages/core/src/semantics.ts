import { elementAssetIds, fillAssetIds } from "./asset-references.ts";
import type { ModelValidation } from "./check-schemas.ts";
import { connectionPoint, lineEndpoints } from "./connectors.ts";
import type { Deck, Fill, FlowLayout, SlideElement } from "./drawing-view.ts";
import { isConnectionTarget, supportsFlowLayout } from "./element-traits.ts";
import { isLineGeometry, shapeGeometry } from "./preset-geometry.ts";
import { isSnapshot } from "./snapshot.ts";
import type { Diagnostic } from "./validate.ts";

/** Asset references of frozen elements. An edit keeps the unchanged elements, so each check collects only the changed ones. */
const elementAssets = new WeakMap<SlideElement, readonly string[]>();
function referencedAssets(el: SlideElement): readonly string[] {
  const cached = elementAssets.get(el);
  if (cached) return cached;
  const ids = elementAssetIds(el);
  if (isSnapshot(el)) elementAssets.set(el, ids);
  return ids;
}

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
 * Semantic checks of the document. With onlySlides, the document-wide checks are skipped and only the given slides are
 * checked. The caller makes sure that the skipped checks still hold (unchangedOutside in validate.ts).
 */
export function* semanticChecks(deck: Deck, onlySlides?: ReadonlySet<string>, model?: ModelValidation): Generator<Diagnostic[]> {
  let out: Diagnostic[] = [];
  const report = (severity: Diagnostic["severity"], code: string, message: string, path: (string | number)[]) =>
    out.push({ severity, code, message, path });

  // A custom element can reference an element on any slide or template, even when only some slides are checked. Collect
  // the IDs only when an element has such a reference, since a move of a chart is checked on every step of a drag.
  let allElements: Set<string> | undefined;
  const collectElements = (elements: SlideElement[], into: Set<string>) => {
    for (const el of elements) {
      into.add(el.id);
      if (el.type === "group") collectElements(el.children, into);
    }
  };
  const elementIds = () => {
    if (!allElements) {
      allElements = new Set();
      for (const surface of [...deck.slides, ...(deck.masters ?? []), ...(deck.masterLayouts ?? [])])
        collectElements(surface.elements, allElements);
    }
    return allElements;
  };
  const ids = new Set<string>();
  const checkId = (id: string, path: (string | number)[]) => {
    if (ids.has(id)) report("error", "duplicate-id", `Duplicate ID: ${id}`, path);
    ids.add(id);
  };

  if (!onlySlides && deck.sections?.length) {
    const actual = deck.sections.flatMap((s) => s.slideIds);
    if (actual.length !== deck.slides.length || actual.some((id, i) => id !== deck.slides[i]?.id))
      report("error", "section-order", "Sections must partition every slide exactly once in document order.", ["sections"]);
    for (const [i, section] of deck.sections.entries()) checkId(section.id, ["sections", i, "id"]);
  }
  if (!onlySlides) for (const [i, asset] of deck.assets.entries()) checkId(asset.id, ["assets", i, "id"]);
  const assetIds = assetIdSet(deck.assets);

  const svgIds = svgAssetIds(deck.assets);
  // PPTXの塗り・箇条書きはSVGを持てず、代替のPNGもないので、SVGは画像要素の vectorAssetId からだけ使う。
  const reportRasterOnly = (path: (string | number)[]) =>
    report("error", "svg-asset-reference", "Reference an SVG asset only through vectorAssetId on an image element.", path);
  const checkFill = (fill: Fill, path: (number | string)[]) => {
    const focus = fill.kind === "gradient" && fill.path?.focus;
    if (focus && !model?.acceptsFocusArea && (focus.left + focus.right !== 100000 || focus.top + focus.bottom !== 100000))
      report("error", "basic-gradient", "Specify a single focal point for a radial gradient.", path);
  };
  const checkBackground = (fill: Fill, path: (string | number)[]) => {
    checkFill(fill, path);
    for (const id of fillAssetIds(fill)) {
      if (!assetIds.has(id)) report("error", "missing-asset", `Asset not found: ${id}`, path);
      if (svgIds.has(id)) reportRasterOnly(path);
    }
  };
  // This runs for every element on the edited slide at each edit, so build paths only when reporting.
  const visit = (el: SlideElement, path: (string | number)[], siblings: SlideElement[]) => {
    if (ids.has(el.id)) report("error", "duplicate-id", `Duplicate ID: ${el.id}`, [...path, "id"]);
    ids.add(el.id);
    if (el.placeholder && (path.length !== 4 || el.type === "group"))
      report("error", "nested-placeholder", "Groups cannot contain placeholders.", path);
    const referenced = el.type === "shape" || el.type === "table" || el.type === "custom" ? referencedAssets(el) : [];
    for (const id of referenced) if (!assetIds.has(id)) report("error", "missing-asset", `Asset not found: ${id}`, path);
    if (el.type === "shape" || el.type === "table") for (const id of referenced) if (svgIds.has(id)) reportRasterOnly(path);
    if (el.type === "custom")
      for (const body of Object.values(el.textSlots ?? {}))
        for (const p of body.paragraphs) if (p.bullet.kind === "image" && svgIds.has(p.bullet.assetId)) reportRasterOnly(path);
    if (el.type === "custom")
      for (const ref of Object.values(el.references.elements))
        if (!elementIds().has(ref)) report("error", "missing-element-reference", `Custom element reference not found: ${ref}`, path);
    switch (el.type) {
      case "shape":
        if (el.routing === "auto" && !el.connectorPath)
          report("error", "invalid-connector-path", "Missing automatic polyline vertices.", path);
        if (el.connectorPath) {
          const route = el.connectorPath;
          if (route.points.length < 4 && el.routing !== "auto")
            report("error", "invalid-connector-path", "A manual path requires at least four vertices.", path);
          if (!shapeGeometry(el).startsWith("bentConnector") || el.text)
            report("error", "invalid-connector-path", "Set a vertex path on a polyline without text.", path);
          for (let i = 0; i < route.points.length; i++) {
            const p = route.points[i]!;
            if (p.x < 0 || p.y < 0 || p.x > route.width || p.y > route.height)
              report("error", "invalid-connector-path", "Bends must lie within the path coordinate range.", path);
            if (i) {
              const axis = (i - 1) % 2 === 0 ? route.axis : route.axis === "x" ? "y" : "x",
                normal = axis === "x" ? "y" : "x";
              if (p[normal] !== route.points[i - 1]![normal])
                report("error", "invalid-connector-path", "Alternate horizontal and vertical segments in a polyline.", path);
            }
          }
        }
        if (model?.checkShape) out.push(...model.checkShape(el, path));
        if (el.fill.kind === "gradient") checkFill(el.fill, [...path, "fill"]);
        if (el.pageNumber && (path.length !== 4 || !el.text || !el.textBox || el.geometry !== "rect"))
          report("error", "page-number-slot", "Set the page number on a top-level slide text box.", path);
        if (el.routing && (el.geometry !== "line" || el.text))
          report("error", "invalid-routing", "Set a path on a line without text.", path);
        if (el.connections) {
          if (!isLineGeometry(el.geometry) || el.text)
            report("error", "invalid-connection", "Set a connection on a line or connector without text.", path);
          for (const side of ["start", "end"] as const) {
            const ref = el.connections[side];
            if (!ref) continue;
            const target = siblings.find((target) => target.id === ref.elementId && isConnectionTarget(target));
            if (!target) report("error", "invalid-connection", "Connect shapes at the same level.", path);
            else {
              const expected = connectionPoint(target, ref.side),
                actual = lineEndpoints(el)[side];
              if (Math.abs(expected.x - actual.x) > 1 || Math.abs(expected.y - actual.y) > 1)
                report("error", "connection-position", "The line endpoint differs from the connection target position.", path);
            }
          }
        }
        if (el.attachedTo && !siblings.some((target) => target.id === el.attachedTo!.elementId && target.type === "image"))
          report("error", "invalid-attachment", `Attached image not found at the same level: ${el.attachedTo.elementId}`, [
            ...path,
            "attachedTo",
          ]);
        if (el.textBox && el.geometry !== "rect") {
          report("error", "textbox-geometry", "A text box requires rect geometry.", [...path, "geometry"]);
        }
        if (el.dateField && el.placeholder?.kind !== "date")
          report("error", "date-field-slot", "Set automatic dates on a date placeholder.", [...path, "dateField"]);
        if (el.geometry === "line" && el.text) {
          report("warning", "line-with-text", "A line cannot display text.", [...path, "text"]);
        }
        break;
      case "image":
        if (!assetIds.has(el.assetId)) {
          report("error", "missing-asset", `Asset not found: ${el.assetId}`, [...path, "assetId"]);
        }
        if (svgIds.has(el.assetId)) reportRasterOnly([...path, "assetId"]);
        if (el.vectorAssetId && !svgIds.has(el.vectorAssetId))
          report("error", "missing-asset", `SVG asset not found: ${el.vectorAssetId}`, [...path, "vectorAssetId"]);
        if (el.geometry && isLineGeometry(el.geometry))
          report("error", "invalid-image-geometry", "Cannot use line geometry for an image crop.", [...path, "geometry"]);
        if (el.crop.left + el.crop.right >= 100000 || el.crop.top + el.crop.bottom >= 100000) {
          report("error", "invalid-crop", "The crop removes the entire image.", [...path, "crop"]);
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
          report("error", "invalid-table-grid", "Duplicate or missing cells, or a merged range extends outside the table.", path);
        if (
          el.columns.map((c) => c.width).reduce((a, b) => a + b, 0) !== el.frame.cx ||
          el.rows.map((r) => r.height).reduce((a, b) => a + b, 0) !== el.frame.cy
        )
          report("error", "invalid-table-size", "Row or column totals differ from the table frame.", path);
        // graphicFrameには図形と同じ回転・反転を保存できないため、無視せず拒否する。
        if (el.frame.rot || el.frame.flipH || el.frame.flipV)
          report("error", "invalid-table-transform", "Table frames do not support rotation or reflection.", path);
        break;
      }
      case "custom":
        if (el.frameConstraint === "axisAligned" && (el.frame.rot || el.frame.flipH || el.frame.flipV))
          report("error", "invalid-element-transform", "This custom element frame does not support rotation or reflection.", path);
        break;
      case "group":
        if (el.binding) {
          const children = new Set(el.children.map((child) => child.id));
          for (const [role, id] of Object.entries(el.binding.elements))
            if (!children.has(id))
              report("error", "missing-group-child", "The group extension references a missing child.", [
                ...path,
                "binding",
                "elements",
                role,
              ]);
        }
        for (const [i, child] of el.children.entries()) visit(child, [...path, "children", i], el.children);
        break;
    }
  };

  if (!onlySlides && deck.defaultMasterLayoutId && !deck.masterLayouts?.some((layout) => layout.id === deck.defaultMasterLayoutId))
    report("error", "missing-layout", "Default layout for new slides not found.", ["defaultMasterLayoutId"]);
  for (const [kind, surfaces] of [
    ["masters", onlySlides ? [] : (deck.masters ?? [])],
    ["masterLayouts", onlySlides ? [] : (deck.masterLayouts ?? [])],
  ] as const) {
    for (const [index, surface] of surfaces.entries()) {
      checkId(surface.id, [kind, index, "id"]);
      const master = "masterId" in surface ? deck.masters?.find((m) => m.id === surface.masterId) : undefined;
      if ("masterId" in surface && !master) report("error", "missing-master", "The layout references a missing master.", [kind, index]);
      checkBackground(surface.background, [kind, index, "background"]);
      for (const [ei, el] of surface.elements.entries()) {
        visit(el, [kind, index, "elements", ei], surface.elements);
        if (el.placeholder && (el.type !== "shape" || !el.text))
          report("error", "master-placeholder", "Define master placeholders as shapes containing text.", [kind, index, "elements", ei]);
        if (
          el.placeholder?.sourceId &&
          !master?.elements.some((p) => p.id === el.placeholder!.sourceId && p.placeholder?.kind === el.placeholder!.kind)
        )
          report("error", "missing-placeholder", "Matching master placeholder not found.", [kind, index, "elements", ei]);
      }
      if (surface.elements.filter((e) => e.type === "shape" && e.pageNumber).length > 1)
        report("error", "page-number-slot", "A master or layout supports at most one number placeholder.", [kind, index]);
    }
  }
  yield out;
  out = [];
  for (const [si, slide] of deck.slides.entries()) {
    if (onlySlides && !onlySlides.has(slide.id)) continue;
    checkId(slide.id, ["slides", si, "id"]);
    checkBackground(slide.background, ["slides", si, "background"]);
    const design = deck.masterLayouts?.find((l) => l.id === slide.masterLayoutId);
    if (slide.masterLayoutId && !design) report("error", "missing-layout", "The slide references a missing layout.", ["slides", si]);
    const sources = new Set<string>();
    for (const el of slide.elements)
      if (el.placeholder?.sourceId) {
        const source = design?.elements.find((p) => p.id === el.placeholder!.sourceId && p.placeholder?.kind === el.placeholder!.kind);
        if (!source || sources.has(el.placeholder.sourceId))
          report("error", "missing-placeholder", "Missing placeholder source or duplicate placeholder mapping.", [
            "slides",
            si,
            "elements",
          ]);
        sources.add(el.placeholder.sourceId);
      }
    for (const [ei, el] of slide.elements.entries()) visit(el, ["slides", si, "elements", ei], slide.elements);
    if (slide.elements.filter((el) => el.type === "shape" && el.pageNumber).length > 1)
      report("error", "page-number-slot", "A slide supports at most one page-number placeholder.", ["slides", si]);
    if (slide.layout) {
      const seen = new Set<string>();
      let count = 0;
      const layoutError = (message: string) => report("error", "invalid-layout", message, ["slides", si, "layout"]);
      const visitLayout = (node: FlowLayout, depth: number, parent?: FlowLayout): void => {
        if (++count > 1000 || depth > 12) {
          layoutError("Limit the layout to 1000 nodes and 12 levels.");
          return;
        }
        if (parent?.type !== "absolute" && (node.x !== undefined || node.y !== undefined))
          layoutError("Only children of absolute containers accept x and y.");
        if (parent?.type === "absolute" && node.width === undefined) layoutError("Supply width on children of absolute containers.");
        if (node.width === 0 || node.height === 0) layoutError("Layout width and height must be positive integers.");
        if (node.type === "element") {
          const el = slide.elements.find((el) => el.id === node.elementId);
          if (!el || !supportsFlowLayout(el))
            layoutError("Layout targets must be top-level shapes, images, or custom elements on the same slide.");
          if (el?.type === "shape" && el.pageNumber) layoutError("Page numbers cannot participate in automatic content layout.");
          if (seen.has(node.elementId)) layoutError("An element can occur only once in a layout structure.");
          seen.add(node.elementId);
        } else {
          if (node.widths && (node.type !== "columns" || node.widths.length !== node.children.length))
            layoutError("Supply one width per child of a columns container.");
          if (node.columns !== undefined && node.type !== "grid") layoutError("Only a grid accepts columns.");
          for (const child of node.children) visitLayout(child, depth + 1, node);
        }
      };
      visitLayout(slide.layout, 0);
    }
    const titles = slide.elements.filter((el) => el.role === "title").length;
    if (titles > 1) report("warning", "multiple-titles", "Multiple elements have the title role.", ["slides", si]);
    yield out;
    out = [];
  }
}
