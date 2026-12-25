// The menu of the shapes that a person can put on the slide.
import { CONNECTOR_NAMES, type Insertion } from "@ptica/canvas";
import { BASIC_GEOMETRIES } from "@ptica/core";
import type { PresetGeometry } from "@ptica/core/app-api";
import type { ConnectorKind } from "@ptica/core/engine";
import { icon } from "./editor-shell.ts";
import { type ControlKeys, iconButton, propertyIcon, tooltip } from "./icon-controls.ts";
import { connectorPreview } from "./line-preview.ts";
import { SHAPE_CATALOG, shapePicture } from "./shape-catalog.ts";
import type { ViewChoices } from "./view-storage.ts";

interface GalleryOptions {
  /** The geometries besides the basic ones. */
  readonly geometries?: readonly PresetGeometry[];
  /** Drawing tools of extensions, below the shapes. */
  readonly tools?: readonly { readonly label: string; readonly title?: string | undefined; run(): void }[];
  /** Remembers the shapes that the person used. */
  readonly choices?: ViewChoices;
  /** `after` is for a shape that is on the slide. */
  insert(insertion: Insertion, after: () => void): void;
}
interface Offered {
  readonly id: string;
  readonly label: string;
  readonly category: string;
  readonly insertion: Insertion;
  readonly keys?: ControlKeys | undefined;
  picture(doc: Document): Node;
}

const CATEGORIES = [...new Set(SHAPE_CATALOG.map(({ category }) => category))];
/** The lines have one entry for each kind, as the bubble offers them. Its presets are for the drawings of other programs. */
const LINES = "線・コネクタ";
const lines = (Object.entries(CONNECTOR_NAMES) as [ConnectorKind, string][]).map(
  ([connector, label]): Offered => ({
    id: `line:${connector}`,
    label,
    category: LINES,
    insertion: { kind: "line", connector },
    keys: connector === "straight" ? "insertLine" : undefined,
    picture: (doc) => connectorPreview(doc, connector),
  }),
);
const KEYS: Partial<Record<PresetGeometry, ControlKeys>> = { rect: "insertRectangle", ellipse: "insertEllipse" };

/** The shapes that the person used last, by their IDs. */
interface ShapeChoices {
  recent: string[];
}
const RECENT = "shapes";
/** One row of them. */
const RECENT_COUNT = 7;

/**
 * Offers the shapes that the person used last, then all by their category, with a field that finds them by the name or the
 * category. Returns the field.
 */
export function shapeGallery(host: HTMLElement, { geometries = [], tools = [], choices, insert }: GalleryOptions): HTMLInputElement {
  const doc = host.ownerDocument;
  const known = new Set<string>([...BASIC_GEOMETRIES, ...geometries]);
  const offered = CATEGORIES.flatMap((category): Offered[] =>
    category === LINES
      ? lines
      : SHAPE_CATALOG.filter((shape) => shape.category === category && known.has(shape.geometry)).map(({ geometry, label }) => ({
          id: geometry,
          label,
          category,
          insertion: { kind: "shape", geometry },
          keys: KEYS[geometry],
          picture: (doc) => shapePicture(doc, geometry),
        })),
  );
  const kept = choices?.read<ShapeChoices>(RECENT)?.recent;
  const recent = Array.isArray(kept) ? kept.filter((id): id is string => typeof id === "string") : [];
  const choose = ({ id, insertion }: Offered) =>
    insert(insertion, () => choices?.write(RECENT, { recent: [id, ...recent.filter((other) => other !== id)].slice(0, RECENT_COUNT) }));

  const search = doc.createElement("input");
  search.type = "search";
  search.placeholder = "図形を検索";
  search.setAttribute("aria-label", "図形を検索");
  const field = doc.createElement("div");
  field.className = "pg-control pg-shape-search";
  field.append(propertyIcon(doc, "search"), search);
  const gallery = doc.createElement("div");
  gallery.className = "pg-shape-gallery";
  gallery.setAttribute("role", "group");
  gallery.setAttribute("aria-label", "図形一覧");

  const section = (title: string, shapes: readonly Offered[]): HTMLElement => {
    const node = doc.createElement("section"),
      heading = doc.createElement("h3"),
      grid = doc.createElement("div");
    heading.textContent = title;
    grid.className = "pg-shape-grid";
    for (const shape of shapes) {
      const button = iconButton(doc, `${shape.label}を挿入`, [shape.picture(doc)], () => choose(shape), shape.keys);
      button.title = tooltip(doc, shape.label, shape.keys);
      button.dataset.shape = shape.id;
      button.tabIndex = -1;
      grid.append(button);
    }
    node.append(heading, grid);
    return node;
  };
  const empty = doc.createElement("p");
  empty.className = "pg-field-help";
  empty.textContent = "一致する図形がありません";
  const draw = () => {
    const query = search.value.normalize("NFKC").trim().toLowerCase();
    const found = query ? offered.filter(({ id, label, category }) => `${label} ${category} ${id}`.toLowerCase().includes(query)) : offered;
    const used = query ? [] : recent.flatMap((id) => offered.find((shape) => shape.id === id) ?? []);
    const sections = [...new Set(found.map(({ category }) => category))].map((category) =>
      section(
        category,
        found.filter((shape) => shape.category === category),
      ),
    );
    gallery.replaceChildren(...(used.length ? [section("最近使った図形", used)] : []), ...(sections.length ? sections : [empty]));
    const first = gallery.querySelector("button");
    if (first) first.tabIndex = 0;
  };
  draw();
  search.addEventListener("input", draw);

  const reach = (button: HTMLButtonElement | undefined) => {
    if (!button) return;
    for (const other of gallery.querySelectorAll<HTMLButtonElement>('button[tabindex="0"]')) other.tabIndex = -1;
    button.tabIndex = 0;
    button.focus();
  };
  search.addEventListener("keydown", (event) => {
    if (event.isComposing) return;
    const first = gallery.querySelector("button");
    if (event.key === "Enter" && search.value.trim()) first?.click();
    else if (event.key === "ArrowDown") reach(first ?? undefined);
    else return;
    event.preventDefault();
  });
  gallery.addEventListener("keydown", (event) => {
    const buttons = [...gallery.querySelectorAll("button")];
    const index = buttons.indexOf(event.target as HTMLButtonElement);
    if (index < 0) return;
    const moves: Record<string, () => HTMLButtonElement | undefined> = {
      ArrowLeft: () => buttons[index - 1],
      ArrowRight: () => buttons[index + 1],
      ArrowUp: () => inNextRow(buttons.slice(0, index).reverse(), buttons[index]!),
      ArrowDown: () => inNextRow(buttons.slice(index + 1), buttons[index]!),
      Home: () => buttons[0],
      End: () => buttons.at(-1),
    };
    const move = moves[event.key];
    if (!move) return;
    event.preventDefault();
    const next = move();
    if (!next && event.key === "ArrowUp") search.focus();
    else reach(next);
  });
  host.append(field, gallery);
  for (const tool of tools) {
    const button = doc.createElement("button");
    button.type = "button";
    button.className = "pg-popover-row";
    if (tool.title) button.title = tool.title;
    button.append(icon(doc, "edit"), tool.label);
    button.addEventListener("click", () => tool.run());
    host.append(button);
  }
  return search;
}

/** The button in the first row of the others that is nearest to the column of one. */
function inNextRow(others: readonly HTMLButtonElement[], from: HTMLButtonElement): HTMLButtonElement | undefined {
  const { top, left } = from.getBoundingClientRect();
  const boxes = others.map((button) => ({ button, box: button.getBoundingClientRect() })).filter(({ box }) => Math.abs(box.top - top) > 1);
  const row = boxes.filter(({ box }) => Math.abs(box.top - boxes[0]!.box.top) <= 1);
  return row.toSorted((a, b) => Math.abs(a.box.left - left) - Math.abs(b.box.left - left))[0]?.button;
}
