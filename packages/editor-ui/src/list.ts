// The list of a field that offers values, alike in the panel and in the bubble.
import { fieldChevron, iconButton, propertyIcon } from "./icon-controls.ts";
import { openPopovers, Popover } from "./popover.ts";
import { editorRoot } from "./property-edit.ts";

export interface ListItem {
  readonly value: string;
  readonly label: string;
  /** A picture of the value, beside its name. */
  readonly picture?: ((doc: Document) => Node) | undefined;
  /** The heading above the items of the same group. */
  readonly group?: string | undefined;
  readonly title?: string | undefined;
  /** A CSS font family to show the name in. */
  readonly font?: string | undefined;
  /** The value that the document has, and that a list does not offer otherwise. A line sets it apart from the others. */
  readonly unlisted?: boolean;
}
interface ListOptions {
  readonly label: string;
  readonly items: readonly ListItem[];
  /** The value that holds, or undefined when the values of the selection differ. */
  readonly value: string | undefined;
  /** Filters a long list by name, with a field that says this. */
  readonly search?: string | undefined;
  /** Shows the pictures above their names, in this many columns. */
  readonly columns?: number | undefined;
  choose(value: string): void;
}

/** How long the letters typed on a list count as one word. */
const WORD_MS = 700;

/** Fills host with the values and marks the one that holds. The arrows move, Enter chooses, and letters find a name. */
export function listBox(host: HTMLElement, { label, items, value, search, columns, choose }: ListOptions): { focus(): void } {
  const doc = host.ownerDocument,
    view = doc.defaultView!;
  const id = `pg-list-${crypto.randomUUID()}`;
  const list = doc.createElement("div");
  list.className = columns ? "pg-list pg-list-grid" : "pg-list";
  if (columns) list.style.setProperty("--pg-columns", String(columns));
  list.id = id;
  // A search field keeps the focus, and otherwise Tab comes back to the list from what is below it.
  list.tabIndex = search === undefined ? 0 : -1;
  list.setAttribute("role", "listbox");
  list.setAttribute("aria-label", label);
  const field = search === undefined ? undefined : doc.createElement("input");
  if (field && search !== undefined) {
    field.type = "text";
    field.placeholder = search;
    field.setAttribute("role", "combobox");
    field.setAttribute("aria-label", `${label}を名前で探す`);
    field.setAttribute("aria-controls", id);
    field.setAttribute("aria-expanded", "true");
    const frame = doc.createElement("div");
    frame.className = "pg-control pg-list-search";
    frame.append(propertyIcon(doc, "search"), field);
    host.append(frame);
  }
  host.append(list);
  const focused = field ?? list;
  let shown: { item: ListItem; node: HTMLElement }[] = [];
  let active = -1;

  const show = (index: number) => {
    shown[active]?.node.removeAttribute("data-active");
    active = index;
    const node = shown[index]?.node;
    if (!node) {
      focused.removeAttribute("aria-activedescendant");
      return;
    }
    node.dataset.active = "true";
    focused.setAttribute("aria-activedescendant", node.id);
    node.scrollIntoView?.({ block: "nearest" });
  };
  const draw = (offered: readonly ListItem[]) => {
    let group: string | undefined;
    let parent: HTMLElement = list;
    list.replaceChildren();
    shown = offered.map((item, index) => {
      if (item.group !== group || !index) {
        group = item.group;
        parent = list;
        if (group !== undefined) {
          parent = doc.createElement("div");
          parent.className = "pg-list-group";
          parent.setAttribute("role", "group");
          parent.setAttribute("aria-label", group);
          const heading = doc.createElement("div");
          heading.className = "pg-list-heading";
          heading.setAttribute("aria-hidden", "true");
          heading.textContent = group;
          parent.append(heading);
          list.append(parent);
        }
      }
      const node = doc.createElement("div");
      node.className = "pg-list-item";
      node.id = `${id}-${index}`;
      node.dataset.value = item.value;
      node.setAttribute("role", "option");
      node.setAttribute("aria-label", item.label);
      node.setAttribute("aria-selected", String(item.value === value));
      if (item.title) node.title = item.title;
      if (item.unlisted) node.dataset.unlisted = "true";
      const name = doc.createElement("span");
      name.className = "pg-list-name";
      name.textContent = item.label;
      if (item.font) name.style.fontFamily = item.font;
      if (columns) node.append(...(item.picture ? [item.picture(doc)] : []), name);
      else node.append(propertyIcon(doc, "check"), name, ...(item.picture ? [item.picture(doc)] : []));
      node.addEventListener("pointermove", () => {
        if (active !== index) show(index);
      });
      // The focus stays in the list, or in the text that is edited.
      node.addEventListener("mousedown", (event) => event.preventDefault());
      node.addEventListener("click", () => choose(item.value));
      parent.append(node);
      return { item, node };
    });
    if (!offered.length) {
      const note = doc.createElement("div");
      note.className = "pg-list-heading";
      note.textContent = "見つかりません";
      list.append(note);
    }
  };
  const current = () => shown.findIndex(({ item }) => item.value === value);
  draw(items);
  show(current());

  const starts = (text: string, from: number) => {
    const word = text.toLowerCase();
    for (let step = 0; step < shown.length; step++) {
      const index = (from + step) % shown.length;
      if (shown[index]!.item.label.toLowerCase().startsWith(word)) return index;
    }
    return -1;
  };
  let word = "";
  let wordEnds: number | undefined;
  focused.addEventListener("keydown", (event) => {
    if (event.isComposing || event.ctrlKey || event.metaKey) return;
    const last = shown.length - 1;
    const page = Math.max(1, Math.floor(list.clientHeight / (shown[0]?.node.offsetHeight || 28)) - 1);
    const moves: Record<string, number> = {
      ...(columns
        ? {
            ArrowRight: Math.min(last, active + 1),
            ArrowLeft: Math.max(0, active - 1),
            ArrowDown: active + columns <= last ? active + columns : active,
            ArrowUp: active - columns >= 0 ? active - columns : active,
          }
        : { ArrowDown: active < last ? active + 1 : 0, ArrowUp: active > 0 ? active - 1 : last }),
      PageDown: Math.min(last, active + page),
      PageUp: Math.max(0, active - page),
      ...(!field && { Home: 0, End: last }),
    };
    const next = moves[event.key];
    if (next !== undefined) show(next);
    else if (event.key === "Enter" || (!field && event.key === " " && !word)) {
      const item = shown[active]?.item;
      if (item) choose(item.value);
    } else if (!field && event.key.length === 1) {
      view.clearTimeout(wordEnds);
      wordEnds = view.setTimeout(() => {
        word = "";
      }, WORD_MS);
      // The same letter again goes to the next name that starts with it.
      const again = word === event.key;
      word = again ? word : word + event.key;
      const index = starts(word, again ? active + 1 : Math.max(0, active));
      if (index >= 0) show(index);
    } else return;
    event.preventDefault();
    event.stopPropagation();
  });
  field?.addEventListener("input", (event) => {
    event.stopPropagation();
    const text = field.value.trim().toLowerCase();
    draw(items.filter((item) => item.label.toLowerCase().includes(text)));
    show(text ? 0 : current());
  });
  return { focus: () => focused.focus({ preventScroll: true }) };
}

/** What the list of a control offers at the moment it opens. */
type ListSource = () => ListOptions;
const sources = new WeakMap<HTMLElement, ListSource>();

/** Opens the list of a control under its field, or closes it when it is open. */
export function openList(control: HTMLElement): void {
  const open = openPopovers(editorRoot(control)).find((popover) => popover.opener === control);
  if (open) {
    open.close(true);
    return;
  }
  const source = sources.get(control);
  if (!source) return;
  let drawn = "";
  const fill = (from: HTMLElement) => {
    const options = sources.get(from)?.();
    if (!options) {
      popover.close();
      return;
    }
    const next = JSON.stringify([options.value, options.items]);
    if (next === drawn) return;
    drawn = next;
    popover.element.replaceChildren();
    const box = listBox(popover.element, {
      ...options,
      choose: (value) => {
        popover.close(true);
        sources.get(popover.opener)?.().choose(value);
      },
    });
    popover.position();
    box.focus();
  };
  const popover = new Popover(control, {
    label: source().label,
    role: "group",
    className: "pg-list-popover",
    matchWidth: !source().columns,
    onFollow: fill,
  });
  fill(control);
}

/** Gives a control the list that openList opens. */
export function attachList(control: HTMLElement, source: ListSource): void {
  sources.set(control, source);
  control.setAttribute("aria-haspopup", "listbox");
  control.setAttribute("aria-expanded", "false");
}

/** The button in the field of an input that opens the list of its common values. */
export function listButton(input: HTMLInputElement): HTMLButtonElement {
  const doc = input.ownerDocument;
  const open = iconButton(doc, `${input.getAttribute("aria-label") ?? ""}の候補`, [fieldChevron(doc)]);
  open.classList.add("pg-field-list");
  open.tabIndex = -1;
  // The focus stays in the field, and what was typed there is not left.
  open.addEventListener("mousedown", (event) => event.preventDefault());
  open.addEventListener("click", (event) => {
    event.preventDefault();
    openList(input);
  });
  return open;
}
/** Offers common texts for an input, where the person can type others. Returns the field around it. */
export function textWithList(input: HTMLInputElement, texts: readonly string[]): HTMLElement {
  const doc = input.ownerDocument,
    view = doc.defaultView!;
  const field = doc.createElement("span");
  field.className = "pg-control";
  input.replaceWith(field);
  attachList(input, () => ({
    label: input.getAttribute("aria-label") ?? "",
    items: texts.map((text) => ({ value: text, label: text })),
    value: input.value,
    choose: (text) => {
      if (input.value === text) return;
      input.value = text;
      for (const type of ["input", "change"]) input.dispatchEvent(new view.Event(type, { bubbles: true }));
    },
  }));
  input.addEventListener("keydown", (event) => {
    if (event.key !== "ArrowDown" || event.isComposing) return;
    event.preventDefault();
    event.stopPropagation();
    openList(input);
  });
  field.append(input, listButton(input));
  return field;
}

interface ListSelectOptions {
  /** A picture for each value, in the closed field too. */
  readonly picture?: ((value: string, doc: Document) => Node) | undefined;
  readonly search?: string | undefined;
  readonly columns?: number | undefined;
}

/**
 * Shows the options of a select in our list in place of that of the browser. The select stays: it holds the value and
 * sends its change event. Returns the field around it.
 */
export function listSelect(select: HTMLSelectElement, { picture, search, columns }: ListSelectOptions = {}): HTMLElement {
  const doc = select.ownerDocument,
    view = doc.defaultView!;
  const field = doc.createElement("span");
  field.className = "pg-control pg-select";
  select.replaceWith(field);
  field.append(select);
  if (picture) {
    const shown = doc.createElement("span");
    shown.className = "pg-select-picture";
    shown.setAttribute("aria-hidden", "true");
    field.prepend(shown);
    const update = () => shown.replaceChildren(...(select.value ? [picture(select.value, doc)] : []));
    select.addEventListener("change", update);
    update();
  }
  field.append(fieldChevron(doc));
  attachList(select, () => ({
    label: select.getAttribute("aria-label") ?? "",
    value: select.value,
    search,
    columns,
    items: [...select.options]
      .filter((option) => !option.disabled)
      .map((option) => ({
        value: option.value,
        label: option.textContent ?? "",
        ...(option.title && { title: option.title }),
        ...(option.style.fontFamily && { font: option.style.fontFamily }),
        ...(option.dataset.unlisted && { unlisted: true }),
        ...(option.parentElement instanceof view.HTMLOptGroupElement && { group: option.parentElement.label }),
        ...(picture && { picture: () => picture(option.value, doc) }),
      })),
    choose: (value) => {
      if (select.value === value) return;
      select.value = value;
      select.dispatchEvent(new view.Event("change", { bubbles: true }));
    },
  }));
  // The browser opens the list of its own on a press and on these keys.
  select.addEventListener("mousedown", (event) => {
    event.preventDefault();
    if (event.button !== 0 || select.disabled) return;
    select.focus({ preventScroll: true });
    openList(select);
  });
  select.addEventListener("keydown", (event) => {
    if (event.isComposing || event.ctrlKey || event.metaKey || select.disabled) return;
    if (!["ArrowDown", "ArrowUp", "Enter", " "].includes(event.key)) return;
    event.preventDefault();
    event.stopPropagation();
    openList(select);
  });
  return field;
}
