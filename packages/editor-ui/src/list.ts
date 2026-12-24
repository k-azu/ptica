// The list of a field that offers values, alike in the panel and in the bubble.
import { fieldChevron, propertyIcon } from "./icon-controls.ts";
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
}
interface ListOptions {
  readonly label: string;
  readonly items: readonly ListItem[];
  /** The value that holds, or undefined when the values of the selection differ. */
  readonly value: string | undefined;
  /** Filters a long list by name. */
  readonly search?: boolean;
  choose(value: string): void;
}

/** How long the letters typed on a list count as one word. */
const WORD_MS = 700;

/** Fills host with the values and marks the one that holds. The arrows move, Enter chooses, and letters find a name. */
export function listBox(host: HTMLElement, { label, items, value, search = false, choose }: ListOptions): { focus(): void } {
  const doc = host.ownerDocument,
    view = doc.defaultView!;
  const id = `pg-list-${crypto.randomUUID()}`;
  const list = doc.createElement("div");
  list.className = "pg-list";
  list.id = id;
  list.tabIndex = -1;
  list.setAttribute("role", "listbox");
  list.setAttribute("aria-label", label);
  const field = search ? doc.createElement("input") : undefined;
  if (field) {
    field.type = "text";
    field.className = "pg-list-search";
    field.placeholder = "名前で探す";
    field.setAttribute("role", "combobox");
    field.setAttribute("aria-label", `${label}を名前で探す`);
    field.setAttribute("aria-controls", id);
    field.setAttribute("aria-expanded", "true");
    host.append(field);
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
      const name = doc.createElement("span");
      name.className = "pg-list-name";
      name.textContent = item.label;
      node.append(propertyIcon(doc, "check"), name);
      if (item.picture) node.append(item.picture(doc));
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
      ArrowDown: active < last ? active + 1 : 0,
      ArrowUp: active > 0 ? active - 1 : last,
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
    matchWidth: true,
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

interface ListSelectOptions {
  /** A picture for each value, in the closed field too. */
  readonly picture?: ((value: string, doc: Document) => Node) | undefined;
  readonly search?: boolean;
}

/**
 * Shows the options of a select in our list in place of that of the browser. The select stays: it holds the value and
 * sends its change event. Returns the field around it.
 */
export function listSelect(select: HTMLSelectElement, { picture, search }: ListSelectOptions = {}): HTMLElement {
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
    ...(search !== undefined && { search }),
    items: [...select.options]
      .filter((option) => !option.disabled)
      .map((option) => ({
        value: option.value,
        label: option.textContent ?? "",
        ...(option.title && { title: option.title }),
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
