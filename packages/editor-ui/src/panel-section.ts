// A section of the format panel: a title that opens and closes it, and beside the title what holds while it is closed.
import { propertyIcon } from "./icon-controls.ts";

export interface PanelSection {
  /**
   * Unique among the sections of the panel. The panel remembers by it whether the person left the section open. A section of
   * an extension with the ID of a built-in one goes to the top of that one.
   */
  readonly id: string;
  readonly title: string;
  /** What the title says while the section is closed: the value that holds, or what is missing. */
  readonly summary?: string | undefined;
  /** CSS colors to show before the summary, such as those of the series of a chart. */
  readonly colors?: readonly string[] | undefined;
  /** Whether the section is open until the person closes it. */
  readonly open?: boolean;
  /** Draws the content. Return a function to release what the section holds. */
  // oxlint-disable-next-line typescript/no-invalid-void-type -- most sections hold nothing to release.
  render(host: HTMLElement): (() => void) | undefined | void;
}

/** Draws the frame of a section into parent. toggled runs when the person opens or closes it. Returns where its content goes. */
export function drawSection(
  parent: HTMLElement,
  { id, title, summary, colors }: Omit<PanelSection, "render">,
  open: boolean,
  toggled: (open: boolean) => void,
): HTMLElement {
  const doc = parent.ownerDocument;
  const section = doc.createElement("section");
  section.className = "pg-section";
  section.dataset.section = id;
  const heading = doc.createElement("h3");
  const button = doc.createElement("button");
  button.type = "button";
  button.className = "pg-section-head";
  button.dataset.fieldKey = `section:${id}`;
  const name = doc.createElement("span");
  name.textContent = title;
  const chevron = propertyIcon(doc, "chevron");
  chevron.classList.add("pg-section-chevron");
  button.append(chevron, name);
  if (summary) {
    const value = doc.createElement("span");
    value.className = "pg-section-value";
    value.textContent = value.title = summary;
    if (colors?.length) {
      const samples = doc.createElement("span");
      samples.className = "pg-section-colors";
      samples.append(
        ...colors.map((color) => {
          const sample = doc.createElement("span");
          sample.className = "pg-color-sample";
          sample.style.background = color;
          return sample;
        }),
      );
      button.append(samples);
    }
    button.append(value);
  }
  const body = doc.createElement("div");
  body.className = "pg-section-body";
  body.id = `pg-section-${crypto.randomUUID()}`;
  button.setAttribute("aria-controls", body.id);
  const show = (on: boolean) => {
    section.toggleAttribute("data-open", on);
    button.setAttribute("aria-expanded", String(on));
    body.hidden = !on;
  };
  show(open);
  button.addEventListener("click", () => {
    const next = body.hidden !== false;
    show(next);
    toggled(next);
  });
  heading.append(button);
  section.append(heading, body);
  parent.append(section);
  return body;
}
