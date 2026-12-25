import { icon } from "./editor-shell.ts";

/** What stands where a person expects content that is not there, with what they can do about it. */
export interface PageMessage {
  title: string;
  /** Why, and what to do next. */
  text?: string;
  /** The first one is the main one. */
  actions: readonly { label: string; icon?: "plus"; run: () => void }[];
}

export function pageMessage(doc: Document, { title, text, actions }: PageMessage): HTMLElement {
  const page = doc.createElement("div");
  page.className = "pg-page-message";
  const heading = doc.createElement("p");
  heading.className = "pg-page-title";
  heading.textContent = title;
  page.append(heading);
  if (text) {
    const reason = doc.createElement("p");
    reason.textContent = text;
    page.append(reason);
  }
  const row = doc.createElement("div");
  row.className = "pg-page-actions";
  row.append(
    ...actions.map(({ label, icon: name, run }, index) => {
      const button = doc.createElement("button");
      button.type = "button";
      button.classList.toggle("pg-primary", index === 0);
      if (name) button.append(icon(doc, name));
      button.append(label);
      button.onclick = run;
      return button;
    }),
  );
  page.append(row);
  return page;
}
