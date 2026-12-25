import { showFieldProblem } from "./property-fields.ts";

/**
 * Section boundaries are managed on the thumbnails; this dialog only takes the name. apply returns false when it could
 * not use the name, of which it told the person.
 */
export function editSectionName(root: HTMLElement, title: string, value: string, apply: (name: string) => boolean): void {
  const doc = root.ownerDocument,
    dialog = doc.createElement("dialog");
  dialog.className = "pg-section-name";
  dialog.setAttribute("aria-label", title);
  const heading = doc.createElement("h2");
  heading.textContent = title;
  const form = doc.createElement("form"),
    label = doc.createElement("label"),
    input = doc.createElement("input");
  label.textContent = "セクション名";
  input.setAttribute("aria-label", "セクション名");
  input.value = value;
  input.required = true;
  input.maxLength = 120;
  label.append(input);
  const save = doc.createElement("button"),
    cancel = doc.createElement("button");
  save.type = "submit";
  save.className = "pg-outline";
  save.textContent = "確定";
  cancel.type = "button";
  cancel.textContent = "キャンセル";
  cancel.onclick = () => dialog.close();
  form.append(label, save, cancel);
  form.noValidate = true;
  input.oninput = () => showFieldProblem(input, undefined);
  form.onsubmit = (event) => {
    event.preventDefault();
    const name = input.value.trim();
    if (!name) showFieldProblem(input, "セクション名を入力してください");
    else if (apply(name)) dialog.close();
  };
  dialog.addEventListener("keydown", (event) => event.stopPropagation());
  dialog.addEventListener("close", () => dialog.remove());
  dialog.append(heading, form);
  root.append(dialog);
  dialog.showModal();
  input.focus();
  input.select();
}
