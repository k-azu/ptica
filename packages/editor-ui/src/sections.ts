/**
 * Section boundaries are managed on the thumbnails; this dialog only takes the name. apply returns the message to show
 * when it cannot use the name, or undefined when it did.
 */
export function editSectionName(root: HTMLElement, title: string, value: string, apply: (name: string) => string | undefined): void {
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
  const status = doc.createElement("p");
  status.setAttribute("role", "status");
  const save = doc.createElement("button"),
    cancel = doc.createElement("button");
  save.type = "submit";
  save.className = "pg-outline";
  save.textContent = "確定";
  cancel.type = "button";
  cancel.textContent = "キャンセル";
  cancel.onclick = () => dialog.close();
  form.append(label, save, cancel, status);
  form.onsubmit = (event) => {
    event.preventDefault();
    try {
      const name = input.value.trim();
      const message = name ? apply(name) : "セクション名を入力してください";
      if (message === undefined) dialog.close();
      else status.textContent = message;
    } catch (error) {
      status.textContent = error instanceof Error ? error.message : String(error);
    }
  };
  dialog.addEventListener("keydown", (event) => event.stopPropagation());
  dialog.addEventListener("close", () => dialog.remove());
  dialog.append(heading, form);
  root.append(dialog);
  dialog.showModal();
  input.focus();
  input.select();
}
