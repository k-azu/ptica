/** 区切りの管理はサムネイル上で行い、ここでは名前の入力だけを受け付ける。 */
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
  const status = doc.createElement("p");
  status.setAttribute("role", "status");
  const save = doc.createElement("button"),
    cancel = doc.createElement("button");
  save.type = "submit";
  save.textContent = "確定";
  cancel.type = "button";
  cancel.textContent = "キャンセル";
  cancel.onclick = () => dialog.close();
  form.append(label, save, cancel, status);
  form.onsubmit = (event) => {
    event.preventDefault();
    try {
      if (!input.value.trim()) throw new Error("セクション名を入力してください");
      if (apply(input.value.trim())) dialog.close();
      else throw new Error("セクションを変更できませんでした");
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
