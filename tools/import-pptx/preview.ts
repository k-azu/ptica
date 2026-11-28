import "./import-page.ts";
import type { ImportPage } from "./import-page.ts";

const api = (window as unknown as { importTest: ImportPage }).importTest;
const file = document.querySelector<HTMLInputElement>("#file")!;
const slide = document.querySelector<HTMLSelectElement>("#slide")!;
const status = document.querySelector<HTMLElement>("#status")!;
const diagnostics = document.querySelector<HTMLDetailsElement>("#diagnostics")!;
const button = (id: string) => document.querySelector<HTMLButtonElement>(`#${id}`)!;
let busy = false,
  canceled = false,
  filename = "文書";
const controls = () => {
  const count = api.getDeck()?.slides.length ?? 0;
  slide.disabled = busy || !count;
  button("previous").disabled = busy || Number(slide.value) <= 0 || !count;
  button("next").disabled = busy || Number(slide.value) >= count - 1 || !count;
  for (const id of ["undo", "redo", "save"]) button(id).disabled = busy || !api.getDeck();
  file.disabled = busy;
  button("cancel").disabled = !busy;
};
file.onchange = async () => {
  const selected = file.files?.[0];
  if (!selected || busy) return;
  busy = true;
  canceled = false;
  controls();
  status.textContent = `${selected.name} を読み込んでいます…`;
  try {
    const bytes = new Uint8Array(await selected.arrayBuffer());
    if (canceled) throw new Error("インポートをキャンセルしました");
    const result = await api.run(bytes);
    filename = selected.name.replace(/\.pptx$/i, "");
    slide.replaceChildren(...Array.from({ length: result.slides }, (_, i) => new Option(`${i + 1} / ${result.slides}`, String(i))));
    status.textContent = `${selected.name} — ${result.slides}枚・変換 ${Math.round(result.convertMs)}ms・表示まで ${Math.round(result.readyMs)}ms`;
    const list = diagnostics.querySelector("ul")!;
    list.replaceChildren(
      ...result.diagnostics.map((entry) => {
        const item = document.createElement("li");
        item.textContent = `${entry.code}: ${entry.message}`;
        return item;
      }),
    );
    diagnostics.hidden = !result.diagnostics.length;
    diagnostics.querySelector("summary")!.textContent = `近似・未対応の項目（${result.diagnostics.length}種類）`;
  } catch (error) {
    status.textContent = String(error);
  } finally {
    busy = false;
    file.value = "";
    controls();
  }
};
button("cancel").onclick = () => {
  canceled = true;
  api.cancel();
};
slide.onchange = () => {
  api.selectSlide(Number(slide.value));
  controls();
};
for (const [id, delta] of [
  ["previous", -1],
  ["next", 1],
] as const) {
  button(id).onclick = () => {
    slide.value = String(Number(slide.value) + delta);
    api.selectSlide(Number(slide.value));
    controls();
  };
}
button("undo").onclick = () => {
  api.undo();
};
button("redo").onclick = () => {
  api.redo();
};
button("save").onclick = () => {
  const url = URL.createObjectURL(new Blob([new Uint8Array(api.save())], { type: "application/octet-stream" }));
  const link = document.createElement("a");
  link.href = url;
  link.download = `${filename}.cupptx`;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
};
