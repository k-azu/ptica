import type { SlideCanvas } from "@ptica/canvas";

/** SDKの公開APIだけで組み立てる最小UI。標準StandardEditorのDOMには依存しない。 */
export function mountCanvasToolbar(root: HTMLElement, canvas: SlideCanvas, save: () => void): void {
  const toolbar = root.ownerDocument.createElement("div");
  toolbar.className = "pg-theme";
  toolbar.dataset.canvasToolbar = "true";
  toolbar.setAttribute("role", "toolbar");
  toolbar.setAttribute("aria-label", "利用側の編集ツールバー");
  Object.assign(toolbar.style, { display: "flex", gap: "8px", height: "44px", alignItems: "center", padding: "4px 12px" });
  root.before(toolbar);
  root.style.height = "calc(100vh - 44px)";
  const button = (label: string, run: () => void) => {
    const node = root.ownerDocument.createElement("button");
    node.textContent = label;
    node.onclick = run;
    toolbar.append(node);
    return node;
  };
  button("テキスト", () => canvas.insertBasic("text"));
  button("表", () => canvas.tables.insert());
  button("グラフを操作", () => {
    const id = canvas.state.selection[0];
    if (id) canvas.startCustomInteraction(id);
  });
  button("グラフの操作を終了", () => canvas.exitMode("custom"));
  const customElement = () => {
    const { mode } = canvas.state;
    return mode.kind === "custom" ? mode.elementId : null;
  };
  const saveState = button("現在の状態を保存", () => {
    const id = customElement();
    if (id) void canvas.saveCustomState(id);
  });
  const bold = button("太字", () => canvas.text.format({ bold: true }));
  const undo = button("元に戻す", () => canvas.undo());
  const redo = button("やり直し", () => canvas.redo());
  button("画面に合わせる", () => canvas.view.setZoom("fit"));
  button("保存", save);
  const update = () => {
    saveState.disabled = !customElement() || !canvas.canExecute("edit");
    bold.disabled = !canvas.canExecute("format");
    undo.disabled = !canvas.canExecute("undo");
    redo.disabled = !canvas.canExecute("redo");
  };
  canvas.subscribe(update);
  update();
}
