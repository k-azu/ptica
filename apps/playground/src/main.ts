// ブラウザの入口。`ptica:deck` は server.ts が、起動時に指定されたデッキのモジュールに解決する。
import * as source from "ptica:deck";
import { sendViaDevServer } from "./assistant.ts";
import { AssistantPanel } from "./assistant-panel.ts";
import { playgroundExtensions } from "./extensions.ts";
import { createPlayground } from "./playground.ts";

// 初期表示は画面に合わせる。座標を固定倍率で扱う検証スクリプトは ?zoom=actual で100%にする。
const playground = createPlayground(document.getElementById("app")!, {
  deck: source.deck,
  ...playgroundExtensions(),
  images: source.images ?? {},
  fitToViewport: new URLSearchParams(location.search).get("zoom") !== "actual",
});
new AssistantPanel(playground, sendViaDevServer);
// The developer tools reach the Editor and the changes of the AI through these.
Object.assign(window, { playground });
Object.defineProperty(window, "editor", { get: () => playground.canvas.editor });

// デッキやアプリのファイルが変わったら再読み込みする（esbuild の serve の通知）。
new EventSource("/esbuild").addEventListener("change", () => location.reload());
