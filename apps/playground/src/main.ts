// The entry of the browser. server.ts resolves `ptica:deck` to the module of the deck that it was started with.
import * as source from "ptica:deck";
import { sendViaDevServer } from "./assistant.ts";
import { AssistantPanel } from "./assistant-panel.ts";
import { playgroundExtensions } from "./extensions.ts";
import { createPlayground } from "./playground.ts";

// ?theme=dark, hc-dark or hc-light shows a theme of VS Code, which marks it with these classes on the body of a webview.
const THEMES: Record<string, string[]> = {
  dark: ["vscode-dark"],
  "hc-dark": ["vscode-high-contrast"],
  "hc-light": ["vscode-high-contrast", "vscode-high-contrast-light"],
};
document.body.classList.add(...(THEMES[new URLSearchParams(location.search).get("theme") ?? ""] ?? ["vscode-light"]));

// The first view fits the window. Checks that need a fixed scale for their coordinates set 100% with ?zoom=actual.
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

// Reload when a file of the deck or of the app changes, as esbuild's server tells.
new EventSource("/esbuild").addEventListener("change", () => location.reload());
