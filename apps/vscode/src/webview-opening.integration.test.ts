// @vitest-environment happy-dom
// The page that the person sees until the document opens: the frame of the editor, or why the document does not open.
import { editorFrame } from "@ptica/editor-ui/frame";
import { createEmptyDeck, createSlide, OperationError } from "@ptica/extension-office/model";
import { expect, it, vi } from "vitest";
import { connectView, ExtensionHost, settle } from "../../../tests/fixtures/extension-host.ts";

const host = new ExtensionHost();
const buttons = () => [...document.querySelectorAll<HTMLButtonElement>(".pg-page-message button")];
const labels = () => buttons().flatMap((button) => (button.hidden ? [] : [button.textContent]));
const press = (label: string) =>
  buttons()
    .find((button) => button.textContent === label)!
    .click();
const text = () => document.querySelector(".pg-page-message")?.textContent ?? "";

it("shows the frame, then why the document does not open, and the editor once it does", async () => {
  connectView(host);
  document.body.innerHTML = `<div id="app">${editorFrame()}</div>`;
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s1")];
  await host.open(deck);
  host.unopened = new OperationError("invalid-archive", "The ZIP end of central directory record is missing.");
  host.hasGitVersion = true;
  await import("./webview.ts");
  expect(document.querySelector(".pg-frame")).not.toBeNull();
  await vi.waitFor(() => expect(labels()).toEqual(["もう一度開く", "Git の前の版を開く", "詳しい記録"]), { timeout: 20_000 });
  expect(document.querySelector('#app > [role="alert"] .pg-page-message')).not.toBeNull();
  expect(document.querySelector(".pg-frame")).toBeNull();
  expect(text()).toContain("この文書を開けませんでした");
  expect(text()).toContain("ファイルが途中で切れているか、壊れています。");
  // The reason in English is only in the log.
  expect(text()).not.toContain("ZIP");
  expect(host.requests).toContain("log");
  press("詳しい記録");
  await settle();
  expect(host.requests).toContain("showLog");

  // Another try that ends with another reason, for which Git has no version.
  host.unopened = Object.assign(new Error("File not found"), { code: "FileNotFound" });
  host.hasGitVersion = false;
  press("もう一度開く");
  expect(document.querySelector(".pg-frame")).not.toBeNull();
  await settle();
  expect(labels()).toEqual(["もう一度開く", "詳しい記録"]);
  expect(text()).toContain("ファイルが見つかりません。");
  expect(document.activeElement?.textContent).toBe("もう一度開く");

  // The file changed, so the extension tried again by itself, and Git has a version by now.
  host.unopened = new OperationError("invalid-document", "The document has errors.");
  host.hasGitVersion = true;
  host.post({ kind: "reopened" });
  await settle();
  expect(labels()).toEqual(["もう一度開く", "Git の前の版を開く", "詳しい記録"]);
  press("Git の前の版を開く");
  await vi.waitFor(() => expect(document.querySelector(".pg-canvas .cx-slide")).not.toBeNull());
  expect(document.querySelector(".pg-page-message:not([hidden]), .pg-frame")).toBeNull();
  await settle();
  expect(document.querySelector(".pg-notice-text")!.textContent).toBe(
    "Git の前の版を開きました。保存すると、ファイルがこの内容に置き換わります。",
  );
  expect(host.requests).toContain("ready");
}, 30_000);
