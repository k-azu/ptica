// @vitest-environment happy-dom
// The button of the AI tab with which the person connects an agent.
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { type AgentConnection, type ConnectionFile, type EditorChange, StandardEditor } from "../index.ts";

const FILES: ConnectionFile[] = [
  { path: ".mcp.json", exists: true },
  { path: ".claude/skills/ptica/SKILL.md", exists: false },
];
let root: HTMLElement;
let ui: StandardEditor;
let connected: boolean;
let tell: () => void;
let connection: { [K in keyof AgentConnection]: ReturnType<typeof vi.fn<AgentConnection[K]>> };
beforeEach(() => {
  root = document.body.appendChild(document.createElement("div"));
  connected = false;
  connection = {
    connected: vi.fn(async () => connected),
    files: vi.fn(async () => FILES),
    connect: vi.fn(async () => {
      connected = true;
    }),
    subscribe: vi.fn((listener) => {
      tell = listener;
      return () => {
        tell = () => {};
      };
    }),
  };
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s1")];
  ui = new StandardEditor(root, { deck });
});
afterEach(() => {
  ui.dispose();
  document.body.replaceChildren();
});

const settle = () => new Promise<void>((resolve) => setTimeout(resolve, 0));
async function follow(options: { connection?: AgentConnection; changes?: EditorChange[] } = { connection }): Promise<void> {
  ui.followChanges({
    list: () => options.changes ?? [],
    compare: () => undefined,
    subscribe: () => () => {},
    ...(options.connection && { connection: options.connection }),
  });
  await settle();
}
const button = () => root.querySelector<HTMLButtonElement>(".pg-connect-agent");
const offered = () => button() !== null && !button()!.hidden;
const files = () => root.querySelector<HTMLElement>(".pg-connect-popover");
const write = () => files()!.querySelector("button")!;
async function press(node: HTMLElement): Promise<void> {
  node.click();
  await settle();
}

it("offers the connection below まだありません。 only where the host can make one and none is there", async () => {
  await follow({});
  expect(button()).toBeNull();
  connected = true;
  await follow();
  expect(offered()).toBe(false);
  connected = false;
  await follow();
  expect(offered()).toBe(true);
  expect(button()!.textContent).toBe("AI をつなぐ");
  const section = root.querySelector(".pg-changes")!;
  expect([...section.children].filter((node) => !(node as HTMLElement).hidden).map((node) => node.textContent)).toEqual([
    "AI の変更履歴",
    "まだありません。",
    "AI をつなぐ",
  ]);
});

it("shows the files with their paths, and writes them only after a second press", async () => {
  await follow();
  button()!.focus();
  await press(button()!);
  expect([...files()!.querySelectorAll("li")].map((row) => [...row.children].map((part) => part.textContent))).toEqual([
    [".mcp.json", "変更"],
    [".claude/skills/ptica/SKILL.md", "新規"],
  ]);
  // A key that is held on the button presses nothing here.
  expect(document.activeElement).toBe(files());
  expect(connection.connect).not.toHaveBeenCalled();
  write().click();
  expect(write().disabled).toBe(true);
  await settle();
  expect(connection.connect).toHaveBeenCalledTimes(1);
  expect([files(), offered()]).toEqual([null, false]);
  expect(document.activeElement).toBe(root.querySelector(".pg-canvas"));
});

it("writes nothing when the person closes the window", async () => {
  await follow();
  button()!.focus();
  await press(button()!);
  files()!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
  await settle();
  expect([files(), offered(), document.activeElement === button()]).toEqual([null, true, true]);
  await press(button()!);
  await press(button()!);
  expect(files()).toBeNull();
  expect(connection.connect).not.toHaveBeenCalled();
});

it("reads the files again at each press, and tells why it cannot", async () => {
  await follow();
  connection.files.mockRejectedValueOnce(new Error("no project"));
  await press(button()!);
  expect(files()).toBeNull();
  expect(root.querySelector(".pg-notice-error .pg-notice-text")!.textContent).toContain("AI をつなげませんでした");
  await press(button()!);
  connection.connect.mockRejectedValueOnce(new Error("read only"));
  await press(write());
  expect([files(), offered()]).toEqual([null, true]);
  expect(connection.files).toHaveBeenCalledTimes(2);
});

it("follows a connection that is made elsewhere", async () => {
  await follow();
  await press(button()!);
  connected = true;
  tell();
  await settle();
  expect([files(), offered()]).toEqual([null, false]);
});
