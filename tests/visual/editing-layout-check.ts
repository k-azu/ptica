import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdirSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { parseArgs } from "node:util";
import type { Page } from "playwright";
import { exportPptx } from "../fixtures/office-sdk.ts";
import { checkArgs, test } from "../playwright/fixtures.ts";
import { preparePage } from "./browser.ts";
import { referenceLines } from "./compare.ts";
import { deck, edits, requiredFonts } from "./editing-deck.ts";
import { assertRequiredFonts, fileFontMetrics, fontEnvironment } from "./environment.ts";
import baseline from "./fixtures/editing-layout-desktop.json" with { type: "json" };
import { runPowerShell, windowsPath } from "./powerpoint.ts";

const config = resolve("tests/visual/fonts.conf");
const width = 1280;
test.use({ launchOptions: { env: { ...process.env, FONTCONFIG_FILE: config } }, deviceScaleFactor: 1 });

interface Box {
  lines: string[];
  overflow: boolean;
}
interface Layout {
  boxes: Record<string, Box>;
  rowHeights: number[];
}
interface OfficeLayout extends Layout {
  boxes: Record<string, Box & { text: string }>;
}
interface Expected {
  lines: Record<string, string[]>;
  rowHeights: number[];
}
type State = "before" | "after";
/** The PowerPoint measurements that both renderings must match, with how they were made. */
interface Baseline extends Record<State, Expected> {
  source: string;
  command: string;
  recorded: string;
  /** The PowerPoint build and Windows version that measured it. */
  powerpoint?: string;
  commit?: string;
  /** The PPTX files that PowerPoint opened. */
  pptxSha256?: Record<State, string>;
}
const BASELINE = "tests/visual/fixtures/editing-layout-desktop.json";

async function render(page: Page, state: typeof deck, metrics: ReturnType<typeof fileFontMetrics>): Promise<Layout> {
  return page.evaluate(
    async ([state, metrics, width]) => {
      const [measured] = await window.ptica.renderDeck(state, {}, width, metrics);
      const scale = width / (state.slideSize.cx / 12700);
      const origin = document.querySelector(".cx-slide")!.getBoundingClientRect();
      const boxes = Object.fromEntries(
        measured!.map((box) => {
          const id = box.cellId ?? box.elementId;
          const frame = document
            .querySelector(box.cellId ? `[data-cell-id="${id}"]` : `[data-element-id="${id}"]`)!
            .getBoundingClientRect();
          const lines = box.paragraphs.flat();
          const overflow =
            box.overflow ||
            lines.some((line) => line.x < frame.left - origin.left - 0.5 || line.x + line.width > frame.right - origin.left + 0.5);
          return [id, { lines: lines.map((line) => line.text), overflow }];
        }),
      );
      const rowHeights = ["table.r0c0", "table.r1c0"].map(
        (id) => document.querySelector(`[data-cell-id="${id}"]`)!.getBoundingClientRect().height / scale,
      );
      return { boxes, rowHeights };
    },
    [state, metrics, width] as const,
  );
}

// PowerPointの実測を固定し、同じ誤りが両方の表示に入っても検知する。行高はptで比較する。
function checkLayout(reference: Baseline, state: State, layout: Layout) {
  const expected = reference[state];
  assert.deepEqual(Object.keys(layout.boxes).sort(), Object.keys(expected.lines).sort(), `${state} の要素・セル`);
  for (const [id, lines] of Object.entries(expected.lines)) {
    assert.deepEqual(layout.boxes[id]!.lines, lines, `${state}/${id} の行と文字列`);
    assert.equal(layout.boxes[id]!.overflow, false, `${state}/${id} のはみ出し`);
  }
  assert.equal(layout.rowHeights.length, expected.rowHeights.length);
  for (const [r, height] of layout.rowHeights.entries()) {
    assert.ok(Math.abs(height - expected.rowHeights[r]!) <= 0.05, `${state} の行高${r + 1}: ${height} pt`);
  }
}

async function browserFonts(page: Page) {
  const cdp = await page.context().newCDPSession(page);
  try {
    await cdp.send("DOM.enable");
    await cdp.send("CSS.enable");
    const { root } = await cdp.send("DOM.getDocument");
    const { nodeIds } = await cdp.send("DOM.querySelectorAll", { nodeId: root.nodeId, selector: ".cx-run span" });
    const names = new Set<string>();
    for (const nodeId of nodeIds) {
      const { fonts } = await cdp.send("CSS.getPlatformFontsForNode", { nodeId });
      for (const font of fonts) if (font.glyphCount) names.add(font.postScriptName);
    }
    return [...names].sort();
  } finally {
    await cdp.detach();
  }
}

function inspectOffice(directory: string) {
  runPowerShell(resolve("tests/visual/editing-office.ps1"), ["-Directory", windowsPath(directory)], { timeout: 90000 });
  return JSON.parse(readFileSync(resolve(directory, "office.json"), "utf8").replace(/^\uFEFF/u, "")) as Record<
    State | "edited" | "reopened",
    OfficeLayout
  > & { powerpoint: string };
}

/** Writes what PowerPoint measured as the new baseline, with the PPTX digests and the commit it was measured at. */
function recordBaseline(office: ReturnType<typeof inspectOffice>, pptx: Record<State, Uint8Array>): Baseline {
  const expected = (state: State): Expected => ({
    lines: Object.fromEntries(
      Object.entries(office[state].boxes)
        .toSorted(([a], [b]) => (a < b ? -1 : 1))
        .map(([id, box]) => [id, box.lines]),
    ),
    rowHeights: office[state].rowHeights,
  });
  const sha256 = (data: Uint8Array) => createHash("sha256").update(data).digest("hex");
  const recorded: Baseline = {
    source: baseline.source,
    command: baseline.command,
    recorded: `Measured on ${new Date().toISOString().slice(0, 10)}`,
    powerpoint: office.powerpoint,
    commit: execFileSync("git", ["describe", "--always", "--dirty", "--abbrev=40"], { encoding: "utf8" }).trim(),
    pptxSha256: { before: sha256(pptx.before), after: sha256(pptx.after) },
    before: expected("before"),
    after: expected("after"),
  };
  writeFileSync(resolve(BASELINE), `${JSON.stringify(recorded, null, 2)}\n`);
  execFileSync("pnpm", ["exec", "biome", "format", "--write", BASELINE], { stdio: "ignore" });
  return recorded;
}

test("editing-layout-check", async ({ page }) => {
  const { values } = parseArgs({
    args: checkArgs(),
    options: { "browser-only": { type: "boolean" }, "update-baseline": { type: "boolean" } },
  });
  const root = resolve("out/editing-layout");
  mkdirSync(root, { recursive: true });
  const directory = mkdtempSync(resolve(root, "run-"));
  console.log("編集前後の検証結果", directory);
  assertRequiredFonts(fontEnvironment(deck, config), requiredFonts);
  const metrics = fileFontMetrics(deck, config);
  await preparePage(page, width);
  const before = await render(page, deck, metrics);
  const expectedFonts = requiredFonts.toSorted();
  assert.deepEqual(await browserFonts(page), expectedFonts, "編集前にChromiumが描画したフォント");
  const edited = await page.evaluate(([deck, edits, metrics]) => window.ptica.editDeck(deck, edits, metrics), [
    deck,
    edits,
    metrics,
  ] as const);
  const after = await render(page, edited, metrics);
  writeFileSync(resolve(directory, "browser.json"), JSON.stringify({ before, after }, null, 2));
  const pptx = {} as Record<State, Uint8Array>;
  for (const [name, state] of [
    ["before", deck],
    ["after", edited],
  ] as const) {
    const exported = await exportPptx(state, { fonts: { targets: ["windows"] } });
    assert.deepEqual(exported.diagnostics, []);
    writeFileSync(resolve(directory, `${name}.pptx`), exported.data);
    pptx[name] = exported.data;
  }
  // With --update-baseline, PowerPoint measures the baseline again before either rendering is compared with it.
  const measured = values["update-baseline"] ? inspectOffice(directory) : undefined;
  const reference: Baseline = measured ? recordBaseline(measured, pptx) : baseline;
  checkLayout(reference, "before", before);
  checkLayout(reference, "after", after);
  assert.deepEqual(await browserFonts(page), expectedFonts, "編集後にChromiumが描画したフォント");
  for (const id of ["body", "table.r1c1"])
    assert.equal(after.boxes[id]!.lines.length, before.boxes[id]!.lines.length + 1, `${id} の自動折り返しが1行増える`);
  assert.ok(after.rowHeights[1]! > before.rowHeights[1]!, "編集で2行目が高くなる");
  if (values["browser-only"]) return;
  const office = measured ?? inspectOffice(directory);
  for (const [name, state] of [
    ["before", deck],
    ["after", edited],
  ] as const) {
    checkLayout(reference, name, office[name]);
    const data = readFileSync(resolve(directory, `${name}.pdf`)).toString("base64");
    const pdf = await page.evaluate(([data, width]) => window.ptica.renderPdf(data, width, true), [data, width] as const);
    assert.equal(pdf.length, 1);
    assert.deepEqual(pdf[0]!.fonts, expectedFonts, "PowerPointが描画したフォント");
    const rendered = referenceLines(state, 0, pdf[0]!.items, width);
    assert.deepEqual(rendered.issues, []);
    for (const [id, lines] of Object.entries(reference[name].lines)) {
      assert.deepEqual(
        rendered.lines.get(id)?.map((l) => l.text.normalize("NFKC").trimEnd()),
        lines,
        `${name}/${id} のPowerPoint出力PDFの行`,
      );
    }
  }
  assert.deepEqual(office.reopened, office.edited);
  for (const [id, box] of Object.entries(office.after.boxes)) {
    const expected = id === "body" ? box.text.replace("資料", "文書") : id === "table.r1c1" ? box.text.replace("確認", "点検") : box.text;
    assert.equal(office.reopened.boxes[id]!.text, expected, `PowerPointで再編集して保存した ${id}`);
    assert.equal(office.reopened.boxes[id]!.overflow, false);
  }
});
