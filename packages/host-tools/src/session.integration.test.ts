import { coreValidation } from "@ptica/core/validation";
import { createKpi, kpiExtension } from "@ptica/example-kpi";
import { createTextCard, textCardExtension } from "@ptica/example-text-card";
import { CHART_ID, chartFromTsv } from "@ptica/extension-chart";
import { officeExtension } from "@ptica/extension-office";
import {
  addStandardMaster,
  addTextBox,
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  Editor,
  fitTableRows,
  pageNumberElement,
  setDefaultMasterLayout,
  setPageNumbering,
  setPlainText,
} from "@ptica/extension-office/model";
import { createSlideSdk } from "@ptica/sdk";
import { describe, expect, it, vi } from "vitest";
import { importPptx } from "../../../tests/fixtures/office-sdk.ts";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { DocumentSession } from "./session.ts";

const sdk = createSlideSdk(officeExtension, kpiExtension, textCardExtension);

function sample() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  return deck;
}
it("ホストへの確定・外部編集・Undo相当の復元で版を巻き戻さない", async () => {
  const initial = sample();
  let text = JSON.stringify(initial);
  const session = new DocumentSession(sdk, initial, async (deck) => {
    text = JSON.stringify(deck);
    session.ingest(JSON.parse(text));
    return true;
  });
  await session.apply(addTextBox(session.editor.deck, "s", "t", createFrame(0, 0, 1000000, 1000000), "本文"), 0);
  expect(session.editor.version).toBe(1);
  expect(JSON.parse(text)).toEqual(session.editor.deck);
  const changed = session.editor.deck;
  session.ingest(initial);
  expect(session.editor.version).toBe(2);
  session.ingest(changed);
  expect(session.editor.version).toBe(3);
  await expect(session.apply([], 1)).rejects.toThrow("changed");
});

it("passes the mergeKey of an applied edit to the host's write", async () => {
  // The host keeps the undo history, and merges the steps of consecutive edits with the same key, such as typing.
  const writes: { mergeKey?: string }[] = [];
  const session = new DocumentSession(sdk, sample(), async (_deck, change) => {
    writes.push(change);
    return true;
  });
  await session.apply(addTextBox(session.editor.deck, "s", "t", createFrame(0, 0, 1000000, 1000000), "a"), 0, { mergeKey: "typing:t" });
  await session.apply(setPlainText(session.editor.deck, { elementId: "t" }, "ab"), 1, { mergeKey: "typing:t" });
  await session.apply(setPlainText(session.editor.deck, { elementId: "t" }, "abc"), 2);
  expect(writes).toEqual([{ mergeKey: "typing:t" }, { mergeKey: "typing:t" }, {}]);
});

it("takes a document in the drawing form, as a host that opens files in that form passes it", async () => {
  const view = sample();
  view.slides[0]!.elements.push(createShape("star", "star5", createFrame(0, 0, 914400, 914400)));
  const session = new DocumentSession(sdk, view, async () => true);
  expect(session.editor.deck).toEqual(sdk.storeDocument(view));
  const moved = structuredClone(view);
  moved.slides[0]!.elements[0]!.frame = createFrame(12700, 0, 914400, 914400);
  expect(session.ingest(moved)).not.toHaveLength(0);
  expect(session.editor.deck).toEqual(sdk.storeDocument(moved));
});
it("位置のUndoは属性の差分だけを返し、本文と他ページの参照を保持する", async () => {
  const initial = sample();
  const session = new DocumentSession(sdk, initial, async () => true);
  await session.apply(addTextBox(initial, "s", "t", createFrame(0, 0, 1000000, 1000000), "本文"), 0);
  const before = session.editor.deck;
  const frame = before.slides[0]!.elements[0]!.frame;
  await session.apply([{ type: "setElementProps", elementId: "t", props: { frame: { ...frame, x: 10000 } } }], 1);
  const changed = session.editor.deck;
  const patch = session.ingest(structuredClone(before));
  expect(patch).toEqual([{ type: "setElementProps", elementId: "t", props: { frame }, preserveLayout: true }]);
  expect(session.editor.deck).toEqual(before);
  const a = session.editor.deck.slides[0]!.elements[0]!,
    b = changed.slides[0]!.elements[0]!;
  expect(a.type === "shape" && b.type === "shape" && a.text === b.text).toBe(true);
  session.ingest(structuredClone(changed));
  expect(session.editor.deck).toEqual(changed);
});
it("AIの提案は承認前に文書を変えず、並行変更で競合する", async () => {
  const initial = sample();
  const session = new DocumentSession(sdk, initial, async () => true);
  await session.apply(addTextBox(session.editor.deck, "s", "t", createFrame(0, 0, 1000000, 1000000), "本文"), 0);
  session.tools.execute("read_deck", {});
  const proposal = toolValue(
    session.tools.execute("propose_edits", {
      baseVersion: 1,
      label: "AI",
      edits: [{ type: "setPlainText", elementId: "t", text: "AI本文" }],
    }),
  );
  const before = session.editor.deck;
  expect(session.editor.deck).toBe(before);
  await session.apply(setPlainText(before, { elementId: "t" }, "人間の変更"), 1);
  await expect(session.accept(proposal.proposalId)).rejects.toThrow("proposal-needs-rebuild");
  expect(session.editor.deck.slides[0]!.elements[0]).toMatchObject({ text: { paragraphs: [{ inlines: [{ text: "人間の変更" }] }] } });
});
it("書き込み失敗・計測中の変更では提案を確定しない", async () => {
  const initial = sample();
  const failed = new DocumentSession(sdk, initial, async () => false);
  await expect(failed.apply(addTextBox(initial, "s", "t", createFrame(0, 0, 1000, 1000)), 0)).rejects.toMatchObject({
    body: { code: "write-failed" },
  });
  expect(failed.editor.version).toBe(0);
  const session = new DocumentSession(sdk, initial, async () => true);
  const p = toolValue(
    session.tools.execute("propose_edits", {
      baseVersion: 0,
      label: "追加",
      edits: [{ type: "addTable", slideId: "s", id: "t", rect: { x: 0, y: 0, width: 236, height: 158 }, rows: 2, columns: 2 }],
    }),
  );
  await expect(
    session.accept(p.proposalId, async () => {
      const next = sample();
      next.slides.push(createSlide("other"));
      session.ingest(next);
      return [];
    }),
  ).rejects.toThrow("during measurement");
  expect(session.editor.deck.slides[0]!.elements).toEqual([]);
});
it("表の計測をプレビューと確定に共通で適用し、承認前は文書を変えない", async () => {
  const initial = sample();
  const session = new DocumentSession(sdk, initial, async () => true);
  const p = toolValue(
    session.tools.execute("propose_edits", {
      baseVersion: 0,
      label: "表",
      edits: [{ type: "addTable", slideId: "s", id: "t", rect: { x: 0, y: 0, width: 236, height: 15 }, rows: 1, columns: 1 }],
    }),
  );
  const measure = vi.fn(async (proposal: import("@ptica/extension-office/model").Proposal) => {
    const table = proposal.preview!.slides[0]!.elements[0]!;
    if (table.type !== "table") throw new Error("Table not found.");
    return fitTableRows(proposal.preview!, "t", Object.fromEntries(table.cells.map((cell) => [cell.id, 1000000])));
  });
  const preview = await session.prepareProposal(p.proposalId, measure);
  expect(await session.prepareProposal(p.proposalId, measure)).toBe(preview);
  expect(session.editor.deck).toEqual(initial);
  expect(preview.preview!.slides[0]!.elements[0]!.frame.cy).toBeGreaterThan(200000);
  await session.accept(p.proposalId, measure);
  expect(measure).toHaveBeenCalledTimes(1);
  expect(session.editor.deck).toEqual(preview.preview);
  await expect(session.prepareProposal(p.proposalId, measure)).rejects.toThrow("proposal-accepted");
});

it("計測は同時要求で共有し、文書・計測関数の変更と失敗では再実行する", async () => {
  const session = new DocumentSession(sdk, sample(), async () => true);
  const p = toolValue(
    session.tools.execute("propose_edits", {
      baseVersion: 0,
      label: "表",
      edits: [{ type: "addTable", slideId: "s", id: "t", rect: { x: 0, y: 0, width: 236, height: 15 }, rows: 1, columns: 1 }],
    }),
  );
  const measure = vi.fn(async () => []);
  const [a, b] = await Promise.all([session.prepareProposal(p.proposalId, measure), session.prepareProposal(p.proposalId, measure)]);
  expect(a).toBe(b);
  expect(a).toBe(session.tools.pending()[0]!.proposal);
  expect(measure).toHaveBeenCalledTimes(1);
  await session.apply([{ type: "insertSlide", index: 1, slide: createSlide("other") }], 0);
  expect((await session.prepareProposal(p.proposalId, measure)).version).toBe(1);
  expect(measure).toHaveBeenCalledTimes(2);
  const changedMeasure = vi.fn(async () => []);
  await session.prepareProposal(p.proposalId, changedMeasure);
  expect(changedMeasure).toHaveBeenCalledTimes(1);
  const failed = vi.fn(async () => {
    throw new Error("計測失敗");
  });
  await expect(session.prepareProposal(p.proposalId, failed)).rejects.toThrow("計測失敗");
  await expect(session.prepareProposal(p.proposalId, failed)).rejects.toThrow("計測失敗");
  expect(failed).toHaveBeenCalledTimes(2);
  session.tools.reject(p.proposalId);
  await expect(session.prepareProposal(p.proposalId, measure)).rejects.toThrow("proposal-rejected");
});

it("計測済みでも後の競合を無視せず、承認に失敗した提案は再試行できる", async () => {
  const session = new DocumentSession(sdk, sample(), vi.fn().mockResolvedValueOnce(false).mockResolvedValue(true));
  const p = toolValue(
    session.tools.execute("propose_edits", {
      baseVersion: 0,
      label: "表",
      edits: [{ type: "addTable", slideId: "s", id: "t", rect: { x: 0, y: 0, width: 236, height: 15 }, rows: 1, columns: 1 }],
    }),
  );
  const measure = vi.fn(async () => []);
  await session.prepareProposal(p.proposalId, measure);
  await expect(session.accept(p.proposalId, measure)).rejects.toThrow("write the document");
  await session.accept(p.proposalId, measure);
  expect(measure).toHaveBeenCalledTimes(1);
  const next = toolValue(
    session.tools.execute("propose_edits", {
      baseVersion: 1,
      label: "本文",
      edits: [{ type: "setPlainText", elementId: "t", cellId: "t.r0c0", text: "AI" }],
    }),
  );
  await session.prepareProposal(next.proposalId, measure);
  await session.apply([{ type: "deleteElement", elementId: "t" }], 1);
  await expect(session.accept(next.proposalId, measure)).rejects.toThrow("proposal-needs-rebuild");
});

it("外部更新では変更したページだけを置換し、未変更ページを保持する", () => {
  const deck = sample();
  for (let i = 0; i < 39; i++) deck.slides.push(createSlide(`s${i}`));
  const session = new DocumentSession(sdk, deck, async () => true);
  const stable = session.editor.deck.slides[2];
  const events: import("@ptica/extension-office/model").ChangeEvent[] = [];
  session.editor.subscribe((event) => events.push(event));
  const next = structuredClone(deck);
  next.slides[0]!.notes = "変更";
  session.ingest(next);
  expect(events[0]!.operations).toHaveLength(2);
  expect(session.editor.deck.slides[2]).toBe(stable);
  expect(session.editor.deck).toEqual(next);
  next.slides.reverse();
  session.ingest(next);
  expect(session.editor.deck).toEqual(next);
  next.slides.splice(2, 4);
  next.slides.splice(1, 0, createSlide("new"));
  session.ingest(next);
  expect(session.editor.deck).toEqual(next);
  session.ingest(deck);
  expect(session.editor.deck).toEqual(deck);
});

it("ページ番号の設定・番号枠の解除・外部Undoを差分同期する", async () => {
  const session = new DocumentSession(sdk, sample(), async () => true);
  const original = session.editor.deck;
  await session.apply(setPageNumbering(original, { enabled: true, start: 0, hideFirst: true }), 0);
  const numbered = session.editor.deck;
  await session.apply([{ type: "setElementProps", elementId: pageNumberElement(numbered.slides[0]!)!.id, props: { pageNumber: null } }], 1);
  const staticDeck = session.editor.deck;
  session.ingest(numbered);
  expect(session.editor.deck).toEqual(numbered);
  session.ingest(staticDeck);
  expect(session.editor.deck).toEqual(staticDeck);
  session.ingest(original);
  expect(session.editor.deck).toEqual(original);
  session.ingest(numbered);
  expect(session.editor.deck).toEqual(numbered);
});

it("番号の有効・無効の外部Undoは文書設定の差分だけを同期する", async () => {
  const session = new DocumentSession(sdk, sample(), async () => true);
  await session.apply(setPageNumbering(session.editor.deck, { enabled: true }), 0);
  const enabled = session.editor.deck;
  await session.apply(setPageNumbering(enabled, { enabled: false }), 1);
  const patch = session.ingest(enabled);
  expect(patch).toEqual([{ type: "setDeckProps", props: { pageNumbering: { enabled: true, start: 1 } } }]);
  expect(session.editor.deck.slides[0]).toBe(enabled.slides[0]);
});

it("既定レイアウトの外部Undo/Redoを差分と文書置換の両方で同期する", async () => {
  const session = new DocumentSession(sdk, sample(), async () => true);
  await session.apply(addStandardMaster(session.editor.deck, "standard"), session.editor.version);
  const before = session.editor.deck,
    id = before.masterLayouts![1]!.id;
  await session.apply(setDefaultMasterLayout(before, id), session.editor.version);
  const after = session.editor.deck;
  expect(session.ingest(before)).toEqual([{ type: "setDeckProps", props: { defaultMasterLayoutId: before.defaultMasterLayoutId } }]);
  expect(session.editor.deck).toEqual(before);
  session.ingest(after);
  expect(session.editor.deck).toEqual(after);
  const resized = { ...before, slideSize: { ...before.slideSize, cx: before.slideSize.cx + 100 } };
  delete resized.defaultMasterLayoutId;
  session.ingest(resized);
  expect(session.editor.deck.defaultMasterLayoutId).toBeUndefined();
  session.ingest(after);
  expect(session.editor.deck).toEqual(after);
});

it("独自データの外部更新とUndo相当の復元は専用Operationを通す", () => {
  const initial = sample();
  initial.slides[0]!.elements.push(
    createKpi("kpi", createFrame(0, 0, 1000000, 1000000), { title: "売上", value: 1, unit: "円", color: "FFFFFF" }),
  );
  const session = new DocumentSession(sdk, initial, async () => true);
  const next = structuredClone(initial);
  const card = next.slides[0]!.elements[0]!;
  if (card.type !== "custom") throw new Error("KPIがありません");
  card.data = { ...(card.data as object), value: 2 };
  expect(session.ingest(next)).toEqual([{ type: "setCustomData", elementId: "kpi", dataVersion: 1, data: card.data }]);
  expect(session.editor.deck).toEqual(next);
  session.ingest(initial);
  expect(session.editor.deck).toEqual(initial);
});

it.each([false, true])("禁則設定の外部変更と保存を反映する（文書全体の置換: %s）", async (replace) => {
  const initial = sample();
  const write = vi.fn(async (_deck: import("@ptica/extension-office/model").Deck) => true);
  const session = new DocumentSession(sdk, initial, write);
  for (const value of [true, false, undefined]) {
    const external = structuredClone(session.editor.deck);
    if (value === undefined) delete external.strictFirstAndLastChars;
    else external.strictFirstAndLastChars = value;
    if (replace) external.slideSize.cx += 100;
    expect(session.ingest(external).length).toBeGreaterThan(0);
    expect(session.editor.deck).toEqual(external);
    await session.apply([{ type: "setSlideProps", slideId: "s", props: { notes: String(value) } }], session.editor.version);
    const saved = write.mock.lastCall![0];
    expect(saved.strictFirstAndLastChars).toBe(value);
    if (value === undefined) expect(saved).not.toHaveProperty("strictFirstAndLastChars");
  }
});

it("restores a named text slot from the host's history with text operations, which conflict with a proposal on the card", () => {
  const initial = sample();
  initial.slides[0]!.elements.push(createTextCard("card", createFrame(0, 0, 1000000, 1000000)));
  const session = new DocumentSession(sdk, initial, async () => true);
  const original = session.editor.deck;
  const proposal = session.editor.propose({
    baseVersion: 0,
    operations: setPlainText(original, { elementId: "card", textSlot: "title" }, "AIの見出し"),
  });
  const next = structuredClone(original);
  const card = next.slides[0]!.elements[0]!;
  if (card.type !== "custom") throw new Error("カードがありません");
  const body = card.textSlots!.body!;
  body.paragraphs[0]!.align = "center";
  body.paragraphs[0]!.latinLineBreak = true;
  body.paragraphs[0]!.endStyle.bold = true;
  body.paragraphSpacingAtEdges = true;
  body.anchor = "bottom";
  body.paragraphs[0]!.inlines = [{ ...body.paragraphs[0]!.inlines[0]!, type: "text", text: "人間の本文" }];
  const operations = session.ingest(next);
  expect(operations.every((op) => "textSlot" in op && op.textSlot === "body")).toBe(true);
  expect(session.editor.deck).toEqual(next);
  expect(session.editor.propose(proposal.input).conflicts.map((c) => c.target)).toEqual(["element:card"]);
  session.ingest(original);
  expect(session.editor.deck).toEqual(original);
  session.ingest(next);
  expect(session.editor.deck).toEqual(next);
});

it("表示を開かず拡張の棒グラフの値を確定し、ネイティブPPTXを出力できる", async () => {
  const deck = sample();
  const session = new DocumentSession(sdk, deck, async () => true);
  const data = (value: number) => chartFromTsv(`項目\t件数\n前期\t${value}`, "bar", "集計");
  const element = session.editor.extensions.createElement(CHART_ID, "b", data(2), createFrame(0, 0, 3000000, 2000000));
  await session.apply([{ type: "insertElement", slideId: "s", parentId: null, index: 0, element }], 0);
  expect(session.editor.extensions.definition("ptica:bar-chart")).toBeUndefined();
  await session.apply(
    [
      {
        type: "setCustomData",
        elementId: "b",
        dataVersion: 1,
        data: data(-4.5),
      },
    ],
    1,
  );
  const result = await sdk.exportPptx(sdk.storeDocument(session.editor.deck));
  expect(importPptx(result.data).deck.slides[0]!.elements[0]).toMatchObject({
    type: "custom",
    extension: "ptica.chart",
    data: { series: [{ values: [-4.5] }] },
  });
});

it("LLMの提案には、ホストが読み込み済みの画像だけを登録でき、書いただけの登録やdata URLは拒否する", () => {
  const initial = createEmptyDeck();
  initial.slides.push(createSlide("s", []));
  const staged = new Set(["image-1"]);
  const session = new DocumentSession(sdk, initial, async () => true, {
    acceptAsset: (asset) => staged.has(asset.id) && asset.uri === `asset:${asset.id}`,
  });
  const propose = (asset: object) =>
    session.tools.execute("propose_edits", {
      baseVersion: 0,
      label: "画像",
      edits: [
        { type: "insertAsset", index: 0, asset: { kind: "image", mimeType: "image/png", pixelWidth: 10, pixelHeight: 10, ...asset } },
      ],
    });
  session.tools.execute("read_deck", {});
  expect(toolValue(propose({ id: "image-1", uri: "asset:image-1" })).proposalId).toBeDefined();
  expect(toolError(propose({ id: "fake", uri: "screens/dashboard.png" })).code).toBe("asset-not-imported");
  expect(toolError(propose({ id: "image-1", uri: "data:image/png;base64,AAAA" })).code).toBe("asset-not-imported");
  // 判定を渡さないホストでは、画像を登録できない。
  const plain = new DocumentSession(sdk, initial, async () => true);
  plain.tools.execute("read_deck", {});
  const result = toolError(
    plain.tools.execute("propose_edits", {
      baseVersion: 0,
      label: "画像",
      edits: [
        {
          type: "insertAsset",
          index: 0,
          asset: { id: "image-1", kind: "image", uri: "asset:image-1", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 },
        },
      ],
    }),
  );
  expect(result.code).toBe("asset-not-imported");
});

it("takes in a restored version that it wrote without checking the whole document again", async () => {
  // VS Code's undo restores a version that shares its unchanged parts with the Editor. With large chart data, checking
  // the whole document four times and writing both versions out as text to compare them took about 0.4 s for each undo.
  // The Editor commits the previews of the session's proposals, so a version that the session wrote is known as checked.
  const initial = sample();
  const session = new DocumentSession(sdk, initial, async () => true);
  await session.apply(addTextBox(initial, "s", "t", createFrame(0, 0, 1000000, 1000000), "本文"), 0);
  const before = session.editor.deck;
  const frame = before.slides[0]!.elements[0]!.frame;
  await session.apply([{ type: "setElementProps", elementId: "t", props: { frame: { ...frame, x: 10000 } } }], 1);
  const checks = [vi.spyOn(coreValidation.checks, "deck"), vi.spyOn(Editor.validation.checks, "deck")];
  const stringify = vi.spyOn(JSON, "stringify");
  try {
    expect(session.ingest(before)).toEqual([{ type: "setElementProps", elementId: "t", props: { frame }, preserveLayout: true }]);
    expect(checks.map((check) => check.mock.calls.length)).toEqual([0, 0]);
    const documents = stringify.mock.calls.filter(
      ([value]) => !!value && typeof value === "object" && ("slides" in value || "elements" in value),
    );
    expect(documents).toEqual([]);
  } finally {
    vi.restoreAllMocks();
  }
  expect(session.editor.deck).toEqual(before);
});

it("rejects an edit whose drawing view is invalid", async () => {
  // The Editor checks the drawing view of the changed slides, in place of a check of the whole document.
  const initial = sample();
  const session = new DocumentSession(sdk, initial, async () => true);
  await session.apply(addTextBox(initial, "s", "t", createFrame(0, 0, 1000000, 1000000), "本文"), 0);
  const before = session.editor.deck;
  const next = structuredClone(before);
  Object.assign(next.slides[0]!.elements[0]!, {
    geometryExtension: { extension: "ptica.office.geometry", dataVersion: 1, data: { unknown: true } },
  });
  expect(() => session.ingest(next)).toThrow("Invalid Office shape data.");
  expect(session.editor.deck).toBe(before);
});

const withKpi = () => {
  const deck = sample();
  deck.slides[0]!.elements.push(
    createKpi("kpi", createFrame(0, 0, 1000000, 1000000), { title: "売上", value: 1, unit: "円", color: "FFFFFF" }),
  );
  return deck;
};

it.each([false, true])("takes in metadata changed outside the Editor (whole document replaced: %s)", (replace) => {
  // A VS Code undo or an edit of the JSON text can change the metadata of the document and of its elements.
  const initial = withKpi();
  const session = new DocumentSession(sdk, initial, async () => true);
  const changed = structuredClone(initial);
  changed.metadata = { "com.example.app": { revision: 1 } };
  changed.slides[0]!.metadata = { "com.example.app": { page: 1 } };
  changed.slides[0]!.elements[0]!.metadata = { "com.example.app": { recordId: "record-1" } };
  if (replace) changed.slideSize.cx += 100;
  const operations = session.ingest(changed);
  expect(session.editor.deck).toEqual(changed);
  // Without other changes, metadata is set on its own and the slide is kept, so it does not conflict with other edits.
  if (!replace)
    expect(operations.map((op) => (op.type === "setMetadata" ? op.target.kind : op.type))).toEqual(["deck", "slide", "element"]);
  const edited = structuredClone(changed);
  edited.metadata = { "com.example.app": { revision: 2 } };
  edited.slides[0]!.metadata = { "com.example.app": { page: 2 } };
  edited.slides[0]!.elements[0]!.metadata = { "com.example.app": { recordId: "record-2" } };
  session.ingest(edited);
  expect(session.editor.deck).toEqual(edited);
  // Restoring the first version removes the metadata again.
  session.ingest(initial);
  expect(session.editor.deck).toEqual(initial);
});

it("takes in a frame constraint of a custom element changed outside the Editor", () => {
  // setElementProps cannot set the frame constraint, so the slide is replaced.
  const initial = withKpi();
  const session = new DocumentSession(sdk, initial, async () => true);
  const changed = structuredClone(initial);
  Object.assign(changed.slides[0]!.elements[0]!, { frameConstraint: "axisAligned" });
  expect(session.ingest(changed).map((op) => op.type)).toEqual(["deleteSlide", "insertSlide"]);
  expect(session.editor.deck).toEqual(changed);
  session.ingest(initial);
  expect(session.editor.deck).toEqual(initial);
});

it("takes in vertical text removed from a text slot outside the Editor", () => {
  // setTextBodyProps keeps a property that is left out, so a removed one is sent as null.
  const initial = sample();
  initial.slides[0]!.elements.push(createTextCard("card", createFrame(0, 0, 1000000, 1000000)));
  const session = new DocumentSession(sdk, initial, async () => true);
  const original = session.editor.deck;
  const vertical = structuredClone(original);
  const card = vertical.slides[0]!.elements[0]!;
  if (card.type !== "custom") throw new Error("The card is missing.");
  card.textSlots!.body!.vertical = "eaVert";
  session.ingest(vertical);
  expect(session.editor.deck).toEqual(vertical);
  session.ingest(original);
  expect(session.editor.deck).toEqual(original);
});

it("ingests one property of a text slot changed outside the Editor, which conflicts with a pending proposal on the card", () => {
  const initial = sample();
  initial.slides[0]!.elements.push(createTextCard("card", createFrame(0, 0, 1000000, 1000000)));
  const session = new DocumentSession(sdk, initial, async () => true);
  const original = session.editor.deck;
  const proposal = session.editor.propose({
    baseVersion: session.editor.version,
    operations: [{ type: "setTextBodyProps", elementId: "card", textSlot: "body", props: { vertical: "eaVert" } }],
  });
  expect(proposal.conflicts).toEqual([]);
  const next = structuredClone(original);
  const card = next.slides[0]!.elements[0]!;
  if (card.type !== "custom") throw new Error("The card is missing.");
  card.textSlots!.body!.anchor = "bottom";
  expect(session.ingest(next)).toEqual([{ type: "setTextBodyProps", elementId: "card", textSlot: "body", props: { anchor: "bottom" } }]);
  expect(session.editor.deck).toEqual(next);
  expect(session.editor.propose(proposal.input).conflicts.map((c) => c.target)).toEqual(["element:card"]);
});

/** A promise with its resolve function, like Promise.withResolvers, which the ES2023 library does not declare. */
function deferred<T>() {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>((r) => {
    resolve = r;
  });
  return { promise, resolve };
}

describe("decisions while a proposal is being accepted", () => {
  const table = (id: string) => ({
    type: "addTable",
    slideId: "s",
    id,
    rect: { x: 0, y: 0, width: 236, height: 158 },
    rows: 2,
    columns: 2,
  });
  /** A session whose host write and measurement wait until the test lets them finish. */
  function pausedSession() {
    let writes = 0;
    const write = deferred<boolean>();
    const session = new DocumentSession(sdk, sample(), async () => {
      writes++;
      return write.promise;
    });
    const { proposalId } = toolValue(session.tools.execute("propose_edits", { baseVersion: 0, label: "Table", edits: [table("t")] }));
    return { session, proposalId: proposalId as string, writes: () => writes, finishWrite: () => write.resolve(true) };
  }
  const revise = (session: DocumentSession, proposalId: string) =>
    session.tools.execute("propose_edits", { baseVersion: 0, proposalId, label: "Table v2", edits: [table("t2")] });
  const ids = (session: DocumentSession) => session.editor.deck.slides[0]!.elements.map((element) => element.id);

  it("refuses a revision during measurement and writes the proposal the user accepted", async () => {
    const { session, proposalId, finishWrite } = pausedSession();
    const measured = deferred<[]>();
    const started = deferred<void>();
    const accepting = session.accept(proposalId, async () => {
      started.resolve();
      return measured.promise;
    });
    await started.promise;
    expect(toolError(revise(session, proposalId)).code).toBe("proposal-busy");
    expect(() => session.tools.reject(proposalId)).toThrow("being applied");
    expect(session.tools.proposalStatus(proposalId).status).toBe("pending");
    measured.resolve([]);
    finishWrite();
    await accepting;
    expect(ids(session)).toEqual(["t"]);
    expect(session.tools.proposalStatus(proposalId).status).toBe("accepted");
  });

  it("refuses a discard while the host writes", async () => {
    const { session, proposalId, writes, finishWrite } = pausedSession();
    const accepting = session.accept(proposalId);
    await vi.waitFor(() => expect(writes()).toBe(1));
    expect(() => session.tools.reject(proposalId)).toThrow("being applied");
    finishWrite();
    await accepting;
    expect(session.tools.proposalStatus(proposalId).status).toBe("accepted");
    expect(ids(session)).toEqual(["t"]);
  });

  it("refuses a revision whose measurement ends after the host started writing", async () => {
    const { session, proposalId, writes, finishWrite } = pausedSession();
    const layout = deferred<[]>();
    const revising = session.tools.executeAsync(
      "propose_edits",
      { baseVersion: 0, proposalId, label: "Fit", edits: [{ type: "fitText", slideId: "s" }] },
      async () => layout.promise,
    );
    const accepting = session.accept(proposalId);
    await vi.waitFor(() => expect(writes()).toBe(1));
    layout.resolve([]);
    expect(toolError(await revising).code).toBe("proposal-busy");
    finishWrite();
    await accepting;
    expect(writes()).toBe(1);
    expect(ids(session)).toEqual(["t"]);
    expect(session.tools.proposalStatus(proposalId).status).toBe("accepted");
    expect(session.tools.pending()).toEqual([]);
  });

  it("refuses a second accept of the same proposal without releasing the first", async () => {
    const { session, proposalId, writes, finishWrite } = pausedSession();
    const accepting = session.accept(proposalId);
    await vi.waitFor(() => expect(writes()).toBe(1));
    await expect(session.accept(proposalId)).rejects.toThrow("being applied");
    expect(() => session.tools.reject(proposalId)).toThrow("being applied");
    expect(toolError(revise(session, proposalId)).code).toBe("proposal-busy");
    finishWrite();
    await accepting;
    expect(writes()).toBe(1);
    expect(ids(session)).toEqual(["t"]);
    expect(session.tools.proposalStatus(proposalId).status).toBe("accepted");
  });

  it("allows decisions again after an accept fails", async () => {
    const session = new DocumentSession(sdk, sample(), async () => false);
    const { proposalId } = toolValue(session.tools.execute("propose_edits", { baseVersion: 0, label: "Table", edits: [table("t")] }));
    await expect(session.accept(proposalId)).rejects.toThrow("Could not write");
    expect(toolValue(revise(session, proposalId)).proposalId).toBeDefined();
    expect(session.tools.proposalStatus(proposalId).status).toBe("replaced");
  });
});

describe("accepting through the host", () => {
  function notesDeck() {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("A"), createSlide("B"));
    return deck;
  }
  function proposeNotes(session: DocumentSession): string {
    const result = session.tools.execute("propose_edits", {
      baseVersion: 0,
      label: "Notes",
      edits: [{ type: "setSlideProps", slideId: "A", props: { notes: "agent" } }],
    });
    expect(result.isError, result.content).toBe(false);
    return toolValue(result).proposalId;
  }
  const notes = (deck: { slides: { notes?: string }[] }, index: number) => deck.slides[index]!.notes ?? "";

  it("blocks edits and other accepts during measurement, then unlocks after a failure", async () => {
    const write = vi.fn(async () => true);
    const session = new DocumentSession(sdk, notesDeck(), write);
    const id = proposeNotes(session);
    const other = proposeNotes(session);
    expect(session.tools).not.toHaveProperty("beginAccept");
    const measurement = deferred<void>();
    const accepting = session.accept(id, async () => {
      await measurement.promise;
      throw new Error("Measurement failed");
    });
    await expect(session.apply([], 0)).rejects.toThrow("being applied");
    await expect(session.accept(other)).rejects.toThrow("being applied");
    expect(write).not.toHaveBeenCalled();
    measurement.resolve();
    await expect(accepting).rejects.toThrow("Measurement failed");
    await session.accept(other);
    expect(write).toHaveBeenCalledTimes(1);
  });

  it("lets a host refuse a stale write without losing an external edit", async () => {
    const external = notesDeck();
    external.slides[1]!.notes = "human";
    let first = true;
    const session = new DocumentSession(sdk, notesDeck(), async (_deck, _change, isCurrent) => {
      if (first) {
        first = false;
        session.ingest(external);
      }
      return isCurrent();
    });
    const id = proposeNotes(session);
    await expect(session.accept(id)).rejects.toMatchObject({ body: { code: "stale-write" } });
    expect(notes(session.editor.deck, 1)).toBe("human");
    await session.accept(id);
    expect(notes(session.editor.deck, 0)).toBe("agent");
    expect(notes(session.editor.deck, 1)).toBe("human");
  });

  it("requires the authoritative host document after a successful stale write", async () => {
    const external = notesDeck();
    external.slides[1]!.notes = "human";
    const write = vi.fn(async () => {
      session.ingest(external);
      return true;
    });
    const session = new DocumentSession(sdk, notesDeck(), write);
    const id = proposeNotes(session);
    const failure = { body: { code: "resync-required" } };
    await expect(session.accept(id)).rejects.toMatchObject(failure);
    await expect(session.accept(id)).rejects.toMatchObject(failure);
    await expect(session.apply([], 1)).rejects.toMatchObject(failure);
    expect(write).toHaveBeenCalledTimes(1);
    expect(notes(session.editor.deck, 1)).toBe("human");
    session.ingest(external);
    await session.accept(id);
    expect(notes(session.editor.deck, 0)).toBe("agent");
    expect(notes(session.editor.deck, 1)).toBe("human");
  });

  it("recognizes an already written proposal on resync without applying it twice", async () => {
    const write = vi.fn(async (_deck: ReturnType<typeof notesDeck>) => true);
    const session = new DocumentSession(sdk, notesDeck(), write);
    const id = proposeNotes(session);
    vi.spyOn(session.editor, "accept").mockImplementationOnce(() => {
      throw new Error("Commit failed");
    });
    await expect(session.accept(id)).rejects.toMatchObject({ body: { code: "resync-required", reason: "Commit failed" } });
    expect(() => session.tools.reject(id)).toThrow("being applied");
    session.ingest(write.mock.calls[0]![0]);
    expect(session.tools.proposalStatus(id)).toEqual({ status: "accepted", version: 1 });
    await expect(session.accept(id)).rejects.toMatchObject({ body: { code: "proposal-accepted" } });
    expect(write).toHaveBeenCalledTimes(1);
  });

  it("records the accept that the host's reload brings in before anyone hears of the change, and names it as the cause", async () => {
    const writes: ReturnType<typeof notesDeck>[] = [];
    const elsewhere = [{ type: "setSlideProps" as const, slideId: "B", props: { notes: "elsewhere" } }];
    // Another change reaches the Editor while the host writes, so the commit fails and the host must reload.
    const session: DocumentSession = new DocumentSession(sdk, notesDeck(), async (deck) => {
      writes.push(deck);
      if (writes.length === 1) session.editor.transact({ origin: "user", operations: elsewhere });
      return true;
    });
    const id = proposeNotes(session);
    const propose = (label: string, notes: string, after?: string) =>
      toolValue(
        session.tools.execute("propose_edits", {
          baseVersion: session.editor.version,
          label,
          edits: [{ type: "setSlideProps", slideId: "A", props: { notes } }],
          ...(after ? { after } : {}),
        }),
      ).proposalId as string;
    const other = propose("Other", "other");
    const next = propose("Next", "agent, then more", id);
    const states = () => [id, other, next].map((p) => session.tools.proposalStatus(p));
    const heard: unknown[] = [];
    session.editor.subscribe(() => heard.push(states()));
    await expect(session.accept(id)).rejects.toMatchObject({ body: { code: "resync-required" } });
    heard.length = 0;
    session.ingest(writes[0]!);
    const version = session.editor.version;
    const expected = [
      { status: "accepted", version },
      { status: "needs-rebuild", version, cause: { acceptedProposal: id }, conflicts: [expect.objectContaining({ target: "slide:A" })] },
      { status: "pending", version },
    ];
    expect(heard).toEqual([expected]);
    expect(states()).toEqual(expected);
  });

  it("refuses a direct accept while the host writes, and a failed write changes neither document", async () => {
    for (const direct of [false, true]) {
      const host = notesDeck();
      const writes: { started: ReturnType<typeof deferred<void>>; result: ReturnType<typeof deferred<boolean>> }[] = [];
      const session = new DocumentSession(sdk, host, async () => {
        const write = writes.shift()!;
        write.started.resolve();
        return write.result.promise;
      });
      const id = proposeNotes(session);
      const first = { started: deferred<void>(), result: deferred<boolean>() };
      writes.push(first);
      const accepting = session.accept(id);
      await first.started.promise;
      if (direct) expect(session.tools.accept(id)).toMatchObject({ ok: false, errors: [{ code: "accept-through-host" }] });
      first.result.resolve(false);
      await expect(accepting).rejects.toThrow("Could not write");
      expect(notes(host, 0)).toBe("");
      expect(notes(session.editor.deck, 0)).toBe("");
      expect(session.tools.proposalStatus(id)).toEqual({ status: "pending", version: 0 });
      // The proposal can be accepted again.
      const second = { started: deferred<void>(), result: deferred<boolean>() };
      writes.push(second);
      second.result.resolve(true);
      await session.accept(id);
      expect(notes(session.editor.deck, 0)).toBe("agent");
      expect(session.tools.proposalStatus(id)).toEqual({ status: "accepted", version: 1 });
    }
  });

  it("refuses a direct accept through the tools of a session", () => {
    const session = new DocumentSession(sdk, notesDeck(), async () => true);
    const id = proposeNotes(session);
    expect(session.tools.accept(id)).toMatchObject({ ok: false, errors: [{ code: "accept-through-host" }] });
    expect(session.editor.version).toBe(0);
    expect(session.tools.proposalStatus(id)).toEqual({ status: "pending", version: 0 });
  });

  it("records the version of the accept when a listener edits the Editor during its notification", async () => {
    const closed: unknown[] = [];
    const session = new DocumentSession(sdk, notesDeck(), async () => true);
    const id = proposeNotes(session);
    session.editor.subscribe((event) => {
      if (event.version === 1)
        session.editor.transact({ origin: "user", operations: [{ type: "setSlideProps", slideId: "B", props: { notes: "later" } }] });
      closed.push(session.tools.proposalStatus(id));
    });
    await session.accept(id);
    expect(closed).toEqual([
      { status: "accepted", version: 1 },
      { status: "accepted", version: 1 },
    ]);
    expect(session.tools.proposalStatus(id)).toEqual({ status: "accepted", version: 1 });
    const read = toolValue(session.tools.execute("read_deck", { proposalId: id, slideId: "B", includeModel: true }));
    expect(read).toMatchObject({ status: "accepted", acceptedVersion: 1, version: 2 });
    expect(read.slide.notes).toBe("");
  });

  it("reports why a proposal that is not pending cannot be accepted", async () => {
    const session = new DocumentSession(sdk, notesDeck(), async () => true);
    const id = proposeNotes(session);
    await session.accept(id);
    await expect(session.accept(id)).rejects.toMatchObject({ body: { code: "proposal-accepted" } });
    await expect(session.accept("p999")).rejects.toMatchObject({ body: { code: "proposal-unknown" } });
  });

  it("states the reason in English with ASCII punctuation", async () => {
    const session = new DocumentSession(sdk, notesDeck(), async () => true);
    const id = proposeNotes(session);
    session.tools.reject(id);
    const error = session.proposalError(id);
    expect(error.body.code).toBe("proposal-rejected");
    expect(error.message).toMatch(/ \(proposal-rejected\)$/u);
    expect(error.message).not.toMatch(/[^\x20-\x7e]/u);
  });
});

describe("errors of a user's edit", () => {
  const notes = (text: string) => [{ type: "setSlideProps" as const, slideId: "s", props: { notes: text } }];

  it("reports a changed document, a failed write and an invalid edit by code", async () => {
    const stale = new DocumentSession(sdk, sample(), async () => true);
    await stale.apply(notes("first"), 0);
    // The same code as a document that changes while the host writes, so that a host handles both the same way.
    await expect(stale.apply(notes("late"), 0)).rejects.toMatchObject({ body: { code: "stale-write", version: 1 } });

    const unwritten = new DocumentSession(sdk, sample(), async () => false);
    await expect(unwritten.apply(notes("lost"), 0)).rejects.toMatchObject({ body: { code: "write-failed" } });
    expect(unwritten.editor.version).toBe(0);

    const invalid = new DocumentSession(sdk, sample(), async () => true);
    await expect(invalid.apply([{ type: "deleteSlide", slideId: "missing" }], 0)).rejects.toMatchObject({
      body: { code: "invalid-proposal" },
    });
    expect(invalid.editor.version).toBe(0);
  });
});
