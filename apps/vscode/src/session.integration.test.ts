import { coreValidation } from "@ptica/core/validation";
import { createKpi } from "@ptica/example-kpi";
import { createTextCard } from "@ptica/example-text-card";
import { CHART_ID, chartFromTsv } from "@ptica/extension-chart";
import {
  addStandardMaster,
  addTextBox,
  createEmptyDeck,
  createFrame,
  createSlide,
  Editor,
  fitTableRows,
  pageNumberElement,
  setDefaultMasterLayout,
  setPageNumbering,
  setPlainText,
} from "@ptica/extension-office/model";
import { exportPptx, importPptx } from "@ptica/extension-office/pptx";
import { createVegaLite, sampleVegaLiteSpec } from "@ptica/extension-vega-lite";
import { expect, it, vi } from "vitest";
import { needsCustomSnapshot } from "./extensions.ts";
import { assetFile, decodeProject, encodeProject } from "./project.ts";
import { DocumentSession } from "./session.ts";

function sample() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  return deck;
}
it("ホストへの確定・外部編集・Undo相当の復元で版を巻き戻さない", async () => {
  const initial = sample();
  let text = encodeProject(initial);
  const session = new DocumentSession(initial, async (deck) => {
    text = encodeProject(deck);
    session.ingest(decodeProject(text));
    return true;
  });
  await session.apply(addTextBox(session.editor.deck, "s", "t", createFrame(0, 0, 1000000, 1000000), "本文"), 0);
  expect(session.editor.version).toBe(1);
  expect(decodeProject(text)).toEqual(session.editor.deck);
  const changed = session.editor.deck;
  session.ingest(initial);
  expect(session.editor.version).toBe(2);
  session.ingest(changed);
  expect(session.editor.version).toBe(3);
  await expect(session.apply([], 1)).rejects.toThrow("changed");
});

it("位置のUndoは属性の差分だけを返し、本文と他ページの参照を保持する", async () => {
  const initial = sample();
  const session = new DocumentSession(initial, async () => true);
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
  const session = new DocumentSession(initial, async () => true);
  await session.apply(addTextBox(session.editor.deck, "s", "t", createFrame(0, 0, 1000000, 1000000), "本文"), 0);
  session.execute("read_deck", {});
  const proposal = JSON.parse(
    session.execute("propose_edits", { baseVersion: 1, label: "AI", edits: [{ type: "setPlainText", elementId: "t", text: "AI本文" }] })
      .content,
  );
  const before = session.editor.deck;
  expect(session.editor.deck).toBe(before);
  await session.apply(setPlainText(before, "t", "人間の変更"), 1);
  await expect(session.accept(proposal.proposalId)).rejects.toThrow("conflict");
  expect(session.editor.deck.slides[0]!.elements[0]).toMatchObject({ text: { paragraphs: [{ inlines: [{ text: "人間の変更" }] }] } });
});
it("書き込み失敗・計測中の変更では提案を確定しない", async () => {
  const initial = sample();
  const failed = new DocumentSession(initial, async () => false);
  await expect(failed.apply(addTextBox(initial, "s", "t", createFrame(0, 0, 1000, 1000)), 0)).rejects.toThrow();
  expect(failed.editor.version).toBe(0);
  const session = new DocumentSession(initial, async () => true);
  const p = JSON.parse(
    session.execute("propose_edits", {
      baseVersion: 0,
      label: "追加",
      edits: [{ type: "addTable", slideId: "s", id: "t", rect: { x: 0, y: 0, width: 236, height: 158 }, rows: 2, columns: 2 }],
    }).content,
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
it("JSON文書の往復と未知の形式・不正な文書を検証する", () => {
  expect(decodeProject(encodeProject(sample()))).toEqual(sample());
  expect(() => decodeProject('{"format":"ptica-project","version":99,"deck":{}}')).toThrow();
  expect(() => decodeProject('{"format":"ptica-project","version":1,"deck":{"schemaVersion":2}}')).toThrow();
  expect(assetFile("../x")).toBe("assets/..%2Fx.bin");
  expect(assetFile("..")).toBe("assets/...bin");
});

it("表の計測をプレビューと確定に共通で適用し、承認前は文書を変えない", async () => {
  const initial = sample();
  const session = new DocumentSession(initial, async () => true);
  const p = JSON.parse(
    session.execute("propose_edits", {
      baseVersion: 0,
      label: "表",
      edits: [{ type: "addTable", slideId: "s", id: "t", rect: { x: 0, y: 0, width: 236, height: 15 }, rows: 1, columns: 1 }],
    }).content,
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
  const session = new DocumentSession(sample(), async () => true);
  const p = JSON.parse(
    session.execute("propose_edits", {
      baseVersion: 0,
      label: "表",
      edits: [{ type: "addTable", slideId: "s", id: "t", rect: { x: 0, y: 0, width: 236, height: 15 }, rows: 1, columns: 1 }],
    }).content,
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
  const session = new DocumentSession(sample(), vi.fn().mockResolvedValueOnce(false).mockResolvedValue(true));
  const p = JSON.parse(
    session.execute("propose_edits", {
      baseVersion: 0,
      label: "表",
      edits: [{ type: "addTable", slideId: "s", id: "t", rect: { x: 0, y: 0, width: 236, height: 15 }, rows: 1, columns: 1 }],
    }).content,
  );
  const measure = vi.fn(async () => []);
  await session.prepareProposal(p.proposalId, measure);
  await expect(session.accept(p.proposalId, measure)).rejects.toThrow("write the document");
  await session.accept(p.proposalId, measure);
  expect(measure).toHaveBeenCalledTimes(1);
  const next = JSON.parse(
    session.execute("propose_edits", {
      baseVersion: 1,
      label: "本文",
      edits: [{ type: "setPlainText", elementId: "t", cellId: "t.r0c0", text: "AI" }],
    }).content,
  );
  await session.prepareProposal(next.proposalId, measure);
  await session.apply([{ type: "deleteElement", elementId: "t" }], 1);
  await expect(session.accept(next.proposalId, measure)).rejects.toThrow("conflict");
});

it("外部更新では変更したページだけを置換し、未変更ページを保持する", () => {
  const deck = sample();
  for (let i = 0; i < 39; i++) deck.slides.push(createSlide(`s${i}`));
  const session = new DocumentSession(deck, async () => true);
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
  const session = new DocumentSession(sample(), async () => true);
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
  const session = new DocumentSession(sample(), async () => true);
  await session.apply(setPageNumbering(session.editor.deck, { enabled: true }), 0);
  const enabled = session.editor.deck;
  await session.apply(setPageNumbering(enabled, { enabled: false }), 1);
  const patch = session.ingest(enabled);
  expect(patch).toEqual([{ type: "setDeckProps", props: { pageNumbering: { enabled: true, start: 1 } } }]);
  expect(session.editor.deck.slides[0]).toBe(enabled.slides[0]);
});

it("既定レイアウトの外部Undo/Redoを差分と文書置換の両方で同期する", async () => {
  const session = new DocumentSession(sample(), async () => true);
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
  const session = new DocumentSession(initial, async () => true);
  const next = structuredClone(initial);
  const card = next.slides[0]!.elements[0]!;
  if (card.type !== "custom") throw new Error("KPIがありません");
  card.data = { ...(card.data as object), value: 2 };
  expect(session.ingest(next)).toEqual([{ type: "setCustomData", elementId: "kpi", dataVersion: 1, data: card.data }]);
  expect(session.editor.deck).toEqual(next);
  session.ingest(initial);
  expect(session.editor.deck).toEqual(initial);
});

it("非同期の確定準備が失敗したら書き込みも文書変更も行わない", async () => {
  const write = vi.fn(async () => true);
  const session = new DocumentSession(sample(), write);
  const before = session.editor.deck;
  session.prepareCommit = async () => {
    throw new Error("画像生成失敗");
  };
  await expect(session.apply(addTextBox(before, "s", "t", createFrame(0, 0, 1000000, 1000000), "本文"), 0)).rejects.toThrow("画像生成失敗");
  expect(write).not.toHaveBeenCalled();
  expect(session.editor.deck).toBe(before);
  delete session.prepareCommit;
  await session.apply(addTextBox(before, "s", "t", createFrame(0, 0, 1000000, 1000000), "本文"), 0);
  expect(write).toHaveBeenCalledTimes(1);
});
it("非同期の確定準備中に外部更新されたら古い版を書き込まない", async () => {
  const write = vi.fn(async () => true);
  const session = new DocumentSession(sample(), write);
  let finish!: (operations: import("@ptica/extension-office/model").Operation[]) => void;
  session.prepareCommit = () =>
    new Promise((resolve) => {
      finish = resolve;
    });
  const applying = session.apply(addTextBox(session.editor.deck, "s", "t", createFrame(0, 0, 1000000, 1000000), "本文"), 0);
  const external = sample();
  external.slides[0]!.notes = "外部からの変更";
  session.ingest(external);
  finish([]);
  await expect(applying).rejects.toThrow("while preparing the fallback image");
  expect(write).not.toHaveBeenCalled();
  expect(session.editor.deck).toEqual(external);
});

it.each([false, true])("禁則設定の外部変更と保存を反映する（文書全体の置換: %s）", async (replace) => {
  const initial = sample();
  const write = vi.fn(async (_deck: import("@ptica/extension-office/model").Deck) => true);
  const session = new DocumentSession(initial, write);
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

it("名前付き本文のホスト履歴復元は本文操作を使い、別領域の提案を保つ", () => {
  const initial = sample();
  initial.slides[0]!.elements.push(createTextCard("card", createFrame(0, 0, 1000000, 1000000)));
  const session = new DocumentSession(initial, async () => true);
  const original = session.editor.deck;
  const proposal = session.editor.propose({ baseVersion: 0, operations: setPlainText(original, "card", "AIの見出し", undefined, "title") });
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
  expect(session.editor.propose(proposal.input).conflicts).toEqual([]);
  session.ingest(original);
  expect(session.editor.deck).toEqual(original);
  session.ingest(next);
  expect(session.editor.deck).toEqual(next);
});

it("表示を開かず拡張の棒グラフの値を確定し、ネイティブPPTXを出力できる", async () => {
  const deck = sample();
  const session = new DocumentSession(deck, async () => true);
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
  expect(needsCustomSnapshot(element, session.editor.extensions)).toBe(false);
  expect(needsCustomSnapshot({ ...element, dataVersion: 2 }, session.editor.extensions)).toBe(true);
  const result = exportPptx(session.editor.deck, { extensions: session.editor.extensions });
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
  const session = new DocumentSession(initial, async () => true, {
    acceptAsset: (asset) => staged.has(asset.id) && asset.uri === `asset:${asset.id}`,
  });
  const propose = (asset: object) =>
    JSON.parse(
      session.execute("propose_edits", {
        baseVersion: 0,
        label: "画像",
        edits: [
          { type: "insertAsset", index: 0, asset: { kind: "image", mimeType: "image/png", pixelWidth: 10, pixelHeight: 10, ...asset } },
        ],
      }).content,
    ) as { proposalId?: string; code?: string };
  session.execute("read_deck", {});
  expect(propose({ id: "image-1", uri: "asset:image-1" }).proposalId).toBeDefined();
  expect(propose({ id: "fake", uri: "screens/dashboard.png" }).code).toBe("asset-not-imported");
  expect(propose({ id: "image-1", uri: "data:image/png;base64,AAAA" }).code).toBe("asset-not-imported");
  // 判定を渡さないホストでは、画像を登録できない。
  const plain = new DocumentSession(initial, async () => true);
  plain.execute("read_deck", {});
  const result = JSON.parse(
    plain.execute("propose_edits", {
      baseVersion: 0,
      label: "画像",
      edits: [
        {
          type: "insertAsset",
          index: 0,
          asset: { id: "image-1", kind: "image", uri: "asset:image-1", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 },
        },
      ],
    }).content,
  );
  expect(result.code).toBe("asset-not-imported");
});

it("takes in a restored version with one check of the whole document", async () => {
  // VS Code's undo restores a version that shares its unchanged parts with the Editor. With large chart data, checking
  // the whole document four times and writing both versions out as text to compare them took about 0.4 s for each undo.
  const initial = sample();
  const session = new DocumentSession(initial, async () => true);
  await session.apply(addTextBox(initial, "s", "t", createFrame(0, 0, 1000000, 1000000), "本文"), 0);
  const before = session.editor.deck;
  const frame = before.slides[0]!.elements[0]!.frame;
  await session.apply([{ type: "setElementProps", elementId: "t", props: { frame: { ...frame, x: 10000 } } }], 1);
  const checks = [vi.spyOn(coreValidation.checks, "deck"), vi.spyOn(Editor.validation.checks, "deck")];
  const stringify = vi.spyOn(JSON, "stringify");
  try {
    expect(session.ingest(before)).toEqual([{ type: "setElementProps", elementId: "t", props: { frame }, preserveLayout: true }]);
    expect(checks.map((check) => check.mock.calls.length)).toEqual([0, 1]);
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
  const session = new DocumentSession(initial, async () => true);
  await session.apply(addTextBox(initial, "s", "t", createFrame(0, 0, 1000000, 1000000), "本文"), 0);
  const before = session.editor.deck;
  const next = structuredClone(before);
  Object.assign(next.slides[0]!.elements[0]!, {
    geometryExtension: { extension: "ptica.office.geometry", dataVersion: 1, data: { unknown: true } },
  });
  expect(() => session.ingest(next)).toThrow();
  expect(session.editor.deck).toBe(before);
});

it("undoes a new fallback image without replacing the slides", async () => {
  // Committing an edit of a chart adds a new fallback image. Undoing it replaced the whole document, so the editor view
  // drew every chart again.
  const image = (id: string) => ({
    id,
    kind: "image" as const,
    mimeType: "image/png" as const,
    uri: `asset:${id}`,
    pixelWidth: 2,
    pixelHeight: 1,
  });
  const chart = createVegaLite("chart", createFrame(0, 0, 3000000, 2000000), structuredClone(sampleVegaLiteSpec));
  chart.references.assets["ptica.snapshot"] = "old";
  chart.fallback = { assetKey: "ptica.snapshot", source: "old", renderer: "test" };
  const initial = sample();
  initial.assets.push(image("logo"), image("old"));
  initial.slides[0]!.elements.push(chart);
  initial.slides.push(createSlide("other"));
  const session = new DocumentSession(initial, async () => true);
  const before = session.editor.deck;
  // The edit: a wider chart with a new fallback image in place of the old one.
  const resized = structuredClone(before);
  resized.assets.splice(1, 1, image("new"));
  const element = resized.slides[0]!.elements[0]!;
  if (element.type !== "custom") throw new Error("The chart is missing.");
  element.frame.cx = 4000000;
  element.references.assets["ptica.snapshot"] = "new";
  element.fallback = { assetKey: "ptica.snapshot", source: "new", renderer: "test" };
  for (const to of [resized, before]) {
    const other = session.editor.deck.slides[1];
    const operations = session.ingest(structuredClone(to));
    expect(operations.map((op) => op.type)).toEqual(["insertAsset", "setCustomFallback", "setElementProps", "deleteAsset"]);
    expect(session.editor.deck).toEqual(to);
    expect(session.editor.deck.slides[1]).toBe(other);
  }
});

it("returns the operations that committing adds for the editor view", async () => {
  // The host adds the fallback images of changed charts while it commits an edit made in the editor view. The view
  // applies them, so that it can take in a later undo as a change.
  const session = new DocumentSession(sample(), async () => true);
  const asset = {
    id: "fallback",
    kind: "image" as const,
    mimeType: "image/png" as const,
    uri: "asset:fallback",
    pixelWidth: 2,
    pixelHeight: 1,
  };
  session.prepareCommit = async (deck) => [{ type: "insertAsset", index: deck.assets.length, asset }];
  const added = await session.apply(addTextBox(session.editor.deck, "s", "t", createFrame(0, 0, 1000000, 1000000), "本文"), 0);
  expect(added).toEqual([{ type: "insertAsset", index: 0, asset }]);
  expect(session.editor.deck.assets).toEqual([asset]);
  delete session.prepareCommit;
  expect(await session.apply(addTextBox(session.editor.deck, "s", "u", createFrame(0, 0, 1000000, 1000000), "本文"), 1)).toEqual([]);
});
