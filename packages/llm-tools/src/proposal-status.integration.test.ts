import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
} from "@ptica/extension-office/model";
import { expect, it, vi } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools, createHostDeckTools, DeckToolError, SVG_ELEMENTS, toolDefinitions } from "./index.ts";

function setup() {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [createTextBox("body", createFrame(0, 0, 100, 100), createTextBody([createParagraph([createTextRun("元")])]))]),
  );
  const editor = new Editor(deck);
  return { editor, tools: createDeckTools(editor) };
}
const propose = (tools: ReturnType<typeof createDeckTools>, version: number, text: string) =>
  toolValue(
    tools.execute("propose_edits", { baseVersion: version, label: text, edits: [{ type: "setPlainText", elementId: "body", text }] }),
  ).proposalId as string;

it("承認・破棄・置換・競合・不明の提案を、エラーのcodeで区別する", () => {
  const { editor, tools } = setup();
  const accepted = propose(tools, 0, "承認");
  const rejected = propose(tools, 0, "破棄");
  const stale = propose(tools, 0, "競合");
  const replaced = propose(tools, 0, "置換");
  expect(tools.proposalStatus(stale)).toEqual({ status: "pending", version: 0 });
  tools.reject(rejected);
  const revised = toolValue(
    tools.execute("propose_edits", {
      baseVersion: 0,
      proposalId: replaced,
      label: "修正",
      edits: [{ type: "setSlideProps", slideId: "s", props: { notes: "注" } }],
    }),
  ).proposalId;
  expect(tools.accept(accepted).ok).toBe(true);

  const read = (id: string) => toolError<{ proposal: { status: string } }>(tools.execute("read_deck", { proposalId: id }));
  // 承認済みの提案は、承認した直後の文書として読める（承認とAIの確認が前後しても使える）。
  expect(toolValue(tools.execute("read_deck", { proposalId: accepted }))).toMatchObject({
    proposalId: accepted,
    status: "accepted",
  });
  expect(tools.proposalError(accepted).body.code).toBe("proposal-accepted");
  expect(read(rejected).code).toBe("proposal-rejected");
  // 置き換わった提案の読み取りは置き換え先を読む。置き換え先が使えないときは、その状態を返す。
  expect(tools.proposalStatus(replaced)).toEqual({ status: "replaced", replacedBy: revised });
  expect(read(replaced)).toMatchObject({ proposal: { id: revised } });
  expect(read("p999").code).toBe("proposal-unknown");
  // 同じ本文を変える提案は、承認された提案と競合して失効する。
  expect(read(stale).code).toBe("proposal-needs-rebuild");
  const conflicts = [{ code: "concurrent-edit", target: "element:body" }];
  expect(tools.proposalStatus(stale)).toMatchObject({ status: "needs-rebuild", version: editor.version, conflicts });
  expect(read(stale)).toMatchObject({ proposal: { conflicts } });
  const partial = tools.execute("propose_edits", {
    baseVersion: editor.version,
    proposalId: accepted,
    label: "追加",
    edits: [{ type: "setSlideProps", slideId: "s", props: { notes: "注" } }],
  });
  expect(toolError(partial).code).toBe("proposal-accepted");
  const again = tools.accept(accepted);
  expect(again.ok).toBe(false);
  expect(!again.ok && again.errors[0]!.code).toBe("proposal-accepted");
});

/** Slides A and B with empty notes, tools that record each closed proposal, and a proposal that writes "agent" in A's notes. */
function notesSetup(hostWrites = false) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("A"), createSlide("B"));
  const editor = new Editor(deck);
  const closed: string[] = [];
  const onProposalClosed = (id: string, status: { status: string }) => closed.push(`${id}:${status.status}`);
  const host = createHostDeckTools(editor, { onProposalClosed });
  const tools = hostWrites ? host.tools : createDeckTools(editor, { onProposalClosed });
  const id = proposeNotes(tools, 0, "agent");
  return { editor, tools, closed, id, host };
}
function proposeNotes(tools: ReturnType<typeof createDeckTools>, baseVersion: number, notes: string, proposalId?: string): string {
  const result = tools.execute("propose_edits", {
    baseVersion,
    label: "Notes",
    edits: [{ type: "setSlideProps", slideId: "A", props: { notes } }],
    ...(proposalId ? { proposalId } : {}),
  });
  expect(result.isError, result.content).toBe(false);
  return toolValue(result).proposalId;
}
const notes = (editor: Editor, index: number) => editor.deck.slides[index]!.notes ?? "";

it("keeps an accepted proposal accepted when a listener rejects it during the change notification", () => {
  for (const rejectInListener of [false, true]) {
    const { editor, tools, closed, id } = notesSetup();
    editor.subscribe(() => {
      if (rejectInListener) tools.reject(id);
    });
    expect(tools.accept(id)).toEqual({ ok: true });
    expect(notes(editor, 0)).toBe("agent");
    expect(tools.proposalStatus(id)).toEqual({ status: "accepted", version: 1 });
    expect(closed).toEqual([`${id}:accepted`]);
  }
});

it("records the version and document of the accept itself when a listener edits during its notification", () => {
  const { editor, tools, id } = notesSetup();
  editor.subscribe((event) => {
    if (event.version === 1)
      editor.transact({ origin: "user", operations: [{ type: "setSlideProps", slideId: "B", props: { notes: "later" } }] });
  });
  expect(tools.accept(id)).toEqual({ ok: true });
  expect(editor.version).toBe(2);
  expect(notes(editor, 1)).toBe("later");
  expect(tools.proposalStatus(id)).toEqual({ status: "accepted", version: 1 });
  const read = toolValue(tools.execute("read_deck", { proposalId: id, slideId: "B", includeModel: true }));
  // The read starts with the version and the state of the proposal, as inspect_slide and render_slide do.
  expect(Object.entries(read).slice(0, 5)).toEqual(
    Object.entries({ version: 2, proposalId: id, status: "accepted", acceptedVersion: 1, nextBaseVersion: 2 }),
  );
  expect(read.slide.notes).toBe("");
  // The version of the accept stays available as the base of the next proposal.
  expect(proposeNotes(tools, 1, "next")).toBeDefined();
});

it("reports a proposal as accepted to the listeners of its accept", () => {
  const { editor, tools, id } = notesSetup();
  const seen: unknown[] = [];
  editor.subscribe(() => {
    seen.push(tools.proposalStatus(id));
    const read = toolValue(tools.execute("read_deck", { proposalId: id, slideId: "A", includeModel: true }));
    seen.push([read.status, read.acceptedVersion, read.slide.notes]);
  });
  tools.accept(id);
  expect(seen).toEqual([{ status: "accepted", version: 1 }, ["accepted", 1, "agent"]]);
});

it("closes each proposal once, with its final status", () => {
  const { tools, closed, id } = notesSetup();
  expect(tools.accept(id)).toEqual({ ok: true });
  expect(tools.accept(id)).toMatchObject({ ok: false, errors: [{ code: "proposal-accepted" }] });
  tools.reject(id);
  const rejected = proposeNotes(tools, 1, "rejected");
  tools.reject(rejected);
  tools.reject(rejected);
  const revised = proposeNotes(tools, 1, "first");
  const revision = proposeNotes(tools, 1, "second", revised);
  expect(closed).toEqual([`${id}:accepted`, `${rejected}:rejected`, `${revised}:replaced`]);
  expect(tools.proposalStatus(id)).toEqual({ status: "accepted", version: 1 });
  expect(tools.proposalStatus(revision)).toEqual({ status: "pending", version: 1 });
});

it("tells onProposalClosed of a replaced proposal once its revision is pending", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("A"));
  const seen: unknown[] = [];
  const tools: ReturnType<typeof createDeckTools> = createDeckTools(new Editor(deck), {
    onProposalClosed: (id, status) =>
      seen.push({
        id,
        status: status.status,
        pending: tools.pending().map((p) => p.id),
        revision: status.status === "replaced" ? tools.proposalStatus(status.replacedBy).status : undefined,
      }),
  });
  const first = proposeNotes(tools, 0, "first");
  const revision = proposeNotes(tools, 0, "second", first);
  expect(seen).toEqual([{ id: first, status: "replaced", pending: [revision], revision: "pending" }]);
});

it("records the commit through an Editor override that forwards only the proposal", () => {
  const calls = vi.fn();
  class CustomEditor extends Editor {
    override accept(proposal: Parameters<Editor["accept"]>[0]) {
      calls();
      return super.accept(proposal);
    }
  }
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("A"));
  const closed = vi.fn();
  const tools = createDeckTools(new CustomEditor(deck), { onProposalClosed: closed });
  const id = proposeNotes(tools, 0, "agent");
  expect(tools.accept(id)).toEqual({ ok: true });
  expect(calls).toHaveBeenCalledOnce();
  expect(closed).toHaveBeenCalledExactlyOnceWith(id, { status: "accepted", version: 1 });
});

it("records a proposal that a host accepts through beginAccept", () => {
  const { editor, tools, closed, id, host } = notesSetup(true);
  const proposal = tools.proposal(id);
  const acceptance = host.beginAccept(id);
  expect(() => host.beginAccept(id)).toThrow("being applied");
  expect(() => tools.reject(id)).toThrow("being applied");
  expect(tools.accept(id)).toMatchObject({ ok: false, errors: [{ code: "accept-through-host" }] });
  const revision = tools.execute("propose_edits", {
    baseVersion: 0,
    proposalId: id,
    label: "Revise",
    edits: [{ type: "addSlide", id: "C" }],
  });
  expect(toolError(revision).code).toBe("proposal-busy");
  // Until the commit, the proposal is pending: the document does not have it yet.
  expect(tools.proposalStatus(id)).toEqual({ status: "pending", version: 0 });
  expect(acceptance.commit(tools.proposal(id))).toEqual({ ok: true });
  acceptance.release();
  acceptance.release();
  expect(notes(editor, 0)).toBe("agent");
  expect(tools.proposalStatus(id)).toEqual({ status: "accepted", version: 1 });
  expect(closed).toEqual([`${id}:accepted`]);
  expect(() => acceptance.commit(proposal)).toThrow("has ended");
  expect(() => host.beginAccept(id)).toThrow("accepted");
});

it("makes a proposal pending again when a host ends an acceptance without committing it", () => {
  const { editor, tools, closed, id, host } = notesSetup(true);
  host.beginAccept(id).release();
  expect(editor.version).toBe(0);
  expect(tools.proposalStatus(id)).toEqual({ status: "pending", version: 0 });
  expect(closed).toEqual([]);
  const retry = host.beginAccept(id);
  expect(retry.commit(tools.proposal(id))).toEqual({ ok: true });
  retry.release();
});

it("refuses an accept that does not go through the host when the host writes accepted proposals", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("A"));
  const editor = new Editor(deck);
  const host = createHostDeckTools(editor);
  const { tools } = host;
  const id = proposeNotes(tools, 0, "agent");
  expect(tools.accept(id)).toMatchObject({ ok: false, errors: [{ code: "accept-through-host" }] });
  expect(editor.version).toBe(0);
  expect(tools.proposalStatus(id)).toEqual({ status: "pending", version: 0 });
  const acceptance = host.beginAccept(id);
  expect(acceptance.commit(tools.proposal(id))).toEqual({ ok: true });
  acceptance.release();
  expect(tools.proposalStatus(id)).toEqual({ status: "accepted", version: 1 });
});

it("refuses other proposals and their measured previews before recording the intended proposal", () => {
  const { editor, tools, id, host } = notesSetup(true);
  const other = proposeNotes(tools, 0, "other");
  const extra = [{ type: "setSlideProps" as const, slideId: "B", props: { notes: "measured" } }];
  const acceptance = host.beginAccept(id);
  for (const proposal of [tools.proposal(other), host.prepare(other, extra)]) {
    expect(acceptance.commit(proposal)).toMatchObject({ ok: false, errors: [{ code: "proposal-mismatch" }] });
  }
  expect(editor.version).toBe(0);
  expect(acceptance.commit(host.prepare(id, extra))).toEqual({ ok: true });
  acceptance.release();
  expect(notes(editor, 0)).toBe("agent");
  expect(notes(editor, 1)).toBe("measured");
  expect(tools.proposalStatus(id).status).toBe("accepted");
});

it("概要に未承認提案の状態を返し、載せ直せる提案は最新の版で読める", () => {
  const { editor, tools } = setup();
  const id = propose(tools, 0, "提案");
  editor.transact({ operations: [{ type: "setSlideProps", slideId: "s", props: { notes: "利用者" } }], origin: "user" });
  const outline = toolValue(tools.execute("read_deck", {}));
  expect(outline.proposals).toEqual([{ id, label: "提案", status: "pending", version: editor.version }]);
  const view = toolValue(tools.execute("read_deck", { includeModel: true, proposalId: id, slideId: "s" }));
  expect(view.slide.notes).toBe("利用者");
});

it("LLM向けの読み取りと入力：既定のptの要約・置き換え先の追跡・略記・再送の案内", () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor);
  const propose = (edits: unknown[], proposalId?: string) =>
    tools.execute("propose_edits", { baseVersion: editor.version, label: "編集", edits, ...(proposalId ? { proposalId } : {}) });
  const created = toolValue(
    propose([
      { type: "addSlide", id: "s" },
      {
        type: "addTable",
        slideId: "s",
        id: "t",
        rect: { x: 0, y: 0, width: 300, height: 100 },
        values: [
          ["a", "b"],
          ["c", "d"],
        ],
        fontSize: 14,
      },
      { type: "addContent", slideId: "s", content: { type: "text", id: "body", x: 0, y: 200, width: 300, height: 40, text: "本文" } },
    ]),
  );
  expect(tools.accept(created.proposalId).ok).toBe(true);
  // スライドの読み取りは既定でptの要約と表のセルを返し、正本はincludeModelのときだけ返す。
  const compact = toolValue(tools.execute("read_deck", { slideId: "s" }));
  expect(compact.slide).toBeUndefined();
  // 全セルで揃った書式は表のcellStyleに一度だけ返し、各セルには本文と異なる値だけを返す。
  expect(compact.pt.slides[0].elements[0].cellStyle).toMatchObject({ fontSize: 14 });
  expect(compact.pt.slides[0].elements[0].cells[3]).toEqual({ cellId: "t.r1c1", row: 1, column: 1, text: "d" });
  const full = toolValue(tools.execute("read_deck", { slideId: "s", includeModel: true }));
  expect(JSON.stringify(compact).length).toBeLessThan(JSON.stringify(full).length / 2);
  // 低水準の書式の色の略記と、要素からスライドが決まる操作のslideIdを受け付ける。
  const first = toolValue(propose([{ type: "setTextStyle", target: { elementId: "body" }, style: { color: "#ff0000" } }]));
  expect(first.proposalId).toBeDefined();
  const slide = toolError(propose([{ type: "updateContent", slideId: "x", elementId: "body", text: "新" }]));
  expect(slide.diagnostics[0].message).toContain("belongs to slide s, rather than x");
  // 部分修正で置き換わった提案の読み取りは置き換え先を読み、承認には古いIDを使わせない。
  const second = toolValue(propose([{ type: "updateContent", slideId: "s", elementId: "body", text: "二" }], first.proposalId));
  expect(tools.latestProposal(first.proposalId)).toBe(second.proposalId);
  expect(toolValue(tools.execute("read_deck", { proposalId: first.proposalId, slideId: "s" }))).toMatchObject({
    proposalId: second.proposalId,
    followedFrom: first.proposalId,
  });
  expect(tools.accept(first.proposalId).ok).toBe(false);
  // 部分修正で作成済みの操作を再送したときは、元の提案に続けて適用することを知らせる。
  const added = toolValue(propose([{ type: "duplicateSlide", slideId: "s", id: "copy" }]));
  const resent = toolError(propose([{ type: "duplicateSlide", slideId: "s", id: "copy" }], added.proposalId));
  expect(resent.error).toContain("omit operations already included");
});

it("propose_editsの広告はよく使う小さな操作の型だけを載せ、その他は名前を列挙する", () => {
  const definitions = toolDefinitions();
  // The advertisement travels in every turn, so each tool earns its room. withdraw_proposal and the proposal-review
  // arguments of propose_edits raised the budget once, from 20000.
  expect(JSON.stringify(definitions).length).toBeLessThan(21000);
  const variants = (
    definitions.find((d) => d.name === "propose_edits")!.input_schema.properties as {
      edits: { items: { anyOf: { properties: { type: { const?: string; enum?: string[] } } }[] } };
    }
  ).edits.items.anyOf;
  const listed = toolValue(createDeckTools(new Editor(createEmptyDeck())).execute("get_edit_schema", {})).edits.map(
    (e: { type: string }) => e.type,
  );
  const inline = variants.slice(0, -1).map((v) => v.properties.type.const as string);
  expect([...inline, ...(variants.at(-1)!.properties.type.enum as string[])].sort()).toEqual([...listed].sort());
  expect(JSON.stringify(variants.slice(0, -1))).not.toContain("$ref");
  // Each alternative takes edits of the same shape, which the item names without listing them again.
  const alternatives = definitions.find((d) => d.name === "propose_edits")!.input_schema.properties as {
    variants: { items: { properties: { edits: { items: unknown } } } };
  };
  expect(alternatives.variants.items.properties.edits.items).toMatchObject({ type: "object", required: ["type"] });
});

it("接続は辺を位置関係から選び、辺・カギ線・線端・書式・ラベルを指定できる", () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor);
  const box = (id: string, x: number, y: number) => ({
    type: "addContent",
    slideId: "s",
    content: { type: "shape", id, geometry: "rect", x, y, width: 100, height: 50 },
  });
  const proposed = toolValue(
    tools.execute("propose_edits", {
      baseVersion: 0,
      label: "図",
      edits: [
        { type: "addSlide", id: "s" },
        box("top", 300, 40),
        box("left", 60, 300),
        box("right", 600, 40),
        { type: "addConnector", id: "down", startId: "top", endId: "left", routing: "elbow" },
        { type: "addConnector", id: "auto", startId: "top", endId: "right", routing: "auto" },
        {
          type: "addConnector",
          id: "side",
          startId: "top",
          endId: "right",
          arrow: { start: "oval", end: { type: "stealth", width: "lg", length: "sm" } },
          line: { color: "accent2", width: 2, dash: "dash" },
          label: "承認",
        },
        { type: "addConnector", id: "fixed", startId: "left", endId: "right", startSide: "top", endSide: "bottom" },
      ],
    }),
  );
  const deck = tools.pending().find((p) => p.id === proposed.proposalId)!.proposal.preview!;
  /** The parts of a connector or of its label that the test reads. */
  type Read = Record<string, unknown> & { connectorPath: { points: unknown[] }; text: { paragraphs: { inlines: { text: string }[] }[] } };
  const el = (id: string) => deck.slides[0]!.elements.find((e) => e.id === id) as never as Read;
  // 縦に離れていれば下辺→上辺、横に並べば右辺→左辺を自動で選ぶ。
  expect(el("down").connections).toMatchObject({ start: { side: "bottom" }, end: { side: "top" } });
  expect(el("down").routing).toBe("elbow");
  expect(el("auto").connectorPath.points).toHaveLength(2);
  expect(el("side").connections).toMatchObject({ start: { side: "right" }, end: { side: "left" } });
  expect(el("side").line).toMatchObject({
    color: { kind: "theme", value: "accent2" },
    width: 25400,
    dash: "dash",
    headEnd: { type: "oval", width: "med", length: "med" },
    tailEnd: { type: "stealth", width: "lg", length: "sm" },
  });
  expect(el("side.label").text.paragraphs[0]!.inlines[0]!.text).toBe("承認");
  expect(el("fixed").connections).toMatchObject({ start: { side: "top" }, end: { side: "bottom" } });
});

it("SVGの内容はホストの登録で原本と代替画像を持つ画像になり、危険な記述と未対応のホストを拒否する", () => {
  const editor = new Editor(createEmptyDeck());
  const registered: string[] = [];
  const asset = (id: string, mimeType: "image/svg+xml" | "image/png") => ({
    id,
    kind: "image" as const,
    mimeType,
    uri: `asset:${id}`,
    pixelWidth: 24,
    pixelHeight: 12,
  });
  const tools = createDeckTools(editor, {
    prepareSvg: (svg, id) => {
      registered.push(svg);
      return { vector: asset(`${id}.svg`, "image/svg+xml"), raster: asset(`${id}.png`, "image/png") };
    },
  });
  const svg = (markup: string) =>
    tools.execute("propose_edits", {
      baseVersion: 0,
      label: "SVG",
      edits: [
        { type: "addSlide", id: "s" },
        { type: "addContent", slideId: "s", content: { type: "svg", id: "icon", x: 0, y: 0, width: 96, svg: markup } },
      ],
    });
  const ok = toolValue(svg('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 12"><rect width="24" height="12"/></svg>'));
  const deck = tools.pending().find((p) => p.id === ok.proposalId)!.proposal.preview!;
  expect(deck.assets.map((a) => a.id)).toEqual(["icon.svg", "icon.png"]);
  expect(deck.slides[0]!.elements[0]).toMatchObject({
    type: "image",
    assetId: "icon.png",
    vectorAssetId: "icon.svg",
    frame: { cx: 96 * 12700, cy: 48 * 12700 },
  });
  for (const bad of [
    '<svg xmlns="http://www.w3.org/2000/svg"><script>x</script></svg>',
    '<svg xmlns="http://www.w3.org/2000/svg"><image href="https://example.com/a.png"/></svg>',
    "<div/>",
  ])
    expect(svg(bad).isError).toBe(true);
  expect(registered).toHaveLength(1);
  const plain = createDeckTools(new Editor(createEmptyDeck()));
  const unsupported = plain.execute("propose_edits", {
    baseVersion: 0,
    label: "SVG",
    edits: [
      { type: "addSlide", id: "s" },
      {
        type: "addContent",
        slideId: "s",
        content: { type: "svg", id: "icon", x: 0, y: 0, width: 96, svg: '<svg xmlns="http://www.w3.org/2000/svg"/>' },
      },
    ],
  });
  expect(toolError(unsupported).error).toContain("cannot create SVG");
});

it("レイアウトからスライドを作るときに入力枠を種類で埋め、足りない入力枠はある種類を示して拒否する", () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor);
  const proposeSlides = (edits: unknown[]) => tools.execute("propose_edits", { baseVersion: 0, label: "作成", edits });
  const ok = toolValue<{ proposalId: string }>(
    proposeSlides([
      { type: "addStandardMaster", id: "b" },
      { type: "addSlide", id: "a", masterLayoutId: "b.layout1", placeholders: { title: "会社概要", body: "沿革\n拠点" } },
    ]),
  );
  const preview = tools.pending().find((p) => p.id === ok.proposalId)!.proposal.preview;
  const texts = preview!.slides[0]!.elements.map((e) => [
    e.placeholder?.kind,
    "text" in e ? e.text?.paragraphs.map((p) => p.inlines.map((i) => ("text" in i ? i.text : "")).join("")) : undefined,
  ]);
  expect(texts).toEqual([
    ["title", ["会社概要"]],
    ["body", ["沿革", "拠点"]],
  ]);
  const missing = toolError(
    proposeSlides([
      { type: "addStandardMaster", id: "b" },
      { type: "addSlide", id: "c", masterLayoutId: "b.layout5", placeholders: { body: "x" } },
    ]),
  );
  expect(missing.error).toContain("Available kinds: title");
});

it("標準マスターの作成時に配色・フォント・背景・入力枠の書式を決め、レイアウトから作ったスライドが継承する", () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor);
  const result = toolValue<{ proposalId: string }>(
    tools.execute("propose_edits", {
      baseVersion: 0,
      label: "ブランド",
      edits: [
        {
          type: "addStandardMaster",
          id: "brand",
          colors: { accent1: "1F3864" },
          fonts: { major: { latin: "Georgia" } },
          background: "F7F7F2",
          title: { fontSize: 36, color: "accent1", bold: true },
          body: { fontSize: 18 },
        },
        { type: "addSlide", id: "a", masterLayoutId: "brand.layout1", placeholders: { title: "会社概要" } },
      ],
    }),
  );
  expect(tools.accept(result.proposalId).ok).toBe(true);
  const master = editor.deck.masters!.find((m) => m.id === "brand")!;
  expect(master.theme?.colors.accent1).toBe("1F3864");
  expect(master.theme?.fonts.major.latin).toBe("Georgia");
  expect(master.background).toEqual({ kind: "solid", color: { kind: "rgb", value: "F7F7F2" } });
  const title = master.elements.find((e) => e.placeholder?.kind === "title")!;
  const run = JSON.stringify(title);
  expect(run).toContain('"size":3600');
  expect(run).toContain('"accent1"');
  const read = toolValue(tools.execute("read_deck", { slideId: "a" }));
  expect(JSON.stringify(read)).toContain("会社概要");
});

it("図形の内容に文字を持たせると、中央揃えで塗りの濃さに合う文字色になる", () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor);
  const result = toolValue<{ proposalId: string }>(
    tools.execute("propose_edits", {
      baseVersion: 0,
      label: "図形",
      edits: [
        { type: "addSlide", id: "s" },
        {
          type: "addContent",
          slideId: "s",
          content: { type: "shape", id: "d", geometry: "diamond", x: 10, y: 10, width: 120, height: 80, text: "承認?" },
        },
        {
          type: "addContent",
          slideId: "s",
          content: {
            type: "shape",
            id: "l",
            geometry: "roundRect",
            x: 200,
            y: 10,
            width: 120,
            height: 60,
            text: "差し戻し",
            fill: "F2F2F2",
            fontSize: 14,
          },
        },
      ],
    }),
  );
  expect(tools.accept(result.proposalId).ok).toBe(true);
  const shapes = editor.deck.slides[0]!.elements.filter((e) => e.type === "shape");
  const look = (id: string) => {
    const shape = shapes.find((e) => e.id === id)!;
    const text = "text" in shape ? shape.text! : null;
    const run = text!.paragraphs[0]!.inlines[0] as { text: string; style: { color?: unknown; size?: number } };
    return {
      geometry: shape.geometry,
      text: run.text,
      color: run.style.color,
      size: run.style.size,
      align: text!.paragraphs[0]!.align,
      anchor: text!.anchor,
    };
  };
  expect(look("d")).toMatchObject({
    geometry: "diamond",
    text: "承認?",
    color: { kind: "theme", value: "lt1" },
    align: "center",
    anchor: "middle",
  });
  expect(look("l")).toMatchObject({ text: "差し戻し", color: { kind: "theme", value: "dk1" }, size: 1400 });
});

it("承認後も提案IDで、その提案を承認した直後の文書を読める。その後の変更や置き換え元のIDでも同じ内容を返す", () => {
  const { editor, tools } = setup();
  const first = propose(tools, 0, "初案");
  const revised = toolValue(
    tools.execute("propose_edits", {
      baseVersion: 0,
      proposalId: first,
      label: "修正",
      edits: [{ type: "setPlainText", elementId: "body", text: "修正案" }],
    }),
  ).proposalId as string;
  expect(tools.accept(revised).ok).toBe(true);
  const acceptedVersion = editor.version;
  // ユーザーがその後に別の変更を承認しても、承認した提案の状態を確かめられる。
  expect(tools.accept(propose(tools, editor.version, "ユーザーの変更")).ok).toBe(true);
  for (const id of [revised, first]) {
    const read = toolValue(tools.execute("read_deck", { slideId: "s", proposalId: id }));
    expect(read).toMatchObject({ proposalId: revised, status: "accepted", acceptedVersion, version: editor.version });
    expect(JSON.stringify(read)).toContain("修正案");
    expect(JSON.stringify(read)).not.toContain("ユーザーの変更");
  }
  const target = tools.proposalTarget(first);
  expect(
    target instanceof DeckToolError ? target : { status: target.status, version: target.version, followedFrom: target.followedFrom },
  ).toEqual({
    status: "accepted",
    version: acceptedVersion,
    followedFrom: first,
  });
  // 承認した版をもとに、続けて提案できる。
  const next = toolValue(
    tools.execute("propose_edits", {
      baseVersion: acceptedVersion,
      label: "続き",
      edits: [{ type: "setSlideProps", slideId: "s", props: { notes: "続き" } }],
    }),
  );
  expect(next.error).toBeUndefined();
});

it("承認済みの提案を読むと続きの提案に使う版を示し、古い版をもとにした続きの失敗には最新の版を知らせる", () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor);
  // 実際の会話と同じく、最初に読んだ版をもとに提案する。
  tools.execute("read_deck", {});
  const first = toolValue(
    tools.execute("propose_edits", {
      baseVersion: 0,
      label: "見出し",
      edits: [
        { type: "addSlide", id: "s" },
        { type: "addTextBox", slideId: "s", id: "heading", rect: { x: 0, y: 0, width: 300, height: 40 }, text: "見出し" },
      ],
    }),
  ).proposalId as string;
  expect(tools.accept(first).ok).toBe(true);
  expect(toolValue(tools.execute("read_deck", { slideId: "s", proposalId: first }))).toMatchObject({
    status: "accepted",
    nextBaseVersion: editor.version,
  });
  const stale = toolError(
    tools.execute("propose_edits", {
      baseVersion: 0,
      label: "太字",
      edits: [{ type: "setTextStyle", target: { elementId: "heading" }, style: { bold: true } }],
    }),
  );
  expect(stale.latestVersion).toBe(editor.version);
  expect(stale.error).toContain(`baseVersion ${editor.version}`);
});

it("SVGの内容は、ホストの安全化と同じ要素の一覧で先に検査し、使えない要素と使える一覧を返す", () => {
  const editor = new Editor(createEmptyDeck());
  const asset = (id: string, mimeType: "image/svg+xml" | "image/png") => ({
    id,
    kind: "image" as const,
    uri: `asset:${id}`,
    mimeType,
    pixelWidth: 24,
    pixelHeight: 24,
  });
  const tools = createDeckTools(editor, {
    prepareSvg: (_, id) => ({ vector: asset(`${id}.svg`, "image/svg+xml"), raster: asset(`${id}.png`, "image/png") }),
  });
  const propose = (svg: string) =>
    tools.execute("propose_edits", {
      baseVersion: 0,
      label: "アイコン",
      edits: [
        { type: "addSlide", id: "s" },
        { type: "addContent", slideId: "s", content: { type: "svg", id: "icon", svg, x: 0, y: 0, width: 48, height: 48 } },
      ],
    });
  const gradient =
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24"><defs><linearGradient id="g"><stop offset="0" stop-color="#1F3864"/></linearGradient></defs><circle cx="12" cy="12" r="10" fill="url(#g)"/></svg>';
  expect(toolValue(propose(gradient)).proposalId).toBeDefined();
  const shadow =
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24"><filter id="f"><feGaussianBlur stdDeviation="2"/></filter><circle cx="12" cy="12" r="10" filter="url(#f)"/></svg>';
  const error = toolError(propose(shadow)).error;
  expect(error).toContain("Unsupported SVG elements: filter, feGaussianBlur");
  expect(error).toContain(SVG_ELEMENTS.join(", "));
  // LLM向けの説明にも同じ一覧を載せる。
  expect(JSON.stringify(tools.execute("get_edit_schema", { type: "addContent" }).content)).toContain(SVG_ELEMENTS.join(", "));
});

it("ホストが渡した採番で提案IDを振り、部分修正の置き換え先にも使う", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [createTextBox("body", createFrame(0, 0, 100, 100), createTextBody([createParagraph([createTextRun("元")])]))]),
  );
  const ids = ["doc-a:1", "doc-a:2"];
  const tools = createDeckTools(new Editor(deck), { proposalId: () => ids.shift()! });
  const first = propose(tools, 0, "最初");
  expect(first).toBe("doc-a:1");
  const revised = toolValue(
    tools.execute("propose_edits", {
      baseVersion: 0,
      proposalId: first,
      label: "修正",
      edits: [{ type: "setPlainText", elementId: "body", text: "修正" }],
    }),
  ).proposalId;
  expect(revised).toBe("doc-a:2");
  expect(tools.latestProposal(first)).toBe("doc-a:2");
  // 既定は文書ごとの連番。
  expect(propose(setup().tools, 0, "既定")).toBe("p1");
});

it("rebases a pending proposal once for each version, however often its status is read", () => {
  const { editor, tools } = setup();
  const id = propose(tools, 0, "提案");
  const rebase = vi.spyOn(editor, "propose");
  editor.transact({ operations: [{ type: "setSlideProps", slideId: "s", props: { notes: "a" } }] });
  for (let i = 0; i < 3; i++) expect(tools.proposalStatus(id)).toEqual({ status: "pending", version: 1 });
  expect(tools.proposal(id).version).toBe(1);
  expect(rebase).toHaveBeenCalledTimes(1);
  editor.transact({ operations: [{ type: "setSlideProps", slideId: "s", props: { notes: "b" } }] });
  expect(tools.proposalStatus(id)).toEqual({ status: "pending", version: 2 });
  expect(rebase).toHaveBeenCalledTimes(2);
});
