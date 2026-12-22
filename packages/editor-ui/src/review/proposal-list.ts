// The proposal list of the AI tab, below whatever the host puts there: the proposals waiting for the user in the
// order they arrived, the ones that no longer apply, and the history of what the user decided (right panel, A–D).

import type { Deck } from "@ptica/core/app-api";
import type {
  ProposalDecision,
  ProposalEntry,
  ProposalListHandlers,
  ProposalListInput,
  ProposalListItem,
  ProposalListOptions,
  ProposalRebuild,
  ProposalScope,
} from "./list-input.ts";
import { BASE_CHANGE, cardRows, clockTime, type ReviewRow, slideNumber } from "./review-changes.ts";

const RESULT_PILL: Record<ProposalDecision["result"], { label: string; tone: string }> = {
  accepted: { label: "反映", tone: "pg-pill-ok" },
  "partially-accepted": { label: "一部反映", tone: "pg-pill-ok" },
  rejected: { label: "差し戻し", tone: "" },
  "base-rejected": { label: "差し戻し", tone: "" },
  "base-withdrawn": { label: "取り下げ", tone: "" },
  withdrawn: { label: "取り下げ", tone: "" },
};

export class ProposalList {
  readonly element: HTMLElement;
  readonly #doc: Document;
  /** The document the user is editing, which names the slides a proposal changes. */
  readonly #before: () => Deck;
  #input: ProposalListInput = { items: [], rebuild: [], history: [] };
  /** The items as drawn, each proposal once, and the titles of the proposals they hold. */
  #items: ProposalListItem[] = [];
  #titles = new Map<string, string>();
  #handlers: ProposalListHandlers | undefined;
  #options: ProposalListOptions = {};
  /** The rebuild cards the person closed. Closing one hides it; what the agent was told does not change (item 10). */
  readonly #closed = new Set<string>();
  #historyOpen = false;

  constructor(doc: Document, before: () => Deck) {
    this.#doc = doc;
    this.#before = before;
    this.element = this.#el("section", "pg-proposal-list");
  }

  /** The proposals waiting for a decision, which the AI tab counts on its badge (item 5). */
  get waiting(): number {
    return this.#items.length;
  }

  render(input: ProposalListInput, handlers: ProposalListHandlers, options: ProposalListOptions = {}): void {
    this.#input = input;
    this.#items = distinct(input.items);
    this.#titles = new Map(this.#items.flatMap(entriesOf).map((entry) => [entry.id, entry.title]));
    this.#handlers = handlers;
    this.#options = options;
    for (const id of [...this.#closed]) if (!input.rebuild.some((entry) => entry.id === id)) this.#closed.delete(id);
    this.#draw();
  }

  dispose(): void {
    this.element.remove();
  }

  #draw(): void {
    const { history } = this.#input;
    const items = this.#items;
    const rebuild = this.#input.rebuild.filter((entry) => !this.#closed.has(entry.id));
    const nodes: HTMLElement[] = [];
    nodes.push(items.length || rebuild.length ? this.#heading("確認待ち", items.length) : this.#text("h3", "pg-proposal-heading", "提案"));
    if (!items.length) {
      const empty = this.#options.emptyHint ? `確認待ちの提案はありません。${this.#options.emptyHint}` : "確認待ちの提案はありません。";
      nodes.push(this.#text("p", "pg-proposal-empty", empty));
    }
    for (const item of items) nodes.push(this.#item(item));
    if (rebuild.length) {
      nodes.push(this.#heading("作り直しが必要", rebuild.length));
      for (const entry of rebuild) nodes.push(this.#rebuild(entry));
    }
    if (history.length) {
      const toggle = this.#button(`終わった提案（${history.length}）`, () => {
        this.#historyOpen = !this.#historyOpen;
        this.#draw();
      });
      toggle.classList.add("pg-proposal-history-toggle");
      toggle.setAttribute("aria-expanded", String(this.#historyOpen));
      nodes.push(toggle);
      if (this.#historyOpen) {
        const list = this.#el("div", "pg-proposal-history");
        for (const decision of history) list.append(this.#decision(decision));
        nodes.push(list);
      }
    }
    this.element.replaceChildren(...nodes);
  }

  #heading(label: string, count: number): HTMLElement {
    const heading = this.#text("h3", "pg-proposal-heading", label);
    heading.append(this.#text("span", "pg-proposal-muted", String(count)));
    return heading;
  }

  #item(item: ProposalListItem): HTMLElement {
    if (item.kind === "chain") return this.#chain(item.steps);
    if (item.kind === "overlap") return this.#overlap(item.members);
    const rows = item.result ? cardRows(this.#before(), item.result.after, item.result.unit) : undefined;
    return this.#card(item.proposal, rows);
  }

  /** One proposal. A small one shows what it changes in full and applies from the card itself (L7, L8). */
  #card(proposal: ProposalEntry, rows: ReviewRow[] | undefined): HTMLElement {
    const card = this.#el("div", "pg-proposal-card");
    card.dataset.proposal = proposal.id;
    const unseen = this.#options.unseen?.includes(proposal.id) === true;
    card.toggleAttribute("data-new", unseen);
    const head = this.#el("div", "pg-proposal-card-head");
    head.append(this.#text("span", "pg-proposal-title", proposal.title));
    head.append(this.#text("span", "pg-proposal-time", clockTime(proposal.at)));
    if (unseen) head.append(this.#text("span", "pg-pill pg-pill-accent", "新着"));
    card.append(head);
    if (proposal.request) card.append(this.#text("span", "pg-proposal-request", `「${proposal.request}」`));
    const base = this.#builtOn(proposal);
    if (base) card.append(this.#text("span", "pg-proposal-muted", base));
    const chips = this.#chips(proposal);
    if (chips) card.append(chips);
    if (rows) card.append(this.#rows(rows, proposal));
    const actions = this.#el("div", "pg-proposal-actions");
    if (rows) {
      actions.append(this.#action("反映", () => this.#handlers?.accept(proposal.id), true));
      actions.append(this.#action("詳しく確認", () => this.#handlers?.review(proposal.id)));
    } else actions.append(this.#action("確認", () => this.#handlers?.review(proposal.id), true));
    actions.append(this.#action("差し戻す", () => this.#handlers?.reject([proposal.id])));
    card.append(actions);
    return card;
  }

  /** The continuations as numbered steps. 確認 opens the whole chain; a step opens the chain up to itself (item 8). */
  #chain(steps: readonly ProposalEntry[]): HTMLElement {
    const group = this.#el("div", "pg-proposal-group");
    group.append(this.#groupTitle("続きの提案", steps.length));
    const list = this.#el("ol", "pg-proposal-steps");
    steps.forEach((step, index) => {
      const item = this.#doc.createElement("li");
      item.append(this.#text("span", "pg-proposal-step-number", String(index + 1)));
      const body = this.#el("div", "pg-proposal-step-body");
      body.append(this.#text("span", "pg-proposal-step-title", step.title));
      const base = this.#builtOn(step);
      const said = [...(step.request ? [`「${step.request}」`] : []), ...(index === 0 && base ? [base] : [])].join(" · ");
      if (said || index > 0) body.append(stepSaid(this.#text("span", "pg-proposal-muted", said), index));
      if (index < steps.length - 1) {
        const only = this.#button(`${index + 1} だけを確認`, () => this.#handlers?.review(step.id));
        only.classList.add("pg-proposal-link");
        body.append(only);
      }
      item.append(body);
      list.append(item);
    });
    group.append(list);
    const actions = this.#el("div", "pg-proposal-actions");
    actions.append(this.#action("確認", () => this.#handlers?.review(steps.at(-1)!.id), true));
    actions.append(this.#action("差し戻す", () => this.#handlers?.reject(steps.map((step) => step.id))));
    group.append(actions);
    return group;
  }

  /** Proposals of different requests that change the same content, which the user compares before choosing (item 9). */
  #overlap(members: readonly ProposalEntry[]): HTMLElement {
    const group = this.#el("div", "pg-proposal-group pg-proposal-group-warn");
    group.append(this.#groupTitle("同じ箇所を変える提案", members.length));
    // The spec writes this for a pair. Three or more proposals can overlap, so the sentence counts them.
    const warning =
      members.length === 2
        ? "どちらかを反映すると、もう片方は作り直しが必要になります。"
        : "ひとつを反映すると、ほかは作り直しが必要になります。";
    group.append(this.#text("span", "pg-proposal-warn", warning));
    const list = this.#el("ul", "pg-proposal-names");
    for (const member of members) list.append(this.#text("li", "", member.title));
    group.append(list);
    const actions = this.#el("div", "pg-proposal-actions");
    actions.append(this.#action("並べて比べる", () => this.#handlers?.review(members[0]!.id), true));
    group.append(actions);
    return group;
  }

  /** That a proposal continues another one the list shows elsewhere, which only a list a host built can hold. */
  #builtOn(proposal: ProposalEntry): string | undefined {
    const title = proposal.after === undefined ? undefined : this.#titles.get(proposal.after);
    return title === undefined ? undefined : `「${title}」の上に作成`;
  }

  #groupTitle(label: string, count: number): HTMLElement {
    const title = this.#text("span", "pg-proposal-group-title", label);
    title.append(this.#text("span", "pg-proposal-muted", ` · ${count}件`));
    return title;
  }

  /** A proposal the current document left behind. The agent already knows why, so the person only closes it. */
  #rebuild(entry: ProposalRebuild): HTMLElement {
    const card = this.#el("div", "pg-proposal-card pg-proposal-stale");
    card.dataset.proposal = entry.id;
    card.append(this.#text("span", "pg-proposal-title", entry.title));
    const { cause } = entry;
    const why =
      cause.kind === "acceptedProposal"
        ? `${cause.title ? `「${cause.title}」` : "ほかの提案"}を反映したため`
        : cause.kind === "base"
          ? `土台の提案${cause.title ? `「${cause.title}」` : ""}${BASE_CHANGE[cause.change]}ため`
          : `あなたが${this.#slideNames(cause.slides ?? []) || "同じ箇所"}を編集したため`;
    card.append(this.#text("span", "pg-proposal-muted", `${why}、今の文書には反映できません。理由は AI に伝わっています。`));
    const actions = this.#el("div", "pg-proposal-actions");
    actions.append(
      this.#action("閉じる", () => {
        this.#closed.add(entry.id);
        this.#draw();
      }),
    );
    card.append(actions);
    return card;
  }

  #decision(decision: ProposalDecision): HTMLElement {
    const row = this.#el("div", "pg-proposal-history-row");
    const head = this.#el("div", "pg-proposal-history-head");
    const pill = RESULT_PILL[decision.result];
    head.append(this.#text("span", `pg-pill${pill.tone ? ` ${pill.tone}` : ""}`, pill.label));
    head.append(this.#text("span", "pg-proposal-title", decision.title));
    head.append(this.#text("span", "pg-proposal-time", clockTime(decision.at)));
    row.append(head);
    const detail = this.#decisionDetail(decision);
    if (detail) row.append(this.#text("span", "pg-proposal-muted", detail));
    return row;
  }

  #decisionDetail(decision: ProposalDecision): string {
    const deck = this.#before();
    const parts: string[] = [];
    if (decision.variant) parts.push(`案「${decision.variant}」を反映`);
    if (decision.result === "partially-accepted") {
      const applied = unitNames(decision.accepted ?? [], deck, true);
      const left = unitNames(decision.declined ?? [], deck, false);
      parts.push(`${applied}を反映${left ? `。${left}は見送り` : ""}`);
    }
    if (decision.result === "base-rejected") parts.push("土台の提案と一緒に差し戻しました");
    if (decision.result === "base-withdrawn") parts.push("AI が土台の提案と一緒に取り下げました");
    if (decision.result === "withdrawn")
      parts.push(`${decision.neededRebuild ? "作り直しが必要になったあと、" : ""}AI: ${decision.said ?? "取り下げました"}`);
    if (decision.comment) parts.push(`コメント: ${decision.comment}`);
    return parts.join("。");
  }

  #chips(proposal: ProposalEntry): HTMLElement | undefined {
    const labels = proposal.scopes.map((scope) => this.#scopeName(scope));
    if (proposal.variants) labels.push(`案が${proposal.variants}つ`);
    if (proposal.revisions) labels.push(`改訂${proposal.revisions}`);
    if (!labels.length) return undefined;
    const chips = this.#el("div", "pg-proposal-chips");
    for (const label of labels) {
      const accent = label.startsWith("改訂") || label.startsWith("案が");
      chips.append(this.#text("span", `pg-pill${accent ? " pg-pill-accent" : ""}`, label));
    }
    return chips;
  }

  /** The slides of the document the person is editing, as スライド2、3. Empty when it holds none of them. */
  #slideNames(ids: readonly string[]): string {
    const numbers = ids.map((id) => slideNumber(this.#before(), id)).filter((number) => number > 0);
    return numbers.length ? `スライド${[...new Set(numbers)].sort((a, b) => a - b).join("、")}` : "";
  }

  #scopeName(scope: ProposalScope): string {
    if (scope.kind === "order") return "スライドの順序";
    if (scope.kind === "deck") return "テーマ";
    const number = scope.number || slideNumber(this.#before(), scope.id);
    return number ? `スライド${number}` : "スライド";
  }

  /** What a small proposal changes, each line naming the slide, the place and the words before and after. */
  #rows(rows: readonly ReviewRow[], proposal: ProposalEntry): HTMLElement {
    const slide = proposal.scopes.find((scope) => scope.kind === "slide");
    const number = slide ? slide.number || slideNumber(this.#before(), slide.id) : 0;
    const list = this.#el("div", "pg-proposal-rows");
    for (const row of rows) {
      const node = this.#el("div", "pg-proposal-row");
      node.append(this.#text("span", "pg-proposal-muted", `${number ? `スライド${number} · ` : ""}${row.what}`));
      const change = this.#el("span", "");
      if (row.from !== undefined) change.append(this.#text("s", "", row.from), " → ");
      change.append(this.#text("b", "", row.to));
      node.append(change);
      list.append(node);
    }
    return list;
  }

  #action(label: string, run: () => void, primary = false): HTMLButtonElement {
    const button = this.#button(label, run);
    if (primary) button.classList.add("pg-proposal-primary");
    return button;
  }

  #button(label: string, run: () => void): HTMLButtonElement {
    const button = this.#el("button", "");
    button.type = "button";
    button.textContent = label;
    button.onclick = run;
    return button;
  }

  #text<K extends keyof HTMLElementTagNameMap>(tag: K, className: string, text: string): HTMLElementTagNameMap[K] {
    const node = this.#el(tag, className);
    node.textContent = text;
    return node;
  }

  #el<K extends keyof HTMLElementTagNameMap>(tag: K, className: string): HTMLElementTagNameMap[K] {
    const node = this.#doc.createElement(tag);
    if (className) node.className = className;
    return node;
  }
}

function entriesOf(item: ProposalListItem): readonly ProposalEntry[] {
  return item.kind === "chain" ? item.steps : item.kind === "overlap" ? item.members : [item.proposal];
}

/**
 * The items as the list draws them, each proposal once. The tools keep a chain linear, but a host that builds the list
 * itself may give two continuations of one base: the later item then keeps only the proposals not shown yet.
 */
function distinct(items: readonly ProposalListItem[]): ProposalListItem[] {
  const shown = new Set<string>();
  const out: ProposalListItem[] = [];
  for (const item of items) {
    const entries = entriesOf(item);
    const fresh = entries.filter((entry) => !shown.has(entry.id));
    for (const entry of fresh) shown.add(entry.id);
    if (fresh.length === entries.length) out.push(item);
    else if (fresh.length === 1) out.push({ kind: "single", at: item.at, proposal: fresh[0]! });
    else if (fresh.length > 1)
      out.push(item.kind === "chain" ? { ...item, steps: fresh } : { kind: "overlap", at: item.at, members: fresh });
  }
  return out;
}

/**
 * The parts a set of unit keys stands for, as スライド2、3、テーマ. A key joins its members with "+", so the names come
 * from the keys and the document the user is editing. A slide that document does not have is one the proposal
 * removed, among the parts `applied`, or one it would have added, among the parts left out.
 */
export function unitNames(keys: readonly string[], deck: Deck, applied: boolean): string {
  const slides = new Set<number>();
  const absent = new Set<string>();
  const rest: string[] = [];
  for (const key of keys)
    for (const member of key.split("+")) {
      if (member === "order") rest.push("スライドの順序");
      else if (member === "deck") rest.push("テーマ");
      else {
        const id = member.slice("slide:".length);
        const number = slideNumber(deck, id);
        if (number) slides.add(number);
        else absent.add(id);
      }
    }
  const numbers = [...slides].sort((a, b) => a - b);
  const missing = absent.size ? [`${applied ? "スライドの削除" : "スライドの追加"}${absent.size > 1 ? `（${absent.size}枚）` : ""}`] : [];
  return [...(numbers.length ? [`スライド${numbers.join("、")}`] : []), ...missing, ...new Set(rest)].join("、");
}

/**
 * Ends a step's line with the step it builds on, kept on one line so that a narrow panel does not break 1 の上に作成
 * inside the phrase (K3).
 */
export function stepSaid(line: HTMLElement, index: number): HTMLElement {
  if (index === 0) return line;
  if (line.textContent) line.append(" · ");
  const base = line.ownerDocument.createElement("span");
  base.className = "pg-keep";
  base.textContent = `${index} の上に作成`;
  line.append(base);
  return line;
}
