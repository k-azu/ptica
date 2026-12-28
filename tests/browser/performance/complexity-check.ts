import assert from "node:assert/strict";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
  points,
} from "@ptica/extension-office/model";
import type { Browser, Page } from "playwright";
import { closeSlideSidebar, pinSlideSidebar } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1600, height: 1000 } });

test("complexity-check", async ({ context, browser }) => {
  // The work of one letter and of one step of a drag must not depend on the size of the document. This counts it instead of
  // timing it, so that the result does not depend on the machine and can decide in CI. The same operations run on 2 slides
  // with 20 elements and on 2 slides with 1000. It compares the forced layouts, the objects laid out again (dirtyObjects in
  // the trace of Chrome), the elements whose style was computed again, the changes of the DOM of the canvas, and what the
  // scripts read of the page. That catches redrawing of elements that did not change, layout or style invalidated for the
  // whole slide, and a walk over every element with queries or attributes. Work that stays in JS, such as validating the
  // whole document, does not show in these counts. scale-check times it on the reference machine.

  interface Work {
    /** 強制レイアウトの回数。 */
    layouts: number;
    /** レイアウトをやり直したオブジェクトの数の合計。 */
    dirty: number;
    /** スタイルを再計算した要素の数の合計。 */
    styled: number;
    /** キャンバスのDOMの変更（追加・削除したノードと、属性・文字の変更）の数。 */
    mutations: number;
    /** What the scripts read of the page: the attributes, and the elements that a query found. */
    reads: number;
    /**
     * Forced layouts inside the action that started at the document root. A layout from the root revisits every
     * element on the slide when the edited text box is also waiting for layout, even when few objects changed, so
     * typing must lay out only the edited text box. The layout after the action is not counted: by then the text box
     * is laid out, and a root layout for panels outside the canvas, such as the playground's log of the assistant, does not
     * visit the slide.
     */
    rootLayouts: number;
  }

  function deckOf(count: number, slides = 2) {
    const deck = createEmptyDeck();
    for (let s = 0; s < slides; s++)
      deck.slides.push(
        createSlide(
          `s${s}`,
          Array.from({ length: count }, (_, i) => {
            const el = createShape(
              `s${s}e${i}`,
              "rect",
              createFrame(points(10 + (i % 20) * 35), points(10 + (Math.floor(i / 20) % 15) * 25), points(30), points(20)),
            );
            el.text = createTextBody([createParagraph([createTextRun("文字")])]);
            return el;
          }),
        ),
      );
    // スライドの外の要素。全体の検査の結果が通知に届くことを確かめる。
    deck.slides[0]!.elements.unshift(createShape("outside", "rect", createFrame(points(-100), points(10), points(30), points(20))));
    return deck;
  }

  interface TraceEvent {
    name: string;
    ph: string;
    pid: number;
    ts: number;
    args?: {
      name?: string;
      elementCount?: number;
      beginData?: { dirtyObjects?: number };
      endData?: { layoutRoots?: { nodeName?: string }[] };
    };
  }

  interface Around {
    /** The part of the page whose changes of the DOM count. */
    target?: string;
    /** Brings the page to where the action has its work to do. */
    prepare?: () => Promise<void>;
    /** Waits for what follows the action, and leaves the page ready to prepare again. */
    settle?: () => Promise<void>;
  }

  const ATTEMPTS = 3;

  /**
   * Counts the work of one action. Chrome now and then returns a trace without the marks of the page, for a reason not
   * known. Such a trace counts nothing, so the action runs again from its preparation: without it, an action such as a
   * move to the same place would have no work left. Only missing marks lead to another attempt, never the counts.
   */
  async function measure(browser: Browser, page: Page, action: string, { target, prepare, settle }: Around = {}): Promise<Work> {
    for (let attempt = 1; ; attempt++) {
      await prepare?.();
      const { work, missed } = await trace(browser, page, action, target);
      await settle?.();
      if (work) return work;
      const message = `The trace of ${action} lacks marks of the page (attempt ${attempt} of ${ATTEMPTS}): ${missed}`;
      if (attempt === ATTEMPTS) throw new Error(message);
      console.warn(message);
    }
  }

  /** What a trace without all marks holds instead, to tell why they are missing. */
  function describeTrace(events: TraceEvent[], marks: (TraceEvent | undefined)[]): string {
    const processes = events.flatMap(({ name, pid, args }) => (name === "process_name" ? [`${args?.name} ${pid}`] : []));
    const found = marks.flatMap((mark) => (mark ? [`${mark.name} in ${mark.pid}`] : []));
    return JSON.stringify({ events: events.length, processes, found });
  }

  /** 画面が落ち着いてから action を1回だけ同期で実行し、その間の仕事をトレースで数える。 */
  async function trace(
    browser: Browser,
    page: Page,
    action: string,
    target = ".pg-canvas",
  ): Promise<{ work: Work; missed?: undefined } | { work?: undefined; missed: string }> {
    await page.evaluate(
      () =>
        new Promise<void>((r) =>
          requestAnimationFrame(() =>
            requestIdleCallback(() => requestAnimationFrame(() => requestAnimationFrame(() => r())), { timeout: 1000 }),
          ),
        ),
    );
    await browser.startTracing(page, { categories: ["devtools.timeline", "blink.user_timing"] });
    const { mutations, reads } = await page.evaluate(
      ({ action, target }) => {
        const canvas = document.querySelector(".pg-canvas")!;
        const count = (records: MutationRecord[]) =>
          records.reduce((n, r) => n + (r.type === "childList" ? r.addedNodes.length + r.removedNodes.length : 1), 0);
        let total = 0;
        const observer = new MutationObserver((records) => {
          total += count(records);
        });
        observer.observe(document.querySelector(target)!, { subtree: true, childList: true, attributes: true, characterData: true });
        // A deferred task, such as the format panel redrawn after typing pauses, can change the DOM just before the action.
        // Lay out those changes first so that only the action's own work is counted.
        canvas.getBoundingClientRect();
        let reads = 0;
        const { getAttribute, querySelectorAll } = Element.prototype;
        Element.prototype.getAttribute = function (name) {
          reads++;
          return getAttribute.call(this, name);
        };
        Element.prototype.querySelectorAll = function (selector: string) {
          const found = querySelectorAll.call(this, selector);
          reads += found.length;
          return found;
        };
        performance.mark("ptica-work-start");
        (window as unknown as Record<string, () => void>)[action]!();
        performance.mark("ptica-action-end");
        Object.assign(Element.prototype, { getAttribute, querySelectorAll });
        // 利用者が見るまでに必ず起きるレイアウトも数に含める。
        canvas.getBoundingClientRect();
        performance.mark("ptica-work-end");
        total += count(observer.takeRecords());
        observer.disconnect();
        return { mutations: total, reads };
      },
      { action, target },
    );
    const { traceEvents } = JSON.parse((await browser.stopTracing()).toString()) as { traceEvents: TraceEvent[] };
    // トレースの前後に動いたタイマーなどの仕事を除くため、印の間のイベントだけを数える。
    const marks = ["ptica-work-start", "ptica-action-end", "ptica-work-end"].map((name) => traceEvents.find((e) => e.name === name));
    const [start, actionEnd, end] = marks.map((mark) => mark?.ts);
    if (start === undefined || actionEnd === undefined || end === undefined) return { missed: describeTrace(traceEvents, marks) };
    const inside = traceEvents.filter((e) => e.ts >= start && e.ts <= end && (e.ph === "X" || e.ph === "B"));
    const layouts = inside.filter((e) => e.name === "Layout");
    // The layout roots are recorded when a layout ends, on the complete event or on the closing event of a pair.
    const rootLayouts = traceEvents.filter(
      (e) =>
        e.name === "Layout" &&
        e.ts >= start &&
        e.ts <= actionEnd &&
        e.args?.endData?.layoutRoots?.some((root) => root.nodeName === "#document"),
    ).length;
    const work = {
      layouts: layouts.length,
      dirty: layouts.reduce((n, e) => n + (e.args?.beginData?.dirtyObjects ?? 0), 0),
      styled: inside.filter((e) => e.name === "UpdateLayoutTree").reduce((n, e) => n + (e.args?.elementCount ?? 0), 0),
      mutations,
      reads,
      rootLayouts,
    };
    return { work };
  }

  async function run(browser: Browser, page: Page, count: number): Promise<{ input: Work[]; drag: Work[]; deselect: Work[] }> {
    const deck = deckOf(count);
    await page.evaluate((deck) => {
      const ui = window.playground;
      ui.replaceDocument(deck, {});
    }, deck);
    // Count the work with the slide list closed, as before documents opened with it pinned.
    await closeSlideSidebar(page);
    // 最後の要素の本文を編集する。描き直しが先頭からの走査に頼っていれば、要素数の差が回数に出る。
    const last = `s0e${count - 1}`;
    await page.evaluate((id) => {
      const ui = window.playground;
      ui.canvas.startEditing(id);
      const w = window as unknown as Record<string, () => void>;
      w.typeOne = () => {
        const root = document.querySelector<HTMLElement>('[contenteditable="true"]')!;
        root.dispatchEvent(new InputEvent("beforeinput", { inputType: "insertText", data: "あ", bubbles: true, cancelable: true }));
      };
    }, last);
    const input: Work[] = [];
    for (let i = 0; i < 6; i++) input.push(await measure(browser, page, "typeOne"));
    await page.evaluate(() => window.playground.canvas.exitMode("text"));
    const target = page.locator(`.pg-canvas .cx-slide > [data-element-id="${last}"]`);
    await target.click({ force: true });
    const box = (await target.boundingBox())!;
    // 吸着の候補は要素の並びで変わり、ガイド線の有無がDOMの変更数に出る。Altで吸着を外して条件を揃える。
    await page.keyboard.down("Alt");
    await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
    await page.mouse.down();
    await page.mouse.move(box.x + box.width / 2 + 2, box.y + box.height / 2 + 1);
    const drag: Work[] = [];
    let steps = 0;
    const nextPlace = async () => {
      steps++;
      const place = { x: box.x + box.width / 2 + 2 + steps * 3, y: box.y + box.height / 2 + 1 + steps };
      await page.evaluate(({ x, y }) => {
        (window as unknown as Record<string, () => void>).moveOne = () => {
          const init = {
            clientX: x,
            clientY: y,
            bubbles: true,
            cancelable: true,
            pointerId: 1,
            pointerType: "mouse",
            buttons: 1,
            altKey: true,
          };
          document.elementFromPoint(x, y)!.dispatchEvent(new PointerEvent("pointermove", init));
        };
      }, place);
    };
    for (let i = 0; i < 6; i++) drag.push(await measure(browser, page, "moveOne", { prepare: nextPlace }));
    await page.mouse.up();
    await page.keyboard.up("Alt");
    // 選択の解除はスライド全体の検査を始める。文字の計測は要素ごとに強制レイアウトを起こすので、操作の中で全要素を測らない。
    const deselect: Work[] = [];
    const select = () =>
      page.evaluate((id) => {
        const ui = window.playground;
        ui.canvas.select([id]);
        (window as unknown as Record<string, () => void>).deselectOne = () => ui.canvas.select([]);
      }, last);
    const inspected = () => page.locator(".pg-issue", { hasText: "スライドの外にはみ出しています" }).waitFor();
    for (let i = 0; i < 6; i++) deselect.push(await measure(browser, page, "deselectOne", { prepare: select, settle: inspected }));
    return { input, drag, deselect };
  }

  /**
   * 最初の1回は準備の仕事を含むので除き、残りの中央値を使う。操作ごとの仕事は毎回同じ回数なので中央値に表れ、
   * 計測の隙間にまれに混ざる無関係の仕事は除かれる。
   */
  /** 要素数に比例しない揺れの許容。20要素と1000要素の差（要素980個分）より十分小さい。 */
  const SLACK = 10;

  const typical = (works: Work[]): Work => {
    const rest = works.slice(1);
    const median = (key: keyof Work) => rest.map((w) => w[key]).sort((a, b) => a - b)[Math.floor(rest.length / 2)]!;
    return {
      layouts: median("layouts"),
      dirty: median("dirty"),
      styled: median("styled"),
      mutations: median("mutations"),
      reads: median("reads"),
      // Every keystroke must stay off the document root, not only the typical one.
      rootLayouts: Math.max(...rest.map((w) => w.rootLayouts)),
    };
  };

  /** 枚数の違う文書で本文を1文字入力し、サムネイルの一覧のDOMの変更も数える。 */
  async function typeOnSlides(browser: Browser, page: Page, slides: number): Promise<Work[]> {
    await page.evaluate(
      (deck) => {
        const ui = window.playground;
        ui.replaceDocument(deck, {}, { preserveView: true });
        ui.canvas.startEditing("s0e0");
      },
      deckOf(20, slides),
    );
    const works: Work[] = [];
    for (let i = 0; i < 6; i++) works.push(await measure(browser, page, "typeOne", { target: ".pg-slides" }));
    await page.evaluate(() => window.playground.canvas.exitMode("text"));
    return works;
  }

  const url = serverURL("playground");

  const page = await context.newPage();
  page.on("pageerror", (error) => console.error(error));
  await page.goto(url);
  await page.locator(".pg-canvas .cx-slide").waitFor();
  await closeSlideSidebar(page);
  const small = await run(browser, page, 20);
  const large = await run(browser, page, 1000);
  const report = {
    input: { small: typical(small.input), large: typical(large.input) },
    drag: { small: typical(small.drag), large: typical(large.drag) },
    deselect: { small: typical(small.deselect), large: typical(large.deselect) },
  };
  for (const pinned of [false, true]) {
    if (pinned) await pinSlideSidebar(page);
    assert.equal(await page.locator(".pg-slide-panel").isVisible(), pinned);
    const few = typical(await typeOnSlides(browser, page, 2));
    assert.equal(await page.locator(".pg-slide-panel").isVisible(), pinned, "文書の置換後も一覧の状態を保つ");
    const many = typical(await typeOnSlides(browser, page, 300));
    assert.equal(await page.locator(".pg-slide-panel").isVisible(), pinned, "文書の枚数によらず同じ表示条件で測る");
    console.log(JSON.stringify({ ...report, pages: { pinned, few, many } }));
    assert.equal(many.layouts, few.layouts, "文字入力1回の強制レイアウトの回数が枚数で増えました");
    assert.equal(many.mutations, few.mutations, "文字入力1回のサムネイルの一覧のDOMの変更数が枚数で増えました");
    assert.equal(many.reads, few.reads, "A letter made the scripts read more of the page with more slides");
    assert.ok(many.dirty <= few.dirty + SLACK, `文字入力1回のレイアウトの範囲が枚数で広がりました: ${JSON.stringify({ few, many })}`);
    assert.ok(many.styled <= few.styled + SLACK, `文字入力1回のスタイル再計算の範囲が枚数で広がりました: ${JSON.stringify({ few, many })}`);
  }
  // The pointer opens the closed list. Both lists are longer than the window, and only the pictures in view may take work.
  await closeSlideSidebar(page);
  const opening = async (slides: number) => {
    await page.evaluate(
      (deck) => {
        window.playground.replaceDocument(deck, {}, { preserveView: true });
        (window as unknown as Record<string, () => void>).openList = () =>
          document
            .querySelector(".pg-slide-marker")!
            .dispatchEvent(new PointerEvent("pointerover", { bubbles: true, pointerId: 1, pointerType: "mouse" }));
      },
      deckOf(20, slides),
    );
    const panel = page.locator(".pg-slide-panel");
    const works: Work[] = [];
    const closed = () => panel.waitFor({ state: "hidden" });
    const leave = async () => {
      assert.ok(await panel.isVisible(), "The pointer opens the list");
      await page.evaluate(() =>
        document
          .querySelector(".pg-canvas")!
          .dispatchEvent(new PointerEvent("pointerover", { bubbles: true, pointerId: 1, pointerType: "mouse" })),
      );
    };
    for (let i = 0; i < 4; i++)
      works.push(await measure(browser, page, "openList", { target: ".pg-slides", prepare: closed, settle: leave }));
    return typical(works);
  };
  const [short, long] = [await opening(20), await opening(60)];
  console.log(JSON.stringify({ opening: { short, long } }));
  // A slide that is not in view still has its row and its number. Its picture has more than 60 elements.
  const ROW = 12;
  for (const kind of ["styled", "dirty"] as const)
    assert.ok(
      long[kind] - short[kind] <= 40 * ROW,
      `Opening the list takes work for pictures out of view: ${JSON.stringify({ short, long })}`,
    );
  for (const kind of ["input", "drag"] as const) {
    const label = kind === "input" ? "文字入力1回" : "ドラッグ1回";
    const { small, large } = report[kind];
    assert.ok(small.mutations >= 1, `${label}の仕事を数えられていません: ${JSON.stringify(small)}`);
    assert.equal(large.layouts, small.layouts, `${label}の強制レイアウトの回数が要素数で増えました`);
    assert.equal(large.mutations, small.mutations, `${label}のキャンバスのDOMの変更数が要素数で増えました`);
    assert.equal(large.reads, small.reads, `${label}: the scripts read more of the page with more elements`);
    // 範囲はスライド外の部品（サムネイルの番号など）で数個揺れる。要素数に比例する劣化は数百以上増える。
    assert.ok(large.dirty <= small.dirty + SLACK, `${label}のレイアウトの範囲が要素数で広がりました`);
    assert.ok(large.styled <= small.styled + SLACK, `${label}のスタイル再計算の範囲が要素数で広がりました`);
  }
  // The counts above stay small while a layout from the document root still revisits every element on the slide.
  // That happens when typing also rewrites nodes outside the edited text box, such as the handles or a status text.
  for (const size of ["small", "large"] as const)
    assert.equal(
      report.input[size].rootLayouts,
      0,
      `Typing laid out the document from its root instead of only the edited text box: ${JSON.stringify(report.input)}`,
    );
  // 小さいスライドは同期で検査するので、大きいスライドの操作の仕事はそれ以下になる。
  const { small: fewer, large: more } = report.deselect;
  assert.ok(more.layouts <= fewer.layouts, `選択の解除の強制レイアウトの回数が要素数で増えました: ${JSON.stringify(report.deselect)}`);
  assert.ok(more.dirty <= fewer.dirty + SLACK, `選択の解除のレイアウトの範囲が要素数で広がりました: ${JSON.stringify(report.deselect)}`);
  console.log(
    "計算量: 文字入力・ドラッグ1回の強制レイアウトの回数と範囲、スタイル再計算の範囲、DOMの変更数が、20要素と1000要素で変わらず、選択の解除も要素数で増えない",
  );
});
