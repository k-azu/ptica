import { ContextMenu, type MenuItem } from "@ptica/canvas";
import {
  addStandardMaster,
  applyMasterLayout,
  createEmptyDeck,
  createMasterLayout,
  createSlide,
  type Deck,
  type MasterLayout,
  masterPlaceholder,
  type Operation,
  OperationError,
  type SlideMaster,
  sameJson,
  setDefaultMasterLayout,
  upsertMasterLayout,
  upsertSlideMaster,
} from "@ptica/core/app-api";
import { deleteMasterLayout, deleteSlideMaster, prepareMasterStyles } from "@ptica/core/engine";
import type { SlideView } from "@ptica/renderer/adapter";
import type { RenderSdk } from "@ptica/sdk/render";
import type { DocumentData } from "./document-data.ts";
import { masterImportPanel } from "./master-import.ts";
import { createSdkEditor, renderSdkSlide } from "./sdk-document.ts";
import type { StandardEditor } from "./standard-editor.ts";

interface Options {
  /** 親の文書と同じ構成で下書きを編集する。 */
  sdk: RenderSdk;
  /** slideId is null when the document has no slides. */
  current(): DocumentData & { slideId: string | null; slideIds?: string[]; version: number };
  apply(operations: Operation[], images?: Record<string, Uint8Array>): boolean;
  insert?(layoutId: string, index: number): boolean;
  loadDocumentSource?: (() => Promise<DocumentData | undefined>) | undefined;
  /** title names what the editor edits, in the format panel. */
  edit(root: HTMLElement, data: DocumentData, title: string): StandardEditor;
}
type Source = SlideMaster | MasterLayout;

/** The status text of a failure in the dialogs: the dialog's own text for a code it knows, or else the message. */
function failureText(error: unknown): string {
  if (error instanceof OperationError && error.code === "invalid-slide-count")
    return "マスターとレイアウトは、スライド1枚で編集してください。";
  return error instanceof Error ? error.message : String(error);
}

/**
 * What a dialog made of a list of the document, on what others made of the list while it was open. Where both changed an
 * item, the dialog's one stays.
 */
function onto<T extends { id: string }>(opened: readonly T[] = [], edited: readonly T[] = [], current: readonly T[] = []): T[] {
  const [was, is] = [opened, current].map((list) => new Map(list.map((item) => [item.id, item])));
  const kept = edited.flatMap((item) => {
    if (!sameJson(was!.get(item.id), item)) return [item];
    const now = is!.get(item.id);
    return now ? [now] : [];
  });
  return [...kept, ...current.filter((item) => !was!.has(item.id) && !kept.some((other) => other.id === item.id))];
}

/** The list with the items that the document uses and the list lacks, each as it is first in `sources`. */
function withUsed<T extends { id: string }>(list: T[], used: readonly (string | undefined)[], sources: readonly T[]): T[] {
  const missing = new Set(used.filter((id) => !list.some((item) => item.id === id)));
  return [...list, ...sources.filter((item) => missing.delete(item.id))];
}

/** 編集用の1ページ。親の共通図形は通常スライドと同じ描画経路で選択不可にする。 */
function sourceDeck(deck: Deck, source: Source): Deck {
  const master = "masterId" in source ? deck.masters?.find((m) => m.id === source.masterId) : source;
  const projected: Deck = {
    ...createEmptyDeck(),
    slideSize: deck.slideSize,
    theme: master?.theme ?? deck.theme,
    assets: deck.assets,
    pageNumbering: { enabled: true, start: 1 },
    slides: [
      {
        ...createSlide("design"),
        background: source.background,
        elements: source.elements.map((el) => ({ ...el, ...(el.placeholder ? { placeholder: { kind: el.placeholder.kind } } : {}) })),
      },
    ],
  };
  if ("masterId" in source && master && !source.hideMasterGraphics) {
    const { theme: _theme, ...previewMaster } = master;
    projected.masters = [{ ...previewMaster, elements: master.elements.filter((el) => !el.placeholder) }];
    const id = `preview-${crypto.randomUUID()}`;
    projected.masterLayouts = [{ id, masterId: master.id, name: "共通図形の表示", background: source.background, elements: [] }];
    projected.slides[0]!.masterLayoutId = id;
  }
  return projected;
}

function surface(root: HTMLElement, label: string, className: string, sdk: RenderSdk) {
  const doc = root.ownerDocument,
    dialog = doc.createElement("dialog");
  dialog.className = className;
  dialog.setAttribute("aria-label", label);
  const status = doc.createElement("p");
  status.setAttribute("role", "status");
  const button = (label: string, run: () => void) => {
    const b = doc.createElement("button");
    b.type = "button";
    b.textContent = label;
    b.onclick = () => {
      try {
        status.textContent = "";
        run();
      } catch (error) {
        status.textContent = failureText(error);
      }
    };
    return b;
  };
  // 管理ボタンから背面の通常スライドへショートカットを通さない。
  dialog.addEventListener("keydown", (e) => {
    if (!(e.target as Element).closest("[data-design-mode]")) e.stopPropagation();
  });
  const urls = new Map<Uint8Array, string>();
  // The views of the previews, by their elements. Closing the dialog releases them.
  const views = new Map<Element, SlideView>();
  // 下書きは保存用の文書。SDKで描画用へ解決してから描く。
  const preview = (deck: Deck, source: Source, images: DocumentData["images"]) => {
    const projected = sourceDeck(deck, source);
    const view = renderSdkSlide(sdk, projected, projected.slides[0]!.id, {
      document: doc,
      width: 156,
      showPlaceholders: true,
      resolveAssetUrl: (asset) => {
        const bytes = images[asset.id];
        if (!bytes) return asset.uri;
        if (!urls.has(bytes)) urls.set(bytes, URL.createObjectURL(new Blob([bytes as Uint8Array<ArrayBuffer>], { type: asset.mimeType })));
        return urls.get(bytes)!;
      },
    });
    view.element.setAttribute("aria-hidden", "true");
    views.set(view.element, view);
    return view.element;
  };
  /** Release the view of a preview that is no longer shown. */
  const release = (node: Element) => {
    views.get(node)?.dispose();
    views.delete(node);
  };
  dialog.addEventListener("close", () => {
    for (const view of views.values()) view.dispose();
    views.clear();
    for (const url of urls.values()) URL.revokeObjectURL(url);
    dialog.remove();
  });
  root.append(dialog);
  return { doc, dialog, status, button, preview, release };
}

/** 複数の原本を1つの作業領域で編集し、確定時だけ親文書へ反映する。 */
export function openMasterLibrary(root: HTMLElement, options: Options): void {
  const initial = options.current();
  const draft = createSdkEditor(options.sdk, initial.deck);
  draft.transact({ operations: prepareMasterStyles(draft.deck) });
  const prepared = draft.deck;
  const images = { ...initial.images };
  const { doc, dialog, status, button, preview, release } = surface(root, "マスター編集", "pg-master-editor", options.sdk);
  const menu = new ContextMenu(dialog);
  dialog.addEventListener("close", () => menu.dispose());
  const bar = doc.createElement("header");
  bar.className = "pg-master-toolbar";
  const heading = doc.createElement("strong");
  const tools = doc.createElement("div");
  tools.className = "pg-master-tools";
  const slots = doc.createElement("div");
  slots.className = "pg-master-slots";
  const finish = doc.createElement("div");
  finish.className = "pg-master-finish";
  const hint = doc.createElement("p");
  hint.className = "pg-master-scope";
  const body = doc.createElement("div");
  body.className = "pg-master-body";
  const nav = doc.createElement("nav");
  nav.className = "pg-master-nav";
  nav.setAttribute("aria-label", "マスターとレイアウト");
  const tree = doc.createElement("div");
  const actions = doc.createElement("div");
  actions.className = "pg-master-actions";
  const host = doc.createElement("div");
  host.className = "ptica-editor";
  const rename = doc.createElement("form");
  rename.hidden = true;
  const nameLabel = doc.createElement("label");
  const name = doc.createElement("input");
  name.maxLength = 120;
  name.required = true;
  const nameText = doc.createElement("span");
  nameLabel.append(nameText, name);
  rename.append(nameLabel);
  const manage = doc.createElement("details");
  manage.className = "pg-master-manage";
  const summary = doc.createElement("summary");
  summary.textContent = "追加・取り込み";
  manage.append(summary, actions);
  nav.append(manage, tree, rename);
  body.append(nav, host);
  dialog.append(bar, hint, body, status);
  let selectedId = "",
    child: StandardEditor | undefined,
    baseline: Deck | undefined;
  const sources = () => [...(draft.deck.masters ?? []), ...(draft.deck.masterLayouts ?? [])];
  const selected = () => sources().find((s) => s.id === selectedId)!;
  const transact = (operations: Operation[]) => {
    if (!operations.length) return;
    const result = draft.transact({ operations });
    if (!result.ok) throw new OperationError(result.errors[0]!.code, result.errors.map((e) => e.message).join(" / "));
  };
  const flush = () => {
    if (!child || !baseline) return;
    child.canvas.exitMode("text");
    const edited = child.canvas.editor.deck;
    if (edited.slides.length !== 1)
      throw new OperationError("invalid-slide-count", `A master or layout is edited on one slide, not ${edited.slides.length}.`);
    if (sameJson(edited, baseline)) return;
    const source = selected();
    const slide = edited.slides[0]!;
    const next = {
      ...source,
      background: slide.background,
      elements: slide.elements.map((el) => {
        const original = source.elements.find((s) => s.id === el.id);
        return el.placeholder && original?.placeholder?.sourceId
          ? { ...el, placeholder: { ...el.placeholder, sourceId: original.placeholder.sourceId } }
          : el;
      }),
    };
    const operations: Operation[] = [];
    for (const asset of edited.assets.filter((a) => !draft.deck.assets.some((old) => old.id === a.id))) {
      operations.push({ type: "insertAsset", index: Number.MAX_SAFE_INTEGER, asset });
      const bytes = child.canvas.images.bytes(asset.id);
      if (bytes) images[asset.id] = bytes;
    }
    if ("masterId" in next) {
      operations.push(...upsertMasterLayout(draft.deck, next));
      if (!sameJson(edited.theme, baseline.theme)) {
        const master = draft.deck.masters!.find((m) => m.id === next.masterId)!;
        operations.push(...upsertSlideMaster(draft.deck, { ...master, theme: edited.theme }));
      }
    } else operations.push(...upsertSlideMaster(draft.deck, { ...next, theme: edited.theme }));
    transact(operations);
    baseline = edited;
  };
  // 選択の変更だけで全原本を描き直さない。原本の更新は同じ内容の別の原本も複写するので、参照ではなく値で比べる。
  let previews = new Map<string, { inputs: unknown[]; node: HTMLElement }>();
  const renderTree = () => {
    const rendered: typeof previews = new Map();
    const previewOf = (source: Source, master: SlideMaster) => {
      const { slideSize, theme, assets } = draft.deck;
      const inputs = [source, master, slideSize, theme, assets];
      const previous = previews.get(source.id);
      const node = previous?.inputs.every((value, i) => sameJson(value, inputs[i])) ? previous.node : preview(draft.deck, source, images);
      rendered.set(source.id, { inputs, node });
      return node;
    };
    tree.replaceChildren();
    for (const master of draft.deck.masters ?? []) {
      const group = doc.createElement("section");
      for (const source of [master, ...(draft.deck.masterLayouts ?? []).filter((l) => l.masterId === master.id)]) {
        const isLayout = "masterId" in source;
        const item = button(source.name + (draft.deck.defaultMasterLayoutId === source.id ? "（追加時の既定）" : ""), () =>
          select(source.id),
        );
        item.className = `pg-master-item${isLayout ? " pg-master-layout" : ""}`;
        item.setAttribute("aria-label", `${isLayout ? "レイアウト" : "マスター"}: ${source.name}`);
        item.setAttribute("aria-pressed", String(source.id === selectedId));
        item.dataset.sourceId = source.id;
        item.setAttribute("aria-haspopup", "menu");
        item.oncontextmenu = (event) => {
          event.preventDefault();
          event.stopPropagation();
          openSourceMenu(source.id, event.clientX, event.clientY);
        };
        item.onkeydown = (event) => {
          if (event.key !== "ContextMenu" && !(event.shiftKey && event.key === "F10")) return;
          event.preventDefault();
          event.stopPropagation();
          const bounds = item.getBoundingClientRect();
          openSourceMenu(source.id, bounds.left, bounds.bottom);
        };
        item.prepend(previewOf(source, master));
        group.append(item);
      }
      tree.append(group);
    }
    for (const [id, { node }] of previews) if (rendered.get(id)?.node !== node) release(node);
    previews = rendered;
    rename.hidden = true;
  };
  const select = (id: string) => {
    menu.close(false);
    flush();
    child?.dispose();
    child = undefined;
    baseline = undefined;
    selectedId = id;
    const source = selected();
    renderTree();
    if (!source) {
      host.replaceChildren();
      heading.textContent = "マスター編集";
      hint.textContent = "「マスターを追加」から共通デザインを作成してください。";
      return;
    }
    const master = "masterId" in source ? draft.deck.masters!.find((m) => m.id === source.masterId)! : source;
    const kind = "masterId" in source ? "レイアウト" : "マスター";
    sourceActions.textContent = `${kind}の操作`;
    nameText.textContent = `${kind}の名前`;
    heading.textContent = "masterId" in source ? `${master.name} ／ ${source.name}` : `${source.name} ／ マスター`;
    hint.textContent =
      "masterId" in source
        ? "このレイアウトの入力枠と背景を編集します。親マスターの共通図形は左のマスターを選んで編集します。"
        : "共通の背景・図形・配色・フォントを編集します。変更はこのマスターに属するレイアウトとスライドに反映されます。";
    child = options.edit(host, { deck: sourceDeck(draft.deck, source), images }, kind);
    const header = host.querySelector<HTMLElement>(":scope > .pg-header")!;
    const history = header.querySelector<HTMLElement>(".pg-history")!;
    history.querySelector('[aria-label="文書を保存"]')?.remove();
    tools.replaceChildren(history, ...header.querySelectorAll<HTMLElement>('[data-command-menu="編集"], [data-command-menu="配置"]'));
    header.hidden = true;
    const toolbar = host.querySelector<HTMLElement>('[aria-label="挿入ツール"]')!;
    toolbar.prepend(slots);
    slots.hidden = !("masterId" in source);
    host.querySelector(".pg-inspector")!.prepend(themeButton);
    baseline = child.canvas.editor.deck;
    manage.open = false;
  };
  const editDraft = (run: () => string | undefined) => {
    flush();
    const id = run();
    // 更新前のキャンバスを再度確定して、新しい原本を上書きしない。
    baseline = child?.canvas.editor.deck;
    select(id ?? selectedId);
  };
  const openSourceMenu = (id: string, x: number, y: number) => {
    try {
      status.textContent = "";
      if (id !== selectedId) select(id);
      const source = selected();
      if (!source) return;
      const isLayout = "masterId" in source;
      const remove = () => (isLayout ? deleteMasterLayout(draft.deck, id) : deleteSlideMaster(draft.deck, id));
      let reason = "";
      try {
        remove();
      } catch (error) {
        reason = error instanceof Error ? error.message : String(error);
      }
      const safe = (run: () => void) => () => {
        try {
          status.textContent = "";
          run();
        } catch (error) {
          status.textContent = failureText(error);
        }
      };
      const items: MenuItem[] = [
        ...(isLayout
          ? [
              {
                label: "追加時の既定に設定",
                disabled: draft.deck.defaultMasterLayoutId === id,
                run: safe(() =>
                  editDraft(() => {
                    transact(setDefaultMasterLayout(draft.deck, id));
                    return id;
                  }),
                ),
              },
            ]
          : [
              {
                label: "レイアウトを追加",
                run: safe(() =>
                  editDraft(() => {
                    const layoutId = `layout-${crypto.randomUUID()}`;
                    transact(createMasterLayout(draft.deck, id, layoutId, "新しいレイアウト"));
                    return layoutId;
                  }),
                ),
              },
            ]),
        {
          label: "名前を変更",
          run: safe(() => {
            name.value = selected().name;
            rename.hidden = false;
            name.focus();
            name.select();
          }),
        },
        {
          label: isLayout ? "レイアウトを削除" : "マスターを削除（配下のレイアウトを含む）",
          disabled: Boolean(reason),
          run: safe(() =>
            editDraft(() => {
              transact(remove());
              return isLayout ? source.masterId : (draft.deck.masters?.[0]?.id ?? "");
            }),
          ),
        },
      ];
      const focus = [...tree.querySelectorAll<HTMLButtonElement>("[data-source-id]")].find((b) => b.dataset.sourceId === id)!;
      status.textContent = reason;
      menu.open(items, x, y, focus, isLayout ? "レイアウトの操作" : "マスターの操作");
    } catch (error) {
      status.textContent = failureText(error);
    }
  };
  actions.append(
    button("別のファイルから取り込む", () => {
      flush();
      const panel = masterImportPanel(doc, {
        deck: () => draft.deck,
        load: options.loadDocumentSource,
        preview,
        release,
        apply: (operations, importedImages, id) =>
          editDraft(() => {
            transact(operations);
            transact(prepareMasterStyles(draft.deck));
            Object.assign(images, importedImages);
            return id;
          }),
        close: () => {
          panel.remove();
          bar.hidden = body.hidden = hint.hidden = false;
        },
      });
      bar.hidden = body.hidden = hint.hidden = true;
      status.textContent = "";
      dialog.append(panel);
    }),
    button("標準マスターを追加", () =>
      editDraft(() => {
        const id = `master-${crypto.randomUUID()}`;
        transact(addStandardMaster(draft.deck, id));
        return id;
      }),
    ),
    button("マスターを追加", () =>
      editDraft(() => {
        const id = `master-${crypto.randomUUID()}`;
        transact(
          upsertSlideMaster(draft.deck, {
            id,
            name: "新しいマスター",
            theme: draft.deck.theme,
            background: createSlide("blank").background,
            elements: [
              masterPlaceholder(`title-${crypto.randomUUID()}`, "title"),
              masterPlaceholder(`body-${crypto.randomUUID()}`, "body"),
            ],
          }),
        );
        transact(prepareMasterStyles(draft.deck));
        return id;
      }),
    ),
  );
  const sourceActions = button("マスターの操作", () => {
    const item = tree.querySelector<HTMLButtonElement>('[aria-pressed="true"]');
    if (!item) return;
    const bounds = item.getBoundingClientRect();
    openSourceMenu(selectedId, bounds.left, bounds.bottom);
  });
  nav.insertBefore(sourceActions, tree);
  const saveName = () => {
    if (!name.value.trim()) return;
    editDraft(() => {
      const source = selected(),
        next = { ...source, name: name.value.trim() };
      transact("masterId" in next ? upsertMasterLayout(draft.deck, next) : upsertSlideMaster(draft.deck, next));
      return source.id;
    });
  };
  rename.append(
    button("名前を保存", saveName),
    button("名前変更をキャンセル", () => {
      rename.hidden = true;
    }),
  );
  rename.onsubmit = (e) => {
    e.preventDefault();
    saveName();
  };
  const kindLabel = doc.createElement("label");
  kindLabel.textContent = "入力枠";
  const kind = doc.createElement("select");
  kind.setAttribute("aria-label", "追加する入力枠の種類");
  for (const [value, text] of [
    ["title", "タイトル"],
    ["body", "本文"],
    ["picture", "画像"],
    ["slideNumber", "スライド番号"],
    ["footer", "フッター"],
    ["date", "日付"],
  ]) {
    const option = doc.createElement("option");
    option.value = value!;
    option.textContent = text!;
    kind.append(option);
  }
  kindLabel.append(kind);
  slots.append(
    kindLabel,
    button("入力枠を追加", () => {
      if (!child) return;
      child.canvas.exitMode("text");
      const result = child.canvas.editor.transact({
        operations: [
          {
            type: "insertElement",
            slideId: "design",
            parentId: null,
            index: Number.MAX_SAFE_INTEGER,
            element: masterPlaceholder(`slot-${crypto.randomUUID()}`, kind.value as "title"),
          },
        ],
      });
      if (!result.ok) status.textContent = result.errors.map((e) => e.message).join(" / ");
    }),
  );
  const themeButton = button("配色・フォント", () => {
    const source = selected();
    if (source && "masterId" in source) select(source.masterId);
    // 配色・フォントは原本編集の「テーマ」の範囲にある。
    child?.showScope("document");
    host.querySelector<HTMLElement>('.pg-properties [data-section="theme"]')?.scrollIntoView({ block: "nearest" });
  });
  themeButton.className = "pg-master-theme";
  finish.append(
    button("変更を保存して終了", () => {
      flush();
      // 書式見本を準備しただけの原本は保存しない。変更した親の配下だけ参照関係を確定する。
      const touched = new Set<string>();
      for (const master of draft.deck.masters ?? [])
        if (
          !sameJson(
            master,
            prepared.masters?.find((m) => m.id === master.id),
          )
        )
          touched.add(master.id);
      for (const layout of draft.deck.masterLayouts ?? [])
        if (
          !sameJson(
            layout,
            prepared.masterLayouts?.find((l) => l.id === layout.id),
          )
        )
          touched.add(layout.masterId);
      const masters = draft.deck.masters?.map((m) => (touched.has(m.id) ? m : (initial.deck.masters?.find((old) => old.id === m.id) ?? m)));
      const masterLayouts = draft.deck.masterLayouts?.map((l) =>
        touched.has(l.masterId) ? l : (initial.deck.masterLayouts?.find((old) => old.id === l.id) ?? l),
      );
      const now = options.current().deck;
      const assets = draft.deck.assets.filter((a) => ![...initial.deck.assets, ...now.assets].some((old) => old.id === a.id));
      const operations: Operation[] = assets.map((asset) => ({ type: "insertAsset", index: Number.MAX_SAFE_INTEGER, asset }));
      const { defaultMasterLayoutId } = draft.deck.defaultMasterLayoutId === initial.deck.defaultMasterLayoutId ? now : draft.deck;
      // One side can have deleted what the other uses, as a layout that an agent made a slide with. What is in use stays.
      const layouts = withUsed(
        onto(initial.deck.masterLayouts, masterLayouts, now.masterLayouts),
        [defaultMasterLayoutId, ...now.slides.map((slide) => slide.masterLayoutId)],
        [...(now.masterLayouts ?? []), ...(masterLayouts ?? [])],
      );
      const props = {
        masters: withUsed(
          onto(initial.deck.masters, masters, now.masters),
          layouts.map((layout) => layout.masterId),
          [...(now.masters ?? []), ...(masters ?? [])],
        ),
        masterLayouts: layouts,
        defaultMasterLayoutId: defaultMasterLayoutId ?? null,
      };
      if (
        !sameJson(props.masters, now.masters ?? []) ||
        !sameJson(props.masterLayouts, now.masterLayouts ?? []) ||
        props.defaultMasterLayoutId !== (now.defaultMasterLayoutId ?? null)
      )
        operations.push({ type: "setDeckProps", props });
      if (
        !operations.length ||
        options.apply(operations, Object.fromEntries(assets.filter((a) => images[a.id]).map((a) => [a.id, images[a.id]!])))
      )
        dialog.close();
      else status.textContent = "マスターを保存できませんでした。";
    }),
    button("変更を破棄して終了", () => dialog.close()),
  );
  // Editing the masters covers the screen, so the screen's one main button is here.
  finish.firstElementChild!.className = "pg-primary";
  bar.append(heading, tools, finish);
  dialog.addEventListener("keydown", (event) => {
    if (
      (event.ctrlKey || event.metaKey) &&
      event.key.toLowerCase() === "z" &&
      !event.altKey &&
      !(event.target as Element).closest("input, textarea, [contenteditable], [data-design-mode]")
    ) {
      event.preventDefault();
      if (event.shiftKey) child?.canvas.redo();
      else child?.canvas.undo();
    }
  });
  dialog.addEventListener("close", () => child?.dispose());
  // Escape は選択解除などキャンバス内の操作に使う。未確定の複数原本を誤って破棄しない。
  dialog.addEventListener("cancel", (e) => e.preventDefault());
  const layout = draft.deck.masterLayouts?.find((l) => l.id === initial.deck.slides.find((s) => s.id === initial.slideId)?.masterLayoutId);
  select(layout?.masterId ?? draft.deck.masters?.[0]?.id ?? "");
  dialog.showModal();
}

/** 追加と適用は同じ原本一覧を使い、原本の編集・既定設定はマスター編集に集約する。 */
export function openLayoutPicker(root: HTMLElement, options: Options, insertionIndex?: number): void {
  const current = options.current();
  const ids = current.slideIds?.length ? current.slideIds : current.slideId === null ? [] : [current.slideId];
  const inserting = insertionIndex !== undefined;
  const label = inserting ? "レイアウトから追加" : "レイアウトを変更";
  const { doc, dialog, status, button, preview } = surface(root, label, "pg-template-library", options.sdk);
  const heading = doc.createElement("h2");
  heading.textContent = label;
  const hint = doc.createElement("p");
  hint.textContent = inserting
    ? "追加するレイアウトを選択してください。今回の選択で追加時の既定は変わりません。"
    : `選択した${ids.length}枚のレイアウトを変更します。入力済みの本文は保持します。`;
  /** Applies or inserts the layout, or returns why it cannot. */
  const choose = (layoutId: string): string | undefined => {
    const { deck } = options.current();
    if (!deck.masterLayouts?.some((layout) => layout.id === layoutId) || ids.some((id) => !deck.slides.some((slide) => slide.id === id)))
      return "文書が更新されました。レイアウトの一覧を開き直してください。";
    if (inserting) {
      // After the same slide, wherever it is by now.
      const previous = current.deck.slides[insertionIndex - 1]?.id;
      const index = previous === undefined ? 0 : deck.slides.findIndex((slide) => slide.id === previous) + 1 || insertionIndex;
      if (!options.insert?.(layoutId, index)) return "スライドを追加できませんでした";
      dialog.close();
      return;
    }
    const draft = createSdkEditor(options.sdk, deck),
      operations: Operation[] = [];
    for (const id of ids) {
      const next = applyMasterLayout(draft.deck, id, layoutId),
        result = draft.transact({ operations: next });
      if (!result.ok) return result.errors.map((e) => e.message).join(" / ");
      operations.push(...next);
    }
    if (!options.apply(operations)) return "レイアウトを変更できませんでした";
    dialog.close();
  };
  dialog.append(heading, hint);
  for (const master of current.deck.masters ?? []) {
    const title = doc.createElement("h3");
    title.textContent = master.name;
    const gallery = doc.createElement("div");
    gallery.className = "pg-template-gallery";
    for (const layout of current.deck.masterLayouts ?? [])
      if (layout.masterId === master.id) {
        const item = button(layout.name + (layout.id === current.deck.defaultMasterLayoutId ? "（追加時の既定）" : ""), () => {
          status.textContent = choose(layout.id) ?? "";
        });
        item.setAttribute("aria-label", `${inserting ? "追加" : "適用"}: ${master.name} / ${layout.name}`);
        if (!inserting)
          item.setAttribute(
            "aria-pressed",
            String(ids.every((id) => current.deck.slides.find((s) => s.id === id)?.masterLayoutId === layout.id)),
          );
        item.prepend(preview(current.deck, layout, current.images));
        gallery.append(item);
      }
    if (gallery.childElementCount) dialog.append(title, gallery);
  }
  if (!current.deck.masterLayouts?.length) {
    const empty = doc.createElement("p");
    empty.textContent = "この文書にはレイアウトがありません。「マスター編集」で追加してください。";
    dialog.append(empty);
  }
  dialog.append(
    button("閉じる", () => dialog.close()),
    status,
  );
  dialog.showModal();
}
