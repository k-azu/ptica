// The window where a person chooses masters of another file by their pictures. Nothing changes until all of them are read.
import { imageMatchesAsset, readImageFile } from "@ptica/canvas";
import { type Deck, type ImageAsset, type Operation, OperationError } from "@ptica/core/app-api";
import { importMasters } from "@ptica/core/engine";
import type { RenderSdk } from "@ptica/sdk/render";
import type { DocumentData } from "./document-data.ts";
import { FILE_ADVICE, type ShowFailure } from "./failure.ts";
import { iconButton } from "./icon-controls.ts";
import { LayoutPreviews } from "./layout-preview.ts";

const PICTURE = 156;
const LARGEST_FILE = 100 * 1024 * 1024;

interface MasterImportOptions {
  readonly sdk: RenderSdk;
  /** The document as it is now, which others can change while the window is open. */
  deck(): Deck;
  /** Lets the application choose and read the file. */
  readonly load: (() => Promise<DocumentData | undefined>) | undefined;
  /** Returns whether the document took the masters. */
  take(operations: Operation[], images: DocumentData["images"]): boolean;
  /** Shows a master that the document has now, once the window is closed. */
  show(masterId: string): void;
  readonly failed: ShowFailure;
}

export function openMasterImport(root: HTMLElement, options: MasterImportOptions): void {
  const doc = root.ownerDocument;
  const el = <K extends keyof HTMLElementTagNameMap>(tag: K, className = "", text = ""): HTMLElementTagNameMap[K] => {
    const node = doc.createElement(tag);
    node.className = className;
    node.textContent = text;
    return node;
  };
  const button = (text: string, className: string, run: () => void) => {
    const node = el("button", className, text);
    node.type = "button";
    node.addEventListener("click", run);
    return node;
  };
  const dialog = el("dialog", "pg-master-import");
  const heading = el("h2", "", "別のファイルからマスターを取り込む");
  heading.id = `pg-master-import-${crypto.randomUUID()}`;
  dialog.setAttribute("aria-labelledby", heading.id);
  const close = iconButton(doc, "閉じる", "close", () => dialog.close(), { key: "Escape" });
  close.classList.add("pg-icon-button");
  const header = el("header");
  header.append(heading, close);
  const hint = el(
    "p",
    "",
    "マスターを、そのレイアウトと画像ごとコピーします。元のファイルとは同期しません。今のスライドと既定のレイアウトは変わりません。",
  );
  const status = el("p");
  status.setAttribute("role", "status");
  const gallery = el("div", "pg-master-gallery");

  let source: DocumentData | undefined;
  let busy = false;
  const choices = new Map<string, HTMLInputElement>();
  const chosen = () => [...choices].filter(([, { checked }]) => checked).map(([id]) => id);
  const previews = new LayoutPreviews(options.sdk, doc, PICTURE);
  const urls = new Map<string, string>();
  const imageUrl = ({ images }: DocumentData, { id, uri, mimeType }: ImageAsset) => {
    const bytes = images[id];
    if (!bytes) return uri;
    const url = urls.get(id) ?? URL.createObjectURL(new Blob([bytes as Uint8Array<ArrayBuffer>], { type: mimeType }));
    urls.set(id, url);
    return url;
  };
  const clearSource = () => {
    source = undefined;
    choices.clear();
    previews.dispose();
    for (const url of urls.values()) URL.revokeObjectURL(url);
    urls.clear();
    gallery.replaceChildren();
  };

  const showChoice = () => {
    browse.disabled = busy;
    accept.disabled = busy || !chosen().length;
  };
  const run = async (work: () => Promise<void>) => {
    if (busy) return;
    busy = true;
    showChoice();
    status.textContent = "読み込み中…";
    try {
      await work();
    } catch (error) {
      status.textContent = "";
      if (dialog.isConnected)
        options.failed("この文書のマスターは取り込めませんでした", error, {
          advice: FILE_ADVICE,
          actions: [{ label: "選び直す", run: () => browse.click() }],
        });
    } finally {
      busy = false;
      showChoice();
    }
  };
  const show = (data: DocumentData) => {
    if (!dialog.isConnected) return;
    const { masters = [], masterLayouts = [], slideSize } = data.deck;
    if (!masters.length) throw new OperationError("no-masters", "The document to import masters from has no masters.");
    source = data;
    for (const master of masters) {
      const card = el("label");
      const check = el("input");
      check.type = "checkbox";
      check.setAttribute("aria-label", `取り込む: ${master.name}`);
      check.addEventListener("change", showChoice);
      choices.set(master.id, check);
      const layouts = masterLayouts.filter(({ masterId }) => masterId === master.id);
      card.append(
        previews.draw(data.deck, master, (asset) => imageUrl(data, asset)),
        check,
        el("span", "", `${master.name}（${layouts.length}レイアウト）`),
        el("small", "", layouts.map(({ name }) => name).join(" / ")),
      );
      gallery.append(card);
    }
    const size = options.deck().slideSize;
    const scaled = slideSize.cx === size.cx && slideSize.cy === size.cy ? "" : "スライドの大きさが違うので、全体が入る大きさに直します。";
    status.textContent = `取り込むマスターを選んでください。${scaled}`;
  };
  const file = el("input");
  file.type = "file";
  file.accept = ".ptica";
  file.hidden = true;
  file.addEventListener("change", () => {
    const selected = file.files?.[0];
    if (!selected) return;
    void run(async () => {
      clearSource();
      if (selected.size > LARGEST_FILE) throw new OperationError("limit-exceeded", "The document file is larger than 100 MiB.");
      show(options.sdk.loadDocument(new Uint8Array(await selected.arrayBuffer())));
    });
    file.value = "";
  });
  const browse = button("Pticaファイルを選ぶ", "", () => {
    if (!options.load) {
      file.click();
      return;
    }
    void run(async () => {
      clearSource();
      const data = await options.load!();
      if (data) show(data);
      else status.textContent = "ファイルの選択をキャンセルしました。";
    });
  });
  const accept = button("選んだマスターを取り込む", "pg-primary", () => void run(take));
  const take = async () => {
    const { deck, images: bytesOf } = source!;
    // The history keeps the images of an import that was taken back, so each import has IDs of its own.
    const prefix = `import-${crypto.randomUUID()}-`;
    const { operations, assetIds, masterIds } = importMasters(options.deck(), deck, chosen(), prefix);
    const images: DocumentData["images"] = {};
    for (const [id, originalId] of Object.entries(assetIds)) {
      const bytes = bytesOf[originalId];
      if (!bytes?.length) throw new OperationError("missing-media", `The document has no bytes for the image ${originalId}.`);
      const image = await readImageFile(new File([bytes as Uint8Array<ArrayBuffer>], originalId), doc, { allowSvg: true });
      if (!imageMatchesAsset(image, deck.assets.find((asset) => asset.id === originalId)!))
        throw new OperationError(
          "invalid-image",
          `The image ${originalId} does not have the size or the format that the document records.`,
        );
      images[id] = bytes.slice();
    }
    status.textContent = "";
    if (!dialog.isConnected || !options.take(operations, images)) return;
    dialog.close();
    options.show(masterIds[0]!);
  };
  const actions = el("footer");
  actions.append(browse, file, accept);
  dialog.append(header, hint, gallery, status, actions);
  // The keys pressed here are not for the document behind the window.
  dialog.addEventListener("keydown", (event) => event.stopPropagation());
  dialog.addEventListener("close", () => {
    clearSource();
    dialog.remove();
  });
  showChoice();
  root.append(dialog);
  dialog.showModal();
}
