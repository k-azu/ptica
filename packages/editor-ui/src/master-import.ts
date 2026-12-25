import { imageMatchesAsset, readImageFile } from "@ptica/canvas";
import { type Deck, type Operation, OperationError, type SlideMaster } from "@ptica/core/app-api";
import { importMasters } from "@ptica/core/engine";
import type { RenderSdk } from "@ptica/sdk/render";
import type { DocumentData } from "./document-data.ts";
import { FILE_ADVICE, type ShowFailure } from "./failure.ts";

interface Options {
  sdk: RenderSdk;
  deck(): Deck;
  load?: (() => Promise<DocumentData | undefined>) | undefined;
  preview(deck: Deck, master: SlideMaster, images: DocumentData["images"]): Element;
  /** Releases a preview that the panel no longer shows. */
  release(preview: Element): void;
  apply(operations: Operation[], images: DocumentData["images"], masterId: string): void;
  close(): void;
  failed: ShowFailure;
}

/** マスター編集内で選択する。読み込み・画像検証が完了するまで原本を変更しない。 */
export function masterImportPanel(doc: Document, options: Options): HTMLElement {
  const panel = doc.createElement("section");
  panel.className = "pg-master-import";
  panel.setAttribute("aria-label", "別のファイルからマスターを取り込む");
  const title = doc.createElement("h2");
  title.textContent = "別のファイルからマスターを取り込む";
  const hint = doc.createElement("p");
  hint.textContent = "マスターと配下の全レイアウト・画像をコピーします。元ファイルとは同期せず、既存スライドや追加時の既定は変更しません。";
  const status = doc.createElement("p");
  status.setAttribute("role", "status");
  const gallery = doc.createElement("div");
  gallery.className = "pg-template-gallery";
  let source: DocumentData | undefined;
  let busy = false;
  const choices = new Map<string, HTMLInputElement>();
  const previews: Element[] = [];
  const clearSource = () => {
    source = undefined;
    choices.clear();
    for (const preview of previews.splice(0)) options.release(preview);
    gallery.replaceChildren();
  };
  const close = () => {
    clearSource();
    options.close();
  };
  const button = (text: string, run: () => void) => {
    const b = doc.createElement("button");
    b.type = "button";
    b.textContent = text;
    b.onclick = run;
    return b;
  };
  const run = async (work: () => Promise<void>) => {
    if (busy) return;
    busy = true;
    browse.disabled = true;
    accept.disabled = true;
    status.textContent = "読み込み中…";
    try {
      await work();
    } catch (error) {
      status.textContent = "";
      if (panel.isConnected)
        options.failed("この文書のマスターは取り込めませんでした", error, {
          advice: FILE_ADVICE,
          actions: [{ label: "選び直す", run: () => browse.click() }],
        });
    } finally {
      busy = false;
      browse.disabled = false;
      accept.disabled = !source || ![...choices.values()].some((c) => c.checked);
    }
  };
  const show = (data: DocumentData) => {
    if (!panel.isConnected) return;
    clearSource();
    if (data.deck.slideSize.cx !== options.deck().slideSize.cx || data.deck.slideSize.cy !== options.deck().slideSize.cy)
      throw new OperationError("slide-size-differs", "The document to import masters from has another slide size.");
    if (!data.deck.masters?.length) throw new OperationError("no-masters", "The document to import masters from has no masters.");
    source = data;
    for (const master of data.deck.masters) {
      const card = doc.createElement("label");
      const check = doc.createElement("input");
      check.type = "checkbox";
      check.setAttribute("aria-label", `取り込む: ${master.name}`);
      check.onchange = () => {
        accept.disabled = busy || ![...choices.values()].some((c) => c.checked);
      };
      choices.set(master.id, check);
      const caption = doc.createElement("span");
      const layouts = data.deck.masterLayouts?.filter((l) => l.masterId === master.id) ?? [];
      caption.textContent = `${master.name}（${layouts.length}レイアウト）`;
      const names = doc.createElement("small");
      names.textContent = layouts.map((l) => l.name).join(" / ");
      const preview = options.preview(data.deck, master, data.images);
      previews.push(preview);
      card.append(preview, check, caption, names);
      gallery.append(card);
    }
    status.textContent = "取り込むマスターを選択してください。確定後も「変更を保存して終了」までは元の文書に反映しません。";
  };
  const file = doc.createElement("input");
  file.type = "file";
  file.accept = ".ptica";
  file.hidden = true;
  file.onchange = () => {
    const selected = file.files?.[0];
    if (!selected) return;
    void run(async () => {
      clearSource();
      if (selected.size > 100 * 1024 * 1024) throw new OperationError("limit-exceeded", "The document file is larger than 100 MiB.");
      show(options.sdk.loadDocument(new Uint8Array(await selected.arrayBuffer())));
    });
    file.value = "";
  };
  const browse = button(options.load ? "Pticaファイルを選ぶ" : "画像を含むPticaファイルを選ぶ", () => {
    if (options.load)
      void run(async () => {
        clearSource();
        const data = await options.load!();
        if (data) return show(data);
        status.textContent = "ファイルの選択をキャンセルしました。";
      });
    else file.click();
  });
  const accept = button(
    "選択したマスターを取り込む",
    () =>
      void run(async () => {
        const data = source!;
        const imported = importMasters(
          options.deck(),
          data.deck,
          [...choices].filter(([, c]) => c.checked).map(([id]) => id),
          // Undo後の別ファイル取り込みでも、履歴に残る画像IDを再利用しない。
          `import-${crypto.randomUUID()}-`,
        );
        const images: DocumentData["images"] = {};
        for (const [id, originalId] of Object.entries(imported.assetIds)) {
          const bytes = data.images[originalId];
          if (!bytes?.length) throw new OperationError("missing-media", `The document has no bytes for the image ${originalId}.`);
          const asset = data.deck.assets.find((a) => a.id === originalId)!;
          const image = await readImageFile(new File([bytes as Uint8Array<ArrayBuffer>], originalId), doc, { allowSvg: true });
          if (!imageMatchesAsset(image, asset))
            throw new OperationError(
              "invalid-image",
              `The image ${originalId} does not have the size or the format that the document records.`,
            );
          images[id] = bytes.slice();
        }
        if (!panel.isConnected) return;
        options.apply(imported.operations, images, imported.masterIds[0]!);
        close();
      }),
  );
  accept.className = "pg-outline";
  accept.disabled = true;
  panel.append(title, hint, browse, file, gallery, accept, button("マスター編集に戻る", close), status);
  return panel;
}
