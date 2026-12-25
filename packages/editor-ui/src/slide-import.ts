import { imageMatchesAsset, readImageFile } from "@ptica/canvas";
import { OperationError } from "@ptica/core/app-api";
import type { DocumentData } from "@ptica/document";
import type { SlideView } from "@ptica/renderer";
import type { RenderSdk } from "@ptica/sdk/render";
import { FILE_ADVICE, type ShowFailure } from "./failure.ts";

interface Options {
  sdk: RenderSdk;
  slideSize(): DocumentData["deck"]["slideSize"];
  load?: (() => Promise<DocumentData | undefined>) | undefined;
  /** Returns false when the document did not take the slides, of which it told the person. */
  insert(source: DocumentData, slideIds: string[]): boolean;
  failed: ShowFailure;
}

export class SlideImport {
  readonly #dialog: HTMLDialogElement;
  readonly #options: Options;
  #generation = 0;
  #urls: string[] = [];
  #observer: IntersectionObserver | undefined;
  /** The views of the previews of the slides, which loading another file or closing releases. */
  #views: SlideView[] = [];

  constructor(root: HTMLElement, options: Options) {
    this.#options = options;
    this.#dialog = root.ownerDocument.createElement("dialog");
    this.#dialog.className = "pg-template-library pg-slide-import";
    this.#dialog.setAttribute("aria-label", "別の文書からスライドを追加");
    this.#dialog.addEventListener("keydown", (e) => e.stopPropagation());
    this.#dialog.addEventListener("close", () => {
      if (!this.#dialog.open) this.#clear();
    });
    root.append(this.#dialog);
  }

  #clear(): void {
    this.#generation++;
    this.#observer?.disconnect();
    for (const url of this.#urls) URL.revokeObjectURL(url);
    this.#urls = [];
    this.#release();
    this.#dialog.replaceChildren();
  }

  #release(): void {
    for (const view of this.#views) view.dispose();
    this.#views = [];
  }

  dispose(): void {
    this.#clear();
    this.#dialog.remove();
  }

  open(): void {
    this.#clear();
    const generation = this.#generation;
    const doc = this.#dialog.ownerDocument;
    const el = <K extends keyof HTMLElementTagNameMap>(tag: K, text = "") => {
      const node = doc.createElement(tag);
      node.textContent = text;
      return node;
    };
    const button = (label: string, action: () => void) => {
      const node = el("button", label);
      node.type = "button";
      node.onclick = action;
      return node;
    };
    const hint = el(
      "p",
      "元の見た目を保ったコピーを、現在のスライドの直後に追加します。追加後は各要素を編集できます。デザインを共通管理する場合は「マスターを編集」からマスターを取り込んでください。",
    );
    const status = el("p");
    status.setAttribute("role", "status");
    const gallery = el("div");
    gallery.className = "pg-template-gallery";
    const choices = new Map<string, HTMLInputElement>();
    let source: DocumentData | undefined;
    let busy = false;
    const active = () => generation === this.#generation && this.#dialog.open;
    const update = () => {
      const count = [...choices.values()].filter((c) => c.checked).length;
      accept.disabled = busy || !source || count === 0;
      accept.textContent = count ? `選択した${count}枚を追加` : "選択したスライドを追加";
      all.disabled = busy || choices.size === 0;
      none.disabled = all.disabled;
      browse.disabled = busy;
    };
    /** Clears what a document showed and tells why it cannot be added. */
    const fail = (error: unknown) => {
      choices.clear();
      this.#release();
      gallery.replaceChildren();
      this.#observer?.disconnect();
      status.textContent = "";
      this.#options.failed("この文書のスライドは追加できませんでした", error, {
        advice: FILE_ADVICE,
        actions: [{ label: "選び直す", run: () => browse.click() }],
      });
    };
    /** read gives the document, or undefined when the person cancels. */
    const load = async (read: () => Promise<DocumentData | undefined>) => {
      if (busy) return;
      busy = true;
      source = undefined;
      this.#observer?.disconnect();
      choices.clear();
      this.#release();
      gallery.replaceChildren();
      for (const url of this.#urls) URL.revokeObjectURL(url);
      this.#urls = [];
      update();
      status.textContent = "文書を読み込んでいます…";
      try {
        const data = await read();
        if (!active()) return;
        if (!data) {
          status.textContent = "ファイルの選択をキャンセルしました。";
          return;
        }
        const size = this.#options.slideSize();
        if (data.deck.slideSize.cx !== size.cx || data.deck.slideSize.cy !== size.cy)
          throw new OperationError("slide-size-differs", "The document to add slides from has another slide size.");
        if (!data.deck.slides.length) throw new OperationError("no-slides", "The document to add slides from has no slides.");
        for (const asset of data.deck.assets) {
          const bytes = data.images[asset.id];
          if (!bytes?.length) throw new OperationError("missing-media", `The document has no bytes for the image ${asset.id}.`);
          const image = await readImageFile(new File([bytes as Uint8Array<ArrayBuffer>], asset.id), doc, { allowSvg: true });
          if (!active()) return;
          if (!imageMatchesAsset(image, asset))
            throw new OperationError(
              "invalid-image",
              `The image ${asset.id} does not have the size or the format that the document records.`,
            );
        }
        const urls = new Map<string, string>();
        for (const asset of data.deck.assets) {
          const url = URL.createObjectURL(new Blob([data.images[asset.id]! as Uint8Array<ArrayBuffer>], { type: asset.mimeType }));
          this.#urls.push(url);
          urls.set(asset.id, url);
        }
        const previews = new Map<Element, () => void>();
        const Observer = doc.defaultView?.IntersectionObserver;
        this.#observer = Observer
          ? new Observer(
              (entries) => {
                for (const entry of entries)
                  if (entry.isIntersecting && active()) {
                    previews.get(entry.target)?.();
                    previews.delete(entry.target);
                    this.#observer?.unobserve(entry.target);
                  }
              },
              { root: this.#dialog, rootMargin: "240px" },
            )
          : undefined;
        for (const [i, slide] of data.deck.slides.entries()) {
          const card = el("label");
          const check = el("input");
          check.type = "checkbox";
          check.setAttribute("aria-label", `${i + 1}枚目を選択`);
          check.onchange = update;
          choices.set(slide.id, check);
          const preview = el("div");
          preview.style.cssText = `width:240px;aspect-ratio:${data.deck.slideSize.cx}/${data.deck.slideSize.cy};pointer-events:none`;
          preview.setAttribute("aria-hidden", "true");
          const draw = () => {
            const view = this.#options.sdk.renderSlide(data.deck, slide.id, {
              document: doc,
              width: 240,
              resolveAssetUrl: (asset) => urls.get(asset.id)!,
            });
            this.#views.push(view);
            preview.replaceChildren(view.element);
          };
          card.append(preview, check, el("span", `${i + 1}枚目`));
          gallery.append(card);
          if (this.#observer) {
            previews.set(preview, draw);
            this.#observer.observe(preview);
          } else draw();
        }
        source = data;
        status.textContent = `${data.deck.slides.length}枚を読み込みました。追加するスライドを選択してください。`;
      } catch (error) {
        if (active()) fail(error);
      } finally {
        if (active()) {
          busy = false;
          update();
        }
      }
    };
    const file = el("input");
    file.type = "file";
    file.accept = ".ptica";
    file.hidden = true;
    file.onchange = () => {
      const selected = file.files?.[0];
      if (selected)
        void load(async () => {
          if (selected.size > 100 * 1024 * 1024) throw new OperationError("limit-exceeded", "The document file is larger than 100 MiB.");
          return this.#options.sdk.loadDocument(new Uint8Array(await selected.arrayBuffer()));
        });
      file.value = "";
    };
    const browse = button("文書を選ぶ", () => (this.#options.load ? void load(this.#options.load) : file.click()));
    const all = button("すべて選択", () => {
      for (const check of choices.values()) check.checked = true;
      update();
    });
    const none = button("選択を解除", () => {
      for (const check of choices.values()) check.checked = false;
      update();
    });
    const accept = button("選択したスライドを追加", () => {
      if (!source || busy) return;
      try {
        const inserted = this.#options.insert(
          source,
          [...choices].filter(([, check]) => check.checked).map(([id]) => id),
        );
        if (inserted) this.#dialog.close();
      } catch (error) {
        this.#options.failed("スライドを追加できませんでした", error);
      }
    });
    accept.className = "pg-outline";
    const controls = el("div");
    controls.className = "pg-template-actions";
    controls.append(
      browse,
      all,
      none,
      accept,
      button("キャンセル", () => this.#dialog.close()),
    );
    this.#dialog.append(el("h2", "別の文書からスライドを追加"), hint, controls, file, status, gallery);
    update();
    this.#dialog.showModal();
  }
}
