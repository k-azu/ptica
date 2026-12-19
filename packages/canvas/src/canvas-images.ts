// 画像の挿入・差し替え・塗りへの設定と、画像の大きさとトリミングの変更。
import {
  createFrame,
  createImage,
  createSlide,
  type Fill,
  type ImageAsset,
  type ImageElement,
  imagePlacement,
  locateElement,
  type Operation,
} from "@ptica/core/engine";
import type { CanvasHost } from "./canvas-host.ts";
import { readInsertableImage } from "./image-file.ts";

const ACCEPT = "image/png,image/jpeg,image/gif,image/svg+xml";
type InsertableImage = Awaited<ReturnType<typeof readInsertableImage>>;

type ImageInsertTarget =
  | { kind: "new"; slideId: string | undefined }
  | { kind: "placeholder"; slideId: string; elementId: string }
  | { kind: "replace"; elementId: string };

/** What inserting images uses of the canvas. */
export type ImagesHost = Pick<
  CanvasHost,
  | "doc"
  | "options"
  | "editor"
  | "model"
  | "images"
  | "generation"
  | "editable"
  | "commit"
  | "setStatus"
  | "exitMode"
  | "selectSlide"
  | "select"
>;

export class CanvasImages {
  private readonly _h: ImagesHost;

  constructor(host: ImagesHost) {
    this._h = host;
  }

  choose(replaceId?: string): void {
    this._pick((file) => void this.insert(file, replaceId).catch((error) => this._h.setStatus(error.message, true)));
  }

  /** 画像を選び、枠を覆うように切り取った塗りを作る。SVGは代替のPNGで塗る（PPTXの塗りがSVGを持てないため）。 */
  chooseFill(size: { cx: number; cy: number }, target: (fill: Fill) => Operation[]): void {
    this._pick((file) => {
      const generation = this._h.generation;
      void readInsertableImage(file, this._h.doc)
        .then((image) => {
          if (this._h.generation !== generation) throw new Error("読み込み中に文書が切り替わりました");
          this._assertIdle();
          const asset = imageAsset(image);
          const { crop } = imagePlacement(createFrame(0, 0, Math.max(1, size.cx), Math.max(1, size.cy)), asset, "cover");
          this._transact(
            [
              { type: "insertAsset", index: this._h.editor.deck.assets.length, asset },
              ...target({ kind: "image", assetId: asset.id, crop }),
            ],
            "画像の塗り",
            { [asset.id]: image.bytes },
          );
        })
        .catch((error) => this._h.setStatus(error.message, true));
    });
  }

  /** 挿入と画像アセットの登録を1回のUndoにまとめる。差し替え前の画像もUndo用に保持する。 */
  async insert(file: File, replaceId?: string): Promise<void> {
    await this.insertFiles([file], replaceId);
  }

  /**
   * Inserts image files one after another, each with one step of undo. The slide and the image to replace are those
   * of the call, since the person may select something else while the files are read: replaceId, or else a selected
   * picture placeholder, takes the first file, and the other files go on the same slide as new images.
   */
  async insertFiles(files: readonly File[], replaceId?: string): Promise<void> {
    if (!files.length) return;
    this._assertIdle();
    const generation = this._h.generation;
    const { slideId } = this._h.model;
    const selection = this._h.model.elements.ids;
    let target: ImageInsertTarget = replaceId ? { kind: "replace", elementId: replaceId } : { kind: "new", slideId: slideId ?? undefined };
    if (!replaceId && slideId && !this._h.options.designMode && selection.length === 1) {
      const selected = locateElement(this._h.editor.deck, selection[0]!)?.element;
      if (selected?.placeholder?.kind === "picture") target = { kind: "placeholder", slideId, elementId: selected.id };
    }
    for (const file of files) {
      const image = await readInsertableImage(file, this._h.doc);
      if (this._h.generation !== generation) throw new Error("読み込み中に文書が切り替わりました");
      this._assertIdle();
      // A file inserted on a document without slides adds one, which takes the files after it.
      target = { kind: "new", slideId: this._place(image, file.name, target) };
    }
  }

  /** Inserts or replaces one image that has been read, selects it, and returns the id of its slide. */
  private _place(image: InsertableImage, fileName: string, target: ImageInsertTarget): string {
    this._h.exitMode("text");
    const deck = this._h.editor.deck;
    const asset = imageAsset(image);
    const operations: Operation[] = [{ type: "insertAsset", index: deck.assets.length, asset }];
    const bytes: Record<string, Uint8Array> = { [asset.id]: image.bytes };
    const vectorAsset = image.vector ? imageAsset(image.vector) : undefined;
    if (vectorAsset) {
      operations.push({ type: "insertAsset", index: deck.assets.length + 1, asset: vectorAsset });
      bytes[vectorAsset.id] = image.vector!.bytes;
    }
    const vector = vectorAsset ? { vectorAssetId: vectorAsset.id } : {};
    let id: string;
    if (target.kind !== "new") {
      const location = locateElement(deck, target.elementId);
      const old = location?.element;
      if (
        target.kind === "placeholder" &&
        (!location || deck.slides[location.slideIndex]?.id !== target.slideId || old?.placeholder?.kind !== "picture")
      )
        throw new Error("挿入先の画像プレースホルダーが変更されました");
      if (old?.type === "shape" && old.placeholder?.kind === "picture") {
        id = old.id;
        const slide = deck.slides.find((s) => s.elements.includes(old))!;
        operations.push(
          { type: "deleteElement", elementId: old.id },
          {
            type: "insertElement",
            slideId: slide.id,
            parentId: null,
            index: slide.elements.indexOf(old),
            element: createImage(old.id, asset.id, old.frame, {
              name: old.name,
              placeholder: old.placeholder,
              ...vector,
              ...imagePlacement(old.frame, asset, "cover"),
            }),
          },
        );
      } else {
        if (old?.type !== "image") throw new Error("差し替える画像がありません");
        id = old.id;
        operations.push({
          type: "setElementProps",
          elementId: id,
          props: { assetId: asset.id, vectorAssetId: vectorAsset?.id ?? null, ...imagePlacement(old.frame, asset, "cover") },
        });
      }
    } else {
      const { slideId } = target;
      let slide = deck.slides.find((slide) => slide.id === slideId);
      if (slideId && !slide) throw new Error("挿入先のスライドが削除されました");
      if (!slide) {
        slide = createSlide(`slide-${crypto.randomUUID()}`);
        operations.push({ type: "insertSlide", index: deck.slides.length, slide });
      }
      const scale = Math.min((deck.slideSize.cx * 0.7) / image.pixelWidth, (deck.slideSize.cy * 0.7) / image.pixelHeight);
      const width = Math.max(1, Math.round(image.pixelWidth * scale));
      const height = Math.max(1, Math.round(image.pixelHeight * scale));
      id = `picture-${crypto.randomUUID()}`;
      operations.push({
        type: "insertElement",
        slideId: slide.id,
        parentId: null,
        index: slide.elements.length,
        element: createImage(
          id,
          asset.id,
          createFrame(Math.round((deck.slideSize.cx - width) / 2), Math.round((deck.slideSize.cy - height) / 2), width, height),
          { name: Array.from(fileName).slice(0, 256).join(""), ...vector },
        ),
      });
    }
    this._transact(operations, target.kind === "new" ? "画像の挿入" : "画像の差し替え", bytes);
    const placed = locateElement(this._h.editor.deck, id)!;
    const placedSlideId = this._h.editor.deck.slides[placed.slideIndex]!.id;
    this._h.selectSlide(placed.slideIndex);
    this._h.select([id]);
    return placedSlideId;
  }

  setLayout(id: string, width: number, crop: ImageElement["crop"]): void {
    const deck = this._h.editor.deck;
    const el = locateElement(deck, id)?.element;
    if (el?.type !== "image" || this._h.model.preview !== null) return;
    if (
      Object.values(crop).some((v) => !Number.isInteger(v) || v < 0 || v >= 100000) ||
      crop.left + crop.right >= 100000 ||
      crop.top + crop.bottom >= 100000
    )
      throw new Error("切り取る割合は各辺0%以上、対向する2辺の合計100%未満にしてください");
    const asset = deck.assets.find((a) => a.id === el.assetId)!;
    const height = Math.round(
      (width * asset.pixelHeight * (100000 - crop.top - crop.bottom)) / (asset.pixelWidth * (100000 - crop.left - crop.right)),
    );
    this._h.commit(
      [{ type: "setElementProps", elementId: id, props: { crop, frame: { ...el.frame, cx: width, cy: height } } }],
      "画像のサイズとトリミング",
    );
  }

  private _pick(onFile: (file: File) => void): void {
    const input = this._h.doc.createElement("input");
    input.type = "file";
    input.accept = ACCEPT;
    input.addEventListener("change", () => {
      const file = input.files?.[0];
      if (file) onFile(file);
    });
    input.click();
  }

  private _assertIdle(): void {
    if (!this._h.editable()) throw new Error("編集中の変換や提案のプレビューを終えてください");
  }

  /** 画像の内容を登録してから確定する。失敗したら登録を戻し、文書から参照されない内容を残さない。 */
  private _transact(operations: Operation[], label: string, bytes: Record<string, Uint8Array>): void {
    const images = this._h.images;
    Object.assign(images, bytes);
    const result = this._h.editor.transact({ operations, label, origin: "user" });
    if (!result.ok) {
      for (const id of Object.keys(bytes)) delete images[id];
      throw new Error(result.errors.map((e) => e.message).join(" / "));
    }
  }
}

function imageAsset(image: { mimeType: ImageAsset["mimeType"]; pixelWidth: number; pixelHeight: number }): ImageAsset {
  const id = `image-${crypto.randomUUID()}`;
  return { id, kind: "image", uri: `asset:${id}`, mimeType: image.mimeType, pixelWidth: image.pixelWidth, pixelHeight: image.pixelHeight };
}
