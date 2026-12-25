// 画像の挿入・差し替え・塗りへの設定と、画像の大きさとトリミングの変更。

import { OperationError } from "@ptica/core/app-api";
import {
  createFrame,
  createImage,
  type Fill,
  type ImageAsset,
  type ImageElement,
  imagePlacement,
  locateElement,
  type Operation,
} from "@ptica/core/engine";
import type { CanvasHost, ImagePlace } from "./canvas-host.ts";
import { Refusal, transactionError } from "./failure.ts";
import { readInsertableImage } from "./image-file.ts";
import { insertOperations, type NewBox, type Size } from "./new-thing.ts";

const ACCEPT = "image/png,image/jpeg,image/gif,image/svg+xml";
const INSERT_FAILED = "画像を入れられませんでした";
type InsertableImage = Awaited<ReturnType<typeof readInsertableImage>>;

type ImageInsertTarget =
  | { kind: "new"; slideId: string | null; at?: ImagePlace["at"] }
  | { kind: "placeholder"; slideId: string; elementId: string }
  | { kind: "replace"; elementId: string };

/** What inserting images uses of the canvas. */
type ImagesHost = Pick<
  CanvasHost,
  | "doc"
  | "options"
  | "editor"
  | "model"
  | "images"
  | "generation"
  | "disposed"
  | "editable"
  | "commit"
  | "showFailure"
  | "exitMode"
  | "selectSlide"
  | "select"
  | "insertion"
>;

export class CanvasImages {
  private readonly _h: ImagesHost;

  constructor(host: ImagesHost) {
    this._h = host;
  }

  /** Lets the person choose a file, and then its place on the slide. An image or a placeholder that takes it has its place. */
  choose(replaceId?: string): void {
    if (!this._h.editable()) return;
    this._pick((file) => {
      const failed = (error: unknown) => this._readFailed(error, () => this.choose(replaceId));
      if (replaceId || this._placeholder()) {
        void this.insert(file, replaceId).catch(failed);
        return;
      }
      const { generation } = this._h;
      void readInsertableImage(file, this._h.doc)
        .then((image) => {
          this._assertCurrent(generation);
          this._h.insertion.placeThing(newImage(image, file.name, this._h.editor.deck.slideSize));
        })
        .catch(failed);
    });
  }

  /**
   * Lets the person choose an image and makes a fill of it that covers size, cropped. An SVG image fills with its PNG
   * fallback, since a fill in PPTX cannot hold SVG.
   */
  chooseFill(size: { cx: number; cy: number }, target: (fill: Fill) => Operation[]): void {
    if (!this._h.editable()) return;
    this._pick((file) => {
      const generation = this._h.generation;
      void readInsertableImage(file, this._h.doc)
        .then((image) => {
          this._assertCurrent(generation);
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
        .catch((error) => this._readFailed(error, () => this.chooseFill(size, target)));
    });
  }

  /** Inserts one image file: see insertFiles. */
  insert(file: File, replaceId?: string): Promise<boolean> {
    return this.insertFiles([file], { into: replaceId });
  }

  /**
   * Inserts image files one after another, each with one step of undo. The slide and the image to replace are those
   * of the call, since the person may select something else while the files are read. The other files go on the same
   * slide as new images.
   *
   * Resolves false when the canvas cannot edit at the call, and when a change while the files are read stops the
   * insertion; a message then says why. A file that is not a readable image rejects.
   */
  async insertFiles(files: readonly File[], { into, at }: ImagePlace = {}): Promise<boolean> {
    if (into) {
      const element = locateElement(this._h.editor.deck, into)?.element;
      if (element?.type !== "image" && element?.placeholder?.kind !== "picture")
        throw new OperationError("invalid-target", `The element to replace is neither an image nor a picture placeholder: ${into}`);
    }
    if (!files.length || !this._h.editable()) return false;
    const generation = this._h.generation;
    const { slideId } = this._h.model;
    const placeholder = into === undefined ? this._placeholder() : undefined;
    let target: ImageInsertTarget = { kind: "new", slideId, at };
    if (into) target = { kind: "replace", elementId: into };
    else if (slideId && placeholder) target = { kind: "placeholder", slideId, elementId: placeholder };
    try {
      for (const file of files) {
        const image = await readInsertableImage(file, this._h.doc);
        this._assertCurrent(generation);
        if (target.kind !== "new") this._fill(image, target);
        else this._insertNew(image, file.name, target);
        // A file inserted on a document without slides adds one, which takes the files after it.
        target = { kind: "new", slideId: this._h.model.slideId };
      }
    } catch (error) {
      if (!(error instanceof Refusal)) throw error;
      if (!this._h.disposed) this._h.showFailure(INSERT_FAILED, error);
      return false;
    }
    return true;
  }

  /** The selected picture placeholder, which takes an image. */
  private _placeholder(): string | undefined {
    const { ids } = this._h.model.elements;
    if (this._h.options.designMode || ids.length !== 1) return undefined;
    return locateElement(this._h.editor.deck, ids[0]!)?.element.placeholder?.kind === "picture" ? ids[0] : undefined;
  }

  /** Puts an image that has been read on a slide, from a point on or in a free place, and selects it. */
  private _insertNew(image: InsertableImage, fileName: string, { slideId, at }: Extract<ImageInsertTarget, { kind: "new" }>): void {
    this._h.exitMode("text");
    const { deck } = this._h.editor;
    const index = deck.slides.findIndex((slide) => slide.id === slideId);
    if (slideId && index < 0) throw new Refusal("slide-deleted", "The slide to insert on was deleted while the image was read.");
    const thing = newImage(image, fileName, deck.slideSize);
    const { x, y, cx, cy } = this._h.insertion.standardPlace(thing, index, at);
    const id = `element-${crypto.randomUUID()}`;
    this._transact(
      [
        ...thing.images.map(({ asset }, i): Operation => ({ type: "insertAsset", index: deck.assets.length + i, asset })),
        ...insertOperations(deck, slideId, thing.build(id, createFrame(x, y, cx, cy), false)),
      ],
      "画像の挿入",
      Object.fromEntries(thing.images.map(({ asset, bytes }) => [asset.id, bytes])),
    );
    this._h.selectSlide(Math.max(0, index));
    this._h.select([id]);
  }

  /** Fills a picture placeholder with an image that has been read, or replaces another image with it, and selects it. */
  private _fill(image: InsertableImage, target: Exclude<ImageInsertTarget, { kind: "new" }>): void {
    this._h.exitMode("text");
    const deck = this._h.editor.deck;
    const { asset, images, vector } = imageAssets(image);
    const operations = images.map(({ asset }, index): Operation => ({ type: "insertAsset", index: deck.assets.length + index, asset }));
    const location = locateElement(deck, target.elementId);
    const old = location?.element;
    if (
      target.kind === "placeholder" &&
      (!location || deck.slides[location.slideIndex]?.id !== target.slideId || old?.placeholder?.kind !== "picture")
    )
      throw new Refusal("placeholder-changed", "The picture placeholder to fill moved or changed while the image was read.");
    if (old?.type === "shape" && old.placeholder?.kind === "picture") {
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
      if (old?.type !== "image") throw new Refusal("image-gone", "The image to replace was removed while the new one was read.");
      operations.push({
        type: "setElementProps",
        elementId: old.id,
        props: { assetId: asset.id, vectorAssetId: vector.vectorAssetId ?? null, ...imagePlacement(old.frame, asset, "cover") },
      });
    }
    this._transact(operations, "画像の差し替え", Object.fromEntries(images.map(({ asset, bytes }) => [asset.id, bytes])));
    this._h.selectSlide(locateElement(this._h.editor.deck, old.id)!.slideIndex);
    this._h.select([old.id]);
  }

  setLayout(id: string, width: number, crop: ImageElement["crop"]): void {
    if (
      Object.values(crop).some((v) => !Number.isInteger(v) || v < 0 || v >= 100000) ||
      crop.left + crop.right >= 100000 ||
      crop.top + crop.bottom >= 100000
    )
      throw new OperationError(
        "invalid-crop",
        "A crop takes 0 to 99999 from each side, and two opposite sides together take less than 100000.",
      );
    const deck = this._h.editor.deck;
    const el = locateElement(deck, id)?.element;
    if (el?.type !== "image" || !this._h.editable()) return;
    const asset = deck.assets.find((a) => a.id === el.assetId)!;
    const height = Math.round(
      (width * asset.pixelHeight * (100000 - crop.top - crop.bottom)) / (asset.pixelWidth * (100000 - crop.left - crop.right)),
    );
    this._h.commit(
      [{ type: "setElementProps", elementId: id, props: { crop, frame: { ...el.frame, cx: width, cy: height } } }],
      "画像の大きさと切り抜き",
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

  /** Tells why the chosen file did not become an image of the document, with the way to choose another. */
  private _readFailed(error: unknown, chooseAgain: () => void): void {
    if (this._h.disposed) return;
    if (error instanceof Refusal) this._h.showFailure(INSERT_FAILED, error);
    else this._h.showFailure("画像を読み込めませんでした", error, { label: "選び直す", run: chooseAgain });
  }

  /** Refuses to go on with an image read for another document, or when the canvas cannot edit any more. */
  private _assertCurrent(generation: number): void {
    if (this._h.generation !== generation) throw new Refusal("document-switched", "The document was replaced while the image was read.");
    if (!this._h.editable()) throw new Refusal("not-editable", "The canvas cannot edit now: the host locked it or text is being composed.");
  }

  /** 画像の内容を登録してから確定する。失敗したら登録を戻し、文書から参照されない内容を残さない。 */
  private _transact(operations: Operation[], label: string, bytes: Record<string, Uint8Array>): void {
    const images = this._h.images;
    Object.assign(images, bytes);
    const result = this._h.editor.transact({ operations, label, origin: "user" });
    if (!result.ok) {
      for (const id of Object.keys(bytes)) delete images[id];
      throw transactionError(result.errors);
    }
  }
}

function imageAsset(image: { mimeType: ImageAsset["mimeType"]; pixelWidth: number; pixelHeight: number }): ImageAsset {
  const id = `image-${crypto.randomUUID()}`;
  return { id, kind: "image", uri: `asset:${id}`, mimeType: image.mimeType, pixelWidth: image.pixelWidth, pixelHeight: image.pixelHeight };
}

/** The assets of an image that has been read. An SVG image has two, of which PowerPoint shows either. */
function imageAssets(image: InsertableImage) {
  const asset = imageAsset(image);
  const vectorAsset = image.vector && imageAsset(image.vector);
  return {
    asset,
    images: [{ asset, bytes: image.bytes }, ...(vectorAsset ? [{ asset: vectorAsset, bytes: image.vector!.bytes }] : [])],
    vector: vectorAsset ? { vectorAssetId: vectorAsset.id } : {},
  };
}

/** How much of the slide a new image takes, so that two of them fit side by side. */
const IMAGE_SHARE = { cx: 0.45, cy: 0.7 };

function newImage(image: InsertableImage, fileName: string, slide: Size): NewBox & Required<Pick<NewBox, "images">> {
  const { asset, images, vector } = imageAssets(image);
  const { pixelWidth, pixelHeight } = image;
  const scale = Math.min((slide.cx * IMAGE_SHARE.cx) / pixelWidth, (slide.cy * IMAGE_SHARE.cy) / pixelHeight);
  const size = { cx: Math.max(1, Math.round(pixelWidth * scale)), cy: Math.max(1, Math.round(pixelHeight * scale)) };
  const name = Array.from(fileName).slice(0, 256).join("");
  return {
    tool: "image",
    name: "画像",
    images,
    size: () => size,
    ratio: pixelWidth / pixelHeight,
    shrinks: true,
    build: (id, frame) => createImage(id, asset.id, frame, { name, ...vector }),
  };
}
