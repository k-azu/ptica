import { readImageFile, type SlideCanvas } from "@ptica/canvas";
import { getTextBody, locateElement, type Operation, OperationError, sameJson, setParagraphStyle } from "@ptica/core/engine";
import type { ShowFailure } from "./failure.ts";

/** Asks for an image file, and marks the paragraphs that are selected now with it. */
export function chooseBulletImage(doc: Document, canvas: SlideCanvas, failed: ShowFailure): void {
  const targets = canvas.text.targets();
  /** The texts that the bullet is for, which the paragraphs are counted in. */
  const texts = () => {
    const { deck } = canvas.editor;
    return targets.map(({ elementId, cellId, textSlot }) =>
      locateElement(deck, elementId) ? getTextBody(deck, elementId, cellId, textSlot) : null,
    );
  };
  const chosen = texts();
  const input = doc.createElement("input");
  input.type = "file";
  input.accept = "image/png,image/jpeg,image/gif";
  const read = async (file: File) => {
    const image = await readImageFile(file, doc);
    if (!sameJson(chosen, texts()))
      throw new OperationError("document-changed", "The text of the bullets changed while the image was read.");
    // The person may have started composing text or comparing a change while they chose the file.
    if (!canvas.canExecute("edit"))
      throw new OperationError("not-editable", "The canvas cannot edit now: the host locked it or text is being composed.");
    const { deck } = canvas.editor;
    const id = `image-${crypto.randomUUID()}`;
    const { mimeType, pixelWidth, pixelHeight } = image;
    const operations: Operation[] = [
      {
        type: "insertAsset",
        index: deck.assets.length,
        asset: { id, kind: "image", uri: `asset:${id}`, mimeType, pixelWidth, pixelHeight },
      },
      ...targets.flatMap((target) => setParagraphStyle(deck, target, { bullet: { kind: "image", assetId: id, size: 100000 } })),
    ];
    canvas.images.store[id] = image.bytes;
    if (!canvas.execute(operations, "画像の箇条書き")) delete canvas.images.store[id];
  };
  input.onchange = () => {
    const file = input.files?.[0];
    if (file)
      read(file).catch((error: unknown) =>
        failed("箇条書きの画像を読み込めませんでした", error, {
          advice: { "unsupported-media": "PNG、JPEG、GIF のどれかを選んでください。" },
          actions: [{ label: "選び直す", run: () => input.click() }],
        }),
      );
  };
  input.click();
}
