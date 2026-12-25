// Cropping an image: its edits as one step of the undo that can be taken back, and the parts of the picture that are cut
// off, which show dimmed around the frame.
import { type Deck, type ImageElement, locateElement, type Operation, sameJson } from "@ptica/core/app-api";
import { presetOutline } from "@ptica/core/engine";
import { frameTransform } from "@ptica/interaction";

type Placed = Pick<ImageElement, "crop" | "frame">;

function placed(deck: Deck, id: string): Placed | undefined {
  const element = locateElement(deck, id)?.element;
  return element?.type === "image" ? { crop: element.crop, frame: element.frame } : undefined;
}

/** The cropping of one image, from the state it had when the person began. */
export class Cropping {
  readonly elementId: string;
  readonly session: number;
  /** Shared by all edits of the cropping, which makes them one step of undo. */
  readonly mergeKey = `crop-${crypto.randomUUID()}`;
  readonly #before: Placed | undefined;
  /** An edit within the cropping that can be taken back alone, such as a value that is dragged in the panel. */
  #part: { readonly key: string; readonly before: Placed | undefined } | undefined;

  constructor(deck: Deck, elementId: string, session: number) {
    this.elementId = elementId;
    this.session = session;
    this.#before = placed(deck, elementId);
  }

  /** The merge key of an edit. One that only crops or places the image belongs to the cropping, whatever key it has. */
  keyFor(deck: Deck, operations: readonly Operation[], key: string | undefined): string | undefined {
    const crops = operations.every(
      (op) =>
        op.type === "setElementProps" &&
        op.elementId === this.elementId &&
        Object.keys(op.props).every((name) => name === "crop" || name === "frame"),
    );
    if (!crops) return key;
    if (key !== undefined && key !== this.#part?.key) this.#part = { key, before: placed(deck, this.elementId) };
    return this.mergeKey;
  }

  changed(deck: Deck): boolean {
    return !sameJson(placed(deck, this.elementId), this.#before);
  }

  /** What brings back the image as it was before the cropping. */
  restore(deck: Deck): Operation[] {
    return this.#setBack(deck, this.#before);
  }

  /** What takes back the edits with this key alone, or undefined when the key is of no part of the cropping. */
  restorePart(deck: Deck, key: string): Operation[] | undefined {
    return this.#part?.key === key ? this.#setBack(deck, this.#part.before) : undefined;
  }

  #setBack(deck: Deck, before: Placed | undefined): Operation[] {
    const now = placed(deck, this.elementId);
    if (!now || !before || sameJson(now, before)) return [];
    return [{ type: "setElementProps", elementId: this.elementId, props: before }];
  }
}

/**
 * The whole picture around the frame of a cropped image, dimmed where it is cut off. A drag anywhere on it moves the
 * picture in the frame. data-cut-off marks the part outside. scale is EMU per CSS px.
 */
export function croppedPicture(doc: Document, image: ImageElement, scale: number, url: string): HTMLElement {
  const { frame, crop, id } = image;
  const width = frame.cx / scale,
    height = frame.cy / scale;
  const box = (className: string, style: Partial<CSSStyleDeclaration>) => {
    const node = doc.createElement("div");
    node.className = className;
    Object.assign(node.style, { position: "absolute", inset: "0", ...style });
    return node;
  };
  const host = box("pg-crop", {
    inset: "",
    left: `${frame.x / scale}px`,
    top: `${frame.y / scale}px`,
    width: `${width}px`,
    height: `${height}px`,
    transform: frameTransform(frame),
  });
  const full = {
    width: (width * 100000) / (100000 - crop.left - crop.right),
    height: (height * 100000) / (100000 - crop.top - crop.bottom),
  };
  const left = (-crop.left / 100000) * full.width,
    top = (-crop.top / 100000) * full.height;
  const kept =
    image.geometry && image.geometry !== "rect"
      ? presetOutline(image.geometry, width, height, image.adjustments ?? {})
          .paths.filter(({ fill }) => fill !== "none")
          .map(({ d }) => d)
          .join(" ")
      : `M0 0H${width}V${height}H0Z`;
  // The shape that the image is cut to is a hole in the picture around it.
  const cutOff = box("pg-crop-cut-off", {
    clipPath: `path(evenodd, "M${left} ${top}h${full.width}v${full.height}h${-full.width}Z ${kept}")`,
  });
  cutOff.dataset.cutOff = "";
  const picture = doc.createElement("img");
  picture.src = url;
  picture.alt = "";
  picture.decoding = "sync";
  picture.draggable = false;
  Object.assign(picture.style, { left: `${left}px`, top: `${top}px`, width: `${full.width}px`, height: `${full.height}px` });
  cutOff.append(picture);
  host.append(box("pg-crop-kept", {}), cutOff);
  for (const node of host.children as Iterable<HTMLElement>) {
    node.dataset.handle = "pan";
    node.dataset.elementId = id;
  }
  return host;
}
