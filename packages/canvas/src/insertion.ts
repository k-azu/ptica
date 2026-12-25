import type { CreationSize, Frame, ShapeElement, SlideElement } from "@ptica/core/app-api";
import type { CONNECTOR_NAMES } from "./command-names.ts";

/** A new thing for the slide. */
export type Insertion =
  | { readonly kind: "text" }
  | { readonly kind: "shape"; readonly geometry: ShapeElement["geometry"] }
  | { readonly kind: "line"; readonly connector: keyof typeof CONNECTOR_NAMES }
  | { readonly kind: "table"; readonly rows: number; readonly columns: number }
  /**
   * A custom element, which the definition of the extension builds from the input. Its aspectRatio and defaultWidth give
   * the size that a press places.
   */
  | {
      readonly kind: "custom";
      readonly extension: string;
      readonly input: unknown;
      /** What the person calls it, for the status line and the history. */
      readonly name: string;
    }
  /** Any other element, such as a group. `keepsRatio` keeps the aspect ratio of its size when a drag gives another. */
  | {
      readonly kind: "element";
      readonly create: (id: string, frame: Frame) => SlideElement;
      readonly size?: CreationSize;
      readonly keepsRatio?: boolean;
      readonly name: string;
    };
