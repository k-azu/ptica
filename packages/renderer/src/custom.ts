import { type CustomElement, type Deck, type JsonValue, OperationError, type Rect } from "@ptica/core/app-api";

export interface CustomRenderContext {
  document: Document;
  deck: Deck;
  /** The theme of the master of the slide being drawn, or the theme of the deck when no slide is known. */
  theme: Deck["theme"];
  /** 1EMUに対応するCSS px。 */
  scale: number;
  /** SVG等のIDを付けるときのビュー固有の接頭辞。 */
  viewId: string;
  interactive: boolean;
  reportError(error: unknown): void;
  reportWarning?(message: string): void;
}
/** `D` is the type of the element's data, such as `Static<typeof Schema>` for the schema of its definition. */
export interface CustomRenderInstance<D = JsonValue> {
  element: HTMLElement;
  update(element: Omit<CustomElement, "data"> & { data: D }, context: CustomRenderContext): void;
  captureData?(): Promise<D>;
  dispose(): void;
}
/**
 * `D` is the type of the element's data, such as `Static<typeof Schema>` for the schema of its definition. A renderer with
 * typed data can be registered in CustomRendererRegistry because the members that take the element use method syntax, and
 * their element type names `D` without the conditional type of `CustomElement<D>`, which would make `D` invariant.
 */
export interface CustomRenderer<D = JsonValue> {
  /** Frames of the named text slots, in EMU from the top left of the element. The renderer draws and edits their text. */
  textSlotRects?(element: Omit<CustomElement, "data"> & { data: D }): Readonly<Record<string, Rect>>;
  id: string;
  version: number;
  interactive?: boolean;
  /**
   * Draws the image that stands in for the element in an exported file. The image may depend only on the element, apart
   * from its position and rotation, on the elements and assets that it references, and on the theme. StaticImageCache
   * reuses an image while these stay the same, until the revision changes.
   */
  static?: {
    revision: string;
    render(
      element: Omit<CustomElement, "data"> & { data: D },
      context: CustomRenderContext & { pixelRatio: number },
    ): Promise<{ data: Uint8Array; pixelWidth: number; pixelHeight: number }>;
  };
  create(element: Omit<CustomElement, "data"> & { data: D }, context: CustomRenderContext): CustomRenderInstance<D>;
}
export class CustomRendererRegistry {
  readonly #definitions = new Map<string, CustomRenderer>();
  constructor(definitions: readonly CustomRenderer[]) {
    for (const definition of definitions) {
      if (this.#definitions.has(definition.id)) throw new OperationError("duplicate-id", `Duplicate renderer: ${definition.id}`);
      this.#definitions.set(
        definition.id,
        Object.freeze({ ...definition, ...(definition.static ? { static: Object.freeze({ ...definition.static }) } : {}) }),
      );
    }
  }
  static combine(...registries: CustomRendererRegistry[]): CustomRendererRegistry {
    return new CustomRendererRegistry(registries.flatMap((registry) => [...registry.#definitions.values()]));
  }
  get(id: string): CustomRenderer | undefined {
    return this.#definitions.get(id);
  }
}
