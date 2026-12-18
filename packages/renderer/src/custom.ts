import type { CustomElement, Deck, JsonValue, Rect } from "@ptica/core/app-api";

export interface CustomRenderContext {
  document: Document;
  deck: Deck;
  /** 描画中のスライドに適用されるマスターのテーマ。 */
  theme?: Deck["theme"];
  /** 1EMUに対応するCSS px。 */
  scale: number;
  /** SVG等のIDを付けるときのビュー固有の接頭辞。 */
  viewId: string;
  interactive: boolean;
  reportError(error: unknown): void;
  reportWarning?(message: string): void;
}
export interface CustomRenderInstance {
  element: HTMLElement;
  update(element: CustomElement, context: CustomRenderContext): void;
  captureData?(): Promise<JsonValue>;
  dispose(): void;
}
export interface CustomRenderer {
  /** 名前付き本文の枠。要素の左上を原点とするEMU。本文の描画・入力は共通処理が担当する。 */
  textSlotRects?: (element: CustomElement) => Readonly<Record<string, Rect>>;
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
      element: CustomElement,
      context: CustomRenderContext & { pixelRatio: number },
    ): Promise<{ data: Uint8Array; pixelWidth: number; pixelHeight: number }>;
  };
  create(element: CustomElement, context: CustomRenderContext): CustomRenderInstance;
}
export class CustomRendererRegistry {
  readonly #definitions = new Map<string, CustomRenderer>();
  constructor(definitions: readonly CustomRenderer[]) {
    for (const definition of definitions) {
      if (this.#definitions.has(definition.id)) throw new Error(`Duplicate renderer: ${definition.id}`);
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
