// What the extensions tell of an element.
import type { CustomElement, SlideElement } from "@ptica/core/app-api";
import { isLineGeometry } from "@ptica/core/engine";
import type { NameOf } from "./element-names.ts";
import type { EditorUiExtension } from "./extensions.ts";

/** An extension that fails must not take the rest of the editor with it. */
export function safely<T>(run: () => T, fallback: T): T {
  try {
    return run();
  } catch (error) {
    console.error("Extension UI failed:", error);
    return fallback;
  }
}

/** The extension that edits a custom element. Another version of its data has none. */
export const extensionOf = (
  extensions: readonly EditorUiExtension[],
  { extension: id, dataVersion }: CustomElement,
): EditorUiExtension | undefined => extensions.find((extension) => extension.id === id && extension.customElement?.version === dataVersion);

/** The extensions that an element can be of. One with a custom element of its own reads the data of that element. */
export function extensionsOf(extensions: readonly EditorUiExtension[], element: SlideElement): readonly EditorUiExtension[] {
  if (element.type !== "custom") return extensions.filter(({ customElement }) => !customElement);
  const extension = extensionOf(extensions, element);
  return extension ? [extension] : [];
}

interface ElementWords {
  readonly nameOf: NameOf;
  /** What an element shows, where an extension knows it. */
  readonly contentOf: (element: SlideElement) => string | undefined;
}

/**
 * The words for the elements that show. They do not depend on what is selected or edited, since the canvas keeps them for as
 * long as an element stays as it is. `design` tells whether a layout or a master shows, which has elements of its own.
 */
export function elementWords(extensions: readonly EditorUiExtension[], design: () => boolean): ElementWords {
  return {
    nameOf: (element) => {
      if (element.placeholder && design()) return "入力枠";
      for (const extension of extensions) {
        const label = safely(() => extension.elementLabel?.(element), undefined);
        if (label) return label;
      }
      switch (element.type) {
        case "shape":
          return isLineGeometry(element.geometry) ? "線" : element.textBox ? "テキスト" : "図形";
        case "image":
          return "画像";
        case "table":
          return "表";
        case "group":
          return "グループ";
        case "custom":
          return extensionOf(extensions, element)?.label ?? "独自要素";
      }
    },
    contentOf: (element) => {
      for (const extension of extensionsOf(extensions, element)) {
        const content = safely(() => extension.elementContent?.(element), undefined);
        if (content) return content;
      }
      return undefined;
    },
  };
}
