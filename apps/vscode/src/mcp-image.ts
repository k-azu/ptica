// MCPから受け取ったSVGは、静的で自己完結した画像だけを原本として保存する。
import { readInsertableImage } from "@ptica/canvas";
import type { ImageAsset } from "@ptica/extension-office/model";
import { type LayoutCommand, type LayoutNode, SVG_ELEMENTS, type SvgPreparer } from "@ptica/llm-tools";

// LLM向けの説明・事前検査と同じ一覧を使う。
const svgElements = new Set(SVG_ELEMENTS);

const styleFunctions = new Set(["rgb", "rgba", "hsl", "hsla", "rotate", "matrix", "scale", "translate", "skewx", "skewy"]);

function validateSvg(bytes: Uint8Array, doc: Document): void {
  const xml = new doc.defaultView!.DOMParser().parseFromString(new TextDecoder().decode(bytes), "image/svg+xml");
  if (xml.doctype || xml.createTreeWalker(xml, NodeFilter.SHOW_PROCESSING_INSTRUCTION).nextNode())
    throw new Error("SVG must omit DOCTYPE and processing instructions.");
  function validateStyle(value: string) {
    const rest = value.replace(/url\(\s*(["']?)#[\w.:-]+\1\s*\)/giu, "");
    const functions = Array.from(rest.matchAll(/([\w-]+)\(/gu), (match) => match[1]!.toLowerCase());
    if (/[\\@]|\/\*/u.test(rest) || functions.some((name) => !styleFunctions.has(name)))
      throw new Error("Use static SVG styles without external references.");
  }
  for (const el of xml.getElementsByTagName("*")) {
    if (el.namespaceURI !== "http://www.w3.org/2000/svg" || !svgElements.has(el.localName))
      throw new Error("Use static shapes and text in SVG.");
    if (el.localName === "style") validateStyle(el.textContent ?? "");
    for (const attr of el.attributes) {
      if (/^on/iu.test(attr.localName) || attr.localName === "base" || (attr.localName === "href" && !/^#[\w.:-]+$/u.test(attr.value)))
        throw new Error("SVG must omit event handlers and external references.");
      if (attr.localName !== "d" && attr.localName !== "id") validateStyle(attr.value);
    }
  }
}

export function prepareImage(file: File, doc: Document) {
  return readInsertableImage(file, doc, (bytes) => validateSvg(bytes, doc));
}

export function imageMetadata({ mimeType, pixelWidth, pixelHeight }: Pick<ImageAsset, "mimeType" | "pixelWidth" | "pixelHeight">) {
  return { mimeType, pixelWidth, pixelHeight };
}

export async function prepareLayoutImages(command: LayoutCommand, doc: Document) {
  const assets = new Map<string, ReturnType<SvgPreparer>>();
  const images: Record<string, number[]> = {};
  function register(image: ReturnType<typeof imageMetadata> & { bytes: Uint8Array }): ImageAsset {
    const id = `image-${crypto.randomUUID()}`;
    images[id] = Array.from(image.bytes);
    return { id, kind: "image", uri: `asset:${id}`, ...imageMetadata(image) };
  }
  async function visit(node: LayoutNode): Promise<void> {
    if ("children" in node) {
      for (const child of node.children) await visit(child);
    } else if (node.type === "svg") {
      const image = await prepareImage(new File([node.svg], "drawing.svg"), doc);
      if (!image.vector) throw new Error("Supply an SVG document.");
      assets.set(node.id, { raster: register(image), vector: register(image.vector) });
    }
  }
  if (command.type === "composeSlide") await visit(command.layout);
  if (command.type === "addContent") await visit(command.content);
  const prepareSvg: SvgPreparer = (_, id) => assets.get(id)!;
  return { images, prepareSvg };
}
