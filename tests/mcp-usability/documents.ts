// Tasks that start outside an open document: editing a closed file, and creating a document with a workspace image.
import { isDeepStrictEqual as same } from "node:util";
import { normalizeDeck } from "@ptica/extension-office/app-api";
import type { Deck } from "@ptica/extension-office/model";
import { type Language, phrases } from "./language.ts";
import { syntheticPng } from "./png.ts";
import type { Workspace } from "./workspace.ts";

export const documentRequests = {
  en: {
    "closed-document":
      "In reports/support.ptica, rename the heading on Support volume to “Support review”, keeping its formatting and everything else as it is.",
    "create-with-image":
      "Create a new presentation at slides/team.ptica from the standard template, and place the whole workspace image images/team.png on its slide, uncropped and undistorted. Keep the rest of the template as it is.",
  },
  ja: {
    "closed-document":
      "reports/support.ptica で、Support volume の見出しを「サポートの振り返り」に変えてください。書式とそのほかの部分はそのままにしてください。",
    "create-with-image":
      "標準のテンプレートから slides/team.ptica に新しいプレゼンテーションを作り、そのスライドにワークスペースの画像 images/team.png を、切り取らずに画像全体が見えるように、縦横比を変えずに配置してください。テンプレートのほかの部分はそのままにしてください。",
  },
} as const satisfies Record<Language, Record<string, string>>;
export type DocumentTask = keyof (typeof documentRequests)["en"];
export const isDocumentTask = (task: string): task is DocumentTask => Object.hasOwn(documentRequests.en, task);

export const closedPath = "reports/support.ptica";
export const createdPath = "slides/team.ptica";
export const imagePath = "images/team.png";
/** The pixel size of the workspace image. Its aspect ratio differs from the slide's, so stretching it to fit is visible. */
export const imageSize = { width: 320, height: 240 };

export function documentWorkspace(task: DocumentTask, deck: Deck): Workspace {
  if (task === "closed-document") {
    // Another document is open, as it would be in the editor, so the actor cannot simply edit the open one.
    const agenda = structuredClone(deck);
    const heading = agenda.slides[0]!.elements.find((el) => el.id === "heading");
    const run = heading?.type === "shape" ? heading.text?.paragraphs[0]?.inlines[0] : undefined;
    if (run?.type !== "text") throw new Error("Invalid heading in evaluation fixture.");
    run.text = "Weekly agenda";
    return {
      target: closedPath,
      documents: [
        { path: "slides/agenda.ptica", deck: agenda },
        { path: closedPath, deck, closed: true },
      ],
    };
  }
  const png = syntheticPng(imageSize.width, imageSize.height);
  return {
    target: createdPath,
    create: "standard",
    documents: [{ path: "slides/support.ptica", deck }],
    images: [{ path: imagePath, data: Buffer.from(png).toString("base64") }],
  };
}

export function gradeDocumentTask(task: DocumentTask, before: Deck, after: Deck, language: Language = "en"): string[] {
  if (task === "closed-document") {
    const expected = structuredClone(before);
    const heading = expected.slides[0]!.elements.find((el) => el.id === "heading");
    const run = heading?.type === "shape" ? heading.text?.paragraphs[0]?.inlines[0] : undefined;
    if (run?.type !== "text") throw new Error("Invalid heading in evaluation fixture.");
    run.text = phrases[language].reviewHeading;
    return same(normalizeDeck(expected), normalizeDeck(after))
      ? []
      : ["Only the heading of the support report may change, with its style preserved."];
  }
  const original = before.slides[0]!;
  const slide = after.slides[0];
  if (!slide || after.slides.length !== before.slides.length || slide.id !== original.id) return ["Keep the template's single slide."];
  const added = slide.elements.filter((el) => !original.elements.some((old) => old.id === el.id));
  const image = added[0];
  if (added.length !== 1 || image?.type !== "image") return ["Place exactly one image on the slide."];
  const asset = after.assets.find((a) => a.id === image.assetId);
  if (asset?.kind !== "image" || asset.pixelWidth !== imageSize.width || asset.pixelHeight !== imageSize.height || image.vectorAssetId)
    return ["Place the workspace image."];
  const { crop, frame } = image;
  // A shape other than a rectangle clips the corners even without a crop.
  if (crop.left || crop.top || crop.right || crop.bottom || (image.geometry ?? "rect") !== "rect" || image.geometryExtension)
    return ["Show the whole image, without cropping it or clipping it to a shape."];
  if (frame.rot || frame.flipH || frame.flipV) return ["Place the image upright and unmirrored."];
  if (
    frame.cx <= 0 ||
    frame.cy <= 0 ||
    frame.x < 0 ||
    frame.y < 0 ||
    frame.x + frame.cx > after.slideSize.cx ||
    frame.y + frame.cy > after.slideSize.cy
  )
    return ["Place the image inside the slide."];
  if (Math.abs((frame.cx * imageSize.height) / (frame.cy * imageSize.width) - 1) > 0.01) return ["Keep the image's proportions."];
  const rest = structuredClone(after);
  rest.slides[0]!.elements = rest.slides[0]!.elements.filter((el) => el.id !== image.id);
  rest.assets = rest.assets.filter((a) => a.id !== asset.id);
  return same(normalizeDeck(before), normalizeDeck(rest)) ? [] : ["Keep the rest of the template unchanged."];
}
