// What a PPTX could not reproduce, as a list whose items lead to their slides.
import type { Deck, Diagnostic, SlideElement } from "@ptica/core/app-api";
import { elementTitle, type NameOf } from "./element-names.ts";
import { iconButton } from "./icon-controls.ts";

/** A PPTX that was made: the document as it was then, and what the file does not reproduce, by its position in it. */
export interface PptxExport {
  deck: Deck;
  diagnostics: readonly Diagnostic[];
}

/** What an export made: a PPTX, or a file of another format, by the name that the person reads. */
export type ExportedFile = PptxExport | { format: string };

/** One thing that the file does not reproduce. */
export interface ExportLoss {
  /** Where it is, such as スライド 3 with the name of the element. */
  place: string;
  text: string;
  /** Where to go. Things of a master or of the whole document have no slide. */
  slideId?: string;
  elementId?: string;
}

/** The texts of the codes. An extension can add codes of its own, which show their message. */
const LOSSES: Record<string, string> = {
  "autofit-not-computed": "文字の縮小率を測れなかったため、PowerPoint では文字の大きさが変わることがあります",
  "chart-layout-not-exported": "グラフのラベル、軸、バブルの見え方は、PowerPoint では変わることがあります",
  "custom-connection-detached": "変換でつなぐ先がなくなったため、コネクタの接続を外しました",
  "custom-data-not-exported": "見た目だけを書き出しました。PPTX から元のデータには戻せません",
  "custom-element-unsupported": "描けなかったため、「未対応」の枠になりました",
  "custom-rasterized": "画像として書き出しました。PowerPoint では中身を編集できません",
  "default-layout-not-exported": "新しいスライドの既定のレイアウトは入りません",
  "extension-version": "内容の版が合わない拡張のものです",
  "group-binding-not-exported": "ふつうの図形のグループとして書き出しました",
  "invalid-attachment": "合わせる相手の画像がないため、合わせずに書き出しました",
  "layout-not-exported": "自動の配置は入りません。今の位置と大きさで書き出しました",
  "line-with-text": "線には文字を出せません",
  "link-target-missing": "削除されたスライドへのリンクは入りません",
  "metadata-not-exported": "アプリが付けた情報は入りません",
  "missing-extension": "この種類を扱う拡張がありません",
  "missing-group-extension": "このグループを扱う拡張がありません",
  "multiple-titles": "タイトルが2つ以上あります",
  "numbering-restart-not-exported": "PowerPoint では、番号が 1 つ前の番号から続きます",
  "property-extension-not-exported": "PowerPoint にない書式を、近い書式に置き換えました",
  "role-not-exported": "入力枠ではなく、ふつうの図形として書き出しました",
};

function textOf(diagnostic: Diagnostic): string {
  const { code, message } = diagnostic;
  const font = (diagnostic as { font?: unknown }).font;
  if (typeof font === "string" && code.startsWith("font-")) return `フォント「${font}」がない環境では、別のフォントで表示されます`;
  return (Object.hasOwn(LOSSES, code) ? LOSSES[code] : undefined) ?? message;
}

/** The elements from the one on the slide down to the one that the position is in. */
function elementsAt(elements: readonly SlideElement[], path: Diagnostic["path"]): SlideElement[] {
  const found: SlideElement[] = [];
  let list: readonly SlideElement[] | undefined = elements;
  for (let at = 0; list; at += 2) {
    const element: SlideElement | undefined = list[path[at] as number];
    if (!element) break;
    found.push(element);
    list = element.type === "group" && path[at + 1] === "children" ? element.children : undefined;
  }
  return found;
}

function lossOf(deck: Deck, diagnostic: Diagnostic, nameOf: NameOf): ExportLoss {
  const [part, index, inside, ...rest] = diagnostic.path;
  const text = textOf(diagnostic);
  const surface = part === "slides" || part === "masters" || part === "masterLayouts" ? deck[part]?.[index as number] : undefined;
  if (!surface) return { place: "文書", text };
  const elements = inside === "elements" ? elementsAt(surface.elements, rest) : [];
  const where = part === "slides" ? `スライド ${Number(index) + 1}` : part === "masters" ? "マスター" : "レイアウト";
  const element = elements.at(-1);
  return {
    place: element ? `${where}　${elementTitle(nameOf(element), element)}` : where,
    text,
    ...(part === "slides" && { slideId: surface.id, ...(elements[0] && { elementId: elements[0].id }) }),
  };
}

/** What the file does not reproduce. Several positions in one element that say the same make one item. */
export function exportLosses({ deck, diagnostics }: PptxExport, nameOf: NameOf): ExportLoss[] {
  const losses = new Map<string, ExportLoss>();
  for (const diagnostic of diagnostics) {
    const loss = lossOf(deck, diagnostic, nameOf);
    const key = JSON.stringify([loss.slideId ?? loss.place, loss.elementId, loss.place, loss.text]);
    if (!losses.has(key)) losses.set(key, loss);
  }
  return [...losses.values()];
}

/** The list over the canvas. It stays open while the person goes from one item to the next. */
export class ExportReport {
  readonly element: HTMLElement;
  readonly #closed: () => void;

  constructor(doc: Document, losses: readonly ExportLoss[], { go, closed }: { go(loss: ExportLoss): void; closed(): void }) {
    this.#closed = closed;
    this.element = doc.createElement("section");
    this.element.className = "pg-export-report";
    const heading = doc.createElement("h3");
    heading.className = "pg-export-report-title";
    heading.id = `pg-export-report-${crypto.randomUUID()}`;
    heading.textContent = `再現できなかったもの　${losses.length} 件`;
    this.element.setAttribute("aria-labelledby", heading.id);
    const close = iconButton(doc, "閉じる", "close", () => this.close());
    close.classList.add("pg-icon-button");
    const header = doc.createElement("header");
    header.append(heading, close);
    const list = doc.createElement("ul");
    for (const loss of losses) {
      const item = doc.createElement("li");
      let row: HTMLElement;
      if (loss.slideId) {
        const button = doc.createElement("button");
        button.type = "button";
        button.addEventListener("click", () => go(loss));
        row = button;
      } else row = doc.createElement("div");
      row.className = "pg-export-loss";
      const place = doc.createElement("strong");
      place.textContent = loss.place;
      const text = doc.createElement("span");
      text.textContent = loss.text;
      row.append(place, text);
      item.append(row);
      list.append(item);
    }
    this.element.append(header, list);
    this.element.addEventListener("keydown", (event) => {
      if (event.key !== "Escape" || event.isComposing) return;
      event.preventDefault();
      event.stopPropagation();
      this.close();
    });
  }

  focus(): void {
    // The close button, which comes before the items, when none of them leads to a slide.
    (this.element.querySelector<HTMLElement>("button.pg-export-loss") ?? this.element.querySelector("button"))?.focus({
      preventScroll: true,
    });
  }

  close(): void {
    if (!this.element.isConnected) return;
    this.element.remove();
    this.#closed();
  }
}
