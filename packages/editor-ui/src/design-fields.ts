// The fields that only a master or a layout has: its own settings, and the kind and the prompt of its placeholders.
import type { SlideCanvas } from "@ptica/canvas";
import {
  type PlaceholderKind,
  placeholderPrompt,
  type ShapeElement,
  setPlaceholderKind,
  setPlaceholderPrompt,
  upsertMasterLayout,
} from "@ptica/core/app-api";
import { type Design, type DesignCommands, isLayout } from "./design-commands.ts";
import type { ApplyEdit } from "./property-edit.ts";
import { PropertyFields } from "./property-fields.ts";

export const PLACEHOLDER_KINDS = {
  title: "タイトル",
  body: "本文",
  picture: "画像",
  slideNumber: "番号",
  footer: "フッター",
  date: "日付",
} as const satisfies Record<PlaceholderKind, string>;

/** A layout has any number of these. A master gives each kind its format, so it has one of each. */
const SEVERAL: ReadonlySet<PlaceholderKind> = new Set(["body", "picture"]);
/** The document fills these in, so they ask for nothing. */
const FILLED_IN: ReadonlySet<PlaceholderKind> = new Set(["slideNumber", "footer", "date"]);
/** The levels of a list. */
const LEVELS = 9;

interface KindChoice {
  readonly kind: PlaceholderKind;
  readonly label: string;
  /** Why there cannot be another one. */
  readonly reason?: string;
}

/** The kinds for a new placeholder, or for one that is there already. */
export function kindChoices(design: Design, elementId?: string): KindChoice[] {
  const layout = isLayout(design);
  const taken = new Set(design.elements.flatMap(({ id, placeholder }) => (placeholder && id !== elementId ? [placeholder.kind] : [])));
  return (Object.entries(PLACEHOLDER_KINDS) as [PlaceholderKind, string][]).map(([kind, label]) => {
    if (!layout && kind === "picture") return { kind, label, reason: "画像の入力枠は、レイアウトに足せます" };
    if (!taken.has(kind) || (layout && SEVERAL.has(kind))) return { kind, label };
    return { kind, label, reason: `この${layout ? "レイアウト" : "マスター"}にはもうあります` };
  });
}

export function designFields(parent: HTMLElement, design: Design, commands: DesignCommands, edit: ApplyEdit): void {
  const kind = isLayout(design) ? "レイアウト" : "マスター";
  const fields = new PropertyFields(parent);
  const name = fields.input("name", `${kind}名`, design.name, "text", { caption: "名前" });
  name.maxLength = 120;
  if (isLayout(design)) fields.check("hideMasterGraphics", "マスターの図形を隠す", !!design.hideMasterGraphics);
  fields.onChange(({ target }) => {
    if (target === name) {
      if (name.value.trim()) commands.rename(design.id, name.value.trim());
      return;
    }
    const hide = fields.checked("hideMasterGraphics");
    edit((deck) => {
      const own = deck.masterLayouts?.find(({ id }) => id === design.id);
      if (!own) return [];
      const { hideMasterGraphics: _, ...rest } = own;
      return upsertMasterLayout(deck, hide ? { ...rest, hideMasterGraphics: true } : rest);
    }, "マスターの図形の表示");
  });
}

/** `redraw` shows the fields of another level. */
export function placeholderFields(
  parent: HTMLElement,
  element: ShapeElement,
  { design, canvas, edit, redraw }: { design: Design; canvas: SlideCanvas; edit: ApplyEdit; redraw(): void },
): void {
  const { id, placeholder } = element;
  const { kind } = placeholder!;
  const fields = new PropertyFields(parent);
  const kinds = kindChoices(design, id).filter((choice) => choice.reason === undefined || choice.kind === kind);
  const chosen = fields.select(
    "kind",
    "入力枠の種類",
    kinds.map((choice) => [choice.kind, choice.label] as const),
    kind,
    { caption: "種類" },
  );
  let level = 0;
  if (kind === "body") {
    level = canvas.text.designLevel(id);
    const levels = Array.from({ length: LEVELS }, (_, i) => [String(i), `${i + 1}段目`] as const);
    const select = fields.select("level", "書式と案内の文を編集する段", levels, String(level), { caption: "段", rebuildOnChange: false });
    select.addEventListener("change", () => {
      canvas.text.setDesignLevel(id, Number(select.value));
      select.blur();
      redraw();
    });
  }
  const prompt = FILLED_IN.has(kind)
    ? undefined
    : fields.textarea("prompt", "案内の文", placeholderPrompt(element, level), { rows: 2, wide: false });
  if (prompt) prompt.placeholder = "空のときは、種類に合う文を出す";
  fields.onChange(({ target }) => {
    if (target === chosen) edit((deck) => setPlaceholderKind(deck, id, chosen.value as PlaceholderKind), "入力枠の種類の変更");
    else if (target === prompt) edit((deck) => setPlaceholderPrompt(deck, id, prompt!.value, level), "案内の文の変更");
  });
}
