// What a person does to whole masters and layouts. The buttons, the keys and the menus of their list share it.
import type { SlideCanvas } from "@ptica/canvas";
import {
  addStandardMaster,
  createMasterLayout,
  createSlide,
  type Deck,
  deleteMasterLayout,
  deleteSlideMaster,
  duplicateMasterLayout,
  findSurface,
  isSlide,
  type MasterLayout,
  masterPlaceholder,
  moveMasterLayout,
  type Operation,
  type SlideMaster,
  setDefaultMasterLayout,
  upsertMasterLayout,
  upsertSlideMaster,
} from "@ptica/core/app-api";

export type Design = MasterLayout | SlideMaster;

export const isLayout = (design: Design): design is MasterLayout => "masterId" in design;

/** The longest name that a document takes. */
const LONGEST = 120;

/** The commands for masters and layouts, each one step of the history. A new one shows at once. */
export class DesignCommands {
  readonly #canvas: SlideCanvas;
  readonly #takesEdits: (label: string) => boolean;

  /** takesEdits tells the person when the document cannot change now. */
  constructor(canvas: SlideCanvas, takesEdits: (label: string) => boolean) {
    this.#canvas = canvas;
    this.#takesEdits = takesEdits;
  }

  /** The master or the layout that shows. */
  get shown(): Design | undefined {
    const { design, slideId } = this.#canvas.state;
    return design && slideId !== null ? this.find(slideId) : undefined;
  }

  find(id: string): Design | undefined {
    const found = findSurface(this.#canvas.editor.deck, id);
    return found && !isSlide(found) ? found : undefined;
  }

  addMaster(): void {
    const id = `master-${crypto.randomUUID()}`;
    this.#add("マスターの追加", id, (deck) =>
      upsertSlideMaster(deck, {
        id,
        name: "新しいマスター",
        theme: deck.theme,
        background: createSlide("blank").background,
        elements: [masterPlaceholder(`title-${crypto.randomUUID()}`, "title"), masterPlaceholder(`body-${crypto.randomUUID()}`, "body")],
      }),
    );
  }

  addStandardMaster(): void {
    const id = `master-${crypto.randomUUID()}`;
    this.#add("標準マスターの追加", id, (deck) => addStandardMaster(deck, id));
  }

  /** Adds a layout to a master, or else to the one that shows. */
  addLayout(masterId = this.#shownMaster): void {
    if (masterId === undefined) return;
    const id = `layout-${crypto.randomUUID()}`;
    this.#add("レイアウトの追加", id, (deck) => createMasterLayout(deck, masterId, id, "新しいレイアウト"));
  }

  duplicate(layoutId: string): void {
    const id = `layout-${crypto.randomUUID()}`;
    const suffix = "のコピー";
    this.#add("レイアウトの複製", id, (deck) => {
      const name = this.find(layoutId)?.name ?? "";
      return duplicateMasterLayout(deck, layoutId, id, `${name.slice(0, LONGEST - suffix.length)}${suffix}`);
    });
  }

  move(layoutId: string, by: -1 | 1): void {
    this.#edit("レイアウトの移動", (deck) => moveMasterLayout(deck, layoutId, by));
  }

  canMove(layoutId: string, by: -1 | 1): boolean {
    return moveMasterLayout(this.#canvas.editor.deck, layoutId, by).length > 0;
  }

  /** Whether the document took the name. One that is gone takes none, and its field goes with it. */
  rename(id: string, name: string): boolean {
    const design = this.find(id);
    if (!design) return true;
    const { deck } = this.#canvas.editor;
    const next = { ...design, name };
    return isLayout(next)
      ? this.#canvas.execute(upsertMasterLayout(deck, next), "レイアウト名の変更")
      : this.#canvas.execute(upsertSlideMaster(deck, next), "マスター名の変更");
  }

  /** New slides get this layout. */
  makeDefault(layoutId: string): void {
    this.#edit("既定のレイアウトの変更", (deck) => setDefaultMasterLayout(deck, layoutId));
  }

  /** Deletes a layout, or a master with its layouts. */
  delete(id: string): void {
    const design = this.find(id);
    if (!design) return;
    if (isLayout(design)) this.#edit("レイアウトの削除", (deck) => deleteMasterLayout(deck, id));
    else this.#edit("マスターの削除", (deck) => deleteSlideMaster(deck, id));
  }

  /** Why a layout, or a master with its layouts, cannot be deleted. */
  reasonToKeep(id: string): string | undefined {
    const { deck } = this.#canvas.editor;
    const design = this.find(id);
    if (!design) return undefined;
    const layouts = isLayout(design) ? [design] : (deck.masterLayouts ?? []).filter(({ masterId }) => masterId === id);
    const slides = deck.slides.filter(({ masterLayoutId }) => layouts.some((layout) => layout.id === masterLayoutId)).length;
    if (slides) return `スライド${slides}枚が使っています。ほかの${isLayout(design) ? "" : "マスターの"}レイアウトに変えると消せます`;
    if (!layouts.some((layout) => layout.id === deck.defaultMasterLayoutId)) return undefined;
    return isLayout(design)
      ? "既定のレイアウトです。ほかのレイアウトを既定にすると消せます"
      : "既定のレイアウトがあります。ほかのマスターのレイアウトを既定にすると消せます";
  }

  get #shownMaster(): string | undefined {
    const { shown } = this;
    return shown && isLayout(shown) ? shown.masterId : shown?.id;
  }

  #add(label: string, id: string, run: (deck: Deck) => Operation[]): void {
    this.#edit(label, run);
    if (this.find(id)) this.#canvas.openDesign(id);
  }

  #edit(label: string, run: (deck: Deck) => Operation[]): void {
    if (this.#takesEdits(label)) this.#canvas.editStructure(() => run(this.#canvas.editor.deck), { label });
  }
}
