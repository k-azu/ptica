import type { SlideElement } from "@ptica/core/engine";
import type { ApplyEdit } from "./property-edit.ts";
import type { PropertyFields } from "./property-fields.ts";

/** What stands for an element where nobody can see it: for screen readers, PowerPoint and LLMs. */
export function descriptionField(fields: PropertyFields, { id, description }: SlideElement, apply: ApplyEdit): void {
  const field = fields.textarea("description", "代替テキスト", description, { rows: 3, caption: "" });
  field.maxLength = 4096;
  field.placeholder = "画像を見られない人に伝える文";
  fields.onChange(() =>
    apply(() => [{ type: "setElementProps", elementId: id, props: { description: fields.value("description") } }], "代替テキストの変更"),
  );
}
