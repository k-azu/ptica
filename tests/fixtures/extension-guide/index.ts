// The progress bar extension of docs/extensions.md. tests/extension-guide.integration.test.ts checks that the guide quotes
// this file and runs it.
import { createFrame, createGroup, createParagraph, createShape, createTextBody, createTextBox, createTextRun, points } from "@ptica/core";
import { defineCommand, defineCustomElement, ExtensionRegistry, findCustomElement, OperationError } from "@ptica/core/app-api";
import type { SlideExtension } from "@ptica/sdk";
import Type, { type Static } from "typebox";

export const PROGRESS_ID = "acme:progress";

export const ProgressData = Type.Object(
  {
    label: Type.String({ maxLength: 64 }),
    percent: Type.Number({ minimum: 0, maximum: 100 }),
    color: Type.String({ pattern: "^[0-9A-F]{6}$" }),
  },
  { additionalProperties: false },
);
export type ProgressData = Static<typeof ProgressData>;

export const progressElement = defineCustomElement({
  id: PROGRESS_ID,
  version: 1,
  schema: ProgressData,
  create: {
    description: "Progress bar with { label, percent, color }. percent is 0 to 100. color is six uppercase hexadecimal digits.",
    schema: ProgressData,
    aspectRatio: 4,
    defaultWidth: points(320),
    build: (input) => ({ data: input, name: input.label }),
  },
  mapText: (data, map) => ({ ...data, label: map(data.label) }),
  toNative(element, { allocateId }) {
    const { frame, data } = element;
    const fill = (value: string) => ({ fill: { kind: "solid" as const, color: { kind: "rgb" as const, value } } });
    const track = createShape(allocateId(`${element.id}.track`), "rect", createFrame(frame.x, frame.y, frame.cx, frame.cy), fill("E5E7EB"));
    const width = Math.round((frame.cx * data.percent) / 100);
    const bar = createShape(allocateId(`${element.id}.bar`), "rect", createFrame(frame.x, frame.y, width, frame.cy), fill(data.color));
    const text = createTextBox(
      allocateId(`${element.id}.label`),
      createFrame(frame.x, frame.y, frame.cx, frame.cy),
      createTextBody([createParagraph([createTextRun(`${data.label} ${data.percent}%`, { size: 1400 })])], { anchor: "middle" }),
    );
    const group = createGroup(element.id, width > 0 ? [track, bar, text] : [track, text]);
    group.frame = { ...frame };
    group.name = element.name;
    return [group];
  },
});

const updateProgress = defineCommand({
  name: "acme.progress.update",
  description: "Change the label, percent, or color of a progress bar.",
  schema: Type.Object({ elementId: Type.String(), data: ProgressData }, { additionalProperties: false }),
  execute(deck, { elementId, data }) {
    if (!findCustomElement(deck, elementId, progressElement)) throw new OperationError("not-found", `Progress bar not found: ${elementId}`);
    return [{ type: "setCustomData", elementId, dataVersion: 1, data }];
  },
});

/** The progress bar extension for createSlideSdk. It needs no DOM. */
export const progressExtension = {
  id: PROGRESS_ID,
  model: new ExtensionRegistry({ elements: [progressElement], commands: [updateProgress] }),
} satisfies SlideExtension;
