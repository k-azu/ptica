import { Editor as Engine, validateDeck as validate, validateOperations as validateOps } from "@ptica/core/app-api";
import { validation } from "./validation.ts";

// The core's API for extensions with the Office document types: the names below replace those of the basic elements.
// @ptica/extension-office/model offers the part that applications use.
export * from "@ptica/core/app-api";
export {
  CustomGeometry,
  Deck,
  Fill,
  ImageElement,
  MasterLayout,
  Operation,
  PresetGeometry,
  SettableElementProps,
  ShapeElement,
  Slide,
  SlideElement,
  SlideMaster,
  TableCell,
  TableElement,
  TemplateSet,
} from "./schema.ts";
export { deckJsonSchema, jsonSchemaOf, templateSetJsonSchema } from "./validation.ts";
export class Editor extends Engine {
  static override readonly validation = validation;
  override get drawingProfile(): "basic" | "office" {
    return "office";
  }
}
export const validateDeck = (input: unknown) => validate(input, validation);
export const validateOperations = (input: unknown) => validateOps(input, validation);

import {
  createTemplateSet as createSet,
  insertTemplateLayout as insertLayout,
  migrateDeck as migrate,
  validateTemplateSet as validateSet,
} from "@ptica/core/app-api";
import type { Deck, TemplateSet } from "./schema.ts";
export const migrateDeck = (input: unknown) => migrate(input, validateDeck);
export const createTemplateSet = (deck: Deck, name: string, layouts: TemplateSet["layouts"]) => createSet(deck, name, layouts, validation);
export const insertTemplateLayout = (deck: Deck, set: TemplateSet, slideId: string, id: string, index = deck.slides.length) =>
  insertLayout(deck, set, slideId, id, index, validation);
export const validateTemplateSet = (input: unknown) => validateSet(input, validation);
export * from "./custom-geometry.ts";
export { createFreeform, type FreeformNode } from "./freeform.ts";
export * from "./shape-adjustments.ts";
