// The functions that tests/visual/view-check.ts calls in the page. It bundles this module and assigns viewTest to
// window.viewTest. Naming each function keeps the unused-exports check able to see which ones the check uses.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  insertText,
} from "@ptica/extension-office/model";
import { createSlideView, type RenderOptions, refreshTextLayout, renderSlide } from "@ptica/renderer/adapter";
import { domFromTextPosition, measureTextLayout } from "@ptica/renderer/engine";
import { TextEditing } from "@ptica/text-editor";
import { officeRenderOptions } from "../fixtures/office-render-options.ts";

export const viewTest = {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  insertText,
  createSlideView: (options?: RenderOptions) => createSlideView(officeRenderOptions(options)),
  renderSlide: (...[deck, slide, options]: Parameters<typeof renderSlide>) => renderSlide(deck, slide, officeRenderOptions(options)),
  refreshTextLayout,
  domFromTextPosition,
  measureTextLayout,
  TextEditing,
};
