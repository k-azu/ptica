// The render options of an SDK with the Office extension, for code in the pages of browser checks that calls the
// renderer functions with documents in the Office drawing form.
import { officeRenderExtension } from "../../packages/extension-office/src/renderer.ts";
import { createRenderSdk } from "../../packages/sdk/src/render.ts";

export const officeRenderOptions = createRenderSdk(officeRenderExtension).renderOptions;
