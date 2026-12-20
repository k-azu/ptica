// The render options of an SDK with the Office extension, for code in the pages of browser checks that calls the
// renderer functions with documents in the Office drawing form.
import { officeRenderExtension } from "@ptica/extension-office/renderer";
import { createRenderSdk } from "@ptica/sdk/render";

export const officeRenderOptions = createRenderSdk(officeRenderExtension).renderOptions;
