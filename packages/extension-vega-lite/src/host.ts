import { createVegaLiteExtensions, VEGA_LITE_ID } from "./index.ts";
import { createVegaLiteRenderers } from "./renderer.ts";
export const vegaLiteExtension = { id: VEGA_LITE_ID, model: createVegaLiteExtensions(), renderers: createVegaLiteRenderers() };
