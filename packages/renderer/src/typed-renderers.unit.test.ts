import { type CustomElement, createFrame, type Deck, type JsonValue } from "@ptica/core/app-api";
import { type CustomRenderer, CustomRendererRegistry, type CustomRenderInstance } from "@ptica/renderer";
import { expect, expectTypeOf, it } from "vitest";

// The type checks of this file run with `pnpm typecheck`. Each callback also asserts the inferred type of a key that the
// data has, so that an `@ts-expect-error` cannot pass because the inference fell back to an untyped value.

type Kpi = { title: string; value: number };

const kpiRenderer: CustomRenderer<Kpi> = {
  id: "test:kpi",
  version: 1,
  textSlotRects(element) {
    expectTypeOf(element.data.value).toEqualTypeOf<number>();
    // @ts-expect-error `unit` is not a key of the data.
    void element.data.unit;
    return { title: { x: 0, y: 0, cx: element.data.value, cy: element.frame.cy } };
  },
  static: {
    revision: "1",
    render(element, context) {
      expectTypeOf(element.data.title).toEqualTypeOf<string>();
      expectTypeOf(context.theme).toEqualTypeOf<Deck["theme"]>();
      throw new Error("Not drawn in this test.");
    },
  },
  create(element, context) {
    expectTypeOf(element.data.title).toEqualTypeOf<string>();
    expectTypeOf(context.theme).toEqualTypeOf<Deck["theme"]>();
    return {
      element: undefined as unknown as HTMLElement,
      update(next) {
        expectTypeOf(next.data.value).toEqualTypeOf<number>();
        // @ts-expect-error `unit` is not a key of the data.
        void next.data.unit;
      },
      captureData: async () => ({ title: "KPI", value: 1 }),
      dispose() {},
    };
  },
};

// @ts-expect-error The captured data must have the type of the element's data.
const capture: NonNullable<CustomRenderInstance<Kpi>["captureData"]> = async () => ({ title: "KPI" });
void capture;

const untypedRenderer: CustomRenderer = {
  id: "test:untyped",
  version: 1,
  create(element) {
    expectTypeOf(element.data).toEqualTypeOf<JsonValue>();
    throw new Error("Not drawn in this test.");
  },
};

it("registers a renderer with typed data next to an untyped one", () => {
  const registry = new CustomRendererRegistry([kpiRenderer, untypedRenderer]);
  const element: CustomElement<Kpi> = {
    type: "custom",
    id: "kpi",
    name: "KPI",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000, 2000),
    extension: "test:kpi",
    dataVersion: 1,
    data: { title: "Sales", value: 300 },
    references: { assets: {}, elements: {} },
  };
  expect(registry.get("test:kpi")?.textSlotRects?.(element)).toEqual({ title: { x: 0, y: 0, cx: 300, cy: 2000 } });
  expect(registry.get("test:untyped")?.id).toBe("test:untyped");
});
