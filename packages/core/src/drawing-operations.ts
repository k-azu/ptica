import type { CustomGeometry, Deck, Fill, ShapeElement, Slide, SlideElement, TableElement } from "./drawing-view.ts";
import type * as S from "./operations.ts";

export * from "./operations.ts";
export type SettableElementProps = Omit<S.SettableElementProps, "geometry" | "fill" | "cells" | "children"> & {
  geometry?: ShapeElement["geometry"] | null;
  customGeometry?: CustomGeometry | null;
  fill?: Fill;
  cells?: TableElement["cells"];
  children?: SlideElement[];
};
type Patch<K extends S.OperationType, Props> = Omit<S.OperationOf<K>, "props"> & { props: Props };
type SetPage = S.OperationOf<"setSlideProps">["props"];
type SetDeck = S.OperationOf<"setDeckProps">["props"];
export type Operation =
  | Exclude<S.Operation, { type: "insertSlide" | "insertElement" | "setSlideProps" | "setDeckProps" | "setElementProps" }>
  | (Omit<S.OperationOf<"insertSlide">, "slide"> & { slide: Slide })
  | (Omit<S.OperationOf<"insertElement">, "element"> & { element: SlideElement })
  | Patch<"setSlideProps", Omit<SetPage, "background"> & { background?: Fill }>
  | Patch<
      "setDeckProps",
      Omit<SetDeck, "masters" | "masterLayouts"> & {
        masters?: NonNullable<Deck["masters"]> | null;
        masterLayouts?: NonNullable<Deck["masterLayouts"]> | null;
      }
    >
  | Patch<"setElementProps", SettableElementProps>;
export type OperationOf<K extends S.OperationType> = Extract<Operation, { type: K }>;
