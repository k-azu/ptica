declare module "cupptx:deck" {
  import type { Deck } from "@ptica/extension-office/model";

  export const deck: Deck;
  export const images: Record<string, Uint8Array> | undefined;
}
