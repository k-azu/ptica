// データラベル・軸・凡例・画像の塗り・切り抜き・SVG・フッターをWindows PowerPoint desktopと比べる。
//
// Windows版PowerPointのある環境で pnpm visual powerpoint tools/visual/authoring-deck.ts out/visual-desktop/authoring
import { authoringDeck, authoringImages } from "../../packages/ooxml/examples/authoring-deck.ts";

export const deck = authoringDeck();
export const images = authoringImages;
