import { importPptx } from "../../packages/extension-office/src/pptx.ts";
import { groupTextCase } from "./group-text-case.ts";

export const { deck, images } = importPptx(groupTextCase());
export const requiredFonts = ["Meiryo"];
export const caseIds = ["等倍", "半分", "2倍", "横2倍・縦等倍", "入れ子2倍×半分", "保存済み文字縮小75%"];
