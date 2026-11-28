import { NS, textOf, walk, type XmlNode } from "./xml.ts";

export interface Inventory {
  application: string;
  slides: number;
  shapes: number;
  pictures: number;
  groups: number;
  tables: number;
  cells: number;
  runs: number;
  characters: number;
  placeholders: number;
  inheritedFrames: number;
  masters: number;
  layouts: number;
  xmlBytes: number;
  slideTexts: { part: string; texts: string[] }[];
}

export function newInventory(): Inventory {
  return {
    application: "",
    slides: 0,
    shapes: 0,
    pictures: 0,
    groups: 0,
    tables: 0,
    cells: 0,
    runs: 0,
    characters: 0,
    placeholders: 0,
    inheritedFrames: 0,
    masters: 0,
    layouts: 0,
    xmlBytes: 0,
    slideTexts: [],
  };
}

export function inspect(root: XmlNode, name: string, inventory: Inventory): void {
  if (root.namespace === NS.properties) {
    inventory.application =
      [...walk(root)].find((node) => node.name === "Application" && node.namespace === NS.properties)?.children.join("") ?? "";
  }
  if (root.namespace === NS.presentation && root.name === "sldMaster") inventory.masters++;
  if (root.namespace === NS.presentation && root.name === "sldLayout") inventory.layouts++;
  if (root.namespace === NS.presentation && root.name === "sld") {
    inventory.slides++;
    const texts: string[] = [];
    for (const node of walk(root)) {
      if (node.namespace === NS.presentation) {
        if (node.name === "sp") {
          inventory.shapes++;
          const children = [...walk(node)];
          if (
            children.some((child) => child.namespace === NS.presentation && child.name === "ph") &&
            !children.some((child) => child.namespace === NS.drawing && child.name === "xfrm")
          )
            inventory.inheritedFrames++;
        }
        if (node.name === "pic") inventory.pictures++;
        if (node.name === "grpSp") inventory.groups++;
        if (node.name === "ph") inventory.placeholders++;
      }
      if (node.namespace === NS.drawing) {
        if (node.name === "tbl") inventory.tables++;
        if (node.name === "tc") inventory.cells++;
        if (node.name === "r") inventory.runs++;
        if (node.name === "t") {
          const text = textOf(node);
          texts.push(text);
          inventory.characters += [...text].length;
        }
      }
    }
    inventory.slideTexts.push({ part: name, texts });
  }
}
