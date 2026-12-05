import { mkdir, open, realpath } from "node:fs/promises";
import { dirname, isAbsolute, relative, resolve } from "node:path";
import { saveDocument } from "@ptica/extension-office/document";
import { addSlide, createDeck, createEmptyDeck, Editor } from "@ptica/extension-office/model";
import { toolError } from "./tool-error.ts";

/**
 * The folder of the first names of a URI path, such as `/c:/Users`. A root keeps its slash, and so does a drive, since
 * `c:` without it is the current folder on that drive.
 */
export function folderPath(path: string, count: number): string {
  const folder = path.split("/").slice(0, count).join("/");
  if (!folder) return "/";
  return /^\/[a-zA-Z]:$/.test(folder) ? `${folder}/` : folder;
}

/**
 * The index of the first name of a path that is checked against the names its folder lists, or undefined when the file
 * system decides whether the file is there. Only a path that differs from the other one in the case of its letters
 * alone finds the file of the other one on a file system that ignores case. A drive is not listed, and the URIs of one
 * file can name it in either case, so the names after it are compared.
 */
export function listedFrom(path: string, other: string): number | undefined {
  if (path.toLowerCase() !== other.toLowerCase()) return undefined;
  const names = path.split("/");
  const others = other.split("/");
  const same = (index: number) => names[index] === others[index] || (index === 1 && /^[a-zA-Z]:$/.test(names[1]!));
  let index = 0;
  while (index < names.length && same(index)) index++;
  return index < 1 || index === names.length ? undefined : index;
}

/**
 * Whether VS Code takes two paths of files for one file. It ignores the case of the paths on Windows and macOS, also on
 * a file system that does not, and takes them as they are on Linux, also on one that ignores case.
 */
export function sameFileInVsCode(path: string, other: string, platform: NodeJS.Platform = process.platform): boolean {
  return path === other || (platform !== "linux" && path.toLowerCase() === other.toLowerCase());
}

/** ワークスペース外と、外部を指すシンボリックリンクは作成・読込の対象にしない。 */
export async function documentPath(root: string, path: string): Promise<string> {
  if (!path.trim() || !/\.ptica(?:\.json)?$/i.test(path) || path.includes("\0"))
    throw toolError("invalid-input", "Specify a document path ending in .ptica or .ptica.json.");
  const target = resolve(root, path);
  const inside = (base: string, file: string) => {
    const rel = relative(base, file);
    return rel !== ".." && !rel.startsWith("../") && !rel.startsWith("..\\") && !isAbsolute(rel);
  };
  if (!inside(resolve(root), target)) throw toolError("invalid-input", "Specify a document within the workspace.");
  let ancestor = target;
  while (true) {
    try {
      if (!inside(await realpath(root), await realpath(ancestor)))
        throw toolError("invalid-input", "Links outside the workspace are unsupported.");
      break;
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
      const parent = dirname(ancestor);
      if (parent === ancestor) throw error;
      ancestor = parent;
    }
  }
  return target;
}

/** standardは標準マスター・6レイアウトと白紙の1枚、emptyはテーマだけでマスター・レイアウト・スライドを持たない。 */
export type DocumentTemplate = "standard" | "empty";

/** Create a .ptica document. Existing .ptica.json documents open and save, but new documents are .ptica files only. */
export async function createProjectDocument(root: string, path: string, template: DocumentTemplate = "standard"): Promise<string> {
  if (!path.toLowerCase().endsWith(".ptica"))
    throw toolError(
      "invalid-input",
      "Specify a new document path ending in .ptica. Existing .ptica.json documents can be opened but not created.",
    );
  const target = await documentPath(root, path);
  await mkdir(dirname(target), { recursive: true });
  let deck = createEmptyDeck();
  if (template === "standard") {
    const editor = new Editor(createDeck());
    editor.transact({ operations: addSlide(editor.deck, "slide-1") });
    deck = editor.deck;
  }
  // 存在確認と書込を分離すると、同時作成で既存文書を上書きしてしまう。
  const file = await open(target, "wx").catch((error: NodeJS.ErrnoException) => {
    if (error.code === "EEXIST")
      throw toolError("document-exists", "A document exists at this path. Use another path or call open_document.");
    throw error;
  });
  try {
    await file.writeFile(saveDocument(deck, {}));
  } finally {
    await file.close();
  }
  return target;
}
