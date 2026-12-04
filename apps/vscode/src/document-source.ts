import { type DocumentData, loadDocument } from "@ptica/extension-office/document";
import { assetFile, decodeProject, projectImages } from "./project.ts";

/** ファイル選択とI/Oはホストで行い、元文書の隣のassetsだけを読み込む。 */
export async function loadDocumentSource(
  filename: string,
  bytes: Uint8Array,
  readAsset: (relativePath: string) => Promise<Uint8Array>,
): Promise<DocumentData> {
  const limit = 100 * 1024 * 1024;
  if (bytes.length > limit) throw new Error("Document files must be at most 100 MiB.");
  const name = filename.toLowerCase();
  if (name.endsWith(".ptica")) return loadDocument(bytes);
  if (!name.endsWith(".ptica.json")) throw new Error("Select a .ptica.json or .ptica file.");
  const text = new TextDecoder().decode(bytes);
  const deck = decodeProject(text),
    files = projectImages(text);
  const images: DocumentData["images"] = Object.create(null);
  let size = bytes.length;
  for (const asset of deck.assets) {
    const data = await readAsset(files[asset.id] ?? assetFile(asset.id));
    size += data.length;
    if (size > limit) throw new Error("The document including images must be at most 100 MiB.");
    if (!data.length) throw new Error(`Image data not found: ${asset.id}`);
    images[asset.id] = data;
  }
  return { deck, images };
}
