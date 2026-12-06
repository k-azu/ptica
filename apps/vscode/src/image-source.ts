import { open, realpath, stat } from "node:fs/promises";
import { isAbsolute, relative, resolve } from "node:path";
import { toolError } from "@ptica/host-tools";

/** パスだけでなく実体も検査し、外部リンクや特殊ファイルを読み込まない。 */
export async function readWorkspaceImage(root: string, path: string): Promise<Uint8Array> {
  if (path.includes("\0")) throw toolError("invalid-image", "Invalid image path.");
  const base = await realpath(root),
    file = await realpath(resolve(root, path)).catch((error: NodeJS.ErrnoException) => {
      if (error.code === "ENOENT") throw toolError("invalid-image", `Image file not found: ${path}`);
      throw error;
    });
  const rel = relative(base, file);
  if (rel === ".." || rel.startsWith("../") || rel.startsWith("..\\") || isAbsolute(rel))
    throw toolError("invalid-image", "Specify an image inside the workspace.");
  if (!(await stat(file)).isFile()) throw toolError("invalid-image", "Specify a regular image file.");
  const handle = await open(file, "r");
  try {
    const stat = await handle.stat();
    if (!stat.isFile() || stat.size <= 0 || stat.size > 20 * 1024 * 1024)
      throw toolError("invalid-image", "Specify a regular image file of at most 20 MiB.");
    const bytes = new Uint8Array(stat.size + 1);
    let size = 0;
    while (size < bytes.length) {
      const result = await handle.read(bytes, size, bytes.length - size, size);
      if (!result.bytesRead) break;
      size += result.bytesRead;
    }
    if (size !== stat.size) throw toolError("image-changed", "The image file changed while being read.");
    return bytes.slice(0, size);
  } finally {
    await handle.close();
  }
}
