import * as vscode from "vscode";
import { folderPath, listedFrom, sameFileInVsCode } from "./workspace-documents.ts";

/**
 * The URI that names the file at the target: the same URI, or one whose names differ only in case where the file system
 * finds the file under the target's names and does not list them.
 */
export async function fileOf(target: vscode.Uri, uris: readonly vscode.Uri[]): Promise<vscode.Uri | undefined> {
  const exact = uris.find((uri) => uri.toString() === target.toString());
  if (exact) return exact;
  for (const uri of uris) {
    if (uri.scheme !== target.scheme || uri.authority !== target.authority || listedFrom(target.path, uri.path) === undefined) continue;
    if (await existsAs(target, uri)) continue;
    try {
      await vscode.workspace.fs.stat(target);
      return uri;
    } catch (error) {
      if (!(error instanceof vscode.FileSystemError && error.code === "FileNotFound")) throw error;
    }
  }
  return undefined;
}
/**
 * Whether a file is at the path with the letter cases of its names, from the first name that differs from the other
 * path, when the paths differ only in case. A file system that ignores case finds the file under any case, but lists its
 * names as they are. A path that differs in more is found by the file system, so that a file whose name differs only in
 * case is found where the file system ignores case.
 */
export async function existsAs(uri: vscode.Uri, other: vscode.Uri): Promise<boolean> {
  const names = uri.path.split("/");
  const from = listedFrom(uri.path, other.path);
  try {
    if (from === undefined) {
      await vscode.workspace.fs.stat(uri);
      return true;
    }
    for (let index = from; index < names.length; index++) {
      const entries = await vscode.workspace.fs.readDirectory(uri.with({ path: folderPath(uri.path, index) }));
      if (!entries.some(([name]) => name.normalize() === names[index]!.normalize())) return false;
    }
    return true;
  } catch (error) {
    if (error instanceof vscode.FileSystemError && error.code === "FileNotFound") return false;
    throw error;
  }
}
/**
 * Whether VS Code takes the URIs for one file. A rename that changes only the case of such a path keeps its editors at the
 * old path, with their documents.
 */
export function sameFile(uri: vscode.Uri, other: vscode.Uri): boolean {
  if (uri.toString() === other.toString()) return true;
  return uri.scheme === "file" && other.scheme === "file" && uri.authority === other.authority && sameFileInVsCode(uri.path, other.path);
}
