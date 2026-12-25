import * as vscode from "vscode";
import { type DocumentData, decodeArchive } from "./slide-document.ts";

/** The part of the API of VS Code's Git extension that this needs. */
interface GitApi {
  readonly state: "uninitialized" | "initialized";
  readonly onDidChangeState: vscode.Event<unknown>;
  getRepository(uri: vscode.Uri): object | null;
  toGitUri(uri: vscode.Uri, ref: string): vscode.Uri;
}

async function gitApi(): Promise<GitApi | undefined> {
  const extension = vscode.extensions.getExtension<{ enabled: boolean; getAPI(version: 1): GitApi }>("vscode.git");
  if (!extension) return undefined;
  const git = await extension.activate();
  // It throws while the person has Git turned off.
  if (!git.enabled) return undefined;
  const api = git.getAPI(1);
  if (api.state !== "initialized")
    await new Promise<void>((resolve) => {
      const listener = api.onDidChangeState(() => {
        listener.dispose();
        resolve();
      });
    });
  return api;
}

/** The document that the last commit has in the file, or undefined when Git has none or it does not open either. */
export async function committedVersion(uri: vscode.Uri): Promise<DocumentData | undefined> {
  const api = await gitApi();
  if (!api?.getRepository(uri)) return undefined;
  try {
    return decodeArchive(await vscode.workspace.fs.readFile(api.toGitUri(uri, "HEAD")));
  } catch {
    return undefined;
  }
}
