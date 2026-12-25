// How agents reach the documents: the files in the project that name the MCP server of Ptica to the AI clients, and the
// bridge that this server talks to.
import { readFile } from "node:fs/promises";
import { OperationError } from "@ptica/extension-office/model";
import * as vscode from "vscode";
import { type BridgeHandler, startBridge } from "./bridge.ts";
import { log } from "./failures.ts";
import { documents, post } from "./open-documents.ts";
import type { HostResult } from "./protocol.ts";
import { planSetup, type SetupPlan, type SetupResult, setupAI, setupNotice } from "./setup.ts";

export class AiConnection {
  readonly #extension: vscode.Uri;
  readonly #handler: BridgeHandler;
  #bridge: ReturnType<typeof startBridge> | undefined;
  /** An agent has asked the bridge for something, whatever the files of the project say. */
  #used = false;
  #setup: Promise<SetupResult> | undefined;

  constructor(extension: vscode.Uri, handler: BridgeHandler) {
    this.#extension = extension;
    this.#handler = {
      definitions: () => {
        this.#agentCame();
        return handler.definitions();
      },
      call: (name, args) => {
        this.#agentCame();
        return handler.call(name, args);
      },
    };
  }

  /** Whether the settings of an AI client in the project name the server, or an agent has come without them. */
  async connected(): Promise<boolean> {
    if (this.#used) return true;
    try {
      return (await this.#plan()).connected;
    } catch {
      // The person learns why when they connect.
      return false;
    }
  }

  /** What {@link setUp} would write now. */
  async files(): Promise<HostResult<"connectionFiles">> {
    const { files } = await this.#plan();
    return files.map(({ path, exists }) => ({ path: vscode.workspace.asRelativePath(vscode.Uri.joinPath(this.#project(), path)), exists }));
  }

  /** Whether a setup is going on. */
  get settingUp(): boolean {
    return this.#setup !== undefined;
  }

  /** Writes the files. A call during a setup gets the result of that one. */
  setUp(): Promise<SetupResult> {
    this.#setup ??= this.#write().finally(() => {
      this.#setup = undefined;
    });
    return this.#setup;
  }

  /** Starts the bridge, unless it runs. */
  async start(): Promise<void> {
    if (!this.#bridge) {
      if (!vscode.workspace.isTrusted) throw new OperationError("no-project", "Configure AI integration in a trusted project.");
      const roots = (vscode.workspace.workspaceFolders ?? []).filter((f) => f.uri.scheme === "file").map((f) => f.uri.fsPath);
      if (!roots.length) throw new OperationError("no-project", "Open a local or remote project.");
      this.#bridge = startBridge(roots, this.#handler).catch((error) => {
        this.#bridge = undefined;
        throw error;
      });
    }
    await this.#bridge;
  }

  dispose(): void {
    void this.#bridge?.then((server) => server.close()).catch((error: unknown) => log.error(String(error)));
  }

  #project(): vscode.Uri {
    const folder = vscode.workspace.workspaceFolders?.[0];
    if (folder?.uri.scheme !== "file") throw new OperationError("no-project", "Open the project folder.");
    return folder.uri;
  }

  async #distributed(): Promise<[root: string, bundle: Uint8Array, skill: string]> {
    const { fsPath } = this.#project();
    const file = (name: string) => vscode.Uri.joinPath(this.#extension, "dist", name).fsPath;
    return [fsPath, await readFile(file("mcp.cjs")), await readFile(file("SKILL.md"), "utf8")];
  }

  async #plan(): Promise<SetupPlan> {
    return planSetup(...(await this.#distributed()));
  }

  async #write(): Promise<SetupResult> {
    const result = await setupAI(...(await this.#distributed()));
    await this.start();
    log.info(`Workspace: ${this.#project().fsPath}\n${setupNotice(result).details}`);
    this.#changed();
    return result;
  }

  #agentCame(): void {
    if (this.#used) return;
    this.#used = true;
    this.#changed();
  }

  #changed(): void {
    for (const { views } of documents.values()) for (const view of views) void post(view, { kind: "agent_connection" });
  }
}
