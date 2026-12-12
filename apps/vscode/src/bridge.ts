import { randomBytes } from "node:crypto";
import { mkdir, readFile, unlink, writeFile } from "node:fs/promises";
import { createServer } from "node:http";
import { join } from "node:path";
import { ToolError, type ToolErrorBody, toolError, toolErrorBody } from "@ptica/host-tools";

export interface BridgeHandler {
  definitions(): unknown;
  call(name: string, args: unknown): Promise<unknown>;
}
export async function startBridge(roots: string[], handler: BridgeHandler): Promise<{ close(): Promise<void> }> {
  const token = randomBytes(32).toString("hex");
  const server = createServer(async (req, res) => {
    res.setHeader("content-type", "application/json");
    if (req.headers.origin || req.headers.authorization !== `Bearer ${token}`) {
      res.writeHead(403).end(JSON.stringify({ error: "Connection denied.", code: "unauthorized" }));
      return;
    }
    try {
      if (req.url === "/tools" && req.method === "GET") {
        res.end(JSON.stringify(handler.definitions()));
        return;
      }
      if (req.url !== "/call" || req.method !== "POST") {
        res.writeHead(404).end();
        return;
      }
      let size = 0;
      const chunks: Buffer[] = [];
      for await (const chunk of req) {
        size += chunk.length;
        if (size > 4 * 1024 * 1024) throw new Error("Request too large.");
        chunks.push(chunk);
      }
      const input = JSON.parse(Buffer.concat(chunks).toString("utf8")) as { name: string; arguments: unknown };
      res.end(JSON.stringify(await handler.call(input.name, input.arguments)));
    } catch (error) {
      // 誤りの構造（code等）を保ったまま中継する。文字列化するとAIが本文をJSONとして読めない。
      res.writeHead(400).end(JSON.stringify(toolErrorBody(error)));
    }
  });
  await new Promise<void>((resolve, reject) => {
    server.once("error", reject);
    server.listen(0, "127.0.0.1", resolve);
  });
  const address = server.address();
  if (!address || typeof address === "string") throw new Error("Could not create the connection endpoint.");
  const data = JSON.stringify({ url: `http://127.0.0.1:${address.port}`, token });
  for (const root of roots) {
    await mkdir(join(root, ".ptica"), { recursive: true });
    await writeFile(join(root, ".ptica/connection.json"), data, { mode: 0o600 });
  }
  return {
    async close() {
      server.closeAllConnections();
      await new Promise<void>((resolve) => server.close(() => resolve()));
      for (const root of roots) {
        const path = join(root, ".ptica/connection.json");
        try {
          if ((await readFile(path, "utf8")) === data) await unlink(path);
        } catch {}
      }
    },
  };
}
export async function bridgeRequest(root: string, path: "/tools" | "/call", body?: unknown): Promise<unknown> {
  let connection: { url: string; token: string };
  try {
    connection = JSON.parse(await readFile(join(root, ".ptica/connection.json"), "utf8"));
  } catch {
    throw toolError("not-connected", "Open a project slide in VS Code and configure Ptica AI integration.");
  }
  if (!/^http:\/\/127\.0\.0\.1:\d+$/.test(connection.url) || typeof connection.token !== "string")
    throw toolError("not-connected", "Invalid connection settings. Run the Ptica AI setup command in VS Code again.");
  const timeout = path === "/call" ? 180000 : 20000;
  const response = await fetch(connection.url + path, {
    method: body === undefined ? "GET" : "POST",
    headers: { Authorization: `Bearer ${connection.token}`, "Content-Type": "application/json" },
    ...(body === undefined ? {} : { body: JSON.stringify(body) }),
    // 複数スライドの描画・検査は1枚ずつ編集画面へ依頼するため、1回の呼び出しに時間がかかる。
    signal: AbortSignal.timeout(timeout),
  }).catch((error: unknown) => {
    // VSCodeを閉じた後に残った接続先や、応答のない拡張を、AIが次の行動を決められる誤りにする。
    if (error instanceof Error && error.name === "TimeoutError")
      throw toolError("bridge-timeout", `The VS Code extension did not respond within ${timeout / 1000} seconds.`);
    throw toolError("not-connected", "Cannot connect to the VS Code extension. Open the project in VS Code and reconnect AI integration.");
  });
  const result = (await response.json()) as Partial<ToolErrorBody>;
  if (!response.ok || result.error !== undefined)
    throw new ToolError(
      typeof result.error === "string"
        ? (result as { error: string })
        : { error: "Cannot connect to the extension.", code: "not-connected" },
    );
  return result;
}
