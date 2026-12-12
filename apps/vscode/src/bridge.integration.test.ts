import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { ToolError, toolError } from "@ptica/host-tools";
import { expect, it } from "vitest";
import { bridgeRequest, startBridge } from "./bridge.ts";

it("接続用トークンで保護し、同じ文書管理処理を呼び出す", async () => {
  const root = await mkdtemp(join(tmpdir(), "ptica-bridge-"));
  const bridge = await startBridge([root], { definitions: () => ({ tools: [] }), call: async (name, args) => ({ name, args }) });
  try {
    expect(await bridgeRequest(root, "/tools")).toEqual({ tools: [] });
    expect(await bridgeRequest(root, "/call", { name: "read_deck", arguments: { document: "deck" } })).toEqual({
      name: "read_deck",
      args: { document: "deck" },
    });
    const config = JSON.parse(await readFile(join(root, ".ptica/connection.json"), "utf8"));
    expect((await fetch(`${config.url}/tools`)).status).toBe(403);
    expect(
      (await fetch(`${config.url}/tools`, { headers: { Authorization: `Bearer ${config.token}`, Origin: "https://example.com" } })).status,
    ).toBe(403);
  } finally {
    await bridge.close();
    await rm(root, { recursive: true, force: true });
  }
  await expect(bridgeRequest(root, "/tools")).rejects.toMatchObject({ body: { code: "not-connected" } });
});

it("VSCodeを閉じた後に残った接続先には、接続できないことを誤りの種類で返す", async () => {
  const root = await mkdtemp(join(tmpdir(), "ptica-bridge-"));
  const bridge = await startBridge([root], { definitions: () => ({ tools: [] }), call: async () => ({}) });
  try {
    const config = await readFile(join(root, ".ptica/connection.json"), "utf8");
    await bridge.close();
    // 異常終了で接続先の記録だけが残った状態。
    await mkdir(join(root, ".ptica"), { recursive: true });
    await writeFile(join(root, ".ptica/connection.json"), config);
    await expect(bridgeRequest(root, "/call", { name: "read_deck", arguments: {} })).rejects.toMatchObject({
      body: { code: "not-connected" },
    });
    await writeFile(join(root, ".ptica/connection.json"), JSON.stringify({ url: "http://example.com", token: "x" }));
    await expect(bridgeRequest(root, "/tools")).rejects.toMatchObject({ body: { code: "not-connected" } });
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

it("公式MCPクライアントからstdioでツールを列挙・呼び出せる", async () => {
  const { Client } = await import("@modelcontextprotocol/sdk/client/index.js");
  const { StdioClientTransport } = await import("@modelcontextprotocol/sdk/client/stdio.js");
  const { fileURLToPath } = await import("node:url");
  const root = await mkdtemp(join(tmpdir(), "ptica-mcp-"));
  const bridge = await startBridge([root], {
    definitions: () => ({
      tools: [
        { name: "read_deck", description: "文書を読む", inputSchema: { type: "object", properties: {}, additionalProperties: false } },
      ],
    }),
    call: async (name) => {
      if (name === "propose_edits") throw new ToolError({ error: "edits[0] を適用できません", code: "stale-base", index: 0 });
      if (name === "render_slide") throw toolError("stale-version", "文書の版が 3 ではなく 4 です");
      if (name === "open_document") throw new Error("対象文書を開いてください");
      return { version: 7, slides: [] };
    },
  });
  const client = new Client({ name: "ptica-test", version: "1" });
  try {
    await client.connect(
      new StdioClientTransport({
        command: process.execPath,
        args: [fileURLToPath(new URL("./mcp.ts", import.meta.url)), "--workspace", root],
        stderr: "pipe",
      }),
    );
    expect((await client.listTools()).tools[0]!.name).toBe("read_deck");
    const result = await client.callTool({ name: "read_deck", arguments: {} });
    expect(result.content).toEqual([{ type: "text", text: JSON.stringify({ version: 7, slides: [] }) }]);
    // 誤りは包み直さずJSONのまま届き、AIがcodeを読める。
    const errorText = async (name: string) => {
      const failed = await client.callTool({ name, arguments: {} });
      expect(failed.isError).toBe(true);
      return JSON.parse((failed.content as { text: string }[])[0]!.text);
    };
    expect(await errorText("propose_edits")).toEqual({ error: "edits[0] を適用できません", code: "stale-base", index: 0 });
    expect(await errorText("render_slide")).toEqual({ error: "文書の版が 3 ではなく 4 です", code: "stale-version" });
    // An exception that the host did not classify still carries a code.
    expect(await errorText("open_document")).toEqual({ error: "対象文書を開いてください", code: "internal-error" });
  } finally {
    await client.close();
    await bridge.close();
    await rm(root, { recursive: true, force: true });
  }
}, 15000);
