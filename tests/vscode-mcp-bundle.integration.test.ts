import { build } from "esbuild";
import { expect, it } from "vitest";

it("keeps the tool layer out of the stdio MCP server that every AI client session starts", async () => {
  // The server only relays requests to the extension, so it needs the error helpers of @ptica/host-tools and nothing that
  // defines or runs the tools. Bundle it as tools/build-vscode.ts does.
  const result = await build({
    entryPoints: ["apps/vscode/src/mcp.ts"],
    bundle: true,
    platform: "node",
    target: "node20",
    format: "cjs",
    write: false,
    metafile: true,
  });
  const inputs = Object.entries(Object.values(result.metafile.outputs)[0]!.inputs)
    .filter(([, input]) => input.bytesInOutput > 0)
    .map(([path]) => path);
  expect(inputs.some((path) => path.endsWith("packages/host-tools/src/tool-error.ts"))).toBe(true);
  expect(
    inputs.filter((path) => /\/typebox\/|packages\/(?:llm-tools|core|extension-office)\/|host-tools\/src\/host-tools\.ts/.test(path)),
  ).toEqual([]);
});
