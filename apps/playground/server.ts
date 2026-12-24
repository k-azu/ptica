// プレイグラウンドの開発サーバー。デッキのモジュールとアプリを esbuild でまとめて配信し、
// どちらかのファイルが変わったらブラウザを再読み込みさせる。/api/assistant は LLM の API への中継（src/server/）。
//
// usage: pnpm playground [deck.ts]   （PORT で待ち受けるポートを変えられる。.env.local があれば読み込む）
//
// <deck.ts> は `deck`（Deck）と、必要なら `images`（アセットIDからバイト列）を export するモジュール。
// ブラウザで実行するので、Node.js の API は使えない。
import { existsSync, readFileSync } from "node:fs";
import { createServer, request } from "node:http";
import type { AddressInfo } from "node:net";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { context, type Plugin } from "esbuild";
import { selectProvider } from "./src/server/providers.ts";
import { ProviderError, type TurnRequest } from "./src/server/types.ts";

const here = fileURLToPath(new URL(".", import.meta.url));
const root = resolve(here, "../..");
// pnpm のスクリプトは root で実行されるので、利用者がいた場所を基準にパスを解決する。
const cwd = process.env.INIT_CWD ?? process.cwd();
const deckPath = resolve(cwd, process.argv[2] ?? resolve(root, "packages/ooxml/examples/sample-deck.ts"));
if (!existsSync(deckPath)) {
  console.error(`デッキのファイルが見つかりません: ${deckPath}`);
  process.exit(2);
}

/** `ptica:deck` を、指定されたデッキのモジュールに解決する。 */
// API キーを取り出すコマンド（pass など）は、パスフレーズを聞くことがあるので、配信を始める前に実行する。
const llm = selectProvider();

const deckModule: Plugin = {
  name: "ptica-deck",
  setup(build) {
    build.onResolve({ filter: /^ptica:deck$/ }, () => ({ path: deckPath }));
  },
};

const www = resolve(here, "www");
const ctx = await context({
  entryPoints: [resolve(here, "src/main.ts")],
  bundle: true,
  format: "esm",
  platform: "browser",
  sourcemap: true,
  outdir: www,
  // 配信はメモリ上の出力から行い、ディスクには書かない。
  write: false,
  plugins: [deckModule],
  // images の export は任意なので、ないときの警告は出さない。
  logOverride: { "import-is-undefined": "silent" },
  logLevel: "info",
});
await ctx.watch();
// esbuild の配信は内部のポートで受け、/api/ 以外をそこへ中継する（再読み込みの通知 /esbuild も含む）。
const esbuild = await ctx.serve({ servedir: www, port: 0, host: "127.0.0.1" });

const server = createServer(async (req, res) => {
  if (req.url === "/editor.css") {
    const sheets = ["canvas/canvas.css", "editor-ui/style.css"].map((sheet) => readFileSync(resolve(root, "packages", sheet), "utf8"));
    res.writeHead(200, { "content-type": "text/css" }).end(sheets.join("\n"));
    return;
  }
  if (req.method === "POST" && req.url === "/api/assistant") {
    const chunks: Buffer[] = [];
    for await (const chunk of req) chunks.push(chunk as Buffer);
    const reply = (status: number, body: unknown) =>
      res.writeHead(status, { "content-type": "application/json" }).end(JSON.stringify(body));
    if (!llm.provider) return reply(503, { error: `AI を使えません: ${llm.reason}` });
    try {
      reply(200, await llm.provider.turn(JSON.parse(Buffer.concat(chunks).toString("utf8")) as TurnRequest));
    } catch (error) {
      if (error instanceof ProviderError) return reply(error.status, { error: error.message });
      console.error(error);
      reply(500, { error: (error as Error).message });
    }
    return;
  }
  const upstream = request({ host: "127.0.0.1", port: esbuild.port, path: req.url, method: req.method, headers: req.headers }, (up) => {
    res.writeHead(up.statusCode ?? 502, up.headers);
    up.pipe(res);
  });
  upstream.on("error", () => res.writeHead(502).end());
  req.pipe(upstream);
});
const port = Number(process.env.PORT ?? 8040);
server.listen(port, "127.0.0.1", () => {
  // PORT=0 のときはOSが空いているポートを選ぶ。検査（tools/playground-server.ts）は表示したURLから読む。
  const listening = (server.address() as AddressInfo).port;
  console.log(`\nデッキ: ${deckPath}\nhttp://localhost:${listening}/ を開いてください（終了は Ctrl+C）`);
  console.log(llm.provider ? `AI: ${llm.provider.name}（${llm.provider.model}）` : `AI: 使えません（${llm.reason}）`);
});
