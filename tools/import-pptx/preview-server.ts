import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { context } from "esbuild";

const here = fileURLToPath(new URL(".", import.meta.url));
export async function startImportPreview(port = 8041) {
  const ctx = await context({
    entryPoints: [resolve(here, "preview.ts"), resolve(here, "import-worker.ts")],
    outdir: resolve(here, "www"),
    write: false,
    bundle: true,
    format: "esm",
    platform: "browser",
    logLevel: "silent",
  });
  try {
    await ctx.watch();
    const server = await ctx.serve({ servedir: resolve(here, "www"), host: "127.0.0.1", port });
    return { url: `http://localhost:${server.port}/`, close: () => ctx.dispose() };
  } catch (error) {
    await ctx.dispose();
    throw error;
  }
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const server = await startImportPreview(Number(process.env.PORT ?? 8041));
  console.log(`PPTXインポート試用画面: ${server.url}（終了は Ctrl+C）`);
}
