import { mkdir, mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { resolve } from "node:path";
import { runTests } from "@vscode/test-electron";

async function runInNewWorkspace(only?: string) {
  const debugPort = 9200 + Math.floor(Math.random() * 500);
  const workspace = await mkdtemp(`${tmpdir()}/ptica-vscode-`);
  const userData = await mkdtemp(`${tmpdir()}/ptica-vscode-user-`);
  try {
    if (!only || only === "auto-save") {
      await mkdir(`${workspace}/.vscode`);
      await writeFile(`${workspace}/.vscode/settings.json`, JSON.stringify({ "ptica.autoSave": "afterDelay" }));
    }
    await runTests({
      version: "1.144.0",
      extensionDevelopmentPath: resolve("apps/vscode"),
      extensionTestsPath: resolve("apps/vscode/dist/test.cjs"),
      launchArgs: [
        workspace,
        `--user-data-dir=${userData}`,
        "--no-sandbox",
        "--disable-gpu",
        `--remote-debugging-port=${debugPort}`,
        "--ozone-platform=headless",
        "--disable-workspace-trust",
        "--skip-welcome",
        "--skip-release-notes",
      ],
      extensionTestsEnv: {
        PTICA_TEST: "1",
        PTICA_ROOT: process.cwd(),
        PTICA_DEBUG_PORT: String(debugPort),
        PTICA_USER_DATA: userData,
        ...(only ? { PTICA_TEST_ONLY: only } : {}),
      },
    });
  } finally {
    await Promise.all([workspace, userData].map((path) => rm(path, { recursive: true, force: true })));
  }
}

const only = process.env.PTICA_TEST_ONLY;
await runInNewWorkspace(only);
if (!only) {
  // The other scenarios start in a project that has the settings of the AI clients.
  await runInNewWorkspace("connect-agent");
  // Keep the dense input measurement independent of webviews opened by functional tests.
  await runInNewWorkspace("dense");
}
