import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { resolve } from "node:path";
import { runTests } from "@vscode/test-electron";

const debugPort = 9200 + Math.floor(Math.random() * 500);
const workspace = await mkdtemp(`${tmpdir()}/ptica-vscode-`);
const userData = await mkdtemp(`${tmpdir()}/ptica-vscode-user-`);
try {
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
    extensionTestsEnv: { PTICA_TEST: "1", PTICA_ROOT: process.cwd(), PTICA_DEBUG_PORT: String(debugPort) },
  });
} finally {
  await Promise.all([workspace, userData].map((path) => rm(path, { recursive: true, force: true })));
}
