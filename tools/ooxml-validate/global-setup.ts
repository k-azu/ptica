// Build the pinned .NET validator and check that its command-line entry point starts.
// Used by the integration-sdk Vitest project and by `pnpm doctor --integration`.

import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const project = fileURLToPath(new URL(".", import.meta.url));
type Command = (args: string[]) => { status: number | null; stdout: string; stderr: string };
const command: Command = (args) => spawnSync("dotnet", args, { encoding: "utf8", timeout: 180_000 });

export function prepareValidator(run: Command = command): void {
  if (run(["--version"]).status !== 0)
    throw new Error(".NET SDK is not available. Repair the environment with mise install and mise exec -- pnpm doctor --integration.");
  for (const rebuild of [false, true]) {
    const built = run(["build", project, "--nologo", "-p:RestoreLockedMode=true", ...(rebuild ? ["-t:Rebuild"] : [])]);
    if (built.status !== 0)
      throw new Error(`Cannot build the validator. Check the environment and the restore errors.\n${built.stdout}\n${built.stderr}`);
    const probe = run(["run", "--no-build", "--project", project, "--"]);
    // 引数なしは使い方のエラー。ホストが起動し、検証器本体へ到達したことを確認する。
    if (probe.status === 2 && probe.stderr.includes("usage: ooxml-validate")) return;
  }
  throw new Error(
    "Cannot start the validator. Check the generated bin/obj and the .NET runtime, then run mise exec -- pnpm doctor --integration again.",
  );
}

export default function setup(): void {
  prepareValidator();
}
