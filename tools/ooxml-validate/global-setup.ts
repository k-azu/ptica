// Build the pinned .NET validator and check that its command-line entry point starts.
// Used by the integration-sdk Vitest project and by `pnpm doctor --integration`.

import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const project = fileURLToPath(new URL(".", import.meta.url));
type Command = (args: string[]) => { status: number | null; stdout: string; stderr: string };
const command: Command = (args) => spawnSync("dotnet", args, { encoding: "utf8", timeout: 180_000 });

export function prepareValidator(run: Command = command): void {
  if (run(["--version"]).status !== 0)
    throw new Error(".NET SDKが利用できません。mise install と mise exec -- pnpm doctor --integration で環境を修復してください。");
  for (const rebuild of [false, true]) {
    const built = run(["build", project, "--nologo", "-p:RestoreLockedMode=true", ...(rebuild ? ["-t:Rebuild"] : [])]);
    if (built.status !== 0)
      throw new Error(`検証器をビルドできません。環境と復元エラーを確認してください。\n${built.stdout}\n${built.stderr}`);
    const probe = run(["run", "--no-build", "--project", project, "--"]);
    // 引数なしは使い方のエラー。ホストが起動し、検証器本体へ到達したことを確認する。
    if (probe.status === 2 && probe.stderr.includes("usage: ooxml-validate")) return;
  }
  throw new Error(
    "検証器を起動できません。生成済みbin/objと.NET実行環境を確認し、mise exec -- pnpm doctor --integration を再実行してください。",
  );
}

export default function setup(): void {
  prepareValidator();
}
