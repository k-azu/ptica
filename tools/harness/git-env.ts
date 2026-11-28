// Git hookから別リポジトリを扱う子プロセスへ、呼び出し元のGit指定を漏らさない。
import { execFileSync } from "node:child_process";
export function verificationEnvironment(env: NodeJS.ProcessEnv = process.env): NodeJS.ProcessEnv {
  const local = new Set(execFileSync("git", ["rev-parse", "--local-env-vars"], { encoding: "utf8", env }).trim().split("\n"));
  return Object.fromEntries(Object.entries(env).filter(([name]) => !local.has(name)));
}
