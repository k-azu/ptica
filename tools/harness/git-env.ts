// Remove repository-local Git settings from the environment passed to child processes.
// The check runner and pre-push hook use verificationEnvironment() before launching other commands.

import { execFileSync } from "node:child_process";
export function verificationEnvironment(env: NodeJS.ProcessEnv = process.env): NodeJS.ProcessEnv {
  const local = new Set(execFileSync("git", ["rev-parse", "--local-env-vars"], { encoding: "utf8", env }).trim().split("\n"));
  return Object.fromEntries(Object.entries(env).filter(([name]) => !local.has(name)));
}
