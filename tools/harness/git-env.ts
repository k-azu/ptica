// Remove repository-local Git settings from the environment passed to child processes.
// The check runner and pre-push hook use verificationEnvironment() before launching other commands.

import { execFileSync } from "node:child_process";

// Git lists the same names whatever the environment or repository, so ask it once per process.
let localNames: ReadonlySet<string> | undefined;

export function verificationEnvironment(env: NodeJS.ProcessEnv = process.env): NodeJS.ProcessEnv {
  localNames ??= new Set(execFileSync("git", ["rev-parse", "--local-env-vars"], { encoding: "utf8", env }).trim().split("\n"));
  const local = localNames;
  return Object.fromEntries(Object.entries(env).filter(([name]) => !local.has(name)));
}
