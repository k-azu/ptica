// Verify that the outgoing ref points to the clean, checked HEAD and run the configured pre-push checks.
// Git's pre-push hook invokes this script with the outgoing ref updates on stdin.

import { spawnSync } from "node:child_process";
import { readFileSync } from "node:fs";
import { verificationEnvironment } from "./git-env.ts";

export function pushTarget(input: string, head: string): boolean {
  const updates = input
    .trim()
    .split("\n")
    .filter(Boolean)
    .map((line) => line.trim().split(/\s+/));
  if (updates.length === 0) return false;
  if (updates.length !== 1) throw new Error("Push only the current HEAD branch at a time. Check each branch separately.");
  const [localRef, sha, remoteRef, remoteSha] = updates[0]!;
  if (
    !remoteSha ||
    updates[0]!.length !== 4 ||
    (localRef !== "HEAD" && !localRef?.startsWith("refs/heads/")) ||
    !remoteRef?.startsWith("refs/heads/") ||
    sha !== head
  )
    throw new Error(
      "The push target is not the branch at the current HEAD. Check out the target and check it. This entry point does not push deletions or tags.",
    );
  return true;
}
export function prePush(
  input: string,
  cwd: string,
  run = () =>
    spawnSync("prek", ["run", "--stage", "pre-push", "--all-files"], { cwd, stdio: "inherit", env: verificationEnvironment() }).status ===
    0,
) {
  const git = (args: string[]) => {
    const result = spawnSync("git", args, { cwd, encoding: "utf8" });
    if (result.status !== 0) throw new Error("Cannot inspect the Git state of the push target.");
    return result.stdout.trim();
  };
  const head = git(["rev-parse", "HEAD"]);
  if (!pushTarget(input, head)) return;
  const clean = () => git(["status", "--porcelain", "--untracked-files=normal"]) === "";
  if (!clean()) throw new Error("There are uncommitted changes. The full check before push requires a clean working tree.");
  if (!run()) throw new Error("The full check before push failed.");
  if (!clean() || git(["rev-parse", "HEAD"]) !== head) throw new Error("The working tree or HEAD changed during the check. Check again.");
}
if (import.meta.main) {
  try {
    prePush(readFileSync(0, "utf8"), process.cwd());
  } catch (error) {
    console.error((error as Error).message);
    process.exitCode = 1;
  }
}
