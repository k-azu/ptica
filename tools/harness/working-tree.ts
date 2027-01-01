// Identify the content of a checkout by a Git tree, so that a hook can tell what changed since a check passed.
// tools/harness/check.ts records the tree that each check verified, and the Stop hook compares against it.

import { spawnSync } from "node:child_process";
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { verificationEnvironment } from "./git-env.ts";

export type Mode = "stop" | "push" | "full";

function git(root: string, args: string[], env: Record<string, string> = {}): string | undefined {
  const run = spawnSync("git", args, {
    cwd: root,
    encoding: "utf8",
    env: { ...verificationEnvironment(), ...env },
    maxBuffer: 64 * 1024 * 1024,
  });
  return run.status === 0 ? run.stdout : undefined;
}

/** The tree of every tracked and untracked file that Git does not ignore. Leaves the index as it is. Undefined outside a repository. */
export function workingTree(root: string): string | undefined {
  const index = git(root, ["rev-parse", "--git-path", "index"])?.trim();
  if (!index) return undefined;
  const state = resolve(root, ".harness");
  mkdirSync(state, { recursive: true });
  const dir = mkdtempSync(resolve(state, "index-"));
  try {
    const copy = resolve(dir, "index");
    // Starting from the real index spares Git from reading the unchanged files.
    if (existsSync(resolve(root, index))) copyFileSync(resolve(root, index), copy);
    const env = { GIT_INDEX_FILE: copy };
    // .gitignore keeps .harness/, which holds this copy and the records, out of the tree.
    if (git(root, ["add", "--all", "--", "."], env) === undefined) return undefined;
    return git(root, ["write-tree"], env)?.trim();
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

const record = (root: string, mode: Mode) => resolve(root, ".harness", `${mode}-verified`);

export function recordVerified(root: string, mode: Mode, tree: string): void {
  writeFileSync(record(root, mode), `${tree}\n`);
}

/** The tree that the last passing check of this mode verified. */
export function verifiedTree(root: string, mode: Mode): string | undefined {
  try {
    return readFileSync(record(root, mode), "utf8").trim() || undefined;
  } catch {
    return undefined;
  }
}

/**
 * The files that differ between a tree and the last one that the Stop check passed, or else the commit where the branch left the
 * remote's default branch. Includes deleted files. Undefined when there is nothing to compare with.
 */
export function changedFiles(root: string, tree: string): string[] | undefined {
  const fork = () => git(root, ["merge-base", "HEAD", "refs/remotes/origin/HEAD"])?.trim();
  for (const base of [verifiedTree(root, "stop"), fork()]) {
    // Git may have pruned a recorded tree, since no commit has to refer to it.
    const names = base && git(root, ["diff", "--name-only", "--no-renames", "-z", base, tree]);
    if (names !== undefined && base) return (names || "").split("\0").filter(Boolean);
  }
  return undefined;
}
