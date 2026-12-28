// Run a command in a process group of its own and stop whatever is left of the group when it ends.
// tools/harness/check.ts runs each pnpm step with it, and tools/testing-policy.ts runs each check that has a deadline.

import { execFileSync, type SpawnSyncOptions, type StdioOptions, spawnSync } from "node:child_process";

export interface GroupRun {
  /** The command exited with status 0. */
  ok: boolean;
  /** Why the command did not start or did not finish. */
  error: Error | undefined;
  /** The deadline stopped the command. */
  timedOut: boolean;
  /** `ps` lines for the processes left in the group, listed only when `settle` is given. */
  leftovers: string[];
}

export interface GroupOptions {
  cwd: string;
  env?: NodeJS.ProcessEnv;
  stdio: StdioOptions;
  /** Milliseconds before the command is stopped. */
  timeout: number;
  /** Milliseconds to wait after the command exits by itself before listing what remains of its group. */
  settle?: number;
}

export function runInGroup(command: string, args: string[], { cwd, env, stdio, timeout, settle }: GroupOptions): GroupRun {
  // Node's synchronous spawn also honors detached, but SpawnSyncOptions does not declare it.
  const options: SpawnSyncOptions & { detached: boolean } = {
    cwd,
    env,
    stdio,
    // Put the command and its descendants in a new group, so that stopping the group reaches only them.
    detached: true,
    timeout,
    killSignal: "SIGKILL",
  };
  const run = spawnSync(command, args, options);
  const timedOut = (run.error as NodeJS.ErrnoException | undefined)?.code === "ETIMEDOUT";
  let leftovers: string[] = [];
  // The deadline stops only the command, and descendants can outlive a command that exits by itself.
  // Stop them all before returning, so that none holds the output open or outlives the caller's lock.
  if (run.pid) {
    if (settle !== undefined) {
      // Descendants may still be shutting down right after the command exits.
      if (!timedOut) pause(settle);
      leftovers = members(run.pid);
    }
    stop(run.pid);
  }
  return { ok: run.status === 0 && !run.error, error: run.error, timedOut, leftovers };
}

function members(group: number): string[] {
  try {
    return execFileSync("ps", ["-o", "pid=,ppid=,stat=,etime=,args=", "-g", String(group)])
      .toString()
      .trim()
      .split("\n")
      .filter(Boolean)
      .map((line) => line.trim().slice(0, 200));
  } catch {
    // ps fails when no process matches.
    return [];
  }
}

/** A process that the kernel holds, for example in a stuck file access, does not stop. Give up on it after this many milliseconds. */
const STOP_DEADLINE = 5000;

/** Stops a group and waits until its processes are gone, because they can go on for a moment after the signal is sent. */
function stop(group: number): void {
  try {
    process.kill(-group, "SIGKILL");
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== "ESRCH") throw error;
    return;
  }
  const deadline = Date.now() + STOP_DEADLINE;
  while (members(group).some((line) => !exited(line)) && Date.now() < deadline) pause(10);
}

/** An exited process stays in the list as a zombie until its parent reaps it. */
const exited = (line: string) => line.split(/\s+/)[2]!.startsWith("Z");

const pause = (milliseconds: number) => Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, milliseconds);
