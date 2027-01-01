import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, it, vi } from "vitest";
import { runPnpm, verify } from "../../../tools/harness/check.ts";
import { runInGroup } from "../../../tools/harness/process.ts";

// Starts process trees and waits until they are stopped.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

function running(pid: number): boolean {
  try {
    process.kill(pid, 0);
    // On Linux an exited process keeps its PID until its parent reaps it.
    return !(process.platform === "linux" && readFileSync(`/proc/${pid}/stat`, "utf8").split(") ")[1]?.startsWith("Z"));
  } catch (error) {
    if (["ESRCH", "ENOENT"].includes((error as NodeJS.ErrnoException).code ?? "")) return false;
    throw error;
  }
}

it.each(["timeout", "success", "failure"])(
  "stops the child and the grandchild and releases the lock after a %s",
  { timeout: HEAVY_TEST_TIMEOUT },
  (mode) => {
    const root = mkdtempSync(join(tmpdir(), "ptica-process-"));
    const pidsFile = join(root, "pids");
    const pids = () => (existsSync(pidsFile) ? readFileSync(pidsFile, "utf8").trim().split("\n").map(Number) : []);
    try {
      mkdirSync(join(root, "bin"));
      writeFileSync(join(root, "bin/pnpm"), `#!/bin/sh\nexec "${process.execPath}" fixture.mjs\n`, { mode: 0o755 });
      writeFileSync(join(root, "mode"), mode);
      writeFileSync(
        join(root, "fixture.mjs"),
        `
import { spawn } from "node:child_process";
import { appendFileSync, existsSync, readFileSync, writeFileSync } from "node:fs";
const mode = readFileSync("mode", "utf8");
appendFileSync("pids", process.pid + "\\n");
if (!process.argv[2]) {
  spawn(process.execPath, ["fixture.mjs", "child"], { stdio: "ignore" });
  if (mode !== "timeout") {
    const poll = setInterval(() => {
      if (existsSync("ready")) { clearInterval(poll); process.exit(mode === "failure" ? 1 : 0); }
    }, 10);
  }
} else if (process.argv[2] === "child") {
  spawn(process.execPath, ["fixture.mjs", "grandchild"], { stdio: "ignore" });
} else {
  writeFileSync("ready", "");
}
setInterval(() => {}, 1000);
`,
      );
      vi.stubEnv("PATH", `${join(root, "bin")}:${process.env.PATH}`);
      const result = verify(root, "stop", {
        // With no file to lint, the check has one step.
        files: [],
        run: (cwd, script, log, args) => runPnpm(cwd, script, log, args, 1500),
      });
      expect(result.ok).toBe(mode === "success");
      expect(existsSync(join(root, ".harness/lock"))).toBe(false);
      expect(existsSync(join(root, "ready")), "the grandchild started before the check ended").toBe(true);
      expect(pids()).toHaveLength(3);
      expect(pids().filter(running)).toEqual([]);
      expect(verify(root, "stop", { run: () => true }).ok).toBe(true);
    } finally {
      vi.unstubAllEnvs();
      for (const pid of pids()) if (running(pid)) process.kill(pid, "SIGKILL");
      rmSync(root, { recursive: true, force: true });
    }
  },
);

it.skipIf(process.platform === "win32")("returns only after the processes that a command leaves behind are gone", () => {
  // One run can miss a process that outlives it, because most stop within a few milliseconds.
  for (let round = 0; round < 5; round++) {
    const { leftovers } = runInGroup("sh", ["-c", "for i in 1 2 3 4 5; do sleep 60 & done"], {
      cwd: tmpdir(),
      stdio: "ignore",
      timeout: 10_000,
      settle: 0,
    });
    const alive = leftovers.filter((line) => running(Number.parseInt(line, 10)));
    expect(leftovers).toHaveLength(5);
    expect(alive).toEqual([]);
  }
});
