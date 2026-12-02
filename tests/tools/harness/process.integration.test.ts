import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, it, vi } from "vitest";
import { runPnpm, verify } from "../../../tools/harness/check.ts";

// Starts process trees and waits until they are stopped.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

function running(pid: number): boolean {
  try {
    process.kill(pid, 0);
    // Linuxでは終了済みでも親の回収まではPIDが残る。
    return !(process.platform === "linux" && readFileSync(`/proc/${pid}/stat`, "utf8").split(") ")[1]?.startsWith("Z"));
  } catch (error) {
    if (["ESRCH", "ENOENT"].includes((error as NodeJS.ErrnoException).code ?? "")) return false;
    throw error;
  }
}

it.each(["timeout", "success", "failure"])(
  "%sでも子・孫プロセスを止めてロックを解放する",
  { timeout: HEAVY_TEST_TIMEOUT },
  async (mode) => {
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
      const result = verify(root, "unit", {
        run: (cwd, script, log, args) => runPnpm(cwd, script, log, args, 1500),
      });
      expect(result.ok).toBe(mode === "success");
      expect(existsSync(join(root, ".harness/lock"))).toBe(false);
      expect(existsSync(join(root, "ready")), "孫プロセスが起動した状態を検証する").toBe(true);
      expect(pids()).toHaveLength(3);
      await expect.poll(() => pids().filter(running), { timeout: 1000 }).toEqual([]);
      expect(verify(root, "unit", { run: () => true }).ok).toBe(true);
    } finally {
      vi.unstubAllEnvs();
      for (const pid of pids()) if (running(pid)) process.kill(pid, "SIGKILL");
      rmSync(root, { recursive: true, force: true });
    }
  },
);
