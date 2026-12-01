import { execFile } from "node:child_process";
import { existsSync, readFileSync } from "node:fs";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";
import { expect, it } from "vitest";
import { root } from "./config.ts";

const exec = promisify(execFile);
const cli = fileURLToPath(new URL("cli.js", import.meta.resolve("playwright/package.json")));

function running(pid: number): boolean {
  try {
    process.kill(pid, 0);
    // Linuxでは親に回収される前の終了済みプロセスにもPIDが残る。
    if (process.platform === "linux" && readFileSync(`/proc/${pid}/stat`, "utf8").split(") ")[1]?.startsWith("Z")) return false;
    return true;
  } catch (error) {
    if (["ESRCH", "ENOENT"].includes((error as NodeJS.ErrnoException).code ?? "")) return false;
    throw error;
  }
}

it.each(["success", "failure", "timeout", "startup"])(
  "%sでもサーバーと孫プロセスを残さない",
  async (mode) => {
    const dir = await mkdtemp(join(tmpdir(), "cupptx-lifecycle-"));
    const pidsFile = join(dir, "pids.json");
    const entered = join(dir, "entered");
    try {
      const result = await exec(process.execPath, [cli, "test", "--config", "tests/playwright/lifecycle/playwright.config.ts"], {
        cwd: root,
        timeout: 45_000,
        env: {
          ...process.env,
          PTICA_LIFECYCLE_MODE: mode,
          PTICA_LIFECYCLE_PIDS: pidsFile,
          PTICA_LIFECYCLE_ENTERED: entered,
          PTICA_LIFECYCLE_OUTPUT: join(dir, "results"),
        },
      }).then(
        ({ stdout, stderr }) => ({ code: 0, output: stdout + stderr }),
        (error) => ({ code: error.code, output: String(error.stdout) + String(error.stderr) }),
      );
      expect(result.code, result.output).toBe(mode === "success" ? 0 : 1);
      expect(existsSync(entered), result.output).toBe(mode !== "startup");
      expect(existsSync(`${entered}.continued`), result.output).toBe(mode !== "startup");
      if (mode === "failure") expect(result.output).toContain("意図した検証失敗");
      if (mode === "timeout") expect(result.output).toContain("Test timeout of 1000ms exceeded");
      if (mode === "startup") expect(result.output).toContain("Timed out waiting 2000ms from config.webServer");
      const pids = JSON.parse(readFileSync(pidsFile, "utf8")) as number[];
      expect(pids).toHaveLength(2);
      expect(pids.filter(running), result.output).toEqual([]);
    } finally {
      // 回帰した場合もテスト自身が意図的に作ったプロセスを残さない。
      if (existsSync(pidsFile))
        for (const pid of JSON.parse(readFileSync(pidsFile, "utf8")) as number[]) {
          if (running(pid)) process.kill(pid, "SIGKILL");
        }
      await rm(dir, { recursive: true, force: true });
    }
  },
  60_000,
);
