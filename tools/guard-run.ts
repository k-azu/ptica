// CIで検証を実行するラッパー。検証が終わらないときや、終わった後にプロセスが残るとき、手がかりを出して止める
// usage: node tools/guard-run.ts <command> [args...]
//
// - 子に tools/hang-guard.cjs を読み込ませる。GitHub Actions は $GITHUB_ENV で NODE_OPTIONS を設定できないため、
//   ここで子の環境に渡す。検証のプロセスが150秒で終わらなければ、残っているハンドルを出して失敗する
// - 180秒で終わらなければ、検証のプロセスグループのプロセスを出して止める
// - 検証が終わった後もそのプロセスグループに残るプロセスは、出力を開いたままCIの手順を終わらせないことがある。
//   一覧を警告として出してから止める
import { execFileSync, spawn } from "node:child_process";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";

const [command, ...args] = process.argv.slice(2);
if (!command) throw new Error("usage: node tools/guard-run.ts <command> [args...]");
const guard = resolve(fileURLToPath(new URL(".", import.meta.url)), "hang-guard.cjs");
const limitSeconds = Number(process.env.GUARD_RUN_SECONDS ?? 180);

/** 検証のプロセスグループに残っているプロセス。検証は新しいグループで起動するので、CIの手順のシェルを含まない。 */
function leftovers(group: number): string[] {
  try {
    return execFileSync("ps", ["-o", "pid=,ppid=,stat=,etime=,args=", "-g", String(group)])
      .toString()
      .trim()
      .split("\n")
      .filter(Boolean)
      .map((line) => line.trim().slice(0, 200));
  } catch {
    // ps は該当するプロセスがないと失敗する。
    return [];
  }
}

function stop(group: number): void {
  try {
    process.kill(-group, "SIGKILL");
  } catch {}
}

const child = spawn(command, args, {
  stdio: "inherit",
  detached: true,
  env: {
    ...process.env,
    NODE_OPTIONS: `${process.env.NODE_OPTIONS ?? ""} --require ${guard}`.trim(),
    HANG_GUARD_SECONDS: process.env.HANG_GUARD_SECONDS ?? String(Math.max(1, limitSeconds - 30)),
  },
});
const timer = setTimeout(() => {
  console.error(`::error title=検証が${limitSeconds}秒で終わりません::${[command, ...args].join(" ")}`);
  console.error(
    `検証のプロセスグループに残っているプロセス:\n${leftovers(child.pid!)
      .map((line) => `  ${line}`)
      .join("\n")}`,
  );
  stop(child.pid!);
  process.exit(124);
}, limitSeconds * 1000);
child.on("exit", (code, signal) => {
  clearTimeout(timer);
  // 終了の直後は子の後始末が続いていることがある。少し待ってから残りを調べる。
  setTimeout(() => {
    const rest = leftovers(child.pid!);
    if (rest.length) {
      console.log(`::warning title=検証の終了後にプロセスが残っています::${[command, ...args].join(" ")}`);
      console.log(rest.map((line) => `  ${line}`).join("\n"));
      stop(child.pid!);
    }
    process.exit(code ?? (signal ? 1 : 0));
  }, 1000);
});
