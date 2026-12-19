// Report the active handles of a Node verification script that exceeds its deadline.
// pnpm verify (tools/testing-policy.ts) preloads it through NODE_OPTIONS for each check that has a deadline.
// HANG_GUARD_SECONDS controls the diagnostic timer.

const seconds = Number(process.env.HANG_GUARD_SECONDS ?? 180);
// NODE_OPTIONS は pnpm や開発サーバーにも引き継がれる。検証のスクリプト（tools/ の .ts）にだけ効かせる。
const target = /[\\/]tools[\\/].+\.ts$/.test(process.argv[1] ?? "");
const timer =
  target &&
  setTimeout(() => {
    const describe = (h) => {
      const name = h?.constructor?.name ?? typeof h;
      if (name === "ChildProcess")
        return `${name} pid=${h.pid} exitCode=${h.exitCode} signal=${h.signalCode} ${h.spawnargs?.join(" ").slice(0, 160)}`;
      if (name === "Socket" || name === "Pipe")
        return `${name} fd=${h._handle?.fd} readable=${h.readable} writable=${h.writable} destroyed=${h.destroyed}`;
      if (name === "Timeout") return `${name} ${String(h._onTimeout).replace(/\s+/g, " ").slice(0, 120)}`;
      return name;
    };
    console.error(`::error title=Check did not finish within ${seconds} s::${process.argv.slice(1).join(" ")}`);
    console.error("Remaining handles:");
    for (const h of process._getActiveHandles()) console.error(`  ${describe(h)}`);
    for (const r of process._getActiveRequests()) console.error(`  request ${r?.constructor?.name}`);
    process.exit(124);
  }, seconds * 1000);
// このタイマーだけでは終了を妨げない。
if (timer) timer.unref();
