import { spawn } from "node:child_process";
import { writeFileSync } from "node:fs";
import { createServer } from "node:http";
import type { AddressInfo } from "node:net";

// 親だけkillしても孫がstderrを保持する、CIで観測した終了漏れを再現する。
const child = spawn(process.execPath, ["-e", 'process.on("SIGTERM", () => {}); setInterval(() => {}, 1000);'], {
  stdio: ["ignore", "ignore", "inherit"],
});
child.on("spawn", () => {
  writeFileSync(process.env.PTICA_LIFECYCLE_PIDS!, JSON.stringify([process.pid, child.pid]));
  const server = createServer((_req, res) => res.end("検証用サーバー"));
  server.listen(0, "127.0.0.1", () => console.log(`http://localhost:${(server.address() as AddressInfo).port}/`));
});
