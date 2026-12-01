// Check the reported licenses of production dependencies against the project's allowlist.
// Run `pnpm check-licenses`.

import { execFileSync } from "node:child_process";

const ALLOWED = new Set(["MIT", "BSD-2-Clause", "BSD-3-Clause", "Apache-2.0", "ISC", "0BSD"]);
// MPL-2.0 などは個別に判断して、ここに理由と一緒に追加する。
const EXCEPTIONS = new Map<string, string>();

interface LicenseEntry {
  name: string;
  versions: string[];
}

const out = execFileSync("pnpm", ["licenses", "list", "--prod", "--json", "--recursive"], { encoding: "utf8" });
const byLicense = JSON.parse(out || "{}") as Record<string, LicenseEntry[]>;

let failed = false;
for (const [license, pkgs] of Object.entries(byLicense)) {
  for (const pkg of pkgs) {
    if (pkg.name.startsWith("@ptica/")) continue;
    const ok = ALLOWED.has(license) || EXCEPTIONS.has(pkg.name);
    console.log(`${ok ? "ok " : "NG "} ${license.padEnd(14)} ${pkg.name}@${pkg.versions.join(",")}`);
    if (!ok) failed = true;
  }
}
if (failed) {
  console.error("\nSome dependencies use licenses that are not allowed.");
  process.exit(1);
}
