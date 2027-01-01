// Check tool versions and installed workspace dependencies.
// Run `pnpm doctor --integration` to include the Git hook tools and prepare the Open XML validator.

// Keep machine-specific diagnostics out of tracked files.
import { spawnSync } from "node:child_process";
import { existsSync, readFileSync } from "node:fs";
import { resolve } from "node:path";
import { prepareValidator } from "./ooxml-validate/global-setup.ts";

export function versionMatches(actual: string, required: string): boolean {
  const version = actual.trim().replace(/^v/, "");
  return version === required || (!required.includes(".") && version.startsWith(`${required}.`));
}

export function doctor(root: string, integration = false, options: { toolsOnly?: boolean } = {}): void {
  const config = readFileSync(resolve(root, "mise.toml"), "utf8");
  for (const tool of ["node", "pnpm", ...(integration ? ["dotnet", "prek"] : [])]) {
    const required = config.match(new RegExp(`^${tool} = "([^"\n]+)"`, "m"))?.[1];
    const run = spawnSync(tool, ["--version"], { cwd: root, encoding: "utf8", timeout: 15_000 });
    if (!required || run.status !== 0 || !versionMatches((run.stdout ?? "").replace(/^prek /, ""), required)) {
      throw new Error(
        `The pinned version of ${tool} is not available. Run mise install, then check again with mise exec -- pnpm doctor${integration ? " --integration" : ""}.`,
      );
    }
  }
  for (const pkg of ["vitest", "typescript", "oxlint", "oxfmt"]) {
    if (!existsSync(resolve(root, "node_modules", pkg, "package.json"))) {
      throw new Error("Dependencies are missing. Run mise exec -- pnpm install --frozen-lockfile.");
    }
  }
  // pnpm checkでは準備をVitestのglobalSetupへ集約する。単独の環境修復ではここで準備する。
  if (integration && !options.toolsOnly) prepareValidator();
}

if (import.meta.main) {
  try {
    doctor(process.cwd(), process.argv.includes("--integration"), { toolsOnly: process.argv.includes("--tools-only") });
    console.log("The verification environment is ready.");
  } catch (error) {
    console.error((error as Error).message);
    process.exitCode = 1;
  }
}
