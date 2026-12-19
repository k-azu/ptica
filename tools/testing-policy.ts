// Run named verification suites and validate PPTX files produced by the current run.
// Use `pnpm verify --list` to see the suites or `pnpm verify sdk` to run one.

import { spawnSync } from "node:child_process";
import { globSync, statSync } from "node:fs";
import { resolve } from "node:path";
import { parseArgs } from "node:util";
import { printDecks } from "../tests/visual/powerpoint-check.ts";
import { runInGroup } from "./harness/process.ts";

export interface Check {
  evidence: string;
  args: string[];
  guardSeconds?: number;
  pptx?: { pattern: string; versions: string[] };
}
interface Suite {
  environment: "CI" | "Pinned inputs" | "Desktop PowerPoint" | "Publisher references" | "Live model";
  checks: Check[];
}

export const suites = {
  sdk: {
    environment: "CI",
    checks: [
      {
        evidence:
          "Document operations, extension contracts, archives and native OOXML against package assertions, schema snapshots and Open XML SDK",
        args: ["check"],
      },
      {
        evidence:
          "Public entry points, human/agent undo, and the UI packages' declarations and style sheets after installing the actual package tarballs in an empty project",
        args: ["package-check"],
      },
    ],
  },
  canvas: {
    environment: "CI",
    checks: [
      {
        evidence: "Chromium input, clipboard, IME, focus and saved document state; emitted packages against Office schemas",
        args: ["browser-check"],
        pptx: { pattern: "out/*.pptx", versions: ["Office2007", "Office2010"] },
      },
      { evidence: "Released editor objects against heap retention assertions", args: ["core-retention-check"], guardSeconds: 180 },
      { evidence: "Scripted references exercise the MCP usability tasks and their graders in Chromium", args: ["mcp-eval", "--reference"] },
      {
        evidence: "Scripted references satisfy the Japanese requests and their graders",
        args: ["mcp-eval", "--reference", "--language", "ja"],
      },
    ],
  },
  host: {
    environment: "CI",
    checks: [
      {
        evidence: "VS Code edits, persistence, undo and MCP against reopened host state; exported package against the Office schema",
        args: ["vscode:check"],
        guardSeconds: 540,
        pptx: { pattern: "out/vscode.pptx", versions: ["Office2007"] },
      },
      { evidence: "Reference host extension can be packaged as a VSIX", args: ["vscode:package"], guardSeconds: 180 },
    ],
  },
  print: {
    environment: "CI",
    checks: [
      ...Object.entries(printDecks).map(([id, deck]) => ({
        evidence: `Chromium screen vs Chromium PDF: ${id}`,
        args: ["visual", "self-test", deck, `out/visual-ci/${id}`],
        guardSeconds: 180,
      })),
      {
        evidence: "Exported media deck against the Office schema",
        args: ["visual", "pptx", printDecks.media, "out/media.pptx"],
        guardSeconds: 180,
        pptx: { pattern: "out/media.pptx", versions: ["Office2007"] },
      },
    ],
  },
  "mcp-usability": {
    environment: "Live model",
    checks: [
      {
        evidence: "A real model selects, edits, verifies and continues work on synthetic slide documents through MCP, three times per task",
        args: ["mcp-eval", "--repeat", "3"],
      },
    ],
  },
  imports: {
    environment: "Pinned inputs",
    checks: [
      {
        evidence: "Native XML text, media and documented diagnostics in fixed decks; saved edits and re-exported XML",
        args: ["import-pptx-check"],
      },
    ],
  },
  scale: {
    environment: "Pinned inputs",
    checks: [{ evidence: "Larger generated inputs with pinned bytes and round-trip expectations", args: ["test:import-scale"] }],
  },
  corpus: {
    environment: "Pinned inputs",
    checks: [
      {
        evidence: "Importer stability against reviewed Ptica model digests, diagnostics, counts and expected rejections",
        args: ["import-pptx-corpus-check"],
      },
    ],
  },
  desktop: {
    environment: "Desktop PowerPoint",
    checks: [
      {
        evidence: "Edit body text and a table cell in PowerPoint, save, reopen, and check text and layout against measured expectations",
        args: ["browser-check", "editing-layout-check"],
      },
      {
        evidence: "Chromium vs same-deck PowerPoint Slide.Export PNGs for appearance and PowerPoint PDF for line geometry",
        args: ["test:powerpoint"],
      },
      {
        evidence: "Edit an embedded chart workbook in desktop Office, save, reopen and verify both series in Ptica",
        args: ["test:powerpoint", "--edit-chart"],
      },
    ],
  },
  publications: {
    environment: "Publisher references",
    checks: [
      {
        evidence:
          "Import published PPTX and compare visible pages with the publisher's paired PDF, pinned by both digests and PDF producer",
        args: ["import-pptx-check", "--compare", "pdf"],
      },
    ],
  },
} satisfies Record<string, Suite>;

const root = resolve(import.meta.dirname, "..");
const groups: Record<string, Suite> = suites;
export const ciSuites = Object.keys(groups).filter((id) => groups[id]!.environment === "CI");
/**
 * The suites that .github/workflows/pinned-inputs.yml runs on pull requests and pushes to main. imports and corpus
 * download hash-pinned public files, so they stay out of `pnpm verify ci`, which runs offline.
 */
export const pinnedInputSuites = Object.keys(groups).filter((id) => groups[id]!.environment === "Pinned inputs");

export function pptxSnapshot(pattern: string, cwd = root): Map<string, string> {
  return new Map(
    globSync(pattern, { cwd })
      .sort()
      .map((file) => {
        const stat = statSync(resolve(cwd, file), { bigint: true });
        return [file, `${stat.ino}/${stat.mtimeNs}/${stat.ctimeNs}`] as const;
      }),
  );
}

type Run = (args: string[], guardSeconds?: number) => boolean;
const hangGuard = resolve(import.meta.dirname, "hang-guard.cjs");
function run(args: string[], guardSeconds?: number): boolean {
  // pnpm verify runs as a pnpm script, so npm_execpath names the pnpm that started it, even where PATH has another
  // or where only a shell could start pnpm by name (Windows).
  const pnpm = process.env.npm_execpath || "pnpm";
  const [executable, ...argv] = /\.[cm]?js$/i.test(pnpm) ? [process.execPath, pnpm, ...args] : [pnpm, ...args];
  if (!guardSeconds || process.platform === "win32") {
    const result = spawnSync(executable!, argv, { cwd: root, stdio: "inherit" });
    if (result.error) console.error(result.error.message);
    return result.status === 0;
  }
  const command = [executable, ...argv].join(" ");
  const result = runInGroup(executable!, argv, {
    cwd: root,
    // Pass NODE_OPTIONS in the child environment because GitHub Actions restricts it in GITHUB_ENV.
    env: {
      ...process.env,
      NODE_OPTIONS: `${process.env.NODE_OPTIONS ?? ""} --require ${hangGuard}`.trim(),
      HANG_GUARD_SECONDS: process.env.HANG_GUARD_SECONDS ?? String(Math.max(1, guardSeconds - 30)),
    },
    stdio: "inherit",
    timeout: guardSeconds * 1000,
    settle: 1000,
  });
  const leftovers = result.leftovers.map((line) => `  ${line}`).join("\n");
  if (result.timedOut) {
    console.error(`::error title=Check did not finish within ${guardSeconds} s::${command}`);
    console.error(`Processes left in the check's process group:\n${leftovers}`);
  } else if (leftovers) {
    // A descendant can hold CI output pipes open after the command exits.
    console.log(`::warning title=Processes remain after the check finished::${command}`);
    console.log(leftovers);
  } else if (result.error) console.error(result.error.message);
  return result.ok;
}

// Validate only exports written by this invocation, including any produced before a failing case.
export function runChecks(checks: Check[], fetch: boolean, execute: Run = run, snapshot = pptxSnapshot): boolean {
  let passed = true;
  for (const check of checks) {
    console.log(`\nChecking: ${check.evidence}`);
    const before = check.pptx && snapshot(check.pptx.pattern);
    const ok = execute(fetch ? [...check.args, "--fetch"] : check.args, check.guardSeconds);
    console.log(`${ok ? "PASS" : "FAIL"} pnpm ${check.args.join(" ")}`);
    if (!ok) passed = false;
    if (!check.pptx || !before) continue;
    const files = [...snapshot(check.pptx.pattern)].filter(([file, stamp]) => before.get(file) !== stamp).map(([file]) => file);
    if (!files.length) {
      console.error(`FAIL No new PPTX output matching ${check.pptx.pattern} to validate.`);
      passed = false;
      continue;
    }
    for (const version of check.pptx.versions) {
      const valid = execute(["validate-pptx", "--version", version, ...files], 180);
      console.log(`${valid ? "PASS" : "FAIL"} Open XML SDK, ${version}, ${files.length} current exports`);
      if (!valid) passed = false;
    }
  }
  return passed;
}

if (import.meta.main) {
  const { values, positionals } = parseArgs({ options: { list: { type: "boolean" }, fetch: { type: "boolean" } }, allowPositionals: true });
  const [id] = positionals;
  if (
    positionals.length > 1 ||
    (id && id !== "ci" && !Object.hasOwn(groups, id)) ||
    (values.fetch && (!id || !["imports", "corpus", "publications"].includes(id)))
  ) {
    throw new Error("Use pnpm verify [ci | suite] [--list]. Use --fetch only with imports, corpus or publications.");
  }
  const selected = id && id !== "ci" ? [id] : !id && values.list ? Object.keys(groups) : ciSuites;
  let ok = true;
  for (const key of selected) {
    const suite = groups[key]!;
    console.log(`\n${key} [${suite.environment}]`);
    if (values.list) {
      for (const check of suite.checks) console.log(`  ${check.evidence}  (pnpm ${check.args.join(" ")})`);
    } else if (!runChecks(suite.checks, !!values.fetch)) ok = false;
  }
  process.exitCode = ok ? 0 : 1;
}
