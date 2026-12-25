import { createHash, randomUUID } from "node:crypto";
import { mkdir, readFile, rename, rm, stat, writeFile } from "node:fs/promises";
import { dirname, join } from "node:path";
import { OperationError } from "@ptica/extension-office/model";
import * as vscode from "vscode";

export interface SetupEntry {
  path: string;
  status: "created" | "updated" | "unchanged" | "preserved";
  reason?: "modified" | "untracked";
  candidate?: string;
}
export interface SetupResult {
  entries: SetupEntry[];
  warnings: string[];
}
interface SetupState {
  version: 1;
  hashes: Record<string, string>;
}
const statePath = ".ptica/setup-state.json";
const hash = (value: string | Uint8Array): string => createHash("sha256").update(value).digest("hex");

/** What a setup does to the project, worked out from the files that are there now. */
export interface SetupPlan extends SetupResult {
  /** What it writes, in this order, by paths from the root of the project. */
  files: { path: string; content: string | Uint8Array; exists: boolean }[];
  /** Candidates of an earlier setup that its files made up for. */
  settled: string[];
  /** Whether the settings of an AI client in the project have the connection already. */
  connected: boolean;
}

/** Reads the project and writes nothing. The setup keeps the settings and skills that the person changed. */
export async function planSetup(root: string, bundle: Uint8Array, skill: string): Promise<SetupPlan> {
  const plan: SetupPlan = { entries: [], warnings: [], files: [], settled: [], connected: false };
  const stateBytes = await readOptional(join(root, statePath));
  const state = readState(stateBytes, plan.warnings);
  const helper = ".ptica/bin/mcp.cjs";
  const config = { command: "node", args: [join(root, helper), "--workspace", root] };
  const jsonPath = ".mcp.json",
    tomlPath = ".codex/config.toml";
  const previous = await readOptional(join(root, jsonPath));
  const json = previous === null ? {} : readConfig(previous.toString("utf8"));
  if (!record(json) || (json.mcpServers !== undefined && !record(json.mcpServers)))
    throw new OperationError("invalid-mcp-config", "Invalid .mcp.json format.");
  const servers = (json.mcpServers ?? {}) as Record<string, unknown>;
  const existingConfig = Object.hasOwn(servers, "ptica") ? canonical(servers.ptica) : null;
  const nextJson = `${JSON.stringify({ ...json, mcpServers: { ...servers, ptica: config } }, null, 2)}\n`;
  const previousToml = await readOptional(join(root, tomlPath));
  const toml = previousToml?.toString("utf8") ?? "";
  const section = pticaSection(toml);
  const desiredSection = `[mcp_servers.ptica]\ncommand = "node"\nargs = ${JSON.stringify(config.args)}\n`;
  const nextToml =
    section.start === undefined
      ? `${toml.trimEnd()}\n\n${desiredSection}`
      : `${toml.slice(0, section.start)}${desiredSection}${toml.slice(section.end)}`;
  plan.connected = existingConfig !== null || section.value !== null;

  const own = async (path: string, content: string | Uint8Array) => {
    const current = await readOptional(join(root, path));
    await install({ path, current, desired: content, file: content, exists: current !== null });
  };
  await own(helper, bundle);
  // Of the files that others write to as well, only the part of Ptica is compared.
  await install({ path: jsonPath, current: existingConfig, desired: canonical(config), file: nextJson, exists: previous !== null });
  await install({ path: tomlPath, current: section.value, desired: desiredSection, file: nextToml, exists: previousToml !== null });
  for (const path of [".agents/skills/ptica/SKILL.md", ".claude/skills/ptica/SKILL.md"]) await own(path, skill);

  const ignored = await readOptional(join(root, ".gitignore")),
    ignore = ignored?.toString("utf8") ?? "";
  if (!ignore.split(/\r?\n/).some((line) => line === ".ptica/" || line === "/.ptica/"))
    plan.files.push({ path: ".gitignore", content: `${ignore.trimEnd()}\n/.ptica/\n`, exists: ignored !== null });
  plan.files.push({ path: statePath, content: `${JSON.stringify(state, null, 2)}\n`, exists: stateBytes !== null });
  return plan;

  /** `current` and `desired` are the content that Ptica owns in the file, and `file` is the whole of it. */
  async function install({
    path,
    current,
    desired,
    file,
    exists,
  }: {
    path: string;
    current: string | Uint8Array | null;
    desired: string | Uint8Array;
    file: string | Uint8Array;
    exists: boolean;
  }): Promise<void> {
    const wanted = hash(desired),
      actual = current === null ? undefined : hash(current),
      previous = state.hashes[path];
    const candidate = join(".ptica/updates", path);
    const waiting = (await readOptional(join(root, candidate))) !== null;
    if (actual !== undefined && actual !== wanted && actual !== previous) {
      plan.files.push({ path: candidate, content: file, exists: waiting });
      plan.entries.push({ path, status: "preserved", reason: previous ? "modified" : "untracked", candidate });
      return;
    }
    const status = actual === undefined ? "created" : actual === wanted ? "unchanged" : "updated";
    if (status !== "unchanged") plan.files.push({ path, content: file, exists });
    state.hashes[path] = wanted;
    if (waiting) plan.settled.push(candidate);
    plan.entries.push({ path, status });
  }
}

export async function setupAI(root: string, bundle: Uint8Array, skill: string): Promise<SetupResult> {
  const { files, settled, entries, warnings } = await planSetup(root, bundle, skill);
  for (const { path, content } of files) await atomicWrite(join(root, path), content);
  for (const path of settled) await rm(join(root, path), { force: true });
  return { entries, warnings };
}

/** The message is a summary. The details, for the log, have the result of each file and the candidates for an update. */
export function setupNotice(result: SetupResult): { message: string; details: string; warning: boolean } {
  const labels = { created: "Created", updated: "Updated", unchanged: "Current", preserved: "Preserved" };
  const count = (status: keyof typeof labels) => result.entries.filter((e) => e.status === status).length;
  const preserved = count("preserved") > 0;
  return {
    message: [
      vscode.l10n.t(
        "AI integration: Created: {0}, Updated: {1}, Current: {2}, Preserved: {3}.",
        count("created"),
        count("updated"),
        count("unchanged"),
        count("preserved"),
      ),
      ...(preserved ? [vscode.l10n.t("Existing customizations or untracked files were preserved.")] : []),
      ...(result.warnings.length ? [vscode.l10n.t("Update history could not be verified.")] : []),
      vscode.l10n.t("Reconnect MCP in your AI client."),
    ].join(" "),
    warning: preserved || result.warnings.length > 0,
    details: [
      "AI integration setup",
      "Update files that match the previous installation. Record existing files that already match the latest version.",
      "Only the Ptica connection in shared configuration files is managed. Other servers and model settings are preserved.",
      ...result.warnings,
      ...result.entries.map(
        (e) =>
          `${labels[e.status]}: ${e.path}${e.reason === "modified" ? " (modified since the previous installation)" : e.reason === "untracked" ? " (no installation history)" : ""}${e.candidate ? `\n  Update candidate: ${e.candidate}` : ""}`,
      ),
      ...(preserved
        ? [
            "Compare each preserved file with its update candidate and merge the desired changes. Running setup again will recognize files that match the distribution.",
          ]
        : []),
      "Reconnect MCP in your AI client to load the updated helper and settings.",
    ].join("\n"),
  };
}

/** 自分が生成する単純なテーブルだけを更新する。子テーブルもあれば比較対象に加えて保護する。 */
function pticaSection(toml: string): { value: string | null; start?: number; end?: number } {
  // 複数行の説明文字列に含まれる設定例を、本物のテーブルとして書き換えない。
  const strings = [...toml.matchAll(/"""(?:\\[\s\S]|(?!""")[^\\])*"""|'''[\s\S]*?'''|"(?:\\[^\r\n]|[^"\\\r\n])*"|'[^'\r\n]*'|#[^\r\n]*/g)];
  const headers = [...toml.matchAll(/^[\t ]*\[[^\r\n]+\][\t ]*(?:#[^\r\n]*)?(?:\r?\n|$)/gm)].filter(
    (header) => !strings.some((s) => s.index <= header.index && header.index < s.index + s[0].length),
  );
  const prefix = String.raw`\[\s*(?:mcp_servers|"mcp_servers"|'mcp_servers')\s*\.\s*(?:ptica|"ptica"|'ptica')\s*`;
  const own = new RegExp(`^\\s*${prefix}(?:\\]|\\.)`),
    parent = new RegExp(`^\\s*${prefix}\\]`);
  const sections = headers.flatMap((header, index) =>
    own.test(header[0])
      ? [
          {
            start: header.index,
            end: headers[index + 1]?.index ?? toml.length,
            parent: parent.test(header[0]),
          },
        ]
      : [],
  );
  const top = sections.find((s) => s.parent);
  return { ...top, value: sections.length ? sections.map((s) => `${toml.slice(s.start, s.end).trimEnd()}\n`).join("\n") : null };
}
function record(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === "object" && !Array.isArray(value);
}
function canonical(value: unknown): string {
  const sort = (v: unknown): unknown =>
    Array.isArray(v)
      ? v.map(sort)
      : record(v)
        ? Object.fromEntries(
            Object.keys(v)
              .sort()
              .map((k) => [k, sort(v[k])]),
          )
        : v;
  return JSON.stringify(sort(value));
}
function readConfig(text: string): unknown {
  try {
    return JSON.parse(text);
  } catch (error) {
    throw new OperationError("invalid-mcp-config", `Invalid .mcp.json format: ${(error as Error).message}`, { cause: error });
  }
}
function readState(bytes: Buffer | null, warnings: string[]): SetupState {
  if (bytes !== null) {
    try {
      const state: unknown = JSON.parse(bytes.toString("utf8"));
      if (
        record(state) &&
        state.version === 1 &&
        record(state.hashes) &&
        Object.values(state.hashes).every((v) => typeof v === "string" && /^[0-9a-f]{64}$/.test(v))
      )
        return state as unknown as SetupState;
    } catch {
      /* A broken history is no ground to overwrite what is there. */
    }
    warnings.push(`Could not read ${statePath}. Existing files with different content were preserved.`);
  }
  return { version: 1, hashes: {} };
}
async function atomicWrite(path: string, content: string | Uint8Array): Promise<void> {
  await mkdir(dirname(path), { recursive: true });
  const temp = `${path}.${randomUUID()}.ptica-tmp`;
  try {
    const existing = await stat(path).catch((error: NodeJS.ErrnoException) => {
      if (error.code === "ENOENT") return undefined;
      throw error;
    });
    await writeFile(temp, content, { mode: existing ? existing.mode & 0o777 : 0o600 });
    await rename(temp, path);
  } finally {
    await rm(temp, { force: true });
  }
}
async function readOptional(path: string): Promise<Buffer | null> {
  try {
    return await readFile(path);
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT") return null;
    throw error;
  }
}
