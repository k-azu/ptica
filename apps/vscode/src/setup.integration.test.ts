import { chmod, mkdir, mkdtemp, readFile, rm, stat, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { expect, it, vi } from "vitest";
import { planSetup, setupAI, setupNotice } from "./setup.ts";

vi.mock("vscode", () => import("../../../tests/fixtures/vscode-l10n.ts"));

const agents = ".agents/skills/ptica/SKILL.md",
  claude = ".claude/skills/ptica/SKILL.md",
  helper = ".ptica/bin/mcp.cjs";
const state = ".ptica/setup-state.json";
const skill = "---\nname: ptica\ndescription: スライド編集\n---\n本文\n";
const bundle = new Uint8Array([1, 2]);
async function workspace(
  run: (root: string, write: (path: string, text: string) => Promise<void>, read: (path: string) => Promise<string>) => Promise<void>,
) {
  const root = await mkdtemp(join(tmpdir(), "ptica-setup-"));
  try {
    await run(
      root,
      async (path, text) => {
        await mkdir(dirname(join(root, path)), { recursive: true });
        await writeFile(join(root, path), text);
      },
      (path) => readFile(join(root, path), "utf8"),
    );
  } finally {
    await rm(root, { recursive: true, force: true });
  }
}

it("初回に配布内容を記録し、再実行で未変更のSkill・ヘルパーだけ更新する", async () => {
  await workspace(async (root, write, read) => {
    await write(".codex/config.toml", 'model = "chosen-model"\n');
    await write(".mcp.json", JSON.stringify({ mcpServers: { existing: { command: "example" } } }));
    const first = await setupAI(root, bundle, skill);
    expect(first.entries.every((e) => e.status === "created")).toBe(true);
    const toml = await read(".codex/config.toml");
    expect(toml).toContain('model = "chosen-model"');
    expect(JSON.parse(await read(".mcp.json")).mcpServers.existing.command).toBe("example");
    expect(Object.keys(JSON.parse(await read(state)).hashes)).toHaveLength(5);
    await write(agents, "カスタマイズ");
    const result = await setupAI(root, new Uint8Array([3]), `${skill}新機能\n`);
    expect(result.entries).toContainEqual({
      path: agents,
      status: "preserved",
      reason: "modified",
      candidate: `.ptica/updates/${agents}`,
    });
    expect(result.entries).toContainEqual({ path: claude, status: "updated" });
    expect(result.entries).toContainEqual({ path: helper, status: "updated" });
    expect(await read(agents)).toBe("カスタマイズ");
    expect(await read(claude)).toBe(`${skill}新機能\n`);
    expect(await read(`.ptica/updates/${agents}`)).toBe(`${skill}新機能\n`);
    expect(await readFile(join(root, helper))).toEqual(Buffer.from([3]));
    expect(await read(".codex/config.toml")).toBe(toml);
    expect((await read(".gitignore")).match(/ptica/g)).toHaveLength(1);
  });
});

it("履歴がない旧ワークスペースは異なる内容を保持し、同じ内容だけ管理対象に取り込む", async () => {
  await workspace(async (root, write, read) => {
    await write(agents, "旧版か手編集か不明");
    await write(claude, skill);
    await write(helper, "既存のヘルパー");
    const first = await setupAI(root, bundle, skill);
    expect(first.entries.find((e) => e.path === agents)?.reason).toBe("untracked");
    expect(first.entries.find((e) => e.path === helper)?.reason).toBe("untracked");
    expect(first.entries.find((e) => e.path === claude)?.status).toBe("unchanged");
    expect(JSON.parse(await read(state)).hashes[agents]).toBeUndefined();
    await setupAI(root, bundle, "新版");
    expect(await read(agents)).toBe("旧版か手編集か不明");
    expect(await read(helper)).toBe("既存のヘルパー");
    expect(await read(claude)).toBe("新版");
  });
});

it("保持したSkillの更新候補は更新され、配布内容への復帰後は再び自動更新できる", async () => {
  await workspace(async (root, write, read) => {
    await setupAI(root, bundle, "v1");
    await write(agents, "custom");
    await setupAI(root, bundle, "v2");
    await setupAI(root, bundle, "v3");
    expect(await read(agents)).toBe("custom");
    expect(await read(`.ptica/updates/${agents}`)).toBe("v3");
    await write(agents, "v1");
    expect((await setupAI(root, bundle, "v3")).entries.find((e) => e.path === agents)?.status).toBe("updated");
    await expect(read(`.ptica/updates/${agents}`)).rejects.toMatchObject({ code: "ENOENT" });
    expect((await setupAI(root, bundle, "v3")).entries.every((e) => e.status === "unchanged")).toBe(true);
  });
});

it("ワークスペース移動後は未変更のptica接続だけ更新し他の設定を保持する", async () => {
  await workspace(async (root, write, read) => {
    await setupAI(root, bundle, skill);
    const json = JSON.parse(await read(".mcp.json"));
    json.mcpServers.other = { command: "other" };
    await write(".mcp.json", JSON.stringify(json));
    await write(
      ".codex/config.toml",
      `model = "custom-model"\n${await read(".codex/config.toml")}\n[mcp_servers.other]\ncommand = "other"\n`,
    );
    const relocated = join(root, "moved");
    await mkdir(relocated);
    for (const path of [state, ".mcp.json", ".codex/config.toml", agents, claude, helper]) {
      await mkdir(dirname(join(relocated, path)), { recursive: true });
      await writeFile(join(relocated, path), await readFile(join(root, path)));
    }
    const result = await setupAI(relocated, bundle, skill);
    expect(result.entries.find((e) => e.path === ".mcp.json")?.status).toBe("updated");
    expect(result.entries.find((e) => e.path === ".codex/config.toml")?.status).toBe("updated");
    const movedJson = JSON.parse(await readFile(join(relocated, ".mcp.json"), "utf8"));
    expect(movedJson.mcpServers.ptica.args).toContain(relocated);
    expect(movedJson.mcpServers.other).toEqual({ command: "other" });
    const movedToml = await readFile(join(relocated, ".codex/config.toml"), "utf8");
    expect(movedToml).toContain('model = "custom-model"');
    expect(movedToml).toContain('[mcp_servers.other]\ncommand = "other"');
    expect(movedToml).toContain(JSON.stringify(relocated));
  });
});

it("ptica接続のカスタマイズ・子テーブルを保持し、更新候補でも他サーバーを残す", async () => {
  await workspace(async (root, write, read) => {
    await setupAI(root, bundle, skill);
    const json = JSON.parse(await read(".mcp.json"));
    json.mcpServers.ptica.env = { CUSTOM: "keep" };
    json.mcpServers.other = { command: "other" };
    await write(".mcp.json", JSON.stringify(json));
    const toml = `${await read(".codex/config.toml")}\n[mcp_servers."ptica".env]\nCUSTOM = "keep"\n`;
    await write(".codex/config.toml", toml);
    const result = await setupAI(root, bundle, "v2");
    expect(result.entries.filter((e) => e.reason === "modified").map((e) => e.path)).toEqual([".mcp.json", ".codex/config.toml"]);
    expect(JSON.parse(await read(".mcp.json"))).toEqual(json);
    expect(await read(".codex/config.toml")).toBe(toml);
    expect(JSON.parse(await read(".ptica/updates/.mcp.json")).mcpServers.other).toEqual({ command: "other" });
  });
});

it("履歴の破損を通知し、不明な既存内容は上書きしない", async () => {
  await workspace(async (root, write, read) => {
    await setupAI(root, bundle, skill);
    await write(state, "{broken");
    const result = await setupAI(root, new Uint8Array([9]), "v2");
    expect(result.warnings).toHaveLength(1);
    expect(result.entries.find((e) => e.path === agents)?.reason).toBe("untracked");
    expect(await read(agents)).toBe(skill);
    expect(setupNotice(result).warning).toBe(true);
  });
});

it("不正な共有設定は書き込み前に拒否する", async () => {
  await workspace(async (root, write, read) => {
    await write(".mcp.json", "{broken");
    await expect(setupAI(root, bundle, skill)).rejects.toMatchObject({ code: "invalid-mcp-config" });
    await expect(read(helper)).rejects.toMatchObject({ code: "ENOENT" });
    expect(await read(".mcp.json")).toBe("{broken");
  });
});

it("通知で件数と保持理由を示し、詳細で候補と手動更新・再接続を案内する", () => {
  const notice = setupNotice({
    entries: [
      { path: helper, status: "updated" },
      { path: agents, status: "preserved", reason: "modified", candidate: "candidate-a" },
      { path: claude, status: "preserved", reason: "untracked", candidate: "candidate-b" },
    ],
    warnings: [],
  });
  expect(notice.message).toContain("Updated: 1");
  expect(notice.message).toContain("Preserved: 2");
  expect(notice.warning).toBe(true);
  expect(notice.details).toContain("modified since the previous installation");
  expect(notice.details).toContain("no installation history");
  expect(notice.details).toContain("candidate-a");
  expect(notice.details).toContain("merge the desired changes");
  expect(setupNotice({ entries: [{ path: agents, status: "unchanged" }], warnings: [] }).warning).toBe(false);
});

it("引用符つきテーブル・コメント・CRLFの既存設定を重複追加せず保持する", async () => {
  await workspace(async (root, write, read) => {
    const toml =
      'model = "custom"\r\n[mcp_servers."ptica"] # 接続\r\ncommand = "custom"\r\n\r\n[mcp_servers.other]\r\ncommand = "other"\r\n';
    await write(".codex/config.toml", toml);
    const result = await setupAI(root, bundle, skill);
    expect(result.entries.find((e) => e.path === ".codex/config.toml")?.reason).toBe("untracked");
    expect(await read(".codex/config.toml")).toBe(toml);
    const candidate = await read(".ptica/updates/.codex/config.toml");
    expect(candidate.match(/\[mcp_servers\.ptica\]/g)).toHaveLength(1);
    expect(candidate).toContain('[mcp_servers.other]\r\ncommand = "other"');
  });
});

it("手動で最新版を適用した対象を管理対象へ戻し、削除された対象も再作成する", async () => {
  await workspace(async (root, write, read) => {
    await write(agents, "unknown");
    await setupAI(root, bundle, "v1");
    await write(agents, "v1");
    expect((await setupAI(root, bundle, "v1")).entries.find((e) => e.path === agents)?.status).toBe("unchanged");
    await rm(join(root, claude));
    const result = await setupAI(root, bundle, "v2");
    expect(result.entries.find((e) => e.path === agents)?.status).toBe("updated");
    expect(result.entries.find((e) => e.path === claude)?.status).toBe("created");
    expect(await read(agents)).toBe("v2");
  });
});

it("複数行文字列の設定例を本物の接続設定として変更しない", async () => {
  await workspace(async (root, write, read) => {
    const example = 'developer_instructions = """\n設定例:\n[mcp_servers.ptica]\ncommand = \\"example\\"\n"""\n';
    await write(".codex/config.toml", example);
    const first = await setupAI(root, bundle, skill);
    expect(first.entries.find((e) => e.path === ".codex/config.toml")?.status).toBe("created");
    expect(await read(".codex/config.toml")).toContain(example);
    expect((await read(".codex/config.toml")).match(/\[mcp_servers.ptica\]/g)).toHaveLength(2);
    expect((await setupAI(root, bundle, skill)).entries.find((e) => e.path === ".codex/config.toml")?.status).toBe("unchanged");
  });
});

it.skipIf(process.platform === "win32")("更新で既存ファイルのアクセス権を広げない", async () => {
  await workspace(async (root) => {
    await setupAI(root, bundle, "v1");
    await chmod(join(root, agents), 0o640);
    await setupAI(root, bundle, "v2");
    expect((await stat(join(root, agents))).mode & 0o777).toBe(0o640);
    expect((await stat(join(root, state))).mode & 0o777).toBe(0o600);
  });
});

it("plans what it writes without writing, and says whether a client in the project is connected", async () => {
  await workspace(async (root, write, read) => {
    await write(".mcp.json", JSON.stringify({ mcpServers: { existing: { command: "example" } } }));
    await write(agents, "The person's own");
    const plan = await planSetup(root, bundle, skill);
    expect(plan.files.map(({ path, exists }) => [path, exists])).toEqual([
      [helper, false],
      [".mcp.json", true],
      [".codex/config.toml", false],
      [`.ptica/updates/${agents}`, false],
      [claude, false],
      [".gitignore", false],
      [state, false],
    ]);
    expect(plan.connected).toBe(false);
    await expect(read(helper)).rejects.toMatchObject({ code: "ENOENT" });
    await setupAI(root, bundle, skill);
    for (const { path, content } of plan.files) expect(await readFile(join(root, path))).toEqual(Buffer.from(content));
    const next = await planSetup(root, bundle, skill);
    // The person's own skill keeps its candidate.
    expect(next.files.map(({ path, exists }) => [path, exists])).toEqual([
      [`.ptica/updates/${agents}`, true],
      [state, true],
    ]);
    expect(next.connected).toBe(true);
    // One client is enough.
    await write(".mcp.json", "{}");
    expect((await planSetup(root, bundle, skill)).connected).toBe(true);
    await write(".codex/config.toml", "");
    expect((await planSetup(root, bundle, skill)).connected).toBe(false);
  });
});
