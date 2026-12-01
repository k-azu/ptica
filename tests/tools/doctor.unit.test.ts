import { spawnSync } from "node:child_process";
import { expect, it, vi } from "vitest";
import { doctor, versionMatches } from "../../tools/doctor.ts";
import { prepareValidator } from "../../tools/ooxml-validate/global-setup.ts";

it("miseのメジャー指定と固定版を区別する", () => {
  expect(versionMatches("v24.2.0\n", "24")).toBe(true);
  expect(versionMatches("v25.0.0", "24")).toBe(false);
  expect(versionMatches("11.0.8", "11.0.8")).toBe(true);
  expect(versionMatches("11.0.9", "11.0.8")).toBe(false);
});

vi.mock("node:fs", () => ({
  readFileSync: () => 'node = "24"\npnpm = "11.0.8"\ndotnet = "10.0.403"\nprek = "0.5.10"\n',
  existsSync: () => true,
}));
vi.mock("node:child_process", () => ({ spawnSync: vi.fn() }));
vi.mock("../../tools/ooxml-validate/global-setup.ts", () => ({ prepareValidator: vi.fn() }));

it("全件検証の環境診断は全ツールを確認し、SDKの準備はテスト開始時へ任せる", () => {
  const versions: Record<string, string> = { node: "v24.1.0", pnpm: "11.0.8", dotnet: "10.0.403", prek: "prek 0.5.10" };
  vi.mocked(spawnSync).mockImplementation((tool) => ({ status: 0, stdout: versions[tool]!, stderr: "" }) as ReturnType<typeof spawnSync>);
  vi.mocked(prepareValidator).mockClear();
  vi.mocked(spawnSync).mockClear();
  doctor(".", true, { toolsOnly: true });
  expect(vi.mocked(spawnSync).mock.calls.map(([tool]) => tool)).toEqual(["node", "pnpm", "dotnet", "prek"]);
  expect(prepareValidator).not.toHaveBeenCalled();
  doctor(".", true);
  expect(prepareValidator).toHaveBeenCalledExactlyOnceWith();
});
it("ビルドを省く環境診断でもツール不足を成功にしない", () => {
  vi.mocked(spawnSync).mockReturnValue({ status: 1, stdout: "", stderr: "" } as ReturnType<typeof spawnSync>);
  expect(() => doctor(".", true, { toolsOnly: true })).toThrow("pinned version");
});
