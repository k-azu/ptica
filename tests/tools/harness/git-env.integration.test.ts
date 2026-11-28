import { expect, it } from "vitest";
import { verificationEnvironment } from "../../../tools/harness/git-env.ts";

it("Gitが指定するローカル環境だけを取り除き、元の環境と他のツール設定を保つ", () => {
  const env: NodeJS.ProcessEnv = {
    ...process.env,
    GIT_DIR: ".git",
    GIT_INDEX_FILE: "index.fixture",
    GIT_WORK_TREE: ".",
    EXAMPLE_TOOL_OPTION: "keep",
  };
  const clean = verificationEnvironment(env);
  expect(clean.GIT_DIR).toBeUndefined();
  expect(clean.GIT_INDEX_FILE).toBeUndefined();
  expect(clean.GIT_WORK_TREE).toBeUndefined();
  expect(clean.PATH).toBe(env.PATH);
  expect(clean.EXAMPLE_TOOL_OPTION).toBe("keep");
  expect(env.GIT_DIR).toBe(".git");
});
