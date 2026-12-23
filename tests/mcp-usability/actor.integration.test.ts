// Exercise the subprocess boundary without connecting to a model provider.
import { expect, it } from "vitest";
import { runCli, trialPrompts } from "./actor.ts";

it("ends piped input so a CLI receiving its prompt as an argument can begin the turn", async () => {
  const program = 'process.stdin.resume().on("end", () => process.stdout.write(process.argv[1]));';
  const { stdout } = await runCli(process.execPath, ["-e", program, "synthetic request"], process.cwd(), AbortSignal.timeout(4_000));
  expect(stdout).toBe("synthetic request");
});

it("gives every request of a task before the trial, whether or not the actor reaches the second one", () => {
  const condition = { language: "en", skill: false } as const;
  const requests = trialPrompts("same-request", condition).map(({ request }) => request);
  expect(requests).toEqual([expect.stringContaining("Updated weekly."), expect.stringContaining("Updated monthly.")]);
  expect(trialPrompts("alternatives", condition)).toHaveLength(1);
  expect(trialPrompts("precise-cell", condition)).toHaveLength(1);
});
