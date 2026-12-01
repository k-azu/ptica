// Exercise the subprocess boundary without connecting to a model provider.
import { expect, it } from "vitest";
import { runCli } from "./actor.ts";

it("ends piped input so a CLI receiving its prompt as an argument can begin the turn", async () => {
  const program = 'process.stdin.resume().on("end", () => process.stdout.write(process.argv[1]));';
  const { stdout } = await runCli(process.execPath, ["-e", program, "synthetic request"], process.cwd(), AbortSignal.timeout(4_000));
  expect(stdout).toBe("synthetic request");
});
