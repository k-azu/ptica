import { runBrowserCheck } from "../playwright/cli.ts";
import { runVisual } from "./commands.ts";

const args = process.argv.slice(2);
process.exitCode = args[0] === "pptx" ? await runVisual(args) : runBrowserCheck("visual", args);
