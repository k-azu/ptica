import { runBrowserCheck } from "./cli.ts";

const [name, ...args] = process.argv.slice(2);
process.exitCode = runBrowserCheck(name, args);
