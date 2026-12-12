// Compare two MCP usability reports, pairing each task's attempts: pnpm mcp-eval:compare <before.json> <after.json>
import { readFileSync } from "node:fs";
import { compareReports, formatComparison, type Report } from "./comparison.ts";

const [beforePath, afterPath] = process.argv.slice(2);
if (!beforePath || !afterPath) throw new Error("Usage: pnpm mcp-eval:compare <before/report.json> <after/report.json>");
const read = (path: string) => JSON.parse(readFileSync(path, "utf8")) as Report;
const comparison = compareReports(read(beforePath), read(afterPath));
console.log(formatComparison(comparison));
if (comparison.conditionDifferences.length || comparison.total.pairs === 0) process.exitCode = 1;
