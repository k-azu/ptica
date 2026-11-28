# Repository tools

Run commands from the repository root with the tool versions in `mise.toml`. Use `pnpm verify --list` to choose a verification suite. The [verification guide](../docs/verification.md) explains what each comparison establishes.

## If NuGet restore times out

`pnpm doctor --integration` restores the Open XML validator's locked NuGet packages on its first build. If it stalls during restore, test connectivity to the feed from the same shell.

```sh
curl -4 --head --fail --connect-timeout 5 https://api.nuget.org/v3/index.json
curl -6 --head --fail --connect-timeout 5 https://api.nuget.org/v3/index.json
```

If IPv4 succeeds and IPv6 times out, configure .NET to use IPv4 in this worktree and rerun the check.

```sh
mise set --file mise.local.toml DOTNET_SYSTEM_NET_DISABLEIPV6=1
mise exec -- pnpm doctor --integration
```

Git ignores `mise.local.toml`. Remove the setting from that file when IPv6 connectivity returns. [Microsoft .NET networking settings](https://learn.microsoft.com/en-us/dotnet/core/runtime-config/networking#ipv6)

## Commands

| Task | Command | Script |
| --- | --- | --- |
| Check tool versions and dependencies, then build and probe the Open XML validator | `pnpm doctor --integration` | [doctor.ts](doctor.ts) |
| Run the checks for a named suite, such as the SDK | `pnpm verify sdk` | [testing-policy.ts](testing-policy.ts) |
| Run the full development checks and collect logs in `.harness/` | `pnpm check` | [harness/check.ts](harness/check.ts) |
| Install the repository's Git hooks for the current worktree | `pnpm hooks:install` | [harness/install-hooks.ts](harness/install-hooks.ts) |
| Check production dependency licenses against the allowlist | `pnpm check-licenses` | [check-licenses.ts](check-licenses.ts) |
| Build and pack the workspace packages, inspect their contents and exercise an installed SDK consumer | `pnpm package-check` | [package-contents.ts](package-contents.ts) |
| Build the reference VS Code extension, its webview, MCP server and third-party notices | `pnpm vscode:build` | [build-vscode.ts](build-vscode.ts) |
| Check a PPTX and its embedded chart workbooks against an Office format version | `pnpm validate-pptx --version Office2010 deck.pptx` | [ooxml-validate/Program.cs](ooxml-validate/Program.cs) |
| Regenerate document schemas and static validators after a schema change | `pnpm gen-schema` | [gen-schema.ts](gen-schema.ts) |
| Refresh the [public API snapshot](public-api.json) after an intended API change | `pnpm gen-public-api` | [public-api.ts](public-api.ts) |
| Regenerate DrawingML geometry and connection sites from the [preset definitions](data/presetShapeDefinitions.xml) | `node tools/gen-presets.ts` | [gen-presets.ts](gen-presets.ts) |
| Run a command with a deadline and report any processes left behind | `node tools/guard-run.ts <command> [args...]` | [guard-run.ts](guard-run.ts) |

## Hooks and supporting modules

| Module | Caller and role |
| --- | --- |
| [harness/edit-hook.ts](harness/edit-hook.ts) | Codex and Claude Code send edit events here to format and lint the affected files. |
| [harness/stop-hook.ts](harness/stop-hook.ts) | The agent Stop hooks run the unit suite and return failures to the agent. |
| [harness/pre-push.ts](harness/pre-push.ts) | The Git pre-push hook checks the outgoing ref and working tree, then invokes the configured checks through prek. |
| [harness/git-env.ts](harness/git-env.ts) | The check runner and pre-push hook use it to remove repository-local Git variables from child process environments. |
| [hang-guard.cjs](hang-guard.cjs) | The command guard preloads it to report active Node handles when a verification script hangs. |
| [test-groups.ts](test-groups.ts) | The Vitest configuration uses it to discover tests and assign them to projects. |
| [timing-budget.ts](timing-budget.ts) | Browser and VS Code checks use it to enforce local timing budgets and record CI measurements. |
| [ooxml-validate/global-setup.ts](ooxml-validate/global-setup.ts) | The Vitest SDK integration project and environment check use it to restore, build and probe the validator. |
| [schema-check-code.ts](schema-check-code.ts) | The schema generator uses it to compile validators for hosts that restrict dynamic code generation. |
| [dependency-policy.ts](dependency-policy.ts) | Policy tests use it to compare imports and TypeScript references with package declarations. |
| [repository-policy.ts](repository-policy.ts) | Policy tests use it to detect known patterns for private paths and machine-specific information in repository files and commit messages. |

The VS Code build includes the [saxes license](licenses/saxes-6.0.0.txt) when its package lacks a notice. The [TypeScript configuration](tsconfig.json) covers the tools and cross-package tests during `pnpm typecheck`.

## Tests

Tests for these tools live in [tests/tools/](../tests/tools/) and follow the same directory structure. Run them together with `pnpm exec vitest run tests/tools`, or pass a single test path to Vitest. The [browser](../tests/browser/), [PPTX import](../tests/import-pptx/) and [visual](../tests/visual/) suites exercise the SDK and its hosts.
