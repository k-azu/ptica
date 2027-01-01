# Repository tools

## Set up a worktree

Run these commands from the repository root to install the tools in `mise.toml`, restore workspace dependencies, build and check the Open XML validator, and enable Git hooks for this worktree.

```sh
mise install
mise exec -- pnpm install --frozen-lockfile
mise exec -- pnpm doctor --integration
mise exec -- pnpm hooks:install
```

## Run checks

Use `mise exec -- pnpm verify --list` to find the suite for your change. After a successful `pnpm check`, the output lists tests that used more than a fifth of their timeout; the list does not fail the check. For example, run `mise exec -- pnpm verify sdk` for an SDK change. The [verification guide](../docs/verification.md) explains what each suite checks and which prerequisites it needs.

When changing a tool, run `mise exec -- pnpm exec vitest run tests/tools` or pass the path of one test file under [tests/tools/](../tests/tools/).

Run `mise exec -- pnpm run` to list the package scripts. Each tool's source header describes its purpose and gives an invocation or identifies its caller.

Run `mise exec -- pnpm fix` to apply Oxlint's safe fixes and format with Oxfmt. `pnpm typecheck` uses the TypeScript compiler. `pnpm typecheck:fast` checks the same files with tsrs, which the hooks use because it is several times faster.

The hooks keep the last content that passed in `.harness/`. Delete that directory to make them check it again.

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
