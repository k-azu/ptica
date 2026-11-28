# Contributing to repository tools

- Start each tool source file with a brief English comment describing its purpose. For a command, include a typical invocation. For a hook or helper, name its caller and describe how it is used. Update the header when this information changes.
- Update the [tools guide](README.md) only when contributor setup, instructions for running checks, or troubleshooting steps change.
- Put tests for the tools in [tests/tools/](../tests/tools/), mirroring the directory of the implementation. Use the existing `*.unit.test.ts` and `*.integration.test.ts` naming conventions.
- Keep the rationale and acceptance criteria for verification suites in the [verification guide](../docs/verification.md).
