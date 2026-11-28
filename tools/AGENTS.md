# Contributing to repository tools

- Update the [tool index](README.md) in the same change when a tool is added, renamed or removed, or its role or invocation changes. List runnable commands under **Commands** with a repository-root invocation and a link to the script. List hooks and supporting modules with their caller, role and source link.
- Start each tool source file with a brief English comment describing its purpose. For a command, include a typical invocation. For a hook or helper, name its caller and describe how it is used. Update the header when this information changes.
- Put tests for the tools in [tests/tools/](../tests/tools/), mirroring the directory of the implementation. Use the existing `*.unit.test.ts` and `*.integration.test.ts` naming conventions.
- Keep the rationale and acceptance criteria for verification suites in the [verification guide](../docs/verification.md).
