# Ptica for VS Code

The reference extension embeds the slide editor and lets a connected AI assistant propose changes for review.

1. Build the extension with `pnpm vscode:package` from the repository root.
2. Run **Extensions: Install from VSIX** in VS Code and select `out/ptica.vsix`.
3. Open a workspace folder and run **Ptica: Create Slide Project**. This creates `slides/presentation.ptica.json`, which references images stored alongside the document in an assets directory.
4. To connect an assistant, run **Ptica: Set Up AI Integration**, then reconnect MCP in the assistant.

For a single file with embedded images, use **Ptica: New Slide Document** and save it as `.ptica`.

Run the extension and MCP helper in the same environment, with Node.js on PATH. Run the VS Code integration tests from the repository root with `pnpm vscode:check`.
