# Ptica for VS Code

The reference extension embeds the slide editor and lets a connected AI assistant propose changes for review.

1. Build the extension with `pnpm vscode:package` from the repository root.
2. Run **Extensions: Install from VSIX** in VS Code and select `out/ptica.vsix`.
3. Open a workspace folder and run **Ptica: Create Slide Project**. This creates `slides/presentation.ptica`, a single file that holds the slides and their images, and sets up AI integration. To create another document, run **Ptica: New Slide Document**.
4. To connect an assistant, run **Ptica: Set Up AI Integration**, then reconnect MCP in the assistant.

The editor also opens and saves existing `.ptica.json` documents, which keep their images in an `assets` folder next to them. New documents are `.ptica` files. Both kinds of document keep their edits in the extension and write the file when you save. Changes to the file on disk, such as from Git, appear in the editor while it has no unsaved edits, or once undo returns to the saved version.

Run the extension and MCP helper in the same environment, with Node.js on PATH. Run the VS Code integration tests from the repository root with `pnpm vscode:check`.
