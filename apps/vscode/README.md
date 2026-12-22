# Ptica for VS Code

The reference extension embeds the slide editor and lets a connected AI assistant edit the open documents. An assistant's change goes into the document at once, as one step of the undo history. If the assistant and you change the same content at the same time, yours stays.

The **AI** tab lists what the assistant changed, the latest first. Dots in the slide list mark the slides that it changed and you have not looked at yet. Choose **確認する** to compare each slide before and now, and **元に戻す** to take the change back, whole or slide by slide, also after later edits. The editor says so when taking it back can also remove later edits of the same content. Taking a change back is one step of the undo history. The list is not saved: it starts empty when you open the document again.

1. Build the extension with `pnpm vscode:package` from the repository root.
2. Run **Extensions: Install from VSIX** in VS Code and select `out/ptica.vsix`.
3. Open a workspace folder and run **Ptica: Create Slide Project**. This creates `slides/presentation.ptica`, a single file that holds the slides and their images, and sets up AI integration. To create another document, run **Ptica: New Slide Document**.
4. To connect an assistant, run **Ptica: Set Up AI Integration**, then reconnect MCP in the assistant.

The editor keeps edits in memory and writes the file when you save. Changes to the file on disk, such as from Git, appear in the editor while it has no unsaved edits, or once undo returns to the saved version. Renaming a document, or a folder that holds it, saves it first.

Run the extension and MCP helper in the same environment, with Node.js on PATH. Run the VS Code integration tests from the repository root with `pnpm vscode:check`.
