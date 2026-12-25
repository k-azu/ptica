# Ptica for VS Code

The reference extension embeds the slide editor and lets a connected AI assistant edit the open documents. An assistant's change goes into the document at once, as one step of the undo history. If the assistant and you change the same content at the same time, yours stays. While you drag or compose text, the assistant waits, and the status bar says so.

The **AI** tab lists recent changes, newest first, and has a dot while there are changes that you have not looked at. Choose **確認する** to compare slides before and after the edit. These snapshots stay available through Undo and Redo until you close the document. The notification offers **元に戻す** while the write is the latest edit. Consecutive writes for the same request share an Undo step until another edit or a save.

1. Build the extension with `pnpm vscode:package` from the repository root.
2. Run **Extensions: Install from VSIX** in VS Code and select `out/ptica.vsix`.
3. Open a workspace folder and run **Ptica: Create Slide Project**. This creates `slides/presentation.ptica`, a single file that holds the slides and their images, and sets up AI integration. To create another document, run **Ptica: New Slide Document**.
4. To connect an assistant in a project without that setup, choose **AI をつなぐ** in the **AI** tab. It lists the files that it writes before it writes them. The command **Ptica: Set Up AI Integration** does the same at once, and updates an earlier setup. Then reconnect MCP in the assistant.

The commands and messages follow the display language of VS Code, in English and Japanese. The command palette finds the English names too.

The editor keeps edits in memory and writes the file when you save. To save without asking, set VS Code's `files.autoSave`, which works for slide documents as for other files. Changes to the file on disk, such as from Git, appear in the editor while it has no unsaved edits. While it has some, a bar tells you of the change and lets you compare, take the file or go on, and a save asks before it writes over the file. Renaming a document, or a folder that holds it, saves it first.

When a document does not open, the editor says why, opens it again once its file changes, and offers the version of the last commit. That version opens as unsaved edits, so the file stays as it is until you save.

A document opens again where you left it: its slide, zoom, tab and open panels. VS Code keeps them for the workspace, not in the document.

Split the editor to see two slides of a document side by side. Both tabs show the same document and share its undo history, and each keeps the slide and the panels that it shows.

Run the extension and MCP helper in the same environment, with Node.js on PATH. Run the VS Code integration tests from the repository root with `pnpm vscode:check`.
