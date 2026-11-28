# Playground

Run the reference web editor from the repository root, then open the URL printed by the server.

```sh
pnpm playground
pnpm playground tools/visual/fidelity-deck.ts
PORT=8050 pnpm playground
```

A deck module exports `deck` and optionally `images` and runs in the browser. Saving source changes reloads the page and resets unsaved edits.

Configure optional AI providers in a local `.env.local` file. The provider implementation lists supported variables and defaults. [Provider settings](src/server/providers.ts)
