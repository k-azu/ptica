# Ptica

Ptica is a TypeScript SDK in development for building slide editors. It takes inspiration from ProseMirror and Tiptap. The aim is to give application developers a reusable editing engine while leaving them in control of the experience they build around it.

## Goals

- **Let people and AI assistants edit the same deck.** Both should work through the same document model and undo history. If an assistant suggests a new title while someone edits the body, accepting the suggestion should preserve both edits. If their edits conflict, the editor should surface the conflict for review.
- **Make the editor easy to embed.** A service should be able to edit a deck without a browser. A web app should be able to add a canvas and supply its own controls. Permissive licensing is part of that goal for both open-source and commercial applications.
- **Let applications define their own slide elements.** For example, a team should be able to add a KPI card, define how its value is edited and displayed, and choose how it is exported.
- **Keep presentations editable after export.** In a PPTX file, text should remain text, shapes should remain shapes, and supported charts should retain their data so the recipient can keep working in PowerPoint.

## Non-goals

- **A standalone presentation app.** The playground and reference integrations are places to test the SDK and show how to build with it.
- **A hosted AI slide generator.** Model selection, prompting, and the workflow for reviewing suggestions belong to the host application.
- **Lossless round-tripping of every PPTX feature.** Ptica aims for faithful handling of the features it supports and clear diagnostics when it has to approximate or omit content.
