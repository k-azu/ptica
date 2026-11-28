import assert from "node:assert/strict";
import { createEmptyDeck, createSlide } from "@ptica/core";
import { createSlideSdk } from "@ptica/sdk";

const sdk = createSlideSdk();
const deck = createEmptyDeck();
deck.slides.push(createSlide("s1"));
const { data, diagnostics } = await sdk.exportPptx(deck);
assert.deepEqual(diagnostics, []);
assert.equal(sdk.importPptx(data).deck.slides.length, 1);
