import { expect, it } from "vitest";
import { addNotice, NO_NOTICES, type NoticeState, type QueuedNotice, removeNotice, shownNotice } from "./notice-state.ts";

const failure = (text: string) => ({ kind: "error" as const, text });
const change = (text: string) => ({ kind: "change" as const, text });
const info = (text: string) => ({ text });

/** The texts on screen while the person closes one notice after another. */
function read(...notices: QueuedNotice[]): string[] {
  let state: NoticeState<QueuedNotice> = NO_NOTICES;
  for (const notice of notices) state = addNotice(state, notice);
  const texts: string[] = [];
  for (let notice = shownNotice(state); notice; notice = shownNotice(state)) {
    texts.push(notice.text);
    state = removeNotice(state, notice);
  }
  return texts;
}

it("keeps a failure on screen until the person closes it, whatever comes after it", () => {
  expect(read(failure("save"), info("exported"), change("AI"), info("reloaded"))).toEqual(["save", "reloaded", "AI"]);
  expect(read(info("exported"), failure("save"))).toEqual(["save", "exported"]);
});

it("shows every failure, the newest first, and one that repeats only once", () => {
  expect(read(failure("save"), failure("export"))).toEqual(["export", "save"]);
  expect(read(failure("save"), failure("export"), failure("save"))).toEqual(["save", "export"]);
});

it("keeps a change of an agent through what finishes meanwhile, and lets a newer notice of a kind take the place of the one before", () => {
  expect(read(change("AI"), info("exported"))).toEqual(["exported", "AI"]);
  expect(read(change("first"), info("exported"), change("second"))).toEqual(["second", "exported"]);
  expect(read(info("first"), info("second"))).toEqual(["second"]);
});
