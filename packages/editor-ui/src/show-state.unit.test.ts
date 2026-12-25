import { expect, it } from "vitest";
import { moveShow, type ShowMove, type ShowState } from "./show-state.ts";

const slides = [{}, { hidden: true }, {}, {}, { hidden: true }];
const walk = (moves: ShowMove[], from: Partial<ShowState> = {}) => {
  let state: ShowState | undefined = { index: 0, ended: false, black: false, ...from };
  return moves.map((move) => {
    state = state && moveShow(slides, state, move);
    return state && (state.ended ? "end" : state.index);
  });
};

it("skips the slides that a presentation leaves out, and comes to the end after the last one that it shows", () => {
  expect(walk(["next", "next", "next", "next"])).toEqual([2, 3, "end", undefined]);
  expect(walk(["last", "previous", "previous", "previous"])).toEqual([3, 2, 0, 0]);
  expect(walk(["last", "first"])).toEqual([3, 0]);
});

it("goes back from the end to the last slide", () => {
  expect(walk(["last", "next", "previous"])).toEqual([3, "end", 3]);
  expect(walk(["next", "last", "next", "first"])).toEqual([2, 3, "end", 0]);
});

it("goes to a slide by its place, also to one that it skips, and stays where it is without such a slide", () => {
  expect(walk([1, "next", 4, "next", 2])).toEqual([1, 2, 4, "end", 2]);
  expect(walk([7, -1])).toEqual([0, 0]);
});

it("stays black while it moves", () => {
  expect(moveShow(slides, { index: 0, ended: false, black: true }, "next")).toEqual({ index: 2, ended: false, black: true });
});

it("shows the end after the only slides there are, which it skips, and in a document without slides", () => {
  const hidden = [{ hidden: true }];
  expect(moveShow(hidden, { index: 0, ended: false, black: false }, "first")).toMatchObject({ index: 0, ended: false });
  for (const all of [hidden, []]) expect(moveShow(all, { index: 0, ended: false, black: false }, "next")).toMatchObject({ ended: true });
});
