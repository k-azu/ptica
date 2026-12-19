import { expect, it } from "vitest";
import { type Arrival, showsArrival } from "./proposal-arrival.ts";

const canvas = (explicit: boolean, automatic: boolean) => (trigger: "explicit" | "automatic") =>
  trigger === "explicit" ? explicit : automatic;
const arrival = (overrides: Partial<Arrival> = {}): Arrival => ({
  id: "p2",
  revises: undefined,
  asked: false,
  reviewing: undefined,
  reviewOpen: false,
  accepting: false,
  canShow: canvas(true, true),
  ...overrides,
});

it("shows an agent's proposal only while the person is idle and no proposal is in review", () => {
  expect(showsArrival(arrival())).toBe(true);
  expect(showsArrival(arrival({ canShow: canvas(true, false) }))).toBe(false);
  expect(showsArrival(arrival({ reviewing: "p1", reviewOpen: true }))).toBe(false);
  // The view waits for its document to show p1.
  expect(showsArrival(arrival({ reviewing: "p1" }))).toBe(false);
});

it("shows a proposal that the person asked for unless the canvas refuses an explicit request", () => {
  expect(showsArrival(arrival({ asked: true, canShow: canvas(true, false) }))).toBe(true);
  expect(showsArrival(arrival({ asked: true, canShow: canvas(false, false) }))).toBe(false);
});

it("shows the proposal in review, and a revision of it, on a newer version", () => {
  for (const id of ["p1", "p2"]) {
    const revises = id === "p2" ? "p1" : undefined;
    const open = arrival({ id, revises, asked: true, reviewing: "p1", reviewOpen: true, canShow: canvas(false, false) });
    expect(showsArrival(open)).toBe(true);
    // Without an open review, the canvas decides as for a proposal that the person asked for.
    expect(showsArrival({ ...open, reviewOpen: false })).toBe(false);
    expect(showsArrival({ ...open, reviewOpen: false, canShow: canvas(true, false) })).toBe(true);
  }
});

it("shows only the proposal in the open review while a proposal is being accepted", () => {
  expect(showsArrival(arrival({ id: "p1", asked: true, reviewing: "p1", reviewOpen: true, accepting: true }))).toBe(true);
  expect(showsArrival(arrival({ accepting: true }))).toBe(false);
  expect(showsArrival(arrival({ asked: true, accepting: true }))).toBe(false);
  expect(showsArrival(arrival({ revises: "p1", asked: true, reviewing: "p1", reviewOpen: true, accepting: true }))).toBe(false);
});

it("keeps a proposal whose review waits for the document in the list while a proposal is being accepted", () => {
  // As any other proposal that the person asked for. Before, it showed, because an earlier message of it had arrived
  // before the view's document had caught up.
  for (const revises of [undefined, "p1"])
    for (const automatic of [false, true])
      expect(showsArrival(arrival({ revises, asked: true, reviewing: "p2", accepting: true, canShow: canvas(true, automatic) }))).toBe(
        false,
      );
});
