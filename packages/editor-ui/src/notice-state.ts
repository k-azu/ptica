// Which of the notices the person reads now, and which wait. It is plain data, so that sequences of notices can be tested
// without a page.

/** What a notice needs to say to take its place among the others. */
export interface QueuedNotice {
  /**
   * `error` is something that failed, `change` is content that an agent wrote, and `info`, the default, is something
   * that finished.
   */
  readonly kind?: "info" | "error" | "change";
  readonly text: string;
}

/**
 * The failures that the person has not closed, and below them what waits, each with the newest last. At most one notice
 * of each other kind waits, since a newer one says what still matters of the one before.
 */
export interface NoticeState<N extends QueuedNotice> {
  readonly failures: readonly N[];
  readonly waiting: readonly N[];
}

export const NO_NOTICES: NoticeState<never> = { failures: [], waiting: [] };

const kindOf = (notice: QueuedNotice) => notice.kind ?? "info";

/** The notice on screen: the newest failure, or else the newest of the others. */
export const shownNotice = <N extends QueuedNotice>({ failures, waiting }: NoticeState<N>): N | undefined =>
  failures.at(-1) ?? waiting.at(-1);

export function addNotice<N extends QueuedNotice>({ failures, waiting }: NoticeState<N>, notice: N): NoticeState<N> {
  // The same failure again is one to close, and the newest knows what to do about it.
  if (kindOf(notice) === "error") return { failures: [...failures.filter(({ text }) => text !== notice.text), notice], waiting };
  return { failures, waiting: [...waiting.filter((other) => kindOf(other) !== kindOf(notice)), notice] };
}

export const removeNotice = <N extends QueuedNotice>({ failures, waiting }: NoticeState<N>, notice: N): NoticeState<N> => ({
  failures: failures.filter((other) => other !== notice),
  waiting: waiting.filter((other) => other !== notice),
});
