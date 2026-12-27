// Long work in steps: a generator that stops often. Whoever calls it runs it to its end at
// once, or a few milliseconds at a time with the window free in between. One code for both,
// so a file opened slowly is the file opened at once.

export type Steps<T> = Generator<undefined, T, undefined>;

export function atOnce<T>(steps: Steps<T>): T {
  for (;;) { const s = steps.next(); if (s.done) return s.value; }
}

/** Run `ms` at a time; `pause` gives the time in between to others, and may throw to stop. */
export async function inTurns<T>(steps: Steps<T>, pause: () => Promise<void>, ms = 8): Promise<T> {
  for (;;) {
    const until = performance.now() + ms;
    do { const s = steps.next(); if (s.done) return s.value; } while (performance.now() < until);
    await pause();
  }
}
