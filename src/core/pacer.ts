/** Spaces request starts evenly so a burst never passes the per-minute limit. */

export interface Clock {
  now(): number;
  sleep(ms: number): Promise<void>;
}

export const realClock: Clock = {
  now: () => Date.now(),
  sleep: (ms) => new Promise((resolve) => setTimeout(resolve, ms)),
};

export class Pacer {
  private next = 0;
  private readonly interval: number;

  constructor(
    perMinute: number,
    private readonly clock: Clock = realClock,
  ) {
    if (!(perMinute > 0)) throw new Error("perMinute must be positive");
    this.interval = 60_000 / perMinute;
  }

  /** Resolves when the caller may start its next request. */
  async wait(): Promise<void> {
    const now = this.clock.now();
    const start = Math.max(now, this.next);
    this.next = start + this.interval;
    if (start > now) await this.clock.sleep(start - now);
  }
}
