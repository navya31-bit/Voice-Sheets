import type { WorkbookState } from "./types.js";

const DEFAULT_MAX_STEPS = 100;
const MIN_HISTORY_STEPS = 50;
const MAX_HISTORY_STEPS = 100;

function clampMaxSteps(maxSteps: number): number {
  const normalized = Math.trunc(maxSteps);
  if (!Number.isFinite(normalized)) {
    return DEFAULT_MAX_STEPS;
  }
  return Math.max(MIN_HISTORY_STEPS, Math.min(MAX_HISTORY_STEPS, normalized));
}

export class WorkbookHistory {
  readonly past: readonly WorkbookState[];
  readonly present: WorkbookState;
  readonly future: readonly WorkbookState[];
  readonly maxSteps: number;

  constructor(
    present: WorkbookState,
    maxSteps = DEFAULT_MAX_STEPS,
    past: readonly WorkbookState[] = [],
    future: readonly WorkbookState[] = [],
  ) {
    this.present = present;
    this.maxSteps = clampMaxSteps(maxSteps);
    this.past = past.length > this.maxSteps
      ? past.slice(past.length - this.maxSteps)
      : past;
    this.future = future.length > this.maxSteps
      ? future.slice(0, this.maxSteps)
      : future;
  }

  static create(
    initial: WorkbookState,
    maxSteps = DEFAULT_MAX_STEPS,
  ): WorkbookHistory {
    return new WorkbookHistory(initial, maxSteps);
  }

  get canUndo(): boolean {
    return this.past.length > 0;
  }

  get canRedo(): boolean {
    return this.future.length > 0;
  }

  commit(next: WorkbookState): WorkbookHistory {
    if (next === this.present) {
      return this;
    }

    const appended = [...this.past, this.present];
    const nextPast =
      appended.length > this.maxSteps
        ? appended.slice(appended.length - this.maxSteps)
        : appended;

    return new WorkbookHistory(next, this.maxSteps, nextPast, []);
  }

  replacePresent(next: WorkbookState): WorkbookHistory {
    if (next === this.present) {
      return this;
    }
    return new WorkbookHistory(next, this.maxSteps, this.past, this.future);
  }

  undo(): WorkbookHistory {
    if (this.past.length === 0) {
      return this;
    }

    const previous = this.past[this.past.length - 1];
    const nextPast = this.past.slice(0, -1);
    const nextFuture = [this.present, ...this.future].slice(0, this.maxSteps);

    return new WorkbookHistory(previous, this.maxSteps, nextPast, nextFuture);
  }

  redo(): WorkbookHistory {
    if (this.future.length === 0) {
      return this;
    }

    const next = this.future[0];
    const nextFuture = this.future.slice(1);
    const appended = [...this.past, this.present];
    const nextPast =
      appended.length > this.maxSteps
        ? appended.slice(appended.length - this.maxSteps)
        : appended;

    return new WorkbookHistory(next, this.maxSteps, nextPast, nextFuture);
  }
}
