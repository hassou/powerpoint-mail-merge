export class BatchControl {
  private paused = false;
  private cancelled = false;
  private resumeWaiters: Array<() => void> = [];

  pause(): void {
    if (!this.cancelled) this.paused = true;
  }

  resume(): void {
    this.paused = false;
    this.resumeWaiters.splice(0).forEach((resolve) => resolve());
  }

  cancel(): void {
    this.cancelled = true;
    this.resume();
  }

  get isPaused(): boolean {
    return this.paused;
  }

  get isCancelled(): boolean {
    return this.cancelled;
  }

  async waitUntilResumed(): Promise<boolean> {
    while (this.paused && !this.cancelled) {
      await new Promise<void>((resolve) => this.resumeWaiters.push(resolve));
    }
    return !this.cancelled;
  }
}
