export interface BatchOutcome<T, R> {
  item: T;
  result?: R;
  error?: Error;
}

export async function runBatch<T, R>(
  items: T[],
  concurrency: number,
  worker: (item: T) => Promise<R>,
  onComplete?: (outcome: BatchOutcome<T, R>, completed: number) => void,
  /** Asked before each item starts. Items not started are left out of the result. */
  shouldContinue?: () => Promise<boolean>
): Promise<BatchOutcome<T, R>[]> {
  const outcomes = new Array<BatchOutcome<T, R>>(items.length);
  let next = 0;
  let completed = 0;
  const workers = Array.from(
    { length: Math.max(1, Math.min(concurrency, items.length || 1)) },
    async () => {
      while (true) {
        if (next >= items.length || (shouldContinue && !(await shouldContinue()))) return;
        const index = next++;
        if (index >= items.length) return;
        if (index >= items.length) return;
        const item = items[index];
        let outcome: BatchOutcome<T, R>;
        try {
          outcome = { item, result: await worker(item) };
        } catch (error) {
          outcome = {
            item,
            error:
              error instanceof Error ? error : new Error("This recipient could not be processed."),
          };
        }
        completed += 1;
        outcomes[index] = outcome;
        onComplete?.(outcome, completed);
      }
    }
  );
  await Promise.all(workers);
  return outcomes.filter(Boolean);
}
