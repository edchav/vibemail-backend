/**
 * Work that follows an answer (CONTRACT.md 4.1 step 10, 4.8 step 5, 8.5). A handler that goes
 * on working after its response gives that work to `waitUntil`, which keeps the function alive
 * until the work has ended.
 */

/**
 * Runs the work in a later turn of the event loop, so that no part of it begins before the
 * handler has returned its answer. The promise never rejects: nothing that happens after the
 * answer may end the function, or change what was answered.
 */
export function afterTheAnswer(work: () => Promise<unknown>): Promise<void> {
  return new Promise<void>((resolve) => {
    setImmediate(() => {
      work().then(
        () => resolve(),
        () => resolve(),
      );
    });
  });
}
