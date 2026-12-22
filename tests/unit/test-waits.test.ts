import { GRAPH_ORIGIN, MOST_REQUESTS, createFakeGraph } from '../helpers/fake-graph';
import { createFakeMicrosoft } from '../helpers/fake-microsoft';
import { failureOf, throughTheWaits } from '../helpers/sync-world';

// `throughTheWaits` is what a test under the faked clock waits with. While it could not give up,
// one test that ran out of its time took the whole run with it: Jest does not end the body of
// such a test, the body gave the clock back while the next test was waiting, and that wait went
// on turning a clock that Jest no longer drove, without end. These tests keep the helper able to
// give up, and keep it from giving up on a clock that is faked.

const NOT_FAKED = 'The clock is not faked: no time passed while the work was waited for.';

const never = (): Promise<never> => new Promise<never>(() => undefined);

/** Work that ends with this value once this much of the clock has passed. */
const after = (milliseconds: number, value: string): Promise<string> =>
  new Promise<string>((resolve) => {
    setTimeout(() => resolve(value), milliseconds);
  });

describe('the waits of a test under the faked clock', () => {
  beforeEach(() => {
    jest.useFakeTimers();
  });

  afterEach(() => {
    jest.useRealTimers();
  });

  test('end with what the work ends with, however long it waits', async () => {
    const work = new Promise<string>((resolve) => {
      setTimeout(() => resolve('done'), 90_000);
    });

    expect(await throughTheWaits(work)).toBe('done');
  });

  test('end with the failure of the work', async () => {
    const work = new Promise<string>((_resolve, reject) => {
      setTimeout(() => reject(new Error('The work failed.')), 90_000);
    });

    const failure = await failureOf(throughTheWaits(work));

    expect(failure).toMatchObject({ message: 'The work failed.' });
  });

  // Two waits turn the same clock, so a turn of either moves it by more than its own second.
  test('let two waits run side by side', async () => {
    const started = Date.now();

    const both = await Promise.all([
      throughTheWaits(after(5_000, 'first')),
      throughTheWaits(after(9_000, 'second')),
    ]);

    expect(both).toEqual(['first', 'second']);
    expect(Date.now() - started).toBe(9_000);
  });

  test('let a wait run inside the work of another wait', async () => {
    const inner = async (): Promise<string> => throughTheWaits(after(4_000, 'inner'));

    expect(await throughTheWaits(inner())).toBe('inner');
  });

  // The clock that Jest drives is the one that counts, not what `Date` says.
  test('end with what the work ends with when the timers are faked and `Date` is not', async () => {
    jest.useFakeTimers({ doNotFake: ['Date'] });

    expect(await throughTheWaits(after(5_000, 'done'))).toBe('done');
  });

  test('give up on work that has not ended after ten minutes of the faked clock', async () => {
    const started = Date.now();

    const failure = await failureOf(throughTheWaits(never()));

    expect(failure).toMatchObject({
      message:
        'The work did not end in ten minutes of the faked clock. ' +
        'It may wait for something that this clock does not drive.',
    });
    expect(Date.now() - started).toBe(600_000);
  });

  test('give up at once when the test that waited is over', async () => {
    const started = Date.now();

    const failure = await failureOf(throughTheWaits(never(), 'a test that ran before this one'));

    expect(failure).toMatchObject({
      message: 'The test that waited for this work is over, and the work has not ended.',
    });
    expect(Date.now() - started).toBe(0);
  });

  test('give up when the test that waited ends while the work is waited for', async () => {
    const name = expect.getState().currentTestName;
    const started = Date.now();
    // What Jest does when the next test starts, here three and a half seconds into the wait.
    setTimeout(() => expect.setState({ currentTestName: 'the test that follows' }), 3_500);

    let failure: unknown;
    try {
      failure = await failureOf(throughTheWaits(never()));
    } finally {
      expect.setState({ currentTestName: name });
    }

    expect(failure).toMatchObject({
      message: 'The test that waited for this work is over, and the work has not ended.',
    });
    expect(Date.now() - started).toBe(4_000);
  });

  test('give up at the first turn when the clock is not faked', async () => {
    jest.useRealTimers();
    // Jest says so as well, once for every turn of a clock that it does not drive.
    const warned = jest.spyOn(console, 'warn').mockImplementation(() => undefined);

    const failure = await failureOf(throughTheWaits(never()));

    expect(failure).toMatchObject({ message: NOT_FAKED });
    expect(warned).toHaveBeenCalledTimes(1);
  });

  test('give up when the clock is given back while the work is waited for', async () => {
    const warned = jest.spyOn(console, 'warn').mockImplementation(() => undefined);
    // What the body of a test that ran out of its time does to the test that runs by then.
    setTimeout(() => jest.useRealTimers(), 3_500);

    const failure = await failureOf(throughTheWaits(never()));

    expect(failure).toMatchObject({ message: NOT_FAKED });
    // It gives up in the turn in which the clock was given back, or in the one after it.
    expect(warned.mock.calls.length).toBeLessThanOrEqual(1);
  });

  test('give up when the clock is not faked, although the work has ended by then', async () => {
    jest.useRealTimers();
    jest.spyOn(console, 'warn').mockImplementation(() => undefined);

    const failure = await failureOf(throughTheWaits(Promise.resolve('done')));

    expect(failure).toMatchObject({ message: NOT_FAKED });
  });
});

// The faked Graph answers in the same turn, as often as it is asked. Code that asks it without
// end therefore never lets a timer run, and the time limit of a test is a timer: such a test
// would not fail, and the whole run would stand still. So the fake stops answering, which ends
// the work with a failure, and the test fails under its own name.
describe('the faked Graph, asked without end', () => {
  test('fails every request past the most that a test asks for', async () => {
    const graph = createFakeGraph(createFakeMicrosoft({ clientId: 'an-app', clientSecret: 'its-secret' }));
    const ask = (): Promise<Response> => graph.fetch(`${GRAPH_ORIGIN}/v1.0/me/mailFolders/inbox`);

    let answered = 0;
    for (; answered < MOST_REQUESTS; answered += 1) {
      // An answer, if only that the request carries no token.
      if ((await ask()).status !== 401) {
        break;
      }
    }

    expect(answered).toBe(MOST_REQUESTS);
    await expect(ask()).rejects.toThrow('does not come to an end');
    await expect(ask()).rejects.toThrow('does not come to an end');
  });
});
