import { existsSync, readFileSync, readdirSync, statSync } from 'node:fs';
import { join } from 'node:path';

import type { WebhookWorld } from '../helpers/webhook-world';

// Nothing asks Graph for messages on a schedule (CONTRACT.md 5.10, T3.9). The engine learns of a
// change from a notification, or from a catch-up that something requested.
//
// These tests have a file of their own, which imports nothing of the engine at the top: each
// test loads the engine under the faked clock, so that a timer made when a module is loaded is
// seen as well. Microsoft is faked at the HTTP boundary (2.2) and the stores are in memory.

const SECOND_MS = 1_000;
const MINUTE_MS = 60 * SECOND_MS;
const HOUR_MS = 60 * MINUTE_MS;
const DAY_MS = 24 * HOUR_MS;

/**
 * The 24 hours pass in steps: 10 milliseconds, then the rest of the first second, of the first
 * minute and of the first hour, and then the other 23 hours one by one. What a test asserts is
 * looked at before the first step and after each one: the requests, the stores, and the timers
 * of the clock. A timer that is pending when the day starts, as a poller's is, fails the test
 * there, before any of the day has passed. What is made during the day is looked at after the
 * step that made it.
 *
 * What a poller does while `before` still runs is not bounded by this. One with a very short
 * period can take `before` past the time limit of the test, and the test then fails by that
 * limit and not by an assertion.
 */
const DAY_IN_STEPS_MS = [
  10,
  SECOND_MS - 10,
  MINUTE_MS - SECOND_MS,
  HOUR_MS - MINUTE_MS,
  ...Array.from({ length: 23 }, () => HOUR_MS),
];

/** Loading the whole engine takes its time when many test files run side by side. */
const TIME_LIMIT_MS = 30_000;

/** How many tests of a quiet day Jest has ended. The body of one sees here that it is over. */
let ended = 0;

/** The bodies of the tests of a quiet day, for the hook that waits for them at the end. */
const bodies: Promise<void>[] = [];

// Jest does not end the body of a test that ran out of its time, and it tears the environment
// of this file down as soon as the last test is over. Such a body ends at its next look, some
// turns of the event loop later. Without its environment it would touch what is no longer
// there, and Jest would print an error about that after its report. So the end of the file
// waits for the bodies, a second at most.
afterAll(async () => {
  let limit: ReturnType<typeof setTimeout> | undefined;
  await Promise.race([
    Promise.allSettled(bodies),
    new Promise((resolve) => {
      limit = setTimeout(resolve, SECOND_MS);
    }),
  ]);
  clearTimeout(limit);
});

/** What a test here uses, loaded under the faked clock. */
type Helpers = typeof import('../helpers/webhook-world') &
  typeof import('../helpers/sync-world') &
  typeof import('../helpers/fake-graph');

/** What a test lets happen before its quiet day. */
type Before = (helpers: Helpers, world: WebhookWorld) => Promise<void>;

/**
 * Jest's faked clock drives the timers that are made with the global functions, and no others.
 * A timer from Node's two modules of timers, or from `AbortSignal.timeout`, would not fire
 * while the clock is advanced and would not be counted: a test here could not see what it
 * does. So making one fails, and is noted in `made`.
 */
function refuseTimersOutsideTheClock(made: string[]): void {
  const refuse = (name: string) => (): never => {
    made.push(name);
    throw new Error(`A timer was made with ${name}, which the faked clock does not drive.`);
  };
  /** The module, with every function of it that makes a timer refused. */
  const refused = (module: string, from: string = module): Record<string, unknown> => ({
    ...jest.requireActual<Record<string, unknown>>(module),
    setTimeout: refuse(`setTimeout of ${from}`),
    setInterval: refuse(`setInterval of ${from}`),
    setImmediate: refuse(`setImmediate of ${from}`),
  });
  /** The timers that return promises. `timers` has them as well, as `promises`. */
  const promises = (from: string): Record<string, unknown> => ({
    ...refused('node:timers/promises', from),
    scheduler: {
      wait: refuse(`scheduler.wait of ${from}`),
      yield: refuse(`scheduler.yield of ${from}`),
    },
  });
  for (const module of ['node:timers', 'timers']) {
    jest.doMock(module, () => ({ ...refused(module), promises: promises(`${module}.promises`) }));
  }
  for (const module of ['node:timers/promises', 'timers/promises']) {
    jest.doMock(module, () => promises(module));
  }
  jest.spyOn(AbortSignal, 'timeout').mockImplementation(refuse('AbortSignal.timeout'));
}

/**
 * Loads the engine under the faked clock and lets `before` happen: whatever could leave a timer
 * behind. Then 24 hours pass with no inbound request and no scheduled run. In that time nothing
 * is sent to Microsoft, nothing is written to a store, and no timer is left.
 */
async function aQuietDayAfter(before: Before): Promise<void> {
  const madeOutsideTheClock: string[] = [];
  // Jest does not end the body of a test that ran out of its time. From then on the clock and
  // the mocks belong to the test that runs by then, or to none, and this body must leave them
  // alone. It sees in `ended` that its test is over: the hook after each test counts there.
  const test = expect.getState().currentTestName;
  const mine = ended;
  const stillRunning = (): void => {
    if (ended !== mine) {
      throw new Error('This test is over, and its body had not ended.');
    }
  };
  jest.useFakeTimers();
  jest.resetModules();
  refuseTimersOutsideTheClock(madeOutsideTheClock);
  const loaded = {
    ...(await import('../helpers/webhook-world')),
    ...(await import('../helpers/sync-world')),
    ...(await import('../helpers/fake-graph')),
  };
  stillRunning();
  const helpers: Helpers = {
    ...loaded,
    throughTheWaits: (work) => loaded.throughTheWaits(work, test),
  };
  const world = await helpers.throughTheWaits(helpers.createWebhookWorld());
  await before(helpers, world);

  const requests = (): number =>
    [world.first, world.second].reduce(
      (sum, account) => sum + account.graph.requests.length + account.microsoft.requests.length,
      0,
    );
  const sent = requests();
  const stored = world.stored();
  const startedAt = Date.now();

  stillRunning();
  expect(jest.getTimerCount()).toBe(0);
  for (const step of DAY_IN_STEPS_MS) {
    await jest.advanceTimersByTimeAsync(step);
    stillRunning();
    expect(requests()).toBe(sent);
    expect(world.stored()).toBe(stored);
    expect(jest.getTimerCount()).toBe(0);
  }
  expect(Date.now() - startedAt).toBe(DAY_MS);
  expect(madeOutsideTheClock).toEqual([]);
}

/** A test of a quiet day: `aQuietDayAfter`, with its body noted for the end of the file. */
function quietDayAfter(before: Before): Promise<void> {
  const body = aQuietDayAfter(before);
  bodies.push(body);
  return body;
}

/** Both accounts sign in, and the first catch-up of each runs. */
async function signIn({ addMail, throughTheWaits }: Helpers, world: WebhookWorld): Promise<void> {
  for (const account of [world.first, world.second]) {
    addMail(account.graph, 'inbox-id', 3);
    await throughTheWaits(account.sync().setUpMailbox());
    expect(await throughTheWaits(account.sync().runCatchUp())).toEqual({ status: 'completed' });
  }
}

/** A delivery of Microsoft's, and the end of the work that follows its answer. */
async function deliver(
  { throughTheWaits }: Helpers,
  world: WebhookWorld,
  ...items: unknown[]
): Promise<void> {
  const response = await throughTheWaits(world.deliver(...items));
  expect(response.status).toBe(202);
  await throughTheWaits(world.settled());
}

describe('no polling (5.10)', () => {
  // The clock is given back here, and not at the end of a test's own body: the body of a test
  // that ran out of its time would give back the clock of the test that runs when it gets there.
  // The timers of the clock go first. Such a body may be in the middle of a turn of the clock,
  // and a timer that fires again and again would keep that turn going after the test, so that
  // the run never ends. Without its timers the turn ends.
  afterEach(() => {
    ended += 1;
    jest.clearAllTimers();
    jest.useRealTimers();
  });

  it(
    'sends nothing to Microsoft in 24 hours without an inbound request or a scheduled run (T3.9)',
    () =>
      quietDayAfter(async (helpers, world) => {
        const { first } = world;
        // The webhook is built, both accounts sign in and catch up, and a delivery is handled,
        // with the catch-up it asks for.
        await signIn(helpers, world);
        const [id] = helpers.addMail(first.graph, 'inbox-id', 1, 4);
        await deliver(
          helpers,
          world,
          first.graph.notification(id, 'created'),
          first.graph.lifecycleEvent('missed'),
        );
        expect(helpers.lookInto(first).row(id)?.is_read).toBe(false);

        // A change in Outlook that nobody tells the engine about: the mirror keeps the old state.
        first.graph.changeMessage(id, { isRead: true });
      }),
    TIME_LIMIT_MS,
  );

  it(
    'does not come back by itself to a delivery whose message could not be fetched and whose catch-up failed',
    () =>
      quietDayAfter(async (helpers, world) => {
        const { first } = world;
        await signIn(helpers, world);
        const [id] = helpers.addMail(first.graph, 'inbox-id', 1, 4);
        // Graph is away for the whole delivery: the fetch fails after its tries, and so does the
        // catch-up that the same delivery runs.
        const back = first.graph.intercept(() => ({
          status: 503,
          body: helpers.graphError('ServiceUnavailable'),
        }));
        await deliver(helpers, world, first.graph.notification(id, 'created'));
        back();

        expect(helpers.lookInto(first).row(id)).toBeUndefined();
        const failed = world.logged.map((line) => line.event);
        expect(failed).toContain('webhook-step-failed');
        expect(failed).toContain('catch-up-step-failed');
        // The request for the catch-up stays, and waits for the next event (5.10).
        expect(helpers.lookInto(first).state().catch_up_requested_at).not.toBeNull();
      }),
    TIME_LIMIT_MS,
  );

  it(
    'does not look after a subscription by itself once repair has created it',
    () =>
      quietDayAfter(async (helpers, world) => {
        const { first } = world;
        await signIn(helpers, world);
        // The account has lost its subscription, and signs in again (5.11).
        const lost = helpers.lookInto(first).state().subscription_id ?? '';
        await world.mirror.syncStates.clearSubscription(first.accountId, lost);
        first.graph.removeSubscription(lost);

        await helpers.throughTheWaits(first.sync().repair());

        expect(helpers.lookInto(first).state().subscription_id).not.toBeNull();
        // Creating the subscription has requested a catch-up, which the sign-in runs.
        expect(await helpers.throughTheWaits(first.sync().runCatchUp())).toEqual({
          status: 'completed',
        });
      }),
    TIME_LIMIT_MS,
  );

  it(
    'does not look after a subscription by itself once it has taken the place of one that Graph removed',
    () =>
      quietDayAfter(async (helpers, world) => {
        const { first } = world;
        await signIn(helpers, world);
        const old = helpers.lookInto(first).state().subscription_id ?? '';
        const removed = first.graph.lifecycleEvent('subscriptionRemoved');
        first.graph.removeSubscription(old);

        await deliver(helpers, world, removed);

        const state = helpers.lookInto(first).state();
        expect(state.subscription_id).not.toBeNull();
        expect(state.subscription_id).not.toBe(old);
        expect(state.catch_up_requested_at).toBeNull();
      }),
    TIME_LIMIT_MS,
  );

  it(
    'does not ask about an account that needs a new sign-in',
    () =>
      quietDayAfter(async (helpers, world) => {
        const { first } = world;
        await signIn(helpers, world);
        // Microsoft no longer honours the grant, and the engine knows it.
        const account = await first.accounts.getTokens(first.accountId);
        expect(
          await first.accounts.markReauthRequired(first.accountId, account?.updatedAt ?? ''),
        ).toBe(true);
        const [id] = helpers.addMail(first.graph, 'inbox-id', 1, 4);

        await deliver(helpers, world, first.graph.notification(id, 'created'));

        // What came is recorded, and waits for the next sign-in (5.8, step 1).
        expect(helpers.lookInto(first).row(id)).toBeUndefined();
        expect(helpers.lookInto(first).state().catch_up_requested_at).not.toBeNull();
      }),
    TIME_LIMIT_MS,
  );

  it(
    'does not try again by itself once Microsoft has ended the grant in the middle of a delivery',
    () =>
      quietDayAfter(async (helpers, world) => {
        const { first } = world;
        await signIn(helpers, world);
        const [id] = helpers.addMail(first.graph, 'inbox-id', 1, 4);
        first.graph.refusesEveryToken = true;

        await deliver(helpers, world, first.graph.notification(id, 'created'));

        expect((await first.accounts.getTokens(first.accountId))?.status).toBe('reauth_required');
        expect(helpers.lookInto(first).state().catch_up_requested_at).not.toBeNull();
      }),
    TIME_LIMIT_MS,
  );

  it(
    'does not come back by itself after a daily run, whether the run went well or failed (5.13)',
    () =>
      quietDayAfter(async (helpers, world) => {
        const { first, second } = world;
        await signIn(helpers, world);
        // The first account has a quiet day. Graph is away for the second: each of its steps
        // fails after its tries, with the waits between them (3.4).
        const back = second.graph.intercept(() => ({
          status: 503,
          body: helpers.graphError('ServiceUnavailable'),
        }));

        const went = await helpers.throughTheWaits(first.sync().runDailySteps());
        const failed = await helpers.throughTheWaits(second.sync().runDailySteps());
        back();

        expect(went).toEqual({ status: 'renewed' });
        expect(failed.status).toBe('failed');
        // Nothing is left requested: the next try for the account is the run of the next day,
        // which Vercel starts.
        expect(helpers.lookInto(second).state().catch_up_requested_at).toBeNull();
      }),
    TIME_LIMIT_MS,
  );
});

describe('the timers that the engine makes (5.10)', () => {
  const ROOT = join(__dirname, '..', '..');

  /** The folders whose code is deployed: the logic, and the function files (8.5). */
  const FOLDERS = ['src', 'api'];

  /** A file that holds code, whatever it is written in. */
  const IS_CODE = /\.[cm]?[jt]sx?$/;

  /**
   * The engine's own functions that make a timer for whoever calls them. A call of one is a
   * timer made, wherever it stands, so each call is listed like a timer.
   */
  const WRAPPERS = ['sleep', 'afterTheAnswer'];

  /**
   * Every place in the engine's code where a timer is made. The tests above show that the paths
   * they walk leave no timer behind, and they cannot walk every path. This list covers the rest
   * of what a search of the text finds: a timer that it does not name fails the test, and so
   * does a call of one of `WRAPPERS` that it does not name.
   *
   * Add a timer here only after looking at what it does when it fires. It has to belong to work
   * that an inbound request or a scheduled run started, and to end with that work. A timer that
   * starts work of its own, or that repeats, is a schedule. When the new timer stands in a
   * function that other code can call, add that function to `WRAPPERS` as well.
   *
   * The search does not see a timer that is reached under another name, as through a variable
   * that holds `setTimeout`, nor one inside a package that the engine uses. It names where a
   * timer is made and not how often it fires: a change to a listed timer, or to the loop around
   * a listed call, needs the same look as a new timer. And it reads these two folders only,
   * not what a function file loads from another one.
   */
  const KNOWN: Record<string, string[]> = {
    // The time limit of a query, cleared with its answer (6.7). When it fires it ends the query.
    'src/db/client.ts': ['setTimeout'],
    // The time limit of a request for a token (3.3).
    'src/providers/graph/auth.ts': ['setTimeout'],
    // The timer of `sleep`, the time limit of one try of a request to Graph, and the wait
    // between two tries, which is the one call of `sleep` (3.4).
    'src/providers/graph/mailbox.ts': ['setTimeout', 'setTimeout', 'sleep('],
    // `afterTheAnswer` starts the work that follows an answer in a later turn of the event loop
    // (8.5): its declaration and its timer.
    'src/middleware/background.ts': ['afterTheAnswer(', 'setImmediate'],
    // Its two calls. The callback starts the catch-up that a sign-in has requested (4.1, step
    // 10), and the webhook the work of a delivery that it has accepted (4.8). Each runs once,
    // for the request that started it.
    'src/auth/callback.ts': ['afterTheAnswer('],
    'src/webhook/graph.ts': ['afterTheAnswer('],
  };

  /**
   * Everything that a timer can be made with, as a file names it. The test reads the text, so a
   * comment that names one counts as well.
   */
  const TIMER = new RegExp(
    [
      String.raw`\b(?:setTimeout|setInterval|setImmediate)\b`,
      String.raw`\bAbortSignal\s*\.\s*timeout\b`,
      String.raw`\bscheduler\s*\.\s*(?:wait|yield)\b`,
      String.raw`\bAtomics\s*\.\s*wait(?:Async)?\b`,
      String.raw`(?<=['"])(?:node:)?timers(?:\/promises)?(?=['"])`,
      String.raw`\b(?:${WRAPPERS.join('|')})\s*\(`,
    ].join('|'),
    'g',
  );

  it('are the ones that this list names', () => {
    const found: Record<string, string[]> = {};
    for (const folder of FOLDERS) {
      // Git keeps no empty folder, so `api/` is not there before its first function file.
      if (!existsSync(join(ROOT, folder))) {
        continue;
      }
      for (const file of readdirSync(join(ROOT, folder), { encoding: 'utf8', recursive: true })) {
        // A folder can have the name of a code file.
        if (!IS_CODE.test(file) || !statSync(join(ROOT, folder, file)).isFile()) {
          continue;
        }
        const timers = readFileSync(join(ROOT, folder, file), 'utf8').match(TIMER);
        if (timers !== null) {
          found[`${folder}/${file.replace(/\\/g, '/')}`] = timers.map((timer) =>
            timer.replace(/\s/g, ''),
          );
        }
      }
    }

    expect(found).toEqual(KNOWN);
  });
});
