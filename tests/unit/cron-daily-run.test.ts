import crypto, { randomUUID } from 'node:crypto';

import type { CronHandlerOptions } from '../../src/cron/maintenance';
import { createCronWorld } from '../helpers/cron-world';
import type { CronCall, CronWorld } from '../helpers/cron-world';
import { GRAPH_ERROR_TEXT, graphError } from '../helpers/fake-graph';
import type { GraphRequest } from '../helpers/fake-graph';
import {
  addMail,
  failureOf,
  lookInto,
  needNewSignIn,
  signInAndCatchUp,
  storedSubscription,
  throughTheWaits,
} from '../helpers/sync-world';
import type { SyncWorld } from '../helpers/sync-world';
import { untouchable } from '../helpers/webhook-world';

// The daily run over every account (CONTRACT.md 5.13), and the cron endpoint that Vercel calls
// for it once a day (4.9). What the run does for one account is tested in
// `sync-daily-steps.test.ts`. Microsoft is faked at the HTTP boundary (2.2) and the stores are in
// memory. No test here uses a network or a database.

const SUBSCRIPTIONS = '/v1.0/subscriptions';
const FOLDER_TREE = '/v1.0/me/mailFolders/delta';
const MINUTE = 60_000;
const SIX_DAYS_MS = 6 * 24 * 60 * MINUTE;
const AWAY = 'The database is away.';
const SUBJECT = 'A subject that no log may hold';
/** The fields of the lines that the daily run writes (3.7, 5.13). */
const MAY_BE_LOGGED = [
  'accountId',
  'step',
  'folderId',
  'failure',
  'providerCode',
  'providerRequestId',
  'message',
  'renewed',
  'recreated',
  'failed',
  'skipped',
];

const refused = { status: 403, body: graphError('ErrorAccessDenied') };

type Change = (options: CronHandlerOptions) => CronHandlerOptions;

const isRenewal = (request: GraphRequest): boolean =>
  request.method === 'PATCH' && request.path.startsWith(SUBSCRIPTIONS);

/** The requests to the account's Graph as method and path, from the request `from` on. */
const sentTo = (account: SyncWorld, from = 0): string[] =>
  account.graph.requests.slice(from).map((request) => `${request.method} ${request.path}`);

const counts = (renewed: number, recreated: number, failed: number, skipped: number) => ({
  renewed,
  recreated,
  failed,
  skipped,
});

/** The one line that a run ends with (5.13). */
const finished = (renewed: number, recreated: number, failed: number, skipped: number) => ({
  level: 'info',
  event: 'daily-run-finished',
  fields: counts(renewed, recreated, failed, skipped),
});

/** The first sign-in of an account, and the catch-up that follows it. */
async function setUp(account: SyncWorld): Promise<string[]> {
  const mail = addMail(account.graph, 'inbox-id', 2);
  await signInAndCatchUp(account);
  return mail;
}

/** An engine in which every account has a mailbox that is set up. */
async function withMailboxes(numberOfAccounts: number, change?: Change): Promise<CronWorld> {
  const world = await createCronWorld(numberOfAccounts, change);
  for (const account of world.accounts) {
    await setUp(account);
  }
  return world;
}

/** The id of the subscription that the store holds for the account. */
const subscriptionOf = (account: SyncWorld): string => storedSubscription(lookInto(account));

/** Every row that the stores hold for the account, as text. */
const rowsOf = (world: CronWorld, account: SyncWorld): string => {
  const own = (row: { account_id: string }): boolean => row.account_id === account.accountId;
  return JSON.stringify([
    world.mirror.syncStates.rows().filter(own),
    world.mirror.folders.rows().filter(own),
    world.mirror.messages.rows().filter(own),
    world.deliveries.rows().filter(own),
    account.accounts.rows(),
  ]);
};

/** The messages that the store holds for the account, as text. */
const messagesOf = (world: CronWorld, account: SyncWorld): string =>
  JSON.stringify(world.mirror.messages.rows().filter((row) => row.account_id === account.accountId));

/**
 * What a call of a schedule with a path carries besides the secret. The names are those that the
 * local scheduler of the Vercel CLI writes (69.2.0, read in its code), which also sets
 * `ce-source` and headers that start with `ce-vss`. The stub check of 8.5 saw such a call arrive
 * at a function with all of these. A call to a deployment has not been seen.
 */
const headersOfASchedule = (): Record<string, string> => ({
  'user-agent': 'vercel-cron/1.0',
  'x-vercel-cron-schedule': '0 3 * * *',
  'ce-specversion': '1.0',
  'ce-type': 'com.vercel.schedule.v1beta',
  'ce-id': randomUUID(),
});

/** How many requests each account's Graph and Microsoft have had so far. */
const requestsSoFar = (world: CronWorld): number[] =>
  world.accounts.flatMap((account) => [account.graph.requests.length, account.microsoft.requests.length]);

/** The body of an answer, read as JSON. */
const bodyOf = async (response: Response): Promise<unknown> => (await response.json()) as unknown;

describe('the daily run (5.13)', () => {
  it('sends PATCH /subscriptions/{id} with a later expiry for every active subscription, and stores the new expiry (T3.7)', async () => {
    const world = await withMailboxes(3);
    const before = [];
    for (const account of world.accounts) {
      const id = subscriptionOf(account);
      // Two days are left of the six: the last renewal was four days ago.
      const expiry = new Date(Date.now() + 2 * 24 * 60 * MINUTE).toISOString();
      await world.mirror.syncStates.storeSubscriptionExpiry(account.accountId, id, expiry);
      before.push({ id, expiry: Date.parse(expiry), sent: account.graph.requests.length });
    }
    const startedAt = Date.now();

    const result = await world.run();

    expect(result).toEqual(counts(3, 0, 0, 0));
    for (const [index, account] of world.accounts.entries()) {
      const was = before[index];
      const renewals = account.graph.requests.slice(was.sent).filter(isRenewal);
      expect(renewals.map((request) => request.path)).toEqual([`${SUBSCRIPTIONS}/${was.id}`]);
      const asked = Date.parse((renewals[0]?.body as { expirationDateTime: string }).expirationDateTime);
      expect(asked).toBeGreaterThan(was.expiry);
      expect(asked).toBeGreaterThanOrEqual(startedAt + SIX_DAYS_MS);
      const state = lookInto(account).state();
      expect(state.subscription_id).toBe(was.id);
      // What is stored is what Graph holds now.
      expect(Date.parse(state.subscription_expires_at ?? '')).toBe(asked);
      expect(account.graph.subscriptions().map((held) => Date.parse(held.expirationDateTime))).toEqual([asked]);
    }
  });

  it('a 404 from Graph leads to a new subscription and a catch-up (T3.7)', async () => {
    const world = await createCronWorld(2);
    const [kept, lost] = world.accounts;
    await setUp(kept);
    const mail = await setUp(lost);
    const old = subscriptionOf(lost);
    lost.graph.removeSubscription(old);
    // What changed while Graph had no subscription was told by no notification.
    lost.graph.changeMessage(mail[1], { isRead: true });
    const sent = lost.graph.requests.length;
    const messagesOfTheOther = messagesOf(world, kept);

    const result = await world.run();

    expect(result).toEqual(counts(1, 1, 0, 0));
    expect(sentTo(lost, sent).slice(0, 2)).toEqual([`PATCH ${SUBSCRIPTIONS}/${old}`, `POST ${SUBSCRIPTIONS}`]);
    const [held] = lost.graph.subscriptions();
    expect(held?.id).not.toBe(old);
    expect(lookInto(lost).state()).toMatchObject({
      subscription_id: held?.id,
      catch_up_requested_at: null,
      catch_up_started_at: null,
    });
    expect(lookInto(lost).row(mail[1])?.is_read).toBe(true);
    // The other account kept its own, and the catch-up of the first wrote none of its messages:
    // its own turn was a quiet one, which reads no message (T3.10).
    expect(kept.graph.subscriptions().map((one) => one.id)).toEqual([subscriptionOf(kept)]);
    expect(messagesOf(world, kept)).toBe(messagesOfTheOther);
  });

  it('sends only the subscription PATCH and the folder delta request for each quiet account (T3.10)', async () => {
    const world = await withMailboxes(2);
    const sent = world.accounts.map((account) => account.graph.requests.length);
    const asked = world.accounts.map((account) => account.microsoft.requests.length);

    const result = await world.run();

    expect(result).toEqual(counts(2, 0, 0, 0));
    for (const [index, account] of world.accounts.entries()) {
      expect(sentTo(account, sent[index])).toEqual([
        `PATCH ${SUBSCRIPTIONS}/${subscriptionOf(account)}`,
        `GET ${FOLDER_TREE}`,
      ]);
      expect(
        account.graph.requests.slice(sent[index]).filter((request) => request.path.includes('/messages')),
      ).toEqual([]);
      expect(account.microsoft.requests).toHaveLength(asked[index]);
    }
  });

  it('counts every account exactly once: renewed, recreated, failed or skipped', async () => {
    const world = await createCronWorld(5);
    const [quiet, lost, broken, lapsed] = world.accounts;
    for (const account of [quiet, lost, broken, lapsed]) {
      await setUp(account);
    }
    lost.graph.removeSubscription(subscriptionOf(lost));
    broken.graph.intercept((request) => (request.path === FOLDER_TREE ? refused : undefined));
    await needNewSignIn(lapsed);
    // The fifth account has signed in, and its mailbox setup has not completed.

    const result = await world.run();

    expect(result).toEqual(counts(1, 1, 1, 2));
    expect(world.logged[world.logged.length - 1]).toEqual(finished(1, 1, 1, 2));
    // Every account is under one count, and under one only.
    expect(Object.values(result).reduce((sum, count) => sum + count, 0)).toBe(world.accounts.length);
    // One PATCH both reauthorises and renews: the engine never calls `reauthorize` (5.9).
    for (const account of world.accounts) {
      expect(sentTo(account).filter((sent) => sent.endsWith('/reauthorize'))).toEqual([]);
    }
  });

  it('takes the accounts that there are when it starts, also one that signed in after an earlier run', async () => {
    let listed: string[] = [];
    const world = await withMailboxes(2, (options) => ({
      ...options,
      accounts: { ...options.accounts, listIds: async () => listed },
    }));
    const [first, later] = world.accounts;
    listed = [first.accountId];
    expect(await world.run()).toEqual(counts(1, 0, 0, 0));
    const sent = later.graph.requests.length;

    // The second account signs in. The next run can come to the same instance of the function.
    listed = [first.accountId, later.accountId];

    expect(await world.run()).toEqual(counts(2, 0, 0, 0));
    expect(sentTo(later, sent)).toEqual([
      `PATCH ${SUBSCRIPTIONS}/${subscriptionOf(later)}`,
      `GET ${FOLDER_TREE}`,
    ]);
  });

  it('counts an id that the list names and that is no account any more as skipped', async () => {
    const gone = randomUUID();
    const world = await withMailboxes(1, (options) => ({
      ...options,
      accounts: {
        ...options.accounts,
        // An account that was deleted after the run had listed it.
        listIds: async () => [...(await options.accounts.listIds()), gone].sort(),
      },
    }));

    const result = await world.run();

    expect(result).toEqual(counts(1, 0, 0, 1));
    expect(world.logged).toEqual([finished(1, 0, 0, 1)]);
    // Nothing was written for it.
    expect(world.stored()).not.toContain(gone);
  });

  it('asks for one mailbox for each account in a run, and for new ones in the next run (3.3)', async () => {
    const made: string[] = [];
    const world = await withMailboxes(2, (options) => ({
      ...options,
      mailbox: (accountId) => {
        made.push(accountId);
        return options.mailbox(accountId);
      },
    }));
    const ids = world.accounts.map((account) => account.accountId);

    await world.run();

    expect(made).toEqual(ids);

    await world.run();

    // An account in a run is a unit of work of its own, which loads the token cache at its
    // start (3.3): no mailbox serves two runs.
    expect(made).toEqual([...ids, ...ids]);
  });

  it('goes on to the next account when a step fails on one', async () => {
    const world = await withMailboxes(3);
    const [first, second, third] = world.accounts;
    first.graph.intercept((request) => (isRenewal(request) ? refused : undefined));
    const sent = [second, third].map((account) => account.graph.requests.length);

    const result = await world.run();

    expect(result).toEqual(counts(2, 0, 1, 0));
    for (const [index, account] of [second, third].entries()) {
      expect(sentTo(account, sent[index])).toEqual([
        `PATCH ${SUBSCRIPTIONS}/${subscriptionOf(account)}`,
        `GET ${FOLDER_TREE}`,
      ]);
    }
  });

  test.each<[string, (broken: () => string) => Change]>([
    [
      'the state of the account cannot be read',
      (broken) => (options) => ({
        ...options,
        accounts: {
          ...options.accounts,
          getTokens: async (accountId) => {
            if (accountId === broken()) {
              throw new Error(AWAY);
            }
            return options.accounts.getTokens(accountId);
          },
        },
      }),
    ],
    [
      'no mailbox can be made for the account',
      (broken) => (options) => ({
        ...options,
        mailbox: (accountId) => {
          if (accountId === broken()) {
            throw new Error(AWAY);
          }
          return options.mailbox(accountId);
        },
      }),
    ],
  ])('goes on to the next account when %s', async (_what, change) => {
    let broken = '';
    const world = await withMailboxes(
      2,
      change(() => broken),
    );
    const [first, second] = world.accounts;
    broken = first.accountId;
    const sent = [first, second].map((account) => account.graph.requests.length);

    const result = await world.run();

    expect(result).toEqual(counts(1, 0, 1, 0));
    expect(first.graph.requests).toHaveLength(sent[0]);
    expect(second.graph.requests.slice(sent[1]).filter(isRenewal)).toHaveLength(1);
    expect(world.logged).toEqual([
      {
        level: 'error',
        event: 'daily-run-account-failed',
        fields: { accountId: first.accountId, failure: 'Error', message: AWAY },
      },
      finished(1, 0, 1, 0),
    ]);
  });

  it('writes nothing of what was thrown when it is no Error, and goes on to the next account', async () => {
    let broken = '';
    const world = await withMailboxes(2, (options) => ({
      ...options,
      accounts: {
        ...options.accounts,
        getTokens: async (accountId) => {
          if (accountId === broken) {
            // What a library can throw: a text, which may quote the data it failed on.
            throw `a row with the subject "${SUBJECT}"`;
          }
          return options.accounts.getTokens(accountId);
        },
      },
    }));
    const [first, second] = world.accounts;
    broken = first.accountId;
    const sent = second.graph.requests.length;

    const result = await world.run();

    expect(result).toEqual(counts(1, 0, 1, 0));
    expect(second.graph.requests.slice(sent).filter(isRenewal)).toHaveLength(1);
    expect(world.logged).toEqual([
      {
        level: 'error',
        event: 'daily-run-account-failed',
        fields: { accountId: first.accountId, failure: 'unknown' },
      },
      finished(1, 0, 1, 0),
    ]);
  });

  it('comes to the last account of the list, however many there are before it', async () => {
    // Ids that are no account any more are skipped at once, so they make a long list cheap.
    const before = Array.from({ length: 1_500 }, () => randomUUID());
    const world = await withMailboxes(1, (options) => ({
      ...options,
      accounts: {
        ...options.accounts,
        listIds: async () => [...before, ...(await options.accounts.listIds())],
      },
    }));

    expect(await world.run()).toEqual(counts(1, 0, 0, before.length));
  });

  it('goes through every account, however long the ones before it took', async () => {
    // Together less than the five minutes that a function runs (5.10). More is out of scope (9).
    const seconds = [140, 140, 0];
    const world = await withMailboxes(3, (options) => ({
      ...options,
      mailbox: (accountId) => {
        jest.setSystemTime(Date.now() + (seconds.shift() ?? 0) * 1_000);
        return options.mailbox(accountId);
      },
    }));

    jest.useFakeTimers();
    try {
      expect(await throughTheWaits(world.run())).toEqual(counts(3, 0, 0, 0));
    } finally {
      jest.useRealTimers();
    }
  });

  it('takes the accounts one after another, in the order of the list', async () => {
    const world = await withMailboxes(3);
    // The second account has more to do than the others: a catch-up, with requests of its own.
    await world.mirror.syncStates.requestCatchUp(world.accounts[1].accountId, new Date().toISOString());
    const order: string[] = [];
    for (const account of world.accounts) {
      account.graph.intercept(() => {
        order.push(account.accountId);
        return undefined;
      });
    }

    expect(await world.run()).toEqual(counts(3, 0, 0, 0));

    // Every request for one account was sent before the first one for the next.
    const turns = order.filter((accountId, index) => accountId !== order[index - 1]);
    expect(turns).toEqual(world.accounts.map((account) => account.accountId));
    expect(order.length).toBeGreaterThan(2 * turns.length);
  });

  it('asks for the state of an account when its turn comes, and not before', async () => {
    const world = await withMailboxes(2);
    const [first, second] = world.accounts;
    const sent = second.graph.requests.length;
    const held = first.graph.holdFirst(isRenewal);

    const running = world.run();
    await held.arrived;
    // While the first account is at work, the second one comes to need a new sign-in.
    await needNewSignIn(second);
    held.release();

    expect(await running).toEqual(counts(1, 0, 0, 1));
    expect(second.graph.requests).toHaveLength(sent);
  });

  it('skips an account that needs a new sign-in: nothing is sent for it, and nothing of it changes', async () => {
    const world = await withMailboxes(2);
    const [lapsed, active] = world.accounts;
    await needNewSignIn(lapsed);
    const rows = rowsOf(world, lapsed);
    const sent = [lapsed.graph.requests.length, lapsed.microsoft.requests.length];

    const result = await world.run();

    expect(result).toEqual(counts(1, 0, 0, 1));
    expect([lapsed.graph.requests.length, lapsed.microsoft.requests.length]).toEqual(sent);
    // Its account, its sync state, its folders, its messages and its deliveries are as they were.
    expect(rowsOf(world, lapsed)).toBe(rows);
    expect(subscriptionOf(active)).toBe(active.graph.subscriptions()[0]?.id);
  });

  it('gets a new token for an account whose access token is no longer good, through the token layer', async () => {
    const world = await withMailboxes(1);
    const [account] = world.accounts;
    // A day later the access token of the last run has long run out.
    account.graph.refuseTokensIssuedSoFar();
    const asked = account.microsoft.requests.length;
    const cache = (await account.accounts.getTokens(account.accountId))?.tokenCacheCiphertext;

    const result = await world.run();

    expect(result).toEqual(counts(1, 0, 0, 0));
    expect(account.microsoft.requests).toHaveLength(asked + 1);
    // The cache with the rotated refresh token was stored (3.3).
    const stored = (await account.accounts.getTokens(account.accountId))?.tokenCacheCiphertext;
    expect(typeof stored).toBe('string');
    expect(stored).not.toBe(cache);
  });

  it('counts an account whose refresh fails as failed, marks it reauth_required, and skips it from the next run on', async () => {
    const world = await withMailboxes(2);
    const [ended, active] = world.accounts;
    ended.graph.refuseTokensIssuedSoFar();
    ended.microsoft.revokeGrant();
    const sent = ended.graph.requests.length;

    const first = await world.run();

    expect(first).toEqual(counts(1, 0, 1, 0));
    expect((await ended.accounts.getTokens(ended.accountId))?.status).toBe('reauth_required');
    // The renewal was tried once, the refresh failed, and nothing came after it.
    expect(sentTo(ended, sent)).toEqual([`PATCH ${SUBSCRIPTIONS}/${subscriptionOf(ended)}`]);
    expect(world.logged).toEqual([
      {
        level: 'warn',
        event: 'daily-run-step-failed',
        fields: {
          accountId: ended.accountId,
          step: 'subscription',
          failure: 'REAUTH_REQUIRED',
          // What Microsoft's token endpoint said, and its id for the request (3.7).
          providerCode: 'invalid_grant',
          providerRequestId: expect.stringMatching(/^[0-9a-f-]{36}$/) as unknown as string,
        },
      },
      finished(1, 0, 1, 0),
    ]);

    const second = await world.run();

    expect(second).toEqual(counts(1, 0, 0, 1));
    expect(ended.graph.requests).toHaveLength(sent + 1);
    expect(subscriptionOf(active)).toBe(active.graph.subscriptions()[0]?.id);
  });

  it('counts an account whose grant ends after its subscription was extended as failed, and skips it from the next run on', async () => {
    const world = await withMailboxes(1);
    const [account] = world.accounts;
    const id = subscriptionOf(account);
    const expiry = new Date(Date.now() + 2 * 24 * 60 * MINUTE).toISOString();
    await world.mirror.syncStates.storeSubscriptionExpiry(account.accountId, id, expiry);
    let ended = false;
    account.graph.intercept((request) => {
      if (request.path === FOLDER_TREE && !ended) {
        // Between the two steps the user takes the engine's access away.
        ended = true;
        account.graph.refuseTokensIssuedSoFar();
        account.microsoft.revokeGrant();
      }
      return undefined;
    });

    const first = await world.run();

    expect(first).toEqual(counts(0, 0, 1, 0));
    expect(world.logged.map((line) => [line.event, line.fields.step, line.fields.failure])).toEqual([
      ['daily-run-step-failed', 'folders', 'REAUTH_REQUIRED'],
      ['daily-run-finished', undefined, undefined],
    ]);
    // Step 1 was done: `failed` does not say that the subscription was not extended.
    const state = lookInto(account).state();
    expect(state.subscription_id).toBe(id);
    expect(Date.parse(state.subscription_expires_at ?? '')).toBeGreaterThan(Date.parse(expiry));
    expect((await account.accounts.getTokens(account.accountId))?.status).toBe('reauth_required');

    expect(await world.run()).toEqual(counts(0, 0, 0, 1));
  });

  it('ends with one line of the four counts, and writes nothing else on a quiet day', async () => {
    const world = await withMailboxes(2);

    await world.run();

    expect(world.logged).toEqual([finished(2, 0, 0, 0)]);
  });

  it('writes one line for each step that failed: the account, the step and what the log may hold of the failure', async () => {
    const world = await withMailboxes(2);
    const [first] = world.accounts;
    first.graph.intercept((request) =>
      isRenewal(request) || request.path === FOLDER_TREE ? refused : undefined,
    );

    await world.run();

    const failure = {
      failure: 'PROVIDER_FORBIDDEN',
      providerCode: 'ErrorAccessDenied',
      providerRequestId: expect.stringMatching(/^[0-9a-f-]{36}$/) as unknown as string,
    };
    expect(world.logged).toEqual([
      {
        level: 'warn',
        event: 'daily-run-step-failed',
        fields: { accountId: first.accountId, step: 'subscription', ...failure },
      },
      {
        level: 'warn',
        event: 'daily-run-step-failed',
        fields: { accountId: first.accountId, step: 'folders', ...failure },
      },
      finished(1, 0, 1, 0),
    ]);
  });

  it('writes its lines at every run, also when the run before wrote the same ones', async () => {
    const world = await withMailboxes(1);
    world.accounts[0].graph.intercept((request) => (isRenewal(request) ? refused : undefined));
    const events = (): string[] => world.logged.map((line) => line.event);

    await world.run();
    const ofOneRun = events();
    // The next day's run can come to the same instance of the function.
    await world.run();

    expect(ofOneRun).toEqual(['daily-run-step-failed', 'daily-run-finished']);
    expect(events()).toEqual([...ofOneRun, ...ofOneRun]);
  });

  it('writes no token, no clientState, no secret and nothing of the mail to the log (3.7)', async () => {
    const world = await createCronWorld(2);
    const [failing, lost] = world.accounts;
    const mail = [...(await setUp(failing)), ...(await setUp(lost))];
    // A catch-up that reads messages, and one whose folder fails.
    lost.graph.removeSubscription(subscriptionOf(lost));
    lost.graph.changeMessage(mail[3], { isRead: true, subject: SUBJECT });
    await world.mirror.syncStates.requestCatchUp(failing.accountId, new Date().toISOString());
    failing.graph.intercept((request) =>
      request.path.endsWith('/messages/delta') ? refused : undefined,
    );

    expect(await world.run()).toEqual(counts(0, 1, 1, 0));

    const said = JSON.stringify(world.logged);
    expect(world.logged.map((line) => `${line.event} ${String(line.fields.step ?? '')}`.trim())).toEqual([
      'daily-run-step-failed folder',
      'daily-run-step-failed folder',
      'daily-run-finished',
    ]);
    expect(said).not.toContain(world.secret);
    expect(said).not.toContain(GRAPH_ERROR_TEXT);
    for (const account of world.accounts) {
      for (const tokens of account.microsoft.issued) {
        for (const token of [tokens.accessToken, tokens.refreshToken, tokens.idToken]) {
          if (token !== null) {
            expect(said).not.toContain(token);
          }
        }
      }
      for (const held of account.graph.subscriptions()) {
        expect(said).not.toContain(String(held.clientState));
      }
      expect(said).not.toContain(String(lookInto(account).state().client_state_hash));
    }
    for (const id of mail) {
      expect(said).not.toContain(id);
    }
    expect(said).not.toContain(SUBJECT);
    for (const account of world.accounts) {
      for (const address of [account.microsoft.user.email, account.microsoft.user.preferredUsername]) {
        expect(said.toLowerCase()).not.toContain(String(address).toLowerCase());
      }
    }
    // A line holds ids, a step, the kind of a failure and counts, and no other field.
    for (const line of world.logged) {
      expect(MAY_BE_LOGGED).toEqual(expect.arrayContaining(Object.keys(line.fields)));
    }
  });

  it('answers four zeros for an engine without accounts', async () => {
    const world = await createCronWorld(0);

    expect(await world.run()).toEqual(counts(0, 0, 0, 0));
    expect(world.logged).toEqual([finished(0, 0, 0, 0)]);
  });

  it('rejects when the accounts cannot be listed, and names no count', async () => {
    const world = await withMailboxes(2, (options) => ({
      ...options,
      accounts: {
        ...options.accounts,
        listIds: async () => {
          throw new Error(AWAY);
        },
      },
    }));
    const sent = requestsSoFar(world);

    const failure = await failureOf(world.run());

    expect(failure).toEqual(new Error(AWAY));
    expect(requestsSoFar(world)).toEqual(sent);
    expect(world.logged).toEqual([]);
  });

  it('two runs that overlap leave every account with one subscription, the stored one (5.13)', async () => {
    const world = await withMailboxes(2);
    const ids = world.accounts.map(subscriptionOf);

    const results = await Promise.all([world.run(), world.run()]);

    expect(results).toEqual([counts(2, 0, 0, 0), counts(2, 0, 0, 0)]);
    for (const [index, account] of world.accounts.entries()) {
      expect(account.graph.subscriptions().map((held) => held.id)).toEqual([ids[index]]);
      expect(lookInto(account).state()).toMatchObject({
        subscription_id: ids[index],
        catch_up_requested_at: null,
        catch_up_started_at: null,
      });
    }
  });

  it('lets one of two runs that overlap do the catch-up that is requested, and counts no failure for the other (5.10)', async () => {
    const world = await withMailboxes(1);
    const [account] = world.accounts;
    await world.mirror.syncStates.requestCatchUp(account.accountId, new Date().toISOString());
    // The first run holds the claim: its catch-up waits for Graph at its first folder.
    const held = account.graph.holdFirst((request) => request.path.endsWith('/messages/delta'));
    const first = world.run();
    await held.arrived;
    const sent = account.graph.requests.length;

    const second = await world.run();

    // The second run extended the subscription and left the catch-up to the first.
    expect(second).toEqual(counts(1, 0, 0, 0));
    expect(sentTo(account, sent)).toEqual([`PATCH ${SUBSCRIPTIONS}/${subscriptionOf(account)}`]);
    expect(lookInto(account).state().catch_up_started_at).not.toBeNull();

    held.release();

    expect(await first).toEqual(counts(1, 0, 0, 0));
    // Only the run that had the claim cleared it, and the request with it.
    expect(lookInto(account).state()).toMatchObject({
      catch_up_requested_at: null,
      catch_up_started_at: null,
    });
  });
});

describe('the cron endpoint (4.9)', () => {
  const ENVELOPE = 'application/json; charset=utf-8';

  it('does the daily run and answers 200 with the four counts', async () => {
    const world = await withMailboxes(2);
    const sent = world.accounts.map((account) => account.graph.requests.length);

    const response = await world.call();

    expect(response.status).toBe(200);
    expect(response.headers.get('content-type')).toBe(ENVELOPE);
    expect(await bodyOf(response)).toEqual({ data: counts(2, 0, 0, 0), meta: {} });
    for (const [index, account] of world.accounts.entries()) {
      expect(account.graph.requests.slice(sent[index]).filter(isRenewal)).toHaveLength(1);
    }
  });

  it('answers when the run has finished, and not before (A24)', async () => {
    const world = await withMailboxes(2);
    const last = world.accounts[1];
    const held = last.graph.holdFirst((request) => request.path === FOLDER_TREE);
    let answered = false;

    const calling = world.call().then((response) => {
      answered = true;
      return response;
    });
    // The last request of the run has arrived at Graph, and has no answer yet.
    await held.arrived;
    const answeredMeanwhile = answered;
    held.release();
    const response = await calling;

    expect(answeredMeanwhile).toBe(false);
    expect(response.status).toBe(200);
    expect(await bodyOf(response)).toEqual({ data: counts(2, 0, 0, 0), meta: {} });
  });

  it('still answers 200 when an account failed, and says how many did (A24)', async () => {
    const world = await withMailboxes(2);
    world.accounts[0].graph.intercept((request) => (isRenewal(request) ? refused : undefined));

    const response = await world.call();

    expect(response.status).toBe(200);
    expect(await bodyOf(response)).toEqual({ data: counts(1, 0, 1, 0), meta: {} });
  });

  // An endpoint of the UI answers a failure at the provider under the provider's code, with
  // `Retry-After` on a 429 (3.4). This endpoint has two codes (4.9), and neither is one of those.
  it.each<[string, number, string, number]>([
    ['429', 429, 'ApplicationThrottled', 3],
    ['503', 503, 'ServiceUnavailable', 3],
    ['400', 400, 'BadRequest', 1],
  ])('answers 200 while Graph answers %s to an account, and counts the account as failed', async (_status, status, code, tries) => {
    const world = await withMailboxes(2);
    const [failing, other] = world.accounts;
    failing.graph.intercept((request) =>
      isRenewal(request) ? { status, body: graphError(code), headers: { 'retry-after': '0' } } : undefined,
    );
    const sent = failing.graph.requests.length;
    const kept = subscriptionOf(other);

    const response = await world.call();

    expect(response.status).toBe(200);
    expect(response.headers.get('retry-after')).toBeNull();
    expect(await bodyOf(response)).toEqual({ data: counts(1, 0, 1, 0), meta: {} });
    // Background work: the renewal was tried as often as 3.4 has it, and then given up.
    expect(failing.graph.requests.slice(sent).filter(isRenewal)).toHaveLength(tries);
    // The other account kept its subscription, in the store and at Graph.
    expect(subscriptionOf(other)).toBe(kept);
    expect(other.graph.subscriptions().map((held) => held.id)).toEqual([kept]);
  });

  it('logs the four counts in one line', async () => {
    const world = await withMailboxes(1);

    await world.call();

    expect(world.logged).toEqual([finished(1, 0, 0, 0)]);
  });

  it('answers 500 INTERNAL_ERROR when the run cannot go through the accounts', async () => {
    const world = await withMailboxes(2, (options) => ({
      ...options,
      accounts: {
        ...options.accounts,
        listIds: async () => {
          throw new Error(AWAY);
        },
      },
    }));
    const sent = requestsSoFar(world);

    const response = await world.call();

    expect(response.status).toBe(500);
    expect(response.headers.get('content-type')).toBe(ENVELOPE);
    expect(await bodyOf(response)).toEqual({
      error: { code: 'INTERNAL_ERROR', message: 'The engine could not handle the request.', details: [] },
    });
    expect(world.logged).toEqual([
      { level: 'error', event: 'request-failed', fields: { failure: 'Error', message: AWAY } },
    ]);
    expect(requestsSoFar(world)).toEqual(sent);
  });

  it('does the run at the next call, although the last one could not go through the accounts', async () => {
    let away = true;
    const world = await withMailboxes(1, (options) => ({
      ...options,
      accounts: {
        ...options.accounts,
        listIds: async () => {
          if (away) {
            throw new Error(AWAY);
          }
          return options.accounts.listIds();
        },
      },
    }));
    expect((await world.call()).status).toBe(500);
    away = false;

    // It can come to the same instance of the function.
    const response = await world.call();

    expect(response.status).toBe(200);
    expect(await bodyOf(response)).toEqual({ data: counts(1, 0, 0, 0), meta: {} });
  });

  it('answers 200 with every account failed when the store fails for each of them after the list was read', async () => {
    const world = await withMailboxes(2, (options) => ({
      ...options,
      accounts: {
        ...options.accounts,
        getTokens: async () => {
          throw new Error(AWAY);
        },
      },
    }));
    const sent = requestsSoFar(world);

    const response = await world.call();

    // Only a list of the accounts that cannot be read is the 500 of 4.9. What fails in the turn
    // of an account is that account's failure (5.13), also when it fails for every one of them.
    expect(response.status).toBe(200);
    expect(await bodyOf(response)).toEqual({ data: counts(0, 0, 2, 0), meta: {} });
    expect(world.logged.map((line) => line.event)).toEqual([
      'daily-run-account-failed',
      'daily-run-account-failed',
      'daily-run-finished',
    ]);
    expect(requestsSoFar(world)).toEqual(sent);
  });

  it('answers both of two calls that overlap (5.13)', async () => {
    const world = await withMailboxes(2);

    const responses = await Promise.all([world.call(), world.call()]);

    for (const response of responses) {
      expect(response.status).toBe(200);
      expect(await bodyOf(response)).toEqual({ data: counts(2, 0, 0, 0), meta: {} });
    }
  });

  describe('without the right secret (T3.15)', () => {
    const UNAUTHENTICATED = {
      error: {
        code: 'UNAUTHENTICATED',
        message: 'The request does not carry the right secret.',
        details: [],
      },
    };

    /** Another secret of the same length. */
    const another = (secret: string): string =>
      `${secret.slice(0, -1)}${secret.endsWith('A') ? 'B' : 'A'}`;

    // The header has to be the one that Vercel sends, to the letter (4.9).
    test.each<[string, (secret: string) => string | null]>([
      ['no Authorization header', () => null],
      ['an empty header', () => ''],
      ['another secret', (secret) => `Bearer ${another(secret)}`],
      ['the secret and one character more', (secret) => `Bearer ${secret}x`],
      ['the secret without its last character', (secret) => `Bearer ${secret.slice(0, -1)}`],
      ['the secret without the scheme', (secret) => secret],
      ['the scheme without a secret', () => 'Bearer'],
      ['another scheme', (secret) => `Basic ${secret}`],
      ['the scheme in small letters', (secret) => `bearer ${secret}`],
      ['two spaces after the scheme', (secret) => `Bearer  ${secret}`],
      ['the header twice', (secret) => `Bearer ${secret}, Bearer ${secret}`],
    ])('answers 401 UNAUTHENTICATED to %s: nothing is sent, and nothing changes in the store', async (_what, header) => {
      const world = await withMailboxes(2);
      const sent = requestsSoFar(world);
      const before = world.stored();

      const response = await world.call({ authorization: header(world.secret) });

      expect(response.status).toBe(401);
      expect(response.headers.get('content-type')).toBe(ENVELOPE);
      expect(await bodyOf(response)).toEqual(UNAUTHENTICATED);
      expect(requestsSoFar(world)).toEqual(sent);
      expect(world.stored()).toBe(before);
      expect(world.logged).toEqual([]);
    });

    it('takes the secret from the Authorization header alone', async () => {
      const world = await withMailboxes(1);
      const sent = requestsSoFar(world);

      const response = await world.call({
        authorization: null,
        query: `?authorization=${encodeURIComponent(`Bearer ${world.secret}`)}`,
        headers: {
          'x-cron-secret': world.secret,
          'proxy-authorization': `Bearer ${world.secret}`,
          'content-type': 'application/json',
        },
        body: JSON.stringify({ authorization: `Bearer ${world.secret}` }),
      });

      expect(response.status).toBe(401);
      expect(await bodyOf(response)).toEqual(UNAUTHENTICATED);
      expect(requestsSoFar(world)).toEqual(sent);
    });

    it('takes nothing that makes a request look like a call of the schedule in the place of the secret', async () => {
      const world = await withMailboxes(1);
      const sent = requestsSoFar(world);

      const response = await world.call({ authorization: null, headers: headersOfASchedule() });

      expect(response.status).toBe(401);
      expect(await bodyOf(response)).toEqual(UNAUTHENTICATED);
      expect(requestsSoFar(world)).toEqual(sent);
    });

    // "To the letter" has one limit, which is not the engine's: a `Request` hands a header over
    // without the white space around its value, so that white space was never part of it.
    it('takes the header as the request hands it over, without white space around the whole value', async () => {
      const world = await withMailboxes(1);

      const response = await world.call({ authorization: `  Bearer ${world.secret}\t ` });

      expect(response.status).toBe(200);
    });

    it('reads nothing before it has seen the right secret', async () => {
      const touched: string[] = [];
      const world = await createCronWorld(2, (options) => ({
        ...options,
        accounts: untouchable(options.accounts, touched),
        syncStates: untouchable(options.syncStates, touched),
        folders: untouchable(options.folders, touched),
        messages: untouchable(options.messages, touched),
        deliveries: untouchable(options.deliveries, touched),
        mailbox: () => {
          touched.push('mailbox');
          throw new Error('This request must not ask for a mailbox.');
        },
      }));

      const refusedCall = await world.call({ authorization: null });

      expect(refusedCall.status).toBe(401);
      expect(touched).toEqual([]);

      // With the secret, the same engine does ask its store: the test would have seen it.
      const accepted = await world.call();

      expect(accepted.status).toBe(500);
      expect(touched).toEqual(['listIds']);
    });

    it('compares in constant time, whatever the length of what was sent', async () => {
      const world = await withMailboxes(1);
      const compared = jest.spyOn(crypto, 'timingSafeEqual');

      await world.call({ authorization: `Bearer ${another(world.secret)}` });
      await world.call({ authorization: 'Bearer x' });
      await world.call({ authorization: `Bearer ${world.secret}${'x'.repeat(4_000)}` });

      // One comparison for each call, of two values of one length: a difference in length ends
      // no comparison early, and `timingSafeEqual` does not throw over one.
      expect(compared).toHaveBeenCalledTimes(3);
      for (const [one, other] of compared.mock.calls) {
        expect(one.byteLength).toBe(other.byteLength);
      }
    });
  });

  describe('everything else in the request is ignored', () => {
    test.each<[string, CronCall]>([
      ['a body of JSON', { body: '{"renewed":99,"accounts":[]}', headers: { 'content-type': 'application/json' } }],
      ['a body that is no JSON, sent as JSON', { body: '<<<', headers: { 'content-type': 'application/json' } }],
      ['a body of another type', { body: 'run=all', headers: { 'content-type': 'application/x-www-form-urlencoded' } }],
      ['a body without a type', { body: new Uint8Array([0, 159, 146, 150]) }],
      ['a query', { query: '?account=someone&dry=1' }],
      // The handshake belongs to the webhook (4.8). Here the token is a part of the query like any other.
      ['a validationToken in the query', { query: '?validationToken=abc' }],
      // The limit of 1 MB belongs to the endpoints that read a body (3.5). This one reads none.
      ['a body of two megabytes', { body: 'x'.repeat(2 * 1024 * 1024) }],
      ['the headers that the Vercel CLI writes for a call of a schedule', { headers: headersOfASchedule() }],
      ['the Origin of the UI', { headers: { origin: 'https://mail.example.com' } }],
    ])('%s', async (_what, sent) => {
      const world = await withMailboxes(1);

      const response = await world.call(sent);

      expect(response.status).toBe(200);
      expect(await bodyOf(response)).toEqual({ data: counts(1, 0, 0, 0), meta: {} });
      // The endpoint is not for a browser: no answer of it allows an origin (3.2).
      expect([...response.headers.keys()].filter((name) => name.startsWith('access-control-'))).toEqual([]);
    });

    it('a call that repeats the id of an earlier one does the run again: nothing is remembered of a call (5.13)', async () => {
      const world = await withMailboxes(1);
      const [account] = world.accounts;
      const sent = account.graph.requests.length;
      const headers = headersOfASchedule();

      const answers = [await world.call({ headers }), await world.call({ headers })];

      expect(answers.map((response) => response.status)).toEqual([200, 200]);
      expect(account.graph.requests.slice(sent).filter(isRenewal)).toHaveLength(2);
    });
  });

  describe('any other method is 404 NOT_FOUND (8.5)', () => {
    // The course's prompt has the endpoint take GET. The contract has POST alone.
    test.each(['GET', 'PUT', 'PATCH', 'DELETE', 'OPTIONS', 'HEAD'])('%s, with the secret or without it', async (method) => {
      const world = await withMailboxes(1);
      const sent = requestsSoFar(world);
      const before = world.stored();

      const answers = [await world.call({ method }), await world.call({ method, authorization: null })];

      for (const response of answers) {
        expect(response.status).toBe(404);
        expect(await bodyOf(response)).toEqual({
          error: { code: 'NOT_FOUND', message: 'No such route.', details: [] },
        });
        // `OPTIONS` is no preflight here: the 204 of 3.2 belongs to the endpoints with a JWT.
        expect([...response.headers.keys()].filter((name) => name.startsWith('access-control-'))).toEqual([]);
      }
      expect(requestsSoFar(world)).toEqual(sent);
      expect(world.stored()).toBe(before);
      expect(world.logged).toEqual([]);
    });
  });
});

describe('a cron endpoint that is given no log of its own (3.7)', () => {
  it('writes its lines to the console, one line of JSON each', async () => {
    const world = await withMailboxes(2, ({ log: _none, ...options }) => options);
    const [failing] = world.accounts;
    failing.graph.intercept((request) => (isRenewal(request) ? refused : undefined));
    const info = jest.spyOn(console, 'info').mockImplementation(() => undefined);
    const warn = jest.spyOn(console, 'warn').mockImplementation(() => undefined);
    const error = jest.spyOn(console, 'error').mockImplementation(() => undefined);

    const response = await world.call();

    expect(response.status).toBe(200);
    expect(info.mock.calls).toEqual([
      ['{"event":"daily-run-finished","renewed":1,"recreated":0,"failed":1,"skipped":0}'],
    ]);
    expect(warn.mock.calls).toHaveLength(1);
    expect(JSON.parse(String(warn.mock.calls[0]?.[0]))).toMatchObject({
      event: 'daily-run-step-failed',
      accountId: failing.accountId,
      step: 'subscription',
    });
    expect(error.mock.calls).toEqual([]);
  });
});
