import { randomBytes, randomUUID } from 'node:crypto';

import { createInMemoryAccountStore } from '../../src/db/accounts.memory';
import type { InMemoryAccountStore } from '../../src/db/accounts.memory';
import type { TokenStore } from '../../src/db/accounts';
import * as providerModule from '../../src/providers/graph';
import { createGraphProvider } from '../../src/providers/graph';
import type { GraphProviderOptions } from '../../src/providers/graph';
import type { GraphAuthConfig } from '../../src/providers/graph/auth';
import type { EmailProvider, Mailbox, ProviderOperations } from '../../src/types/provider';
import { createFakeGraph, graphError } from '../helpers/fake-graph';
import type { FakeGraph } from '../helpers/fake-graph';
import { createFakeMicrosoft } from '../helpers/fake-microsoft';
import type { FakeMicrosoft } from '../helpers/fake-microsoft';
import { failureOf, throughTheWaits } from '../helpers/sync-world';

// The Graph implementation of the provider interface, whole (CONTRACT.md 7.6): what a handler is
// given. Microsoft is faked at the HTTP boundary (2.2), and nothing here uses a network.

const CLIENT_ID = '11111111-2222-4333-8444-555555555555';
const CLIENT_SECRET = 'client-secret-of-the-test-app';
const WEBHOOK_URL = 'https://engine.example.com/webhook/graph';

interface World {
  microsoft: FakeMicrosoft;
  graph: FakeGraph;
  accounts: InMemoryAccountStore;
  provider: EmailProvider;
  /** The faked Microsoft's user signs in, as the callback does it (4.1). Returns the account. */
  signIn(): Promise<string>;
}

function createWorld(
  change: (options: GraphProviderOptions) => GraphProviderOptions = (options) => options,
): World {
  const microsoft = createFakeMicrosoft({ clientId: CLIENT_ID, clientSecret: CLIENT_SECRET });
  const graph = createFakeGraph(microsoft);
  const accounts = createInMemoryAccountStore();
  const provider = createGraphProvider(
    change({
      config: {
        clientId: CLIENT_ID,
        clientSecret: CLIENT_SECRET,
        tenant: 'consumers',
        redirectUri: 'http://localhost:3000/api/v1/auth/microsoft/callback',
        encryptionKey: randomBytes(32).toString('base64'),
      },
      tokenStore: accounts,
      webhookUrl: WEBHOOK_URL,
      fetch: graph.fetch,
    }),
  );
  return {
    microsoft,
    graph,
    accounts,
    provider,
    async signIn() {
      const attempt = {
        state: randomBytes(32).toString('base64url'),
        nonce: randomBytes(16).toString('base64url'),
        codeVerifier: randomBytes(32).toString('base64url'),
      };
      const { code } = microsoft.authorize(await provider.initiateOAuth(attempt));
      const grant = await provider.exchangeCode({
        code,
        nonce: attempt.nonce,
        codeVerifier: attempt.codeVerifier,
      });
      const accountId = randomUUID();
      const saved = await accounts.saveSignIn({
        accountId,
        microsoftUserId: grant.providerUserId,
        email: grant.email,
        displayName: grant.displayName,
        tokenCacheCiphertext: await grant.sealTokens(accountId),
        grantedScopes: grant.grantedScopes,
      });
      if (saved.status !== 'saved') {
        throw new Error('The sign-in was not stored.');
      }
      return accountId;
    },
  };
}

const last = <T>(items: T[]): T => {
  const item = items[items.length - 1];
  if (item === undefined) {
    throw new Error('Nothing has arrived.');
  }
  return item;
};

const tick = (): Promise<void> =>
  new Promise((resolve) => {
    setImmediate(resolve);
  });

describe('createGraphProvider', () => {
  test('sends nothing when it is made, and nothing when a mailbox is taken from it', async () => {
    const world = createWorld();
    const accountId = await world.signIn();
    const sentToMicrosoft = world.microsoft.requests.length;

    world.provider.mailbox(accountId, { mode: 'interactive' });
    world.provider.mailbox(accountId, { mode: 'background' });
    await tick();

    expect(world.graph.requests).toHaveLength(0);
    expect(world.microsoft.requests).toHaveLength(sentToMicrosoft);
  });

  test('a sign-in through it gives the account a mailbox that Graph answers', async () => {
    const world = createWorld();

    const accountId = await world.signIn();
    const inbox = await world.provider
      .mailbox(accountId, { mode: 'interactive' })
      .findWellKnownFolder('inbox');

    expect(inbox).toBe('inbox-id');
    expect(last(world.graph.requests).headers.authorization).toBe(
      `Bearer ${world.microsoft.issued[0].accessToken}`,
    );
  });

  test('a mailbox has every method of the interface, the token check among them (7.6)', async () => {
    const world = createWorld();
    const accountId = await world.signIn();

    const mailbox = world.provider.mailbox(accountId, { mode: 'interactive' });

    expect(Object.keys(mailbox).sort()).toEqual(
      [
        'createWatch',
        'findWellKnownFolder',
        'getMessage',
        'listFolderChanges',
        'listMessageChanges',
        'listMessages',
        'listWatches',
        'markRead',
        'refreshAccessToken',
        'renewWatch',
        'sendMessage',
        'stopWatch',
      ].sort(),
    );
  });

  test('the token check and the requests of one mailbox share one unit of work (3.3)', async () => {
    const opened: string[] = [];
    const world = createWorld((options) => ({
      ...options,
      tokenStore: {
        ...options.tokenStore,
        getTokens: async (accountId) => {
          opened.push(accountId);
          return options.tokenStore.getTokens(accountId);
        },
      },
    }));
    const accountId = await world.signIn();
    const mailbox = world.provider.mailbox(accountId, { mode: 'interactive' });

    // A request first: the unit of work has opened the stored cache, and holds the first token.
    await mailbox.findWellKnownFolder('inbox');
    const status = await mailbox.refreshAccessToken({ force: true });
    await mailbox.findWellKnownFolder('inbox');

    expect(status.refreshed).toBe(true);
    expect(world.microsoft.issued).toHaveLength(2);
    const [first, renewed] = world.microsoft.issued;
    // The check renewed the token of this very unit of work: the request that follows carries
    // the new token, and not the one that the unit of work held before.
    expect(world.graph.requests.map((request) => request.headers.authorization)).toEqual([
      `Bearer ${first.accessToken}`,
      `Bearer ${renewed.accessToken}`,
    ]);
    // The stored cache was opened once, at the start. The second read is the check's proof
    // that the new tokens are in the store.
    expect(opened).toEqual([accountId, accountId]);
  });

  test('the mode reaches the mailbox: a call from the UI is not repeated, background work is (3.4)', async () => {
    const world = createWorld();
    const accountId = await world.signIn();
    jest.useFakeTimers();
    try {
      world.graph.answerNext(503, graphError('ServiceUnavailable'));
      const error = await throughTheWaits(
        failureOf(world.provider.mailbox(accountId, { mode: 'interactive' }).findWellKnownFolder('inbox')),
      );
      const afterTheUi = world.graph.requests.length;
      world.graph.answerNext(503, graphError('ServiceUnavailable'));
      const inbox = await throughTheWaits(
        world.provider.mailbox(accountId, { mode: 'background' }).findWellKnownFolder('inbox'),
      );

      expect(error).toMatchObject({ code: 'PROVIDER_UNAVAILABLE' });
      expect(afterTheUi).toBe(1);
      expect(inbox).toBe('inbox-id');
      expect(world.graph.requests).toHaveLength(3);
    } finally {
      jest.useRealTimers();
    }
  });

  test("the webhook's address reaches the mailbox: a subscription names it twice (5.4)", async () => {
    const world = createWorld();
    const accountId = await world.signIn();

    await world.provider
      .mailbox(accountId, { mode: 'background' })
      .createWatch({ secret: 'c0ffee00'.repeat(8) });

    expect(last(world.graph.requests).body).toMatchObject({
      notificationUrl: WEBHOOK_URL,
      lifecycleNotificationUrl: WEBHOOK_URL,
    });
  });

  test('a setting that the sign-in layer refuses is refused when the provider is made', () => {
    expect(() =>
      createWorld((options) => ({
        ...options,
        config: { ...options.config, tenant: 'common' },
      })),
    ).toThrow('MICROSOFT_TENANT must be "consumers".');
  });
});

describe('what the module gives away', () => {
  test('one function, and nothing of MSAL or the Graph client', () => {
    expect(Object.keys(providerModule)).toEqual(['createGraphProvider']);
  });
});

// The shapes this file exports, pinned at compile time: the whole provider interface, made of
// the engine's own types. A change to one of them means changing this list on purpose.
type Equal<A, B> =
  (<T>() => T extends A ? 1 : 2) extends (<T>() => T extends B ? 1 : 2) ? true : false;
type Assert<Proof extends true> = Proof;

export type TheProviderIsTheWholeInterface = Assert<
  Equal<ReturnType<typeof createGraphProvider>, EmailProvider>
>;
export type ItsMailboxCarriesOutEveryOperationOfAMailbox = Assert<
  Equal<
    keyof ReturnType<EmailProvider['mailbox']>,
    keyof Mailbox
  >
>;
export type AllFourteenOperationsAreBuilt = Assert<
  Equal<
    keyof ProviderOperations,
    | 'buildSignInUrl'
    | 'redeemAuthorizationCode'
    | 'getAccessToken'
    | 'findWellKnownFolder'
    | 'readFolderChanges'
    | 'readNewestMessages'
    | 'readMessageChanges'
    | 'readOneMessage'
    | 'sendMessage'
    | 'setReadState'
    | 'createSubscription'
    | 'renewSubscription'
    | 'listSubscriptions'
    | 'deleteSubscription'
  >
>;
export type OptionsAreTheSettingsTheTokenStoreTheWebhooksAddressAndFetch = Assert<
  Equal<
    GraphProviderOptions,
    {
      config: GraphAuthConfig;
      tokenStore: TokenStore;
      webhookUrl: string;
      fetch: typeof fetch;
    }
  >
>;
