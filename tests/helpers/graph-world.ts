/**
 * What a test of the mailbox code starts from: Microsoft and Graph faked at the HTTP boundary
 * (CONTRACT.md 2.2), the account store in memory, the engine's real sign-in and token layer, and
 * one account that has signed in. A test can have a second person sign in. Nothing here uses a
 * network or a database.
 */
import { randomBytes, randomUUID } from 'node:crypto';

import { createInMemoryAccountStore } from '../../src/db/accounts.memory';
import type { InMemoryAccountStore } from '../../src/db/accounts.memory';
import { createGraphAuth } from '../../src/providers/graph/auth';
import type { GraphAuth } from '../../src/providers/graph/auth';
import { createGraphMailbox } from '../../src/providers/graph/mailbox';
import type { GraphMailbox } from '../../src/providers/graph/mailbox';
import type { MailboxOptions } from '../../src/types/provider';
import { createFakeGraph } from './fake-graph';
import type { FakeGraph } from './fake-graph';
import { createFakeMicrosoft } from './fake-microsoft';
import type { FakeMicrosoft, FakeUser } from './fake-microsoft';

const CLIENT_ID = '11111111-2222-4333-8444-555555555555';
const CLIENT_SECRET = 'client-secret-of-the-test-app';

/** Where the engine of the tests has its webhook (`GRAPH_WEBHOOK_URL`, 8.1). */
export const WEBHOOK_URL = 'https://engine.example.com/webhook/graph';

export interface GraphWorld {
  microsoft: FakeMicrosoft;
  graph: FakeGraph;
  accounts: InMemoryAccountStore;
  auth: GraphAuth;
  /** The account that has signed in. */
  accountId: string;
  /** The account's mailbox for a new unit of work (3.3). */
  mailbox(mode: MailboxOptions['mode']): GraphMailbox;
  /**
   * Another person signs in at the same Microsoft, and so the one engine has one account more.
   * Returns the id of the new account. The faked Microsoft knows one user at a time: from here
   * on it answers a renewal for this person, whoever's refresh token asks.
   */
  signInAs(user: FakeUser): Promise<string>;
  /** The mailbox of any account that has signed in, for a new unit of work (3.3). */
  mailboxOf(accountId: string, mode: MailboxOptions['mode']): GraphMailbox;
}

export async function createGraphWorld(): Promise<GraphWorld> {
  const microsoft = createFakeMicrosoft({ clientId: CLIENT_ID, clientSecret: CLIENT_SECRET });
  const graph = createFakeGraph(microsoft);
  const accounts = createInMemoryAccountStore();
  // One `fetch` for the token requests and for Graph, as in the engine.
  const auth = createGraphAuth({
    config: {
      clientId: CLIENT_ID,
      clientSecret: CLIENT_SECRET,
      tenant: 'consumers',
      redirectUri: 'http://localhost:3000/api/v1/auth/microsoft/callback',
      // A new key for every world, so no key is written down anywhere.
      encryptionKey: randomBytes(32).toString('base64'),
    },
    tokenStore: accounts,
    fetch: graph.fetch,
  });

  // The sign-in of the faked Microsoft's user, as the callback does it (4.1).
  const signIn = async (): Promise<string> => {
    const attempt = {
      state: randomBytes(32).toString('base64url'),
      nonce: randomBytes(16).toString('base64url'),
      codeVerifier: randomBytes(32).toString('base64url'),
    };
    const { code } = microsoft.authorize(await auth.initiateOAuth(attempt));
    const grant = await auth.exchangeCode({
      code,
      nonce: attempt.nonce,
      codeVerifier: attempt.codeVerifier,
    });
    const id = randomUUID();
    const saved = await accounts.saveSignIn({
      accountId: id,
      microsoftUserId: grant.providerUserId,
      email: grant.email,
      displayName: grant.displayName,
      tokenCacheCiphertext: await grant.sealTokens(id),
      grantedScopes: grant.grantedScopes,
    });
    if (saved.status !== 'saved') {
      throw new Error('The sign-in was not stored.');
    }
    return id;
  };
  const accountId = await signIn();

  const mailboxOf: GraphWorld['mailboxOf'] = (id, mode) =>
    createGraphMailbox({
      tokens: auth.tokens(id),
      fetch: graph.fetch,
      mode,
      webhookUrl: WEBHOOK_URL,
    });

  return {
    microsoft,
    graph,
    accounts,
    auth,
    accountId,
    mailbox: (mode) => mailboxOf(accountId, mode),
    signInAs(user) {
      microsoft.user = user;
      return signIn();
    },
    mailboxOf,
  };
}
