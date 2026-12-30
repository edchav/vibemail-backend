import { randomBytes, randomUUID } from 'node:crypto';

import { version as msalVersion } from '@azure/msal-node';
import type { ConfidentialClientApplication, Configuration } from '@azure/msal-node';

import { createInMemoryAccountStore } from '../../src/db/accounts.memory';
import type { InMemoryAccountStore } from '../../src/db/accounts.memory';
import { createGraphAuth } from '../../src/providers/graph/auth';
import type { GraphAuth } from '../../src/providers/graph/auth';
import type { OAuthStart } from '../../src/types/provider';
import { createFakeMicrosoft } from '../helpers/fake-microsoft';
import type { FakeMicrosoft } from '../helpers/fake-microsoft';
import { engineFiles, textOf } from '../helpers/repository';
import { TEST_CLIENT_ID, TEST_CLIENT_SECRET, TEST_REDIRECT_URI } from '../helpers/test-env';

// Every dealing with the Microsoft identity platform goes through MSAL, and the engine builds no
// token request itself (CONTRACT.md 3.3). MSAL is set up so that it logs no personal data (3.7).
//
// Microsoft is faked at the HTTP boundary (2.2), and a request that the engine had put together
// by itself can look there like one of MSAL's. The tests here tell the two apart: by what MSAL
// alone puts on a request, and by what the engine builds MSAL with.
//
// The real MSAL runs. One class of it is extended, the one the contract names: it notes what
// the engine builds it with, and leaves all the work to the class that it extends.

/** An MSAL application that the engine built, and the configuration that the engine gave it. */
interface Built {
  configuration: Configuration;
  application: ConfidentialClientApplication;
}

// Every MSAL application that the engine has built in the test that runs. The call of `jest.mock`
// is moved to the top of the file, above this line, so its factory may use the list only once
// this line has run: the list is read when an application is built, and not before.
const mockBuilt: Built[] = [];

jest.mock('@azure/msal-node', () => {
  const msal = jest.requireActual<typeof import('@azure/msal-node')>('@azure/msal-node');
  return {
    __esModule: true,
    ...msal,
    ConfidentialClientApplication: class extends msal.ConfidentialClientApplication {
      constructor(configuration: Configuration) {
        super(configuration);
        mockBuilt.push({ configuration, application: this });
      }
    },
  };
});

beforeEach(() => {
  mockBuilt.length = 0;
});

interface World {
  microsoft: FakeMicrosoft;
  accounts: InMemoryAccountStore;
  auth: GraphAuth;
}

/** The engine's sign-in and token layer, with Microsoft faked and the account store in memory. */
function createWorld(): World {
  const microsoft = createFakeMicrosoft({
    clientId: TEST_CLIENT_ID,
    clientSecret: TEST_CLIENT_SECRET,
  });
  const accounts = createInMemoryAccountStore();
  const auth = createGraphAuth({
    config: {
      clientId: TEST_CLIENT_ID,
      clientSecret: TEST_CLIENT_SECRET,
      tenant: 'consumers',
      redirectUri: TEST_REDIRECT_URI,
      // A new key for every world, so no key is written down anywhere.
      encryptionKey: randomBytes(32).toString('base64'),
    },
    tokenStore: accounts,
    fetch: microsoft.fetch,
  });
  return { microsoft, accounts, auth };
}

/** The three values the login route generates for one sign-in attempt (4.5). */
const newSignInAttempt = (): OAuthStart => ({
  state: randomBytes(32).toString('base64url'),
  nonce: randomBytes(16).toString('base64url'),
  codeVerifier: randomBytes(32).toString('base64url'),
});

/**
 * A whole sign-in, as the callback does it (4.1): the user signs in at the address the engine
 * built, the code is redeemed, and the grant is stored. Returns the id of the account.
 */
async function signIn(world: World): Promise<string> {
  const attempt = newSignInAttempt();
  const { code } = world.microsoft.authorize(await world.auth.initiateOAuth(attempt));
  const grant = await world.auth.exchangeCode({
    code,
    nonce: attempt.nonce,
    codeVerifier: attempt.codeVerifier,
  });
  const accountId = randomUUID();
  const saved = await world.accounts.saveSignIn({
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
}

/** A refresh that the caller forces, for an account that has just signed in. */
async function refreshByForce(world: World): Promise<void> {
  const accountId = await signIn(world);
  await world.auth.tokens(accountId).accessToken({ forceRefresh: true });
}

// MSAL says in the address of a sign-in and in every token request which library it is and in
// which version: `x-client-SKU` and `x-client-VER`, there in the query and here in the form.
// The engine sets neither, which the first test below holds: so a request that carries them was
// put together by MSAL.
interface Maker {
  library: string | undefined;
  version: string | undefined;
}

const MSAL: Maker = { library: 'msal.js.node', version: msalVersion };

const makerOf = (fields: Record<string, string>): Maker => ({
  library: fields['x-client-SKU'],
  version: fields['x-client-VER'],
});

describe('the two fields that tell a request of MSAL', () => {
  test('are named nowhere in the engine, and neither is the library as they name it', () => {
    const naming = engineFiles().filter((file) =>
      /x-client-sku|x-client-ver|msal\.js\.node/i.test(textOf(file)),
    );

    expect(naming).toEqual([]);
  });
});

describe('the address of a sign-in (3.3, 4.5)', () => {
  test('is put together by MSAL, and not by the engine', async () => {
    const { auth } = createWorld();

    const address = new URL(await auth.initiateOAuth(newSignInAttempt()));

    expect(makerOf(Object.fromEntries(address.searchParams))).toEqual(MSAL);
  });
});

describe('a token request (3.3)', () => {
  test.each<[string, (world: World) => Promise<unknown>, string[]]>([
    ['the redemption of a code', signIn, ['authorization_code']],
    [
      'the refresh of an access token that is about to run out',
      async (world) => {
        // MSAL refreshes a token that is valid for less than 5 more minutes (3.3).
        world.microsoft.expiresIn = 290;
        const accountId = await signIn(world);
        await world.auth.tokens(accountId).accessToken();
      },
      ['authorization_code', 'refresh_token'],
    ],
    ['the refresh that a caller forces', refreshByForce, ['authorization_code', 'refresh_token']],
  ])('%s is sent by MSAL, and not by the engine', async (_request, work, grantTypes) => {
    const world = createWorld();

    await work(world);

    // Every request that reached Microsoft, the ones of the sign-in before a refresh as well.
    const { requests } = world.microsoft;
    expect(requests.map((request) => request.form.grant_type)).toEqual(grantTypes);
    expect(requests.map((request) => makerOf(request.form))).toEqual(grantTypes.map(() => MSAL));
  });
});

describe('the option of MSAL to log personal data (3.7)', () => {
  test.each<[string, (world: World) => Promise<unknown>]>([
    ['builds the address of a sign-in', (world) => world.auth.initiateOAuth(newSignInAttempt())],
    ['redeems the code of a sign-in', signIn],
    ['refreshes an access token', refreshByForce],
  ])('is off in every MSAL application that the engine builds when it %s', async (_work, work) => {
    const world = createWorld();

    await work(world);

    // MSAL does this work (3.3), so the engine has built an application for it.
    expect(mockBuilt).not.toHaveLength(0);
    const off = mockBuilt.map(() => false);
    // The option as the engine set it. Left out, it is off as well: `false` is MSAL's default.
    expect(
      mockBuilt.map(
        ({ configuration }) => configuration.system?.loggerOptions?.piiLoggingEnabled ?? false,
      ),
    ).toEqual(off);
    // The option as each application holds it when the work is done.
    expect(
      mockBuilt.map(({ application }) => application.getLogger().isPiiLoggingEnabled()),
    ).toEqual(off);
  });
});
