/**
 * The Graph implementation of the provider interface, whole (CONTRACT.md 7.6): the sign-in and
 * the token layer (`auth.ts`) joined with the mailbox (`mailbox.ts`). This is what a handler is
 * given. The engine's own shapes go in and come out, and nothing of MSAL or of Graph does.
 *
 * Where this differs from the course's repository (D29): the course has `auth.ts` alone in its
 * provider folder, and its function files call Gmail's client themselves. Here every call to
 * Microsoft goes through the one interface in `src/types/provider.ts`, so one file has to put
 * the two halves of its implementation together.
 */
import type { TokenStore } from '../../db/accounts';
import type { EmailProvider } from '../../types/provider';
import { createGraphAuth } from './auth';
import type { GraphAuthConfig } from './auth';
import { createGraphMailbox } from './mailbox';

export interface GraphProviderOptions {
  /** The app registration and the key of the token cache (8.1). */
  config: GraphAuthConfig;
  /** Where the encrypted token cache of an account is kept (3.3). */
  tokenStore: TokenStore;
  /** The full public address of the engine's webhook (`GRAPH_WEBHOOK_URL`, 8.1). */
  webhookUrl: string;
  /** What sends the requests to Microsoft. The tests pass a fake (2.2). */
  fetch: typeof fetch;
}

/**
 * Sends nothing by itself. It throws when a setting is one that the sign-in layer refuses, and
 * the error names the variable and never its value (8.1).
 */
export function createGraphProvider(options: GraphProviderOptions): EmailProvider {
  const auth = createGraphAuth({
    config: options.config,
    tokenStore: options.tokenStore,
    fetch: options.fetch,
  });

  return {
    initiateOAuth: (request) => auth.initiateOAuth(request),
    exchangeCode: (request) => auth.exchangeCode(request),

    mailbox(accountId, { mode }) {
      // One token layer for one unit of work (3.3): the token check and every request of this
      // mailbox read the account's cache once and share what a refresh brought.
      const tokens = auth.tokens(accountId);
      return {
        ...createGraphMailbox({
          tokens,
          fetch: options.fetch,
          mode,
          webhookUrl: options.webhookUrl,
        }),
        refreshAccessToken: (refresh) => tokens.refreshAccessToken(refresh),
      };
    },
  };
}
