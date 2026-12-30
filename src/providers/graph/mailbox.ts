/**
 * One account's mailbox at Microsoft Graph (CONTRACT.md 3.4, 7.6): the five methods that read,
 * the one that sends (4.3), the one that sets a message's read state (4.4) and the four that
 * keep the subscription (5.4). Graph is called from this file and from nowhere else, and always
 * with a token from the token layer. Graph's JSON and status codes end here: what leaves is the
 * engine's own shapes, or a ProviderError.
 */
import { Client, ResponseType } from '@microsoft/microsoft-graph-client';

import { ProviderError } from '../../types/provider';
import type {
  ChangesPage,
  Mailbox,
  MailboxOptions,
  OutgoingRecipient,
  ProviderErrorInfo,
  Watch,
} from '../../types/provider';
import type { TokenLayer } from './auth';
import {
  folderChangeFrom,
  idOf,
  isRecord,
  messageChangeFrom,
  messageFrom,
  watchFrom,
} from './normalize';

/**
 * Every method of `Mailbox` that sends a request to Graph. The one that is left,
 * `refreshAccessToken`, is the token layer's (`auth.ts`), and `index.ts` joins the two.
 */
export type GraphMailbox = Pick<
  Mailbox,
  | 'findWellKnownFolder'
  | 'listFolderChanges'
  | 'listMessages'
  | 'listMessageChanges'
  | 'getMessage'
  | 'sendMessage'
  | 'markRead'
  | 'createWatch'
  | 'renewWatch'
  | 'listWatches'
  | 'stopWatch'
>;

export interface GraphMailboxOptions {
  /** The account's tokens for this unit of work (3.3). */
  tokens: TokenLayer;
  /** What sends the requests to Graph. The tests pass a fake (2.2). */
  fetch: typeof fetch;
  mode: MailboxOptions['mode'];
  /**
   * The full public address of the engine's webhook (`GRAPH_WEBHOOK_URL`, 8.1). Graph sends
   * the notifications of a subscription there, and its lifecycle events as well (5.4).
   */
  webhookUrl: string;
}

/** A cursor is a link of Graph. A token is never sent to another address. */
const GRAPH = 'https://graph.microsoft.com/';

// FIELDS of 3.4: what the engine keeps of a message.
const MESSAGE_FIELDS = [
  'id',
  'conversationId',
  'internetMessageId',
  'parentFolderId',
  'subject',
  'bodyPreview',
  'body',
  'from',
  'sender',
  'toRecipients',
  'ccRecipients',
  'bccRecipients',
  'replyTo',
  'receivedDateTime',
  'sentDateTime',
  'lastModifiedDateTime',
  'isRead',
  'hasAttachments',
  'importance',
  'inferenceClassification',
  'flag',
  'categories',
  'webLink',
].join(',');
// What a folder round reads of a folder (5.5), and a baseline of a message (5.6).
const FOLDER_FIELDS = 'id,displayName,parentFolderId,isHidden';
const BASELINE_FIELDS = 'id,isRead,lastModifiedDateTime';

// Without the first, a message gets a new id when it moves to another folder (3.4).
const IMMUTABLE_IDS = 'IdType="ImmutableId"';
const WITH_HTML_BODIES = `${IMMUTABLE_IDS}, outlook.body-content-type="html"`;
// The page size of a change listing is the builders' choice (7.5).
const IN_PAGES_OF_50 = `${IMMUTABLE_IDS}, odata.maxpagesize=50`;

// A subscription is asked for 6 days at a time. Graph allows 7 for messages (5.4).
const WATCH_LIFETIME_MS = 6 * 24 * 60 * 60 * 1000;

const REQUEST_TIMEOUT_MS = 10_000;
const REQUESTS_IN_FLIGHT = 4;
const BACKGROUND_TRIES = 3;
// A send is tried once, whoever asks for it: a second try could deliver the message twice (4.3).
const SEND_TRIES = 1;
// Before the second try and before the third, unless Graph names a time itself.
const WAITS_MS = [1_000, 2_000];
// A Retry-After beyond this is not waited for: the call fails, and later work takes it up.
const LONGEST_WAIT_MS = 60_000;

const MAILBOX_CODES = ['mailboxnotenabledforrestapi', 'mailboxnotsupportedforrestapi'];
const EXPIRED_CURSOR_CODE = 'syncstatenotfound';
const UTC_TIME = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d+)?Z$/;

/** What Graph answered to one request. */
interface Answer {
  status: number;
  /** The body as JSON, or undefined when it is not JSON. */
  body: unknown;
  /** Graph's `error.code`, as it came. */
  code: string | null;
  retryAfter: string | null;
  requestId: string | null;
  /** When the engine sent the request (5.12). */
  sentAt: string;
}

type Query = Record<string, string | number>;

/**
 * What a request changes at Graph. A request without one is a GET. With `statusOnly`, the
 * status is the whole answer: once it says that Graph did what was asked, the body is not
 * waited for.
 */
type Change = (
  | { method: 'POST' | 'PATCH'; body: Record<string, unknown> }
  | { method: 'DELETE' }
) & { statusOnly?: true };

const isGraphLink = (value: unknown): value is string =>
  typeof value === 'string' && value.startsWith(GRAPH);

/** A cursor the caller hands back. Anything but a link of Graph is the caller's mistake. */
function linkOf(cursor: string): string {
  if (!isGraphLink(cursor)) {
    throw new Error('A cursor has to be a link that Microsoft Graph gave.');
  }
  return cursor;
}

// Graph's codes are compared without regard to case: its documents and its answers differ.
const codeIs = (answer: Answer, codes: string[]): boolean =>
  answer.code !== null && codes.includes(answer.code.toLowerCase());

/** `404` with one of the mailbox codes never means that something is gone (3.4). */
const isGone = (answer: Answer): boolean => answer.status === 404 && !codeIs(answer, MAILBOX_CODES);

const hasExpired = (answer: Answer): boolean =>
  answer.status === 410 || codeIs(answer, [EXPIRED_CURSOR_CODE]);

const isWorthAnotherTry = (answer: Answer): boolean =>
  (answer.status === 429 || answer.status >= 500) && !codeIs(answer, [EXPIRED_CURSOR_CODE]);

/** Graph's code and its id for the request. Both are for the log (3.7). */
function detailsOf(answer: Answer): ProviderErrorInfo {
  const details: ProviderErrorInfo = {};
  if (answer.code !== null) {
    details.providerCode = answer.code;
  }
  if (answer.requestId !== null) {
    details.providerRequestId = answer.requestId;
  }
  return details;
}

/** The engine's error for an answer, by status and code and never by Graph's text (3.4). */
function failureOf(answer: Answer): ProviderError {
  const details = detailsOf(answer);
  if (answer.status === 400) {
    return new ProviderError('PROVIDER_REJECTED', 'Microsoft Graph did not accept the request.', details);
  }
  if (answer.status === 403) {
    return new ProviderError('PROVIDER_FORBIDDEN', 'Microsoft Graph does not allow the request.', details);
  }
  if (answer.status === 404 && codeIs(answer, MAILBOX_CODES)) {
    return new ProviderError(
      'MAILBOX_NOT_AVAILABLE',
      'The mailbox cannot be reached through Microsoft Graph.',
      details,
    );
  }
  if (answer.status === 413) {
    return new ProviderError('PAYLOAD_TOO_LARGE', 'The request is too large for Microsoft Graph.', details);
  }
  if (answer.status === 429) {
    if (answer.retryAfter !== null) {
      details.retryAfter = answer.retryAfter;
    }
    return new ProviderError('RATE_LIMITED', 'Microsoft Graph is limiting the requests.', details);
  }
  return new ProviderError('PROVIDER_UNAVAILABLE', 'Microsoft Graph could not answer the request.', details);
}

const unusable = (answer: Answer): ProviderError =>
  new ProviderError(
    'PROVIDER_UNAVAILABLE',
    'Microsoft Graph sent an answer that cannot be used.',
    detailsOf(answer),
  );

/** How long a Retry-After asks to wait: seconds, or a date. Null when it cannot be read. */
function waitOf(retryAfter: string | null): number | null {
  if (retryAfter === null) {
    return null;
  }
  const value = retryAfter.trim();
  if (/^\d+$/.test(value)) {
    return Number(value) * 1_000;
  }
  const until = Date.parse(value);
  return Number.isNaN(until) ? null : Math.max(0, until - Date.now());
}

const sixDaysFromNow = (): string => new Date(Date.now() + WATCH_LIFETIME_MS).toISOString();

/**
 * A recipient as Graph takes one (4.3). One without a name is sent without one: JSON has no
 * place for a property that is undefined.
 */
const recipientFor = ({ address, name }: OutgoingRecipient): Record<string, unknown> => ({
  emailAddress: { address, name },
});

const sleep = (milliseconds: number): Promise<void> =>
  new Promise((resolve) => {
    setTimeout(resolve, milliseconds);
  });

/** Lets at most `limit` pieces of work run at one time, in the order they came. */
function createLimiter(limit: number): <Result>(work: () => Promise<Result>) => Promise<Result> {
  let running = 0;
  const waiting: Array<() => void> = [];
  return async (work) => {
    if (running < limit) {
      running += 1;
    } else {
      // The work that ends hands its place over, so `running` stays as it is.
      await new Promise<void>((resolve) => {
        waiting.push(resolve);
      });
    }
    try {
      return await work();
    } finally {
      const next = waiting.shift();
      if (next === undefined) {
        running -= 1;
      } else {
        next();
      }
    }
  };
}

/** One page of a change listing: its entries, and the link that continues or ends it. */
function changesPage<Change>(
  answer: Answer,
  read: (entry: unknown) => Change | null,
): ChangesPage<Change> {
  const { body } = answer;
  if (!isRecord(body) || !Array.isArray(body.value)) {
    throw unusable(answer);
  }
  const changes: Change[] = [];
  for (const entry of body.value) {
    const change = read(entry);
    if (change === null) {
      throw unusable(answer);
    }
    changes.push(change);
  }
  const next = body['@odata.nextLink'];
  if (next !== undefined) {
    if (!isGraphLink(next)) {
      throw unusable(answer);
    }
    return { status: 'more', changes, nextCursor: next };
  }
  const delta = body['@odata.deltaLink'];
  if (!isGraphLink(delta)) {
    throw unusable(answer);
  }
  return { status: 'complete', changes, syncCursor: delta };
}

export function createGraphMailbox(options: GraphMailboxOptions): GraphMailbox {
  const { tokens } = options;
  const tries = options.mode === 'background' ? BACKGROUND_TRIES : 1;
  const inTurn = createLimiter(REQUESTS_IN_FLIGHT);

  // One middleware of our own, and so none of the client's: its retry handler would repeat a
  // request that this file must not repeat (3.4), and its last handler uses the global `fetch`.
  const client = Client.initWithMiddleware({
    middleware: {
      execute: async (context) => {
        context.response = await options.fetch(context.request, context.options);
      },
    },
  });

  /** Sends one request and reads its answer, all within 10 seconds (3.4). */
  const send = (
    url: string,
    query: Query | null,
    prefer: string | null,
    token: string,
    change?: Change,
  ): Promise<Answer> =>
    inTurn(async () => {
      const controller = new AbortController();
      let timedOut = false;
      const timer = setTimeout(() => {
        timedOut = true;
        controller.abort();
      }, REQUEST_TIMEOUT_MS);
      const sentAt = new Date().toISOString();
      try {
        const headers: Record<string, string> = { Authorization: `Bearer ${token}` };
        if (prefer !== null) {
          headers.Prefer = prefer;
        }
        const request = client
          .api(url)
          .headers(headers)
          .option('signal', controller.signal)
          .responseType(ResponseType.RAW);
        if (query !== null) {
          request.query(query);
        }
        let response: unknown;
        if (change === undefined) {
          response = await request.get();
        } else if (change.method === 'DELETE') {
          response = await request.delete();
        } else if (change.method === 'POST') {
          response = await request.post(change.body);
        } else {
          response = await request.patch(change.body);
        }
        if (!(response instanceof Response)) {
          throw new Error('The Graph client returned no response.');
        }
        let body: unknown;
        if (change?.statusOnly === true && response.ok) {
          // The status has said it all, so the rest of the answer is let go and not read. If
          // it broke off or stalled, what Graph has done would be reported as not done.
          response.body?.cancel().catch(() => undefined);
        } else {
          const text = await response.text();
          try {
            body = JSON.parse(text);
          } catch {
            body = undefined;
          }
        }
        const error = isRecord(body) && isRecord(body.error) ? body.error : {};
        return {
          status: response.status,
          body,
          code: typeof error.code === 'string' ? error.code : null,
          retryAfter: response.headers.get('retry-after'),
          requestId: response.headers.get('request-id'),
          sentAt,
        };
      } catch {
        // What was thrown is not passed on: it can hold the request, and with it the token.
        throw timedOut
          ? new ProviderError('PROVIDER_TIMEOUT', 'Microsoft Graph did not answer within 10 seconds.')
          : new ProviderError('PROVIDER_UNAVAILABLE', 'Microsoft Graph could not be reached.');
      } finally {
        clearTimeout(timer);
      }
    });

  /**
   * One call to Graph under the rules of 3.3 and 3.4. A token that Graph refuses is renewed
   * once, and the request repeated once. Background work tries a call up to 3 times, unless
   * `most` allows fewer.
   */
  const call = async (
    url: string,
    query: Query | null,
    prefer: string | null,
    change?: Change,
    most: number = tries,
  ): Promise<Answer> => {
    let refused = false;
    let renew = false;

    const attempt = async (): Promise<Answer> => {
      for (;;) {
        // A failed renewal leaves `renew` set, so the next try does not use the refused token.
        const token = await tokens.accessToken({ forceRefresh: renew });
        renew = false;
        const answer = await send(url, query, prefer, token, change);
        if (answer.status !== 401) {
          return answer;
        }
        if (refused) {
          throw await tokens.refusedByGraph();
        }
        refused = true;
        renew = true;
      }
    };

    for (let attempts = 1; ; attempts += 1) {
      let failure: ProviderError;
      let asked: number | null = null;
      try {
        const answer = await attempt();
        if (!isWorthAnotherTry(answer)) {
          return answer;
        }
        failure = failureOf(answer);
        asked = waitOf(answer.retryAfter);
      } catch (error) {
        // A network error or a timeout, at Graph or at the token endpoint.
        const transient =
          error instanceof ProviderError &&
          (error.code === 'PROVIDER_UNAVAILABLE' || error.code === 'PROVIDER_TIMEOUT');
        if (!transient) {
          throw error;
        }
        failure = error;
      }
      const wait = asked ?? WAITS_MS[attempts - 1];
      if (attempts >= most || wait > LONGEST_WAIT_MS) {
        throw failure;
      }
      if (wait > 0) {
        await sleep(wait);
      }
    }
  };

  return {
    async findWellKnownFolder(name) {
      const answer = await call(
        `/me/mailFolders/${encodeURIComponent(name)}`,
        { $select: 'id' },
        IMMUTABLE_IDS,
      );
      if (isGone(answer)) {
        return null;
      }
      if (answer.status !== 200) {
        throw failureOf(answer);
      }
      const id = isRecord(answer.body) ? idOf(answer.body) : null;
      if (id === null) {
        throw unusable(answer);
      }
      return id;
    },

    async listFolderChanges({ cursor }) {
      const answer =
        cursor === null
          ? await call('/me/mailFolders/delta', { $select: FOLDER_FIELDS }, IN_PAGES_OF_50)
          : await call(linkOf(cursor), null, IN_PAGES_OF_50);
      if (cursor !== null && hasExpired(answer)) {
        return { status: 'cursor-expired' };
      }
      if (answer.status !== 200) {
        throw failureOf(answer);
      }
      return changesPage(answer, folderChangeFrom);
    },

    async listMessages({ folderId, limit, cursor }) {
      const answer =
        cursor === undefined
          ? await call(
              `/me/mailFolders/${encodeURIComponent(folderId)}/messages`,
              { $top: limit, $orderby: 'receivedDateTime desc', $select: MESSAGE_FIELDS },
              WITH_HTML_BODIES,
            )
          : await call(linkOf(cursor), null, WITH_HTML_BODIES);
      if (isGone(answer)) {
        return { status: 'folder-gone' };
      }
      if (answer.status !== 200) {
        throw failureOf(answer);
      }
      const { body } = answer;
      if (!isRecord(body) || !Array.isArray(body.value)) {
        throw unusable(answer);
      }
      const messages = [];
      for (const entry of body.value) {
        const message = messageFrom(entry, answer.sentAt);
        if (message === null) {
          throw unusable(answer);
        }
        messages.push(message);
      }
      const next = body['@odata.nextLink'];
      if (next !== undefined && !isGraphLink(next)) {
        throw unusable(answer);
      }
      return { status: 'page', messages, nextCursor: next ?? null };
    },

    async listMessageChanges(request) {
      let answer: Answer;
      if (request.cursor !== undefined) {
        answer = await call(linkOf(request.cursor), null, IN_PAGES_OF_50);
        if (hasExpired(answer)) {
          return { status: 'cursor-expired' };
        }
      } else {
        if (!UTC_TIME.test(request.since)) {
          throw new Error('The start of a change listing has to be a time in UTC.');
        }
        answer = await call(
          `/me/mailFolders/${encodeURIComponent(request.folderId)}/messages/delta`,
          { $select: BASELINE_FIELDS, $filter: `receivedDateTime ge ${request.since}` },
          IN_PAGES_OF_50,
        );
      }
      if (isGone(answer)) {
        return { status: 'folder-gone' };
      }
      if (answer.status !== 200) {
        throw failureOf(answer);
      }
      return changesPage(answer, messageChangeFrom);
    },

    async getMessage(messageId) {
      const answer = await call(
        `/me/messages/${encodeURIComponent(messageId)}`,
        { $select: MESSAGE_FIELDS },
        WITH_HTML_BODIES,
      );
      if (isGone(answer)) {
        return { status: 'gone', requestedAt: answer.sentAt };
      }
      if (answer.status !== 200) {
        throw failureOf(answer);
      }
      const message = messageFrom(answer.body, answer.sentAt);
      if (message === null) {
        throw unusable(answer);
      }
      return { status: 'found', message };
    },

    async sendMessage(message) {
      const change: Change = {
        method: 'POST',
        body: {
          message: {
            subject: message.subject,
            body: { contentType: message.body.contentType, content: message.body.content },
            toRecipients: message.toRecipients.map(recipientFor),
            ccRecipients: message.ccRecipients.map(recipientFor),
            bccRecipients: message.bccRecipients.map(recipientFor),
          },
          saveToSentItems: true,
        },
        // Graph has taken the message once it answers with a 2xx, and it sends nothing more.
        statusOnly: true,
      };
      // No form of ids is asked for: Graph answers a send with nothing (4.3). The request that
      // follows a refused token is still made: Graph did not take the first one.
      const answer = await call('/me/sendMail', null, null, change, SEND_TRIES);
      // Graph documents 202. Any other 2xx says the same, that the message was taken, and
      // calling that a failure would invite a second send.
      if (answer.status < 200 || answer.status >= 300) {
        throw failureOf(answer);
      }
    },

    async markRead(messageId, isRead) {
      // Graph answers with the whole message as it is now, its body included, so the request
      // carries both preferences, as every request does that returns a body (3.4). The read
      // state is all that is taken from the answer: what else the message holds reaches the
      // mirror as every other change does (5.7).
      const answer = await call(`/me/messages/${encodeURIComponent(messageId)}`, null, WITH_HTML_BODIES, {
        method: 'PATCH',
        body: { isRead },
      });
      if (isGone(answer)) {
        return { status: 'gone', requestedAt: answer.sentAt };
      }
      if (answer.status !== 200) {
        throw failureOf(answer);
      }
      const reported = isRecord(answer.body) ? answer.body.isRead : undefined;
      if (typeof reported !== 'boolean') {
        throw unusable(answer);
      }
      return { status: 'updated', isRead: reported, requestedAt: answer.sentAt };
    },

    async createWatch({ secret }) {
      // With immutable ids, so that a notification names a message by the id the mirror has.
      const answer = await call('/subscriptions', null, IMMUTABLE_IDS, {
        method: 'POST',
        body: {
          changeType: 'created,updated,deleted',
          notificationUrl: options.webhookUrl,
          lifecycleNotificationUrl: options.webhookUrl,
          resource: 'me/messages',
          expirationDateTime: sixDaysFromNow(),
          clientState: secret,
        },
      });
      if (answer.status === 409) {
        return { status: 'already-exists' };
      }
      if (answer.status !== 201) {
        throw failureOf(answer);
      }
      const watch = watchFrom(answer.body);
      if (watch === null) {
        throw unusable(answer);
      }
      return { status: 'created', watch };
    },

    async renewWatch(watchId) {
      const answer = await call(`/subscriptions/${encodeURIComponent(watchId)}`, null, null, {
        method: 'PATCH',
        body: { expirationDateTime: sixDaysFromNow() },
      });
      if (isGone(answer)) {
        return { status: 'gone' };
      }
      if (answer.status !== 200) {
        throw failureOf(answer);
      }
      const watch = watchFrom(answer.body);
      if (watch === null) {
        throw unusable(answer);
      }
      return { status: 'renewed', watch };
    },

    async listWatches() {
      const watches: Watch[] = [];
      let url = '/subscriptions';
      for (;;) {
        const answer = await call(url, null, null);
        if (answer.status !== 200) {
          throw failureOf(answer);
        }
        const { body } = answer;
        if (!isRecord(body) || !Array.isArray(body.value)) {
          throw unusable(answer);
        }
        for (const entry of body.value) {
          const watch = watchFrom(entry);
          if (watch === null) {
            throw unusable(answer);
          }
          watches.push(watch);
        }
        const next = body['@odata.nextLink'];
        if (next === undefined) {
          return watches;
        }
        if (!isGraphLink(next)) {
          throw unusable(answer);
        }
        url = next;
      }
    },

    async stopWatch(watchId) {
      const answer = await call(`/subscriptions/${encodeURIComponent(watchId)}`, null, null, {
        method: 'DELETE',
      });
      if (answer.status !== 204 && !isGone(answer)) {
        throw failureOf(answer);
      }
    },
  };
}
