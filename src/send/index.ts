/**
 * The logic behind `POST /api/v1/messages` (CONTRACT.md 4.3): it checks the request against the
 * rules of 4.3, hands the message to the account's mailbox, and answers `202`. The provider
 * sends one request to Graph. Graph gives no id back, so the answer has none.
 *
 * The handler is built from what it is given (7.2), and it throws typed errors: its function
 * file (8.5) passes in the provider's mailboxes and wraps it in what every endpoint with a JWT
 * shares (3.2). The JWT check comes first and names the account.
 *
 * Where this differs from the course's `src/send/index.ts` (D29):
 * - The course's file calls Gmail itself. Here the provider is the only code that sends
 *   requests to Microsoft (7.6), so this file knows nothing of Graph.
 * - The course's function takes the fields of a message and leaves the request to its function
 *   file. Here the rules for the request are with the logic (3.6), so this file takes the
 *   `Request`.
 * - The course fetches the sent message, stores it and returns it. Nothing is kept here:
 *   Outlook has the message in Sent Items, which is not synced (5.1), and `sendMail` returns
 *   nothing that a row could be found by.
 */
import { readDeclaredJsonBody } from '../middleware/body';
import { ApiError } from '../middleware/error';
import type { ErrorDetail } from '../middleware/error';
import type { Mailbox, OutgoingMessage, OutgoingRecipient } from '../types/provider';

export interface SendOptions {
  /**
   * The account's mailbox for this request: one unit of work (3.3), under the rule for a
   * request from the UI (3.4).
   */
  mailbox: (accountId: string) => Pick<Mailbox, 'sendMessage'>;
}

/** Answers a request to send, for the account that the JWT check let through (3.2). */
export type SendHandler = (request: Request, accountId: string) => Promise<Response>;

// The limits of 4.3 (A20). A length is counted as a browser counts the length of a text field:
// in UTF-16 code units, so a character outside the Basic Multilingual Plane counts as two.
const SUBJECT_MAX_LENGTH = 255;
const ADDRESS_MAX_LENGTH = 320;
const NAME_MAX_LENGTH = 256;
const RECIPIENTS_MAX = 500;
// A request with more problems than this is told the first ones, and that there are more.
// Without a limit, a body of 1 MB could be answered with several times its size.
const PROBLEMS_MAX = 100;

const RECIPIENT_LISTS = ['toRecipients', 'ccRecipients', 'bccRecipients'] as const;

/*
 * What is taken for an email address: one `@`; before it, anything but spaces, the characters
 * that only a quoted local part may hold, and the code points that Unicode files under
 * "other"; after it, a domain name, which is labels of letters, digits and hyphens with dots
 * between them. Letters and digits of any script count, so an address outside ASCII is one.
 *
 * "Other" is the controls, what cannot be seen (a zero width space, a mark that turns the
 * direction of the text), the code points for private use and those that are no character. An
 * address with one of them looks like the right address and is another. The zero width
 * joiners, which some spellings of Persian and of Indic languages use, are among them.
 *
 * A quoted local part and an address of the network (`[192.168.0.1]`) are no email address
 * here: a browser does not take them for one either. Whether the domain exists, and what
 * Exchange makes of the dots of a local part, is left to Graph, which answers `400` for a
 * recipient it will not accept (3.5).
 */
const LOCAL_PART = /^[^\s\p{C}()<>[\]:;,\\"@]+$/u;
const LABEL = String.raw`[\p{L}\p{N}\p{M}]+(?:-+[\p{L}\p{N}\p{M}]+)*`;
const DOMAIN = new RegExp(String.raw`^${LABEL}(?:\.${LABEL})*$`, 'u');

function isEmailAddress(text: string): boolean {
  const at = text.indexOf('@');
  return at !== -1 && LOCAL_PART.test(text.slice(0, at)) && DOMAIN.test(text.slice(at + 1));
}

type Report = (path: string, message: string) => void;

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === 'object' && value !== null && !Array.isArray(value);

const has = (record: Record<string, unknown>, name: string): boolean =>
  Object.prototype.hasOwnProperty.call(record, name);

/** Whether the property is there. One that is missing is noted. */
function isGiven(record: Record<string, unknown>, name: string, path: string, report: Report): boolean {
  if (has(record, name)) {
    return true;
  }
  report(path, 'is required');
  return false;
}

/** The value as text of at most `longest` characters, or null with the problem noted. */
function textOf(value: unknown, path: string, longest: number | null, report: Report): string | null {
  if (typeof value !== 'string') {
    report(path, 'must be a string');
    return null;
  }
  if (longest !== null && value.length > longest) {
    report(path, `must be at most ${longest} characters`);
    return null;
  }
  return value;
}

// A name that is a plain word joins its path with a dot, as in the contract's example (3.1).
// Any other stands in brackets as a JSON string: an empty name, or one with a dot or a bracket
// in it, would else read like the path of something else.
const PLAIN_NAME = /^[A-Za-z_$][\w$]*$/;

function pathOf(parent: string, name: string): string {
  if (!PLAIN_NAME.test(name)) {
    return `${parent}[${JSON.stringify(name)}]`;
  }
  return parent === '' ? name : `${parent}.${name}`;
}

/** Notes every property of the record at `parent` that the contract does not have (3.1). */
function refuseOthers(
  record: Record<string, unknown>,
  known: readonly string[],
  parent: string,
  report: Report,
): void {
  for (const name of Object.keys(record)) {
    if (!known.includes(name)) {
      report(pathOf(parent, name), 'is not a known property');
    }
  }
}

function subjectOf(request: Record<string, unknown>, report: Report): string | null {
  if (!isGiven(request, 'subject', 'subject', report)) {
    return null;
  }
  return textOf(request.subject, 'subject', SUBJECT_MAX_LENGTH, report);
}

function bodyOf(request: Record<string, unknown>, report: Report): OutgoingMessage['body'] | null {
  if (!isGiven(request, 'body', 'body', report)) {
    return null;
  }
  const { body } = request;
  if (!isRecord(body)) {
    report('body', 'must be an object');
    return null;
  }
  let contentType: OutgoingMessage['body']['contentType'] | null = null;
  if (isGiven(body, 'contentType', 'body.contentType', report)) {
    if (body.contentType === 'text' || body.contentType === 'html') {
      contentType = body.contentType;
    } else {
      report('body.contentType', 'must be "text" or "html"');
    }
  }
  // The content may be empty, and has no limit of its own: the body as a whole has one.
  const content = isGiven(body, 'content', 'body.content', report)
    ? textOf(body.content, 'body.content', null, report)
    : null;
  refuseOthers(body, ['contentType', 'content'], 'body', report);
  return contentType === null || content === null ? null : { contentType, content };
}

function recipientOf(value: unknown, path: string, report: Report): OutgoingRecipient | null {
  if (!isRecord(value)) {
    report(path, 'must be an object');
    return null;
  }
  let address: string | null = null;
  if (isGiven(value, 'address', `${path}.address`, report)) {
    address = textOf(value.address, `${path}.address`, ADDRESS_MAX_LENGTH, report);
    if (address !== null && !isEmailAddress(address)) {
      report(`${path}.address`, 'must be an email address');
      address = null;
    }
  }
  // `undefined`: the recipient has no name, and is sent without one. A name of null says the
  // same: it is how a stored message gives a recipient of whom Graph knew no name (6.3).
  const name =
    has(value, 'name') && value.name !== null
      ? textOf(value.name, `${path}.name`, NAME_MAX_LENGTH, report)
      : undefined;
  refuseOthers(value, ['address', 'name'], path, report);
  if (address === null || name === null) {
    return null;
  }
  return name === undefined ? { address } : { address, name };
}

/** One of the three lists as the request has it, or what is wrong with it as a list. */
type Listed = { items: unknown[]; problem: null } | { items: null; problem: string };

function listed(request: Record<string, unknown>, name: string, mustHaveOne: boolean): Listed {
  if (!has(request, name)) {
    return mustHaveOne ? { items: null, problem: 'is required' } : { items: [], problem: null };
  }
  const list = request[name];
  if (!Array.isArray(list)) {
    return { items: null, problem: 'must be an array' };
  }
  if (mustHaveOne && list.length === 0) {
    return { items: null, problem: 'must have at least 1 item' };
  }
  return { items: list as unknown[], problem: null };
}

/** The three lists of recipients, in the order of `RECIPIENT_LISTS`. Null: the list is not valid. */
function recipientsOf(
  request: Record<string, unknown>,
  report: Report,
): Array<OutgoingRecipient[] | null> {
  const lists = RECIPIENT_LISTS.map((name) => listed(request, name, name === 'toRecipients'));
  const count = lists.reduce((sum, list) => sum + (list.items?.length ?? 0), 0);
  // A request that names too many is refused for that, and none of them is looked at.
  const tooMany = count > RECIPIENTS_MAX;

  const recipients = lists.map((list, index) => {
    const name = RECIPIENT_LISTS[index];
    if (list.items === null) {
      report(name, list.problem);
      return null;
    }
    if (tooMany) {
      return null;
    }
    const valid: OutgoingRecipient[] = [];
    list.items.forEach((item, position) => {
      const recipient = recipientOf(item, `${name}[${position}]`, report);
      if (recipient !== null) {
        valid.push(recipient);
      }
    });
    return valid.length === list.items.length ? valid : null;
  });
  if (tooMany) {
    report('', `must name at most ${RECIPIENTS_MAX} recipients in all`);
  }
  return recipients;
}

/**
 * The message that the body of a request asks to send. A body that breaks a rule of 4.3 is a
 * `VALIDATION_ERROR` that lists its problems in the order of the contract's table: each of
 * them, or the first 100 and, as the last item, that there are more.
 */
function messageFrom(value: unknown): OutgoingMessage {
  const problems: ErrorDetail[] = [];
  let more = false;
  const report: Report = (path, message) => {
    if (problems.length < PROBLEMS_MAX) {
      problems.push({ path, message });
    } else {
      more = true;
    }
  };
  const refused = (): ApiError =>
    new ApiError(
      'VALIDATION_ERROR',
      'The request is not valid.',
      more
        ? [...problems, { path: '', message: `has more problems than the ${PROBLEMS_MAX} that are listed` }]
        : problems,
    );

  if (!isRecord(value)) {
    report('', 'must be an object');
    throw refused();
  }
  const subject = subjectOf(value, report);
  const body = bodyOf(value, report);
  const [toRecipients, ccRecipients, bccRecipients] = recipientsOf(value, report);
  refuseOthers(value, ['subject', 'body', ...RECIPIENT_LISTS], '', report);
  if (
    problems.length > 0 ||
    subject === null ||
    body === null ||
    toRecipients === null ||
    ccRecipients === null ||
    bccRecipients === null
  ) {
    throw refused();
  }
  return { subject, body, toRecipients, ccRecipients, bccRecipients };
}

// "Accepted" means that Microsoft took the message for delivery, not that it was delivered.
const ACCEPTED = JSON.stringify({ data: { status: 'accepted' }, meta: {} });

export function createSendHandler(options: SendOptions): SendHandler {
  return async (request, accountId) => {
    if (request.method !== 'POST') {
      throw new ApiError('NOT_FOUND', 'No such route.');
    }
    // The whole request is checked before any other work (3.1): no mailbox is opened for one
    // that is refused, and no token is fetched.
    const message = messageFrom(await readDeclaredJsonBody(request));
    // The provider sends it once (4.3). What it fails with is answered by the wrapper (3.4).
    await options.mailbox(accountId).sendMessage(message);
    return new Response(ACCEPTED, {
      status: 202,
      headers: { 'Content-Type': 'application/json; charset=utf-8' },
    });
  };
}
