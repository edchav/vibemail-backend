import { BODY_LIMIT_BYTES } from '../../src/middleware/body';
import { withErrors } from '../../src/middleware/error';
import type { LogFields, LogLevel } from '../../src/middleware/log';
import * as sendModule from '../../src/send';
import { createSendHandler } from '../../src/send';
import type { SendHandler, SendOptions } from '../../src/send';
import type { Mailbox } from '../../src/types/provider';
import { GRAPH_ERROR_TEXT, graphError } from '../helpers/fake-graph';
import type { GraphRequest } from '../helpers/fake-graph';
import { createGraphWorld } from '../helpers/graph-world';
import type { GraphWorld } from '../helpers/graph-world';
import { throughTheWaits } from '../helpers/sync-world';

// The logic behind POST /api/v1/messages (CONTRACT.md 4.3). The handler is called with a
// web-standard Request, as its function file will call it (8.5), and for the account that the
// JWT check has let through (3.2): that check is not built yet, so a test names the account.
// Microsoft is faked at the HTTP boundary (2.2): the engine's token layer, its Graph mailbox
// and the real Graph client run, and only `fetch` is replaced.

const ENDPOINT = 'https://engine.example.com/api/v1/messages';
const SEND_MAIL = 'https://graph.microsoft.com/v1.0/me/sendMail';

// The request body of the example in 4.3.
const LUNCH = {
  subject: 'Lunch on Friday?',
  body: { contentType: 'text', content: 'Are you free at 12:30?' },
  toRecipients: [{ address: 'sam@example.com', name: 'Sam Rivera' }],
  ccRecipients: [],
  bccRecipients: [],
};

// What Graph is sent for it.
const LUNCH_AT_GRAPH = {
  message: {
    subject: 'Lunch on Friday?',
    body: { contentType: 'text', content: 'Are you free at 12:30?' },
    toRecipients: [{ emailAddress: { address: 'sam@example.com', name: 'Sam Rivera' } }],
    ccRecipients: [],
    bccRecipients: [],
  },
  saveToSentItems: true,
};

// Nothing of a message may reach a log or an error (3.7).
const OF_THE_MESSAGE = /Lunch|12:30|sam@example\.com|Sam Rivera/;

interface Logged {
  level: LogLevel;
  event: string;
  fields: LogFields;
}

interface Detail {
  path: string;
  message: string;
}

interface SendWorld extends GraphWorld {
  /** What the wrapper around the handler wrote to its log. */
  logged: Logged[];
  /** The accounts that a mailbox was opened for, in order. */
  opened: string[];
  /** The endpoint, for a request that the JWT check let through for this account. */
  call(request: Request, accountId?: string): Promise<Response>;
  /** A POST of this value as JSON, sent as JSON. */
  post(body: unknown, accountId?: string): Promise<Response>;
}

const jsonRequest = (body: unknown, url: string = ENDPOINT): Request =>
  new Request(url, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify(body),
  });

/** `change` lets a test put something else in the place of the mailboxes. */
async function createSendWorld(
  change: (options: SendOptions) => SendOptions = (options) => options,
): Promise<SendWorld> {
  const world = await createGraphWorld();
  const logged: Logged[] = [];
  const opened: string[] = [];
  const send = createSendHandler(
    change({
      mailbox: (accountId) => {
        opened.push(accountId);
        // A request from the UI (3.4).
        return world.mailboxOf(accountId, 'interactive');
      },
    }),
  );
  // As the function file will have it: one wrapper turns what a handler throws into a
  // response (3).
  const call: SendWorld['call'] = (request, accountId = world.accountId) =>
    withErrors(
      (incoming) => send(incoming, accountId),
      (level, event, fields = {}) => {
        logged.push({ level, event, fields });
      },
    )(request);
  return {
    ...world,
    logged,
    opened,
    call,
    post: (body, accountId) => call(jsonRequest(body), accountId),
  };
}

const envelope = async (response: Response): Promise<unknown> => {
  expect(response.headers.get('content-type')).toBe('application/json; charset=utf-8');
  return response.json();
};

/** The one request that reached Graph. */
function onlyRequest(world: SendWorld): GraphRequest {
  expect(world.graph.requests).toHaveLength(1);
  return world.graph.requests[0];
}

/** The message that Graph was handed, in Graph's JSON. */
const messageAtGraph = (world: SendWorld): unknown =>
  (onlyRequest(world).body as { message?: unknown }).message;

/** The request was refused before any other work (3.1): no mailbox, no Graph, no log line. */
async function expectRefused(
  world: SendWorld,
  response: Response,
  details: Detail[],
  message: string = 'The request is not valid.',
): Promise<void> {
  expect(response.status).toBe(400);
  expect(await envelope(response)).toEqual({
    error: { code: 'VALIDATION_ERROR', message, details },
  });
  expect(world.opened).toEqual([]);
  expect(world.graph.requests).toEqual([]);
  expect(world.logged).toEqual([]);
}

describe('a message that is sent (4.3)', () => {
  test('a valid request becomes the one request of 4.3 to Graph, and is answered 202 (T4.1)', async () => {
    const world = await createSendWorld();

    const response = await world.post(LUNCH);

    expect(response.status).toBe(202);
    expect(await envelope(response)).toEqual({ data: { status: 'accepted' }, meta: {} });
    const request = onlyRequest(world);
    expect(request.method).toBe('POST');
    expect(request.url).toBe(SEND_MAIL);
    expect(request.headers.authorization).toBe(`Bearer ${world.microsoft.issued[0].accessToken}`);
    expect(request.headers['content-type']).toBe('application/json');
    expect(request.body).toEqual(LUNCH_AT_GRAPH);
    expect(world.graph.sent).toHaveLength(1);
    expect(world.logged).toEqual([]);
  });

  test('the answer carries nothing else: Graph gives no id back, so there is none', async () => {
    const world = await createSendWorld();

    const response = await world.post(LUNCH);

    expect([...response.headers.keys()]).toEqual(['content-type']);
    expect(await response.text()).toBe('{"data":{"status":"accepted"},"meta":{}}');
  });

  test('opens the mailbox of the account it was called for, once', async () => {
    const world = await createSendWorld();

    await world.post(LUNCH);

    expect(world.opened).toEqual([world.accountId]);
  });

  test('copies and blind copies default to none', async () => {
    const world = await createSendWorld();
    const { subject, body, toRecipients } = LUNCH;

    const response = await world.post({ subject, body, toRecipients });

    expect(response.status).toBe(202);
    expect(onlyRequest(world).body).toEqual(LUNCH_AT_GRAPH);
  });

  test('maps each of the three lists, and gives a recipient without a name none', async () => {
    const world = await createSendWorld();

    const response = await world.post({
      ...LUNCH,
      toRecipients: [{ address: 'sam@example.com', name: 'Sam Rivera' }, { address: 'kim@example.com' }],
      ccRecipients: [{ address: 'lee@example.org', name: '' }],
      bccRecipients: [{ address: 'archive@example.net' }],
    });

    expect(response.status).toBe(202);
    expect(messageAtGraph(world)).toEqual({
      subject: 'Lunch on Friday?',
      body: { contentType: 'text', content: 'Are you free at 12:30?' },
      toRecipients: [
        { emailAddress: { address: 'sam@example.com', name: 'Sam Rivera' } },
        { emailAddress: { address: 'kim@example.com' } },
      ],
      ccRecipients: [{ emailAddress: { address: 'lee@example.org', name: '' } }],
      bccRecipients: [{ emailAddress: { address: 'archive@example.net' } }],
    });
  });

  test('a recipient whose name is null, as a stored message gives one, is sent without a name', async () => {
    const world = await createSendWorld();

    // The recipient of a stored message has a name of null when Graph knew none (6.3).
    const response = await world.post({
      ...LUNCH,
      toRecipients: [{ address: 'sam@example.com', name: null }],
    });

    expect(response.status).toBe(202);
    expect(messageAtGraph(world)).toEqual({
      subject: 'Lunch on Friday?',
      body: { contentType: 'text', content: 'Are you free at 12:30?' },
      toRecipients: [{ emailAddress: { address: 'sam@example.com' } }],
      ccRecipients: [],
      bccRecipients: [],
    });
  });

  test('an empty subject and an empty content are sent as they are', async () => {
    const world = await createSendWorld();

    const response = await world.post({
      ...LUNCH,
      subject: '',
      body: { contentType: 'text', content: '' },
    });

    expect(response.status).toBe(202);
    expect(messageAtGraph(world)).toMatchObject({
      subject: '',
      body: { contentType: 'text', content: '' },
    });
  });

  test('HTML is passed to Graph unchanged', async () => {
    const world = await createSendWorld();
    const content = '<p>Grüße &amp; <b>bis Freitag</b> ✉</p>\r\n<script>alert("x")</script>';

    const response = await world.post({ ...LUNCH, body: { contentType: 'html', content } });

    expect(response.status).toBe(202);
    expect(messageAtGraph(world)).toMatchObject({ body: { contentType: 'html', content } });
  });

  test('a message at every limit is sent', async () => {
    const world = await createSendWorld();
    const person = (number: number): { address: string } => ({ address: `person${number}@example.com` });
    const message = {
      // 255 characters.
      subject: 's'.repeat(255),
      body: { contentType: 'text', content: 'Hello' },
      toRecipients: [
        // 320 characters, and 256.
        { address: `${'a'.repeat(308)}@example.com`, name: 'n'.repeat(256) },
        ...Array.from({ length: 299 }, (_item, index) => person(index)),
      ],
      ccRecipients: Array.from({ length: 150 }, (_item, index) => person(300 + index)),
      // 500 recipients in all.
      bccRecipients: Array.from({ length: 50 }, (_item, index) => person(500 + index)),
    };

    const response = await world.post(message);

    expect(response.status).toBe(202);
    const sent = messageAtGraph(world) as Record<string, unknown[]>;
    expect(sent.subject).toHaveLength(255);
    expect(sent.toRecipients).toHaveLength(300);
    expect(sent.ccRecipients).toHaveLength(150);
    expect(sent.bccRecipients).toHaveLength(50);
  });

  test('a query is ignored: unknown query parameters are, everywhere (3.1)', async () => {
    const world = await createSendWorld();

    const response = await world.call(jsonRequest(LUNCH, `${ENDPOINT}?draft=true&pageSize=x`));

    expect(response.status).toBe(202);
    expect(onlyRequest(world).body).toEqual(LUNCH_AT_GRAPH);
  });

  test('the type of the body may name its charset', async () => {
    const world = await createSendWorld();

    const response = await world.call(
      new Request(ENDPOINT, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json; charset=utf-8' },
        body: JSON.stringify(LUNCH),
      }),
    );

    expect(response.status).toBe(202);
  });

  test('with two accounts signed in, each send carries its own account’s access token (T4.2)', async () => {
    const world = await createSendWorld();
    const first = world.accountId;
    const second = await world.signInAs({
      oid: '00000000-0000-0000-3333-444444444444',
      email: 'other@example.com',
    });
    const [tokenOfFirst, tokenOfSecond] = world.microsoft.issued.map((tokens) => tokens.accessToken);
    expect(tokenOfSecond).not.toBe(tokenOfFirst);

    expect((await world.post(LUNCH, first)).status).toBe(202);
    expect((await world.post(LUNCH, second)).status).toBe(202);
    expect((await world.post(LUNCH, first)).status).toBe(202);

    expect(world.graph.requests.map((request) => request.headers.authorization)).toEqual([
      `Bearer ${tokenOfFirst}`,
      `Bearer ${tokenOfSecond}`,
      `Bearer ${tokenOfFirst}`,
    ]);
    expect(world.opened).toEqual([first, second, first]);
  });

  test('keeps nothing: the account’s row is as it was', async () => {
    const world = await createSendWorld();
    const before = world.accounts.rows();

    await world.post(LUNCH);

    // Sent Items is not synced (5.1), and the engine has no other place for a sent message.
    expect(world.accounts.rows()).toEqual(before);
  });
});

describe('a request that breaks a rule of 4.3', () => {
  const lunchWithout = (name: keyof typeof LUNCH): Record<string, unknown> => {
    const rest: Record<string, unknown> = { ...LUNCH };
    delete rest[name];
    return rest;
  };
  const to = (...toRecipients: unknown[]): Record<string, unknown> => ({ ...LUNCH, toRecipients });
  const NOT_AN_OBJECT = [{ path: '', message: 'must be an object' }];
  const SAM = 'sam@example.com';

  test.each<[string, unknown, Detail[]]>([
    // The body as a whole.
    ['a list in the place of the body', [LUNCH], NOT_AN_OBJECT],
    ['text in the place of the body', 'Lunch on Friday?', NOT_AN_OBJECT],
    ['a number in the place of the body', 42, NOT_AN_OBJECT],
    ['null in the place of the body', null, NOT_AN_OBJECT],

    // subject
    ['no subject', lunchWithout('subject'), [{ path: 'subject', message: 'is required' }]],
    ['a subject of null', { ...LUNCH, subject: null }, [{ path: 'subject', message: 'must be a string' }]],
    ['a subject that is a number', { ...LUNCH, subject: 42 }, [{ path: 'subject', message: 'must be a string' }]],
    [
      'a subject of 256 characters',
      { ...LUNCH, subject: 's'.repeat(256) },
      [{ path: 'subject', message: 'must be at most 255 characters' }],
    ],

    // body
    ['no body', lunchWithout('body'), [{ path: 'body', message: 'is required' }]],
    ['a body of null', { ...LUNCH, body: null }, [{ path: 'body', message: 'must be an object' }]],
    [
      'a body that is the text itself',
      { ...LUNCH, body: '<p>Are you free at 12:30?</p>' },
      [{ path: 'body', message: 'must be an object' }],
    ],
    ['a body that is a list', { ...LUNCH, body: [] }, [{ path: 'body', message: 'must be an object' }]],
    [
      'no content type',
      { ...LUNCH, body: { content: 'Hello' } },
      [{ path: 'body.contentType', message: 'is required' }],
    ],
    [
      'a content type in capitals',
      { ...LUNCH, body: { contentType: 'HTML', content: 'Hello' } },
      [{ path: 'body.contentType', message: 'must be "text" or "html"' }],
    ],
    [
      'a content type that is neither',
      { ...LUNCH, body: { contentType: 'markdown', content: 'Hello' } },
      [{ path: 'body.contentType', message: 'must be "text" or "html"' }],
    ],
    [
      'a content type that is no string',
      { ...LUNCH, body: { contentType: 1, content: 'Hello' } },
      [{ path: 'body.contentType', message: 'must be "text" or "html"' }],
    ],
    [
      'no content',
      { ...LUNCH, body: { contentType: 'text' } },
      [{ path: 'body.content', message: 'is required' }],
    ],
    [
      'content of null',
      { ...LUNCH, body: { contentType: 'text', content: null } },
      [{ path: 'body.content', message: 'must be a string' }],
    ],
    [
      'an unknown property of the body',
      { ...LUNCH, body: { contentType: 'text', content: 'Hello', format: 'flowed' } },
      [{ path: 'body.format', message: 'is not a known property' }],
    ],

    // The three lists.
    ['no recipients', lunchWithout('toRecipients'), [{ path: 'toRecipients', message: 'is required' }]],
    [
      'recipients of null',
      { ...LUNCH, toRecipients: null },
      [{ path: 'toRecipients', message: 'must be an array' }],
    ],
    [
      'one recipient that is not in a list',
      { ...LUNCH, toRecipients: { address: SAM } },
      [{ path: 'toRecipients', message: 'must be an array' }],
    ],
    ['an empty list of recipients', to(), [{ path: 'toRecipients', message: 'must have at least 1 item' }]],
    [
      'nobody to send to, although somebody gets a copy',
      { ...LUNCH, toRecipients: [], ccRecipients: [{ address: SAM }] },
      [{ path: 'toRecipients', message: 'must have at least 1 item' }],
    ],
    [
      'copies of null',
      { ...LUNCH, ccRecipients: null },
      [{ path: 'ccRecipients', message: 'must be an array' }],
    ],
    [
      'blind copies that are an address',
      { ...LUNCH, bccRecipients: 'kim@example.com' },
      [{ path: 'bccRecipients', message: 'must be an array' }],
    ],

    // One recipient.
    ['a recipient that is only an address', to(SAM), [{ path: 'toRecipients[0]', message: 'must be an object' }]],
    ['a recipient of null', to(null), [{ path: 'toRecipients[0]', message: 'must be an object' }]],
    ['a recipient that is a list', to([SAM]), [{ path: 'toRecipients[0]', message: 'must be an object' }]],
    [
      'a recipient without an address',
      to({ name: 'Sam Rivera' }),
      [{ path: 'toRecipients[0].address', message: 'is required' }],
    ],
    [
      'an address that is no string',
      to({ address: 42 }),
      [{ path: 'toRecipients[0].address', message: 'must be a string' }],
    ],
    [
      'an address of null',
      to({ address: null }),
      [{ path: 'toRecipients[0].address', message: 'must be a string' }],
    ],
    [
      'an address that is none',
      to({ address: 'sam' }),
      [{ path: 'toRecipients[0].address', message: 'must be an email address' }],
    ],
    [
      'an address of 321 characters',
      to({ address: `${'a'.repeat(309)}@example.com` }),
      [{ path: 'toRecipients[0].address', message: 'must be at most 320 characters' }],
    ],
    [
      'a name that is no string',
      to({ address: SAM, name: 42 }),
      [{ path: 'toRecipients[0].name', message: 'must be a string' }],
    ],
    [
      'a name of 257 characters',
      to({ address: SAM, name: 'n'.repeat(257) }),
      [{ path: 'toRecipients[0].name', message: 'must be at most 256 characters' }],
    ],
    [
      'an unknown property of a recipient',
      to({ address: SAM, type: 'required' }),
      [{ path: 'toRecipients[0].type', message: 'is not a known property' }],
    ],
    [
      'a recipient in the shape that Graph has',
      to({ emailAddress: { address: SAM } }),
      [
        { path: 'toRecipients[0].address', message: 'is required' },
        { path: 'toRecipients[0].emailAddress', message: 'is not a known property' },
      ],
    ],
    [
      'a second recipient that is wrong',
      to({ address: SAM }, { address: 'kim' }),
      [{ path: 'toRecipients[1].address', message: 'must be an email address' }],
    ],
    [
      'a copy that is wrong',
      { ...LUNCH, ccRecipients: [{ address: 'kim@example.com' }, { address: 'nobody' }] },
      [{ path: 'ccRecipients[1].address', message: 'must be an email address' }],
    ],
    [
      'a blind copy that is wrong',
      { ...LUNCH, bccRecipients: [{}] },
      [{ path: 'bccRecipients[0].address', message: 'is required' }],
    ],

    // Properties that the contract does not have (3.1).
    [
      'the message that a reply would answer',
      { ...LUNCH, inReplyToMessageId: 'AAMkAGI2' },
      [{ path: 'inReplyToMessageId', message: 'is not a known property' }],
    ],
    [
      'attachments',
      { ...LUNCH, attachments: [] },
      [{ path: 'attachments', message: 'is not a known property' }],
    ],
    [
      'a property of Graph’s request',
      { ...LUNCH, saveToSentItems: false },
      [{ path: 'saveToSentItems', message: 'is not a known property' }],
    ],
    [
      'a property that every object has',
      JSON.parse(`${JSON.stringify(LUNCH).slice(0, -1)},"__proto__":{"subject":"x"},"toString":1}`),
      [
        { path: '__proto__', message: 'is not a known property' },
        { path: 'toString', message: 'is not a known property' },
      ],
    ],

    // A name that is no plain word stands in brackets, so that it is not taken for a path.
    ['a property without a name', { ...LUNCH, '': 1 }, [{ path: '[""]', message: 'is not a known property' }]],
    [
      'a property of the body without a name',
      { ...LUNCH, body: { ...LUNCH.body, '': 1 } },
      [{ path: 'body[""]', message: 'is not a known property' }],
    ],
    [
      'a property of a recipient without a name',
      to({ address: SAM, '': 1 }),
      [{ path: 'toRecipients[0][""]', message: 'is not a known property' }],
    ],
    [
      'properties whose names read like the paths of others',
      { ...LUNCH, 'toRecipients[0].address': 1, 'body.content': 1 },
      [
        { path: '["toRecipients[0].address"]', message: 'is not a known property' },
        { path: '["body.content"]', message: 'is not a known property' },
      ],
    ],
    [
      'properties whose names hold a hyphen or a quote',
      { ...LUNCH, body: { ...LUNCH.body, 'content-type': 1, 'a"b': 1 } },
      [
        { path: 'body["content-type"]', message: 'is not a known property' },
        { path: 'body["a\\"b"]', message: 'is not a known property' },
      ],
    ],
  ])('is refused, and nothing is sent: %s', async (_what, body, details) => {
    const world = await createSendWorld();

    const response = await world.post(body);

    await expectRefused(world, response, details);
  });

  test('is refused when it names 501 recipients in all, and none of them is looked at', async () => {
    const world = await createSendWorld();
    const somebody = { address: SAM };

    const response = await world.post({
      ...LUNCH,
      toRecipients: Array.from({ length: 499 }, () => somebody),
      ccRecipients: [somebody],
      // Not even an address: the count is what the request is refused for.
      bccRecipients: ['nobody'],
    });

    await expectRefused(world, response, [
      { path: '', message: 'must name at most 500 recipients in all' },
    ]);
  });

  test('is told every problem at once, in the order of the contract’s table', async () => {
    const world = await createSendWorld();

    // The body that the course's API takes: `to`, `subject`, and the HTML as `body`.
    const response = await world.post({
      to: SAM,
      subject: 42,
      body: { contentType: 'rtf' },
      toRecipients: [{ address: 'sam' }, 'kim@example.com', { address: SAM, name: 7, id: 1 }],
      ccRecipients: {},
      bccRecipients: [{ address: 'lee @example.org' }],
    });

    await expectRefused(world, response, [
      { path: 'subject', message: 'must be a string' },
      { path: 'body.contentType', message: 'must be "text" or "html"' },
      { path: 'body.content', message: 'is required' },
      { path: 'toRecipients[0].address', message: 'must be an email address' },
      { path: 'toRecipients[1]', message: 'must be an object' },
      { path: 'toRecipients[2].name', message: 'must be a string' },
      { path: 'toRecipients[2].id', message: 'is not a known property' },
      { path: 'ccRecipients', message: 'must be an array' },
      { path: 'bccRecipients[0].address', message: 'must be an email address' },
      { path: 'to', message: 'is not a known property' },
    ]);
  });

  const nobodies = (count: number): Record<string, unknown> => ({
    ...LUNCH,
    toRecipients: Array.from({ length: count }, () => ({ address: 'nobody' })),
  });
  const firstNobodies = (count: number): Detail[] =>
    Array.from({ length: count }, (_item, index) => ({
      path: `toRecipients[${index}].address`,
      message: 'must be an email address',
    }));

  test('is told the first 100 problems when it has more, and that there are more', async () => {
    const world = await createSendWorld();

    const response = await world.post(nobodies(150));

    await expectRefused(world, response, [
      ...firstNobodies(100),
      { path: '', message: 'has more problems than the 100 that are listed' },
    ]);
  });

  test('is told all of its problems when it has 100', async () => {
    const world = await createSendWorld();

    const response = await world.post(nobodies(100));

    await expectRefused(world, response, firstNobodies(100));
  });

  test('is told that there are more, whatever the problem that is left out', async () => {
    const world = await createSendWorld();
    const body: Record<string, unknown> = { ...LUNCH.body };
    for (let number = 0; number < 100; number += 1) {
      body[`extra${number}`] = number;
    }

    // The hundred-and-first problem is that the message names nobody to send it to.
    const response = await world.post({ ...LUNCH, body, toRecipients: [] });

    const { error } = (await response.json()) as { error: { details: Detail[] } };
    expect(response.status).toBe(400);
    expect(error.details).toHaveLength(101);
    expect(error.details[99]).toEqual({ path: 'body.extra99', message: 'is not a known property' });
    expect(error.details[100]).toEqual({ path: '', message: 'has more problems than the 100 that are listed' });
    expect(world.opened).toEqual([]);
  });

  test('is not asked of Microsoft either: no token is fetched for it', async () => {
    const world = await createSendWorld();
    // An access token that is as good as run out: to fetch one is to ask Microsoft for it.
    world.microsoft.expiresIn = 290;
    const account = await world.signInAs({
      oid: '00000000-0000-0000-3333-444444444444',
      email: 'other@example.com',
    });
    const sentToMicrosoft = world.microsoft.requests.length;

    await world.post({ ...LUNCH, subject: 42 }, account);

    expect(world.microsoft.requests).toHaveLength(sentToMicrosoft);
    // And a request that is sent does ask: the count above could have grown.
    expect((await world.post(LUNCH, account)).status).toBe(202);
    expect(world.microsoft.requests).toHaveLength(sentToMicrosoft + 1);
  });

  test('is answered in words that repeat nothing of the message', async () => {
    const world = await createSendWorld();

    const response = await world.post({ ...LUNCH, toRecipients: [{ address: 'Sam Rivera <sam@example.com>' }] });

    expect(await response.text()).not.toMatch(OF_THE_MESSAGE);
  });
});

describe('what counts as an email address (4.3)', () => {
  test.each([
    'sam@example.com',
    'Sam.Rivera+lunch@Example.COM',
    "o'brien@example.ie",
    'sam_rivera-1@mail.example.co.uk',
    '1234567890@example.com',
    'x@y.z',
    // Every other character that a local part may hold without quotes.
    '!#$%&*+/=?^`{|}~@example.com',
    // The dots of a local part are not judged here: addresses with such dots exist.
    'sam..rivera.@example.jp',
    // Whether a domain exists is not judged here either.
    'sam@example',
    'sam@xn--mnchen-3ya.example',
    // Addresses outside ASCII.
    'jörg@münchen.example',
    '用户@例子.广告',
    // A script that writes its vowels as marks on a letter, in the domain as well.
    'उपयोगकर्ता@उदाहरण.भारत',
  ])('%s is one, and the message goes to it as it was written', async (address) => {
    const world = await createSendWorld();

    const response = await world.post({ ...LUNCH, toRecipients: [{ address }] });

    expect(response.status).toBe(202);
    expect(messageAtGraph(world)).toMatchObject({ toRecipients: [{ emailAddress: { address } }] });
  });

  test.each([
    ['nothing', ''],
    ['no @', 'sam'],
    ['nothing after the @', 'sam@'],
    ['nothing before the @', '@example.com'],
    ['two @ in a row', 'sam@@example.com'],
    ['two addresses in one', 'sam@kim@example.com'],
    ['a space before the @', 'sam @example.com'],
    ['a space at the start', ' sam@example.com'],
    ['a space at the end', 'sam@example.com '],
    ['a space in the domain', 'sam@exam ple.com'],
    ['a line break at the end', 'sam@example.com\n'],
    ['a tab', 'sam\t@example.com'],
    ['a NUL', 'sam\u0000@example.com'],
    ['a space that does not break', 'sam\u00a0rivera@example.com'],
    ['a name with the address in brackets', 'Sam Rivera <sam@example.com>'],
    ['brackets alone', '<sam@example.com>'],
    ['two addresses with a comma', 'sam@example.com,kim@example.com'],
    ['a semicolon at the end', 'sam@example.com;'],
    ['a bracket at the end', 'sam@example.com>'],
    ['a link', 'mailto:sam@example.com'],
    ['a local part in quotes', '"sam"@example.com'],
    ['a comment', 'sam(work)@example.com'],
    ['a backslash', 'sam\\rivera@example.com'],
    ['a domain that starts with a dot', 'sam@.example.com'],
    ['a domain with two dots in a row', 'sam@example..com'],
    ['a domain that ends with a dot', 'sam@example.com.'],
    ['a label that starts with a hyphen', 'sam@-example.com'],
    ['a label that ends with a hyphen', 'sam@example-.com'],
    ['an address of the network', 'sam@[192.168.0.1]'],
    ['an underscore in the domain', 'sam@exa_mple.com'],
    ['a path after the domain', 'sam@example.com/inbox'],
    // Each of the characters that only a quoted local part may hold, alone before the @.
    ['a comma before the @', 'sam,kim@example.com'],
    ['a semicolon before the @', 'sam;kim@example.com'],
    ['a colon before the @', 'sam:kim@example.com'],
    ['an angle bracket that opens', '<sam@example.com'],
    ['an angle bracket that closes', 'sam>@example.com'],
    ['a square bracket that opens', '[sam@example.com'],
    ['a square bracket that closes', 'sam]@example.com'],
    ['a parenthesis that opens', 'sam(@example.com'],
    ['a parenthesis that closes', 'sam)@example.com'],
    // What cannot be seen makes an address that looks like the right one and is another.
    ['a zero width space at the start', '\u200bsam@example.com'],
    ['a zero width space within', 'sam\u200brivera@example.com'],
    ['a zero width joiner', 'sam\u200d@example.com'],
    ['a mark that turns the direction of the text', '\u202esam@example.com'],
    ['a soft hyphen', 'sam\u00adrivera@example.com'],
    ['a word joiner', '\u2060sam@example.com'],
    ['a zero width space after the @', 'sam@exam\u200bple.com'],
    // And what is no character of any script.
    ['a code point for private use', 'sam\ue000@example.com'],
    ['a code point that is no character', 'sam\uffff@example.com'],
    ['half of a surrogate pair', '\ud800sam@example.com'],
  ])('is refused, as no email address: %s', async (_what, address) => {
    const world = await createSendWorld();

    const response = await world.post({ ...LUNCH, ccRecipients: [{ address }] });

    await expectRefused(world, response, [
      { path: 'ccRecipients[0].address', message: 'must be an email address' },
    ]);
  });

  test('how long an address is, is measured before what it is', async () => {
    const world = await createSendWorld();

    const response = await world.post({ ...LUNCH, toRecipients: [{ address: 'a'.repeat(10_000) }] });

    await expectRefused(world, response, [
      { path: 'toRecipients[0].address', message: 'must be at most 320 characters' },
    ]);
  });
});

// As a browser counts the length of a text field: in UTF-16 code units. A face counts as two,
// and a letter that takes two bytes as one.
describe('how a length is counted (4.3)', () => {
  const FACE = '\u{1f600}';
  const toSam = (name: string): Record<string, unknown> => ({
    ...LUNCH,
    toRecipients: [{ address: 'sam@example.com', name }],
  });

  test.each<[string, Record<string, unknown>]>([
    ['a subject of 127 faces and a letter, which is 255', { ...LUNCH, subject: `${FACE.repeat(127)}!` }],
    ['a subject of 255 letters that take two bytes each', { ...LUNCH, subject: 'ü'.repeat(255) }],
    ['a name of 128 faces, which is 256', toSam(FACE.repeat(128))],
  ])('is within the limit: %s', async (_what, body) => {
    const world = await createSendWorld();

    const response = await world.post(body);

    expect(response.status).toBe(202);
    expect(world.graph.sent).toHaveLength(1);
  });

  test.each<[string, Record<string, unknown>, Detail]>([
    [
      'a subject of 128 faces, which is 256',
      { ...LUNCH, subject: FACE.repeat(128) },
      { path: 'subject', message: 'must be at most 255 characters' },
    ],
    [
      'a name of 129 faces, which is 258',
      toSam(FACE.repeat(129)),
      { path: 'toRecipients[0].name', message: 'must be at most 256 characters' },
    ],
  ])('is over the limit: %s', async (_what, body, detail) => {
    const world = await createSendWorld();

    const response = await world.post(body);

    await expectRefused(world, response, [detail]);
  });
});

describe('a body that cannot be taken (3.1, 3.5)', () => {
  const sentAs = (contentType: string | null, text: string): Request =>
    new Request(ENDPOINT, {
      method: 'POST',
      headers: contentType === null ? {} : { 'content-type': contentType },
      // As bytes: to a body of text, `Request` adds a type of its own.
      body: new TextEncoder().encode(text),
    });

  test.each([
    ['words', 'Lunch on Friday?'],
    ['JSON that is cut off', '{"subject":"Lunch on Friday?"'],
    ['nothing', ''],
  ])('is refused when it is no JSON: %s', async (_what, text) => {
    const world = await createSendWorld();

    const response = await world.call(sentAs('application/json', text));

    await expectRefused(
      world,
      response,
      [{ path: '', message: 'must be JSON' }],
      'The request body must be JSON.',
    );
  });

  test.each<[string, string | null]>([
    ['with no type', null],
    ['as plain text', 'text/plain;charset=UTF-8'],
    ['as a form', 'application/x-www-form-urlencoded'],
  ])('is refused when it is JSON that is sent %s', async (_what, contentType) => {
    const world = await createSendWorld();

    const response = await world.call(sentAs(contentType, JSON.stringify(LUNCH)));

    await expectRefused(
      world,
      response,
      [{ path: '', message: 'must be sent as application/json' }],
      'The request body must be sent as application/json.',
    );
  });

  test('is refused with 413 when it is over 1 MB', async () => {
    const world = await createSendWorld();
    const message = { ...LUNCH, body: { contentType: 'text', content: 'x'.repeat(BODY_LIMIT_BYTES) } };

    const response = await world.post(message);

    expect(response.status).toBe(413);
    expect(await envelope(response)).toEqual({
      error: { code: 'PAYLOAD_TOO_LARGE', message: expect.any(String), details: [] },
    });
    expect(world.opened).toEqual([]);
    expect(world.graph.requests).toEqual([]);
  });

  test('is sent when it is as large as the limit allows', async () => {
    const world = await createSendWorld();
    const empty = JSON.stringify({ ...LUNCH, body: { contentType: 'text', content: '' } });
    const content = 'x'.repeat(BODY_LIMIT_BYTES - new TextEncoder().encode(empty).length);
    const message = { ...LUNCH, body: { contentType: 'text', content } };
    expect(new TextEncoder().encode(JSON.stringify(message))).toHaveLength(BODY_LIMIT_BYTES);

    const response = await world.post(message);

    expect(response.status).toBe(202);
    expect(messageAtGraph(world)).toMatchObject({ body: { content } });
  });
});

describe('what Graph answers to a send (3.4)', () => {
  test.each<[number, string, number, string]>([
    [400, 'ErrorInvalidRecipients', 400, 'PROVIDER_REJECTED'],
    [403, 'ErrorAccessDenied', 403, 'PROVIDER_FORBIDDEN'],
    [404, 'MailboxNotEnabledForRESTAPI', 403, 'MAILBOX_NOT_AVAILABLE'],
    [404, 'MailboxNotSupportedForRESTAPI', 403, 'MAILBOX_NOT_AVAILABLE'],
    [413, 'RequestEntityTooLarge', 413, 'PAYLOAD_TOO_LARGE'],
    [429, 'ApplicationThrottled', 429, 'RATE_LIMITED'],
    [500, 'InternalServerError', 502, 'PROVIDER_UNAVAILABLE'],
    [503, 'ServiceUnavailable', 502, 'PROVIDER_UNAVAILABLE'],
    [504, 'GatewayTimeout', 502, 'PROVIDER_UNAVAILABLE'],
    // A status that the contract's table does not list.
    [404, 'ErrorItemNotFound', 502, 'PROVIDER_UNAVAILABLE'],
    [409, 'ErrorIrresolvableConflict', 502, 'PROVIDER_UNAVAILABLE'],
    [300, 'MultipleChoices', 502, 'PROVIDER_UNAVAILABLE'],
  ])('a %i %s is answered %i %s, after exactly one request (T4.3, T6.4)', async (graphStatus, graphCode, status, code) => {
    const world = await createSendWorld();
    world.graph.answerNext(graphStatus, graphError(graphCode));

    const response = await world.post(LUNCH);
    const text = await response.text();

    expect(response.status).toBe(status);
    expect(response.headers.get('content-type')).toBe('application/json; charset=utf-8');
    expect(JSON.parse(text)).toEqual({ error: { code, message: expect.any(String), details: [] } });
    // No response carries the text of a Graph error, a token or the message (3.1, 3.7).
    expect(text).not.toContain(GRAPH_ERROR_TEXT);
    expect(text).not.toContain(graphCode);
    expect(text).not.toMatch(/access-token|refresh-token/);
    expect(text).not.toMatch(OF_THE_MESSAGE);
    // The send is not repeated (4.3).
    expect(onlyRequest(world).url).toBe(SEND_MAIL);
    expect(world.graph.sent).toEqual([]);
    // Graph's code and its id for the request are in the log, and nothing of the message is.
    expect(world.logged).toEqual([
      {
        level: 'warn',
        event: 'provider-failed',
        fields: {
          failure: code,
          providerCode: graphCode,
          providerRequestId: expect.stringMatching(/^00000000-0000-4000-8000-\d{12}$/),
        },
      },
    ]);
  });

  test('a message that Graph took is answered 202, although the rest of Graph’s answer breaks off', async () => {
    const world = await createSendWorld();
    world.graph.breakNext();

    const response = await world.post(LUNCH);

    // "Retry later" (3.5) would be the advice to send it a second time.
    expect(response.status).toBe(202);
    expect(await envelope(response)).toEqual({ data: { status: 'accepted' }, meta: {} });
    expect(world.graph.sent).toHaveLength(1);
    expect(world.graph.requests).toHaveLength(1);
    expect(world.logged).toEqual([]);
  });

  test('a 429 is answered with the Retry-After of Graph, copied', async () => {
    const world = await createSendWorld();
    world.graph.answerNext(429, graphError('ApplicationThrottled'), { 'retry-after': '30' });

    const response = await world.post(LUNCH);

    expect(response.status).toBe(429);
    expect(response.headers.get('retry-after')).toBe('30');
    expect(world.graph.requests).toHaveLength(1);
  });

  test('a 429 without a Retry-After is answered without one', async () => {
    const world = await createSendWorld();
    world.graph.answerNext(429, graphError('ApplicationThrottled'));

    const response = await world.post(LUNCH);

    expect(response.status).toBe(429);
    expect(response.headers.get('retry-after')).toBeNull();
  });

  test('a message that Graph will not take is answered 400 PROVIDER_REJECTED', async () => {
    const world = await createSendWorld();
    // The faked Graph refuses the next message, as the real one refuses a recipient it will
    // not accept (3.5).
    world.graph.answerNext(400, graphError('ErrorInvalidRecipients'));

    const response = await world.post(LUNCH);

    expect(response.status).toBe(400);
    expect(await envelope(response)).toMatchObject({ error: { code: 'PROVIDER_REJECTED', details: [] } });
  });

  test('a mailbox that Graph cannot reach is answered 403 MAILBOX_NOT_AVAILABLE', async () => {
    const world = await createSendWorld();
    world.graph.mailboxEnabled = false;

    const response = await world.post(LUNCH);

    expect(response.status).toBe(403);
    expect(await envelope(response)).toMatchObject({ error: { code: 'MAILBOX_NOT_AVAILABLE' } });
  });

  test('a network error is answered 502 PROVIDER_UNAVAILABLE, after exactly one request', async () => {
    const world = await createSendWorld();
    world.graph.failNext(new TypeError('fetch failed'));

    const response = await world.post(LUNCH);

    expect(response.status).toBe(502);
    expect(await envelope(response)).toMatchObject({ error: { code: 'PROVIDER_UNAVAILABLE' } });
    expect(world.graph.requests).toHaveLength(1);
    expect(world.logged).toEqual([
      {
        level: 'warn',
        event: 'provider-failed',
        fields: { failure: 'PROVIDER_UNAVAILABLE', providerCode: null, providerRequestId: null },
      },
    ]);
  });

  test('no answer within 10 seconds is answered 504 PROVIDER_TIMEOUT, after exactly one request', async () => {
    const world = await createSendWorld();
    world.graph.hangNext();
    jest.useFakeTimers();
    try {
      const response = await throughTheWaits(world.post(LUNCH));

      // The message may or may not have been sent (4.3).
      expect(response.status).toBe(504);
      expect(await envelope(response)).toMatchObject({ error: { code: 'PROVIDER_TIMEOUT', details: [] } });
      expect(world.graph.requests).toHaveLength(1);
      expect(jest.getTimerCount()).toBe(0);
    } finally {
      jest.useRealTimers();
    }
  });
});

describe('the sign-in of the account (3.3)', () => {
  test('a token that Graph refuses once is renewed, and the message is sent once', async () => {
    const world = await createSendWorld();
    world.graph.refuseTokensIssuedSoFar();

    const response = await world.post(LUNCH);

    expect(response.status).toBe(202);
    expect(world.graph.requests).toHaveLength(2);
    expect(world.graph.sent).toHaveLength(1);
    expect(world.logged).toEqual([]);
  });

  test('an account that is marked reauth_required is answered 401 REAUTH_REQUIRED, and nothing is sent', async () => {
    const world = await createSendWorld();
    const stored = await world.accounts.getTokens(world.accountId);
    expect(await world.accounts.markReauthRequired(world.accountId, stored?.updatedAt ?? '')).toBe(true);
    const sentToMicrosoft = world.microsoft.requests.length;

    const response = await world.post(LUNCH);

    expect(response.status).toBe(401);
    expect(await envelope(response)).toEqual({
      error: { code: 'REAUTH_REQUIRED', message: expect.any(String), details: [] },
    });
    expect(world.graph.requests).toEqual([]);
    expect(world.microsoft.requests).toHaveLength(sentToMicrosoft);
  });

  test('an account that becomes so during the request is answered 401 REAUTH_REQUIRED, and is marked', async () => {
    const world = await createSendWorld();
    world.graph.refusesEveryToken = true;

    const response = await world.post(LUNCH);

    expect(response.status).toBe(401);
    expect(await envelope(response)).toMatchObject({ error: { code: 'REAUTH_REQUIRED', details: [] } });
    expect(world.graph.requests).toHaveLength(2);
    expect(world.graph.sent).toEqual([]);
    expect(world.accounts.rows()[0].status).toBe('reauth_required');
  });

  test('a grant that Microsoft has ended is answered 401 REAUTH_REQUIRED, and nothing is sent', async () => {
    const world = await createSendWorld();
    world.graph.refuseTokensIssuedSoFar();
    world.microsoft.revokeGrant();

    const response = await world.post(LUNCH);

    expect(response.status).toBe(401);
    expect(await envelope(response)).toMatchObject({ error: { code: 'REAUTH_REQUIRED' } });
    expect(world.graph.sent).toEqual([]);
    expect(world.accounts.rows()[0].status).toBe('reauth_required');
  });
});

describe('a failure of the engine’s own (3.5)', () => {
  test('an account that the store does not hold is answered 500 INTERNAL_ERROR, and nothing is sent', async () => {
    const world = await createSendWorld();

    const response = await world.post(LUNCH, '00000000-0000-4000-8000-00000000dead');
    const text = await response.text();

    expect(response.status).toBe(500);
    expect(JSON.parse(text)).toEqual({
      error: { code: 'INTERNAL_ERROR', message: expect.any(String), details: [] },
    });
    expect(text).not.toMatch(OF_THE_MESSAGE);
    expect(world.graph.requests).toEqual([]);
    expect(world.logged).toHaveLength(1);
    expect(world.logged[0]).toMatchObject({ level: 'error', event: 'request-failed' });
  });

  test('a mailbox that cannot be opened is answered 500 INTERNAL_ERROR, and the log holds nothing of the message', async () => {
    const world = await createSendWorld(() => ({
      mailbox: () => {
        throw new Error('The provider could not be built.');
      },
    }));

    const response = await world.post(LUNCH);

    expect(response.status).toBe(500);
    expect(world.graph.requests).toEqual([]);
    expect(world.logged).toEqual([
      {
        level: 'error',
        event: 'request-failed',
        fields: { failure: 'Error', message: 'The provider could not be built.' },
      },
    ]);
  });

  // Of an error of a kind of its own, as a library throws one, the log keeps the name alone. The
  // words of a plain Error are the engine's own and are kept, as the test above shows.
  test('an error of another kind that holds the message leaves none of it in the log or the answer', async () => {
    class LeakyError extends Error {}
    const world = await createSendWorld(() => ({
      mailbox: () => ({
        sendMessage: async (message) => {
          throw new LeakyError(`Could not send "${message.subject}" to ${message.toRecipients[0].address}.`);
        },
      }),
    }));

    const response = await world.post(LUNCH);

    expect(response.status).toBe(500);
    expect(await response.text()).not.toMatch(OF_THE_MESSAGE);
    expect(JSON.stringify(world.logged)).not.toMatch(OF_THE_MESSAGE);
    expect(world.logged).toHaveLength(1);
  });
});

describe('any other method (8.5)', () => {
  test.each(['GET', 'PUT', 'PATCH', 'DELETE'])('%s is answered 404 NOT_FOUND, and nothing is done', async (method) => {
    const world = await createSendWorld();
    const request = new Request(ENDPOINT, {
      method,
      headers: { 'content-type': 'application/json' },
      body: method === 'GET' ? undefined : JSON.stringify(LUNCH),
    });

    const response = await world.call(request);

    expect(response.status).toBe(404);
    expect(await envelope(response)).toEqual({
      error: { code: 'NOT_FOUND', message: expect.any(String), details: [] },
    });
    expect(request.bodyUsed).toBe(false);
    expect(world.opened).toEqual([]);
    expect(world.graph.requests).toEqual([]);
    expect(world.logged).toEqual([]);
  });
});

describe('what the handler is given (7.2)', () => {
  test('the message as the provider’s interface has it, and nothing of the request besides', async () => {
    const taken: unknown[] = [];
    const world = await createSendWorld(() => ({
      mailbox: () => ({
        sendMessage: async (message) => {
          taken.push(message);
        },
      }),
    }));

    const response = await world.post({
      subject: 'Lunch on Friday?',
      body: { contentType: 'html', content: '<p>Are you free at 12:30?</p>' },
      toRecipients: [{ address: 'sam@example.com', name: 'Sam Rivera' }, { address: 'kim@example.com' }],
      ccRecipients: [{ address: 'lee@example.org', name: null }],
    });

    expect(response.status).toBe(202);
    // Strictly: a recipient without a name has no such property at all, not one that is
    // undefined or null.
    expect(taken).toStrictEqual([
      {
        subject: 'Lunch on Friday?',
        body: { contentType: 'html', content: '<p>Are you free at 12:30?</p>' },
        toRecipients: [{ address: 'sam@example.com', name: 'Sam Rivera' }, { address: 'kim@example.com' }],
        ccRecipients: [{ address: 'lee@example.org' }],
        bccRecipients: [],
      },
    ]);
  });

  test('the answer waits for the provider: a send that has not ended has no answer yet', async () => {
    let accept: () => void = () => undefined;
    const accepted = new Promise<void>((resolve) => {
      accept = resolve;
    });
    const world = await createSendWorld(() => ({
      mailbox: () => ({ sendMessage: () => accepted }),
    }));
    let answered = false;

    const answer = world.post(LUNCH).then((response) => {
      answered = true;
      return response;
    });
    await new Promise<void>((resolve) => {
      setImmediate(resolve);
    });
    expect(answered).toBe(false);
    accept();

    expect((await answer).status).toBe(202);
  });
});

describe('what the module gives away', () => {
  test('one function, and nothing of Graph', () => {
    expect(Object.keys(sendModule)).toEqual(['createSendHandler']);
  });
});

// Compile-time: what the send layer takes and gives. It is given no store, because a sent
// message is kept nowhere (4.3), and nothing of Graph's is in what it exports.
type Equal<A, B> =
  (<T>() => T extends A ? 1 : 2) extends (<T>() => T extends B ? 1 : 2) ? true : false;
type Assert<Proof extends true> = Proof;

export type TheOptionsAreTheMailboxesAlone = Assert<
  Equal<SendOptions, { mailbox: (accountId: string) => Pick<Mailbox, 'sendMessage'> }>
>;
export type TheHandlerTakesARequestAndTheAccount = Assert<
  Equal<SendHandler, (request: Request, accountId: string) => Promise<Response>>
>;
