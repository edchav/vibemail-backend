import { createSync } from '../../src/sync';
import type { SyncOptions } from '../../src/sync';
import { ProviderError } from '../../src/types/provider';
import { graphError } from '../helpers/fake-graph';
import type { FakeGraph } from '../helpers/fake-graph';
import {
  addMail,
  changed,
  createSyncWorld,
  failureOf,
  firstLoads,
  folderListings,
  lookInto,
  messageFetches,
  pause,
  receivedAt,
  throughTheWaits,
} from '../helpers/sync-world';
import type { SyncLook, SyncWorld } from '../helpers/sync-world';

// Mailbox setup (CONTRACT.md 5.3), folder setup (5.6) and applying an id (5.7), with Microsoft
// faked at the HTTP boundary (2.2) and the stores in memory. No test here uses a network or a
// database.

const EPOCH = Date.parse('1970-01-01T00:00:00Z');
const BASELINE_FIELDS = 'id,isRead,lastModifiedDateTime';

const refused = { status: 403, body: graphError('ErrorAccessDenied') };

const isBaseline = (request: { path: string }): boolean =>
  request.path.endsWith('/messages/delta');

/** Marks a folder as set up, as a folder setup would have left it. */
async function markSetUp(world: SyncWorld, folderId: string, syncedFrom: string): Promise<void> {
  const { mirror, accountId } = world;
  const begun = await mirror.folders.beginSetup(accountId, folderId, { syncedFrom });
  const done = await mirror.folders.completeSetup(accountId, folderId, {
    syncedFrom,
    deltaLink: `https://graph.microsoft.com/v1.0/me/mailFolders('${folderId}')/messages/delta?$deltatoken=of-a-test`,
    now: new Date().toISOString(),
  });
  if (!begun || !done) {
    throw new Error(`The folder ${folderId} could not be marked as set up.`);
  }
}

describe('mailbox setup at the first sign-in (5.3)', () => {
  let world: SyncWorld;
  let look: SyncLook;

  beforeEach(async () => {
    world = await createSyncWorld();
    look = lookInto(world);
  });

  it('finds the Inbox by its well-known name, in a mailbox of any language (5.1)', async () => {
    const { graph } = world;
    graph.changeFolder('inbox-id', { displayName: 'Bandeja de entrada' });
    // A folder of the user's own that happens to be called Inbox.
    graph.addFolder({ id: 'own-inbox', displayName: 'Inbox' });
    const ids = addMail(graph, 'inbox-id', 3);

    await world.sync().setUpMailbox();

    expect(look.folder('inbox-id')).toMatchObject({
      display_name: 'Bandeja de entrada',
      well_known_name: 'inbox',
    });
    expect(look.folder('inbox-id').initial_synced_at).not.toBeNull();
    expect(look.mirroredIn('inbox-id')).toEqual(ids);
    // The catch-up after the sign-in loads the other one.
    expect(look.folder('own-inbox').initial_synced_at).toBeNull();
  });

  it('loads the folder tree, and then the newest 50 messages of the Inbox (T2.2)', async () => {
    const { graph } = world;
    const ids = addMail(graph, 'inbox-id', 60);
    const before = Date.now();

    await world.sync().setUpMailbox();

    // The folders come first.
    expect(graph.requests[0]?.path).toBe('/v1.0/me/mailFolders/delta');
    expect(look.folder('archive-id').synced).toBe(true);
    // Then the Inbox, and no other folder.
    expect(firstLoads(graph)).toEqual(['inbox-id']);
    const load = graph.requests.find(
      (request) => request.path === '/v1.0/me/mailFolders/inbox-id/messages',
    );
    expect(load?.query).toMatchObject({ $top: '50', $orderby: 'receivedDateTime desc' });
    expect(load?.query.$skiptoken).toBeUndefined();
    // The mirror holds exactly the messages that came back.
    expect(look.mirrored()).toEqual(ids.slice(10));
    // The baseline starts at the oldest of them, and its link is stored as Graph wrote it.
    const baselines = graph.requests.filter(isBaseline);
    expect(baselines).toHaveLength(1);
    expect(baselines[0]?.path).toBe('/v1.0/me/mailFolders/inbox-id/messages/delta');
    expect(baselines[0]?.query).toEqual({
      $select: BASELINE_FIELDS,
      $filter: `receivedDateTime ge ${receivedAt(11)}`,
    });
    const inbox = look.folder('inbox-id');
    expect(inbox.delta_link).toBe(graph.lastLink('delta', 'inbox-id'));
    expect(Date.parse(inbox.synced_from ?? '')).toBe(Date.parse(receivedAt(11)));
    expect(Date.parse(inbox.initial_synced_at ?? '')).toBeGreaterThanOrEqual(before);
    expect(Date.parse(inbox.initial_synced_at ?? '')).toBeLessThanOrEqual(Date.now());
    // Nothing had changed in the meantime, so no message was read a second time.
    expect(messageFetches(graph)).toEqual([]);
  });

  it('stores a message with what Graph holds of it', async () => {
    const { graph, accountId } = world;
    const id = graph.addMessage('inbox-id', {
      subject: 'Lunch on Friday?',
      isRead: true,
      receivedDateTime: receivedAt(5),
      flag: { flagStatus: 'flagged' },
    });
    const before = Date.now();

    await world.sync().setUpMailbox();

    const row = look.row(id);
    expect(row).toMatchObject({
      id,
      account_id: accountId,
      parent_folder_id: 'inbox-id',
      subject: 'Lunch on Friday?',
      is_read: true,
      flag_status: 'flagged',
      received_date_time: receivedAt(5),
      body_content_type: 'html',
      body_content: `<html><body><p>The body of ${id}</p></body></html>`,
    });
    // When the engine sent the request that brought this copy (5.12).
    expect(Date.parse(row?.fetched_at ?? '')).toBeGreaterThanOrEqual(before);
    expect(Date.parse(row?.fetched_at ?? '')).toBeLessThanOrEqual(Date.now());
  });

  it('stores the first 50 with the moment their request was sent, however long the answer takes (5.12)', async () => {
    const { graph } = world;
    const [id] = addMail(graph, 'inbox-id', 3);
    const held = graph.holdFirst((request) => request.path === '/v1.0/me/mailFolders/inbox-id/messages');
    const before = Date.now();
    const setup = world.sync().setUpMailbox();
    await held.arrived;
    const sent = Date.now();
    await pause(25);
    held.release();
    await setup;

    const fetchedAt = Date.parse(look.row(id)?.fetched_at ?? '');
    expect(fetchedAt).toBeGreaterThanOrEqual(before);
    expect(fetchedAt).toBeLessThanOrEqual(sent);
  });

  it('stores every field of a Graph message under its own column of 6.1 (C-3)', async () => {
    const { graph, accountId } = world;
    // Every field has a value, and no two fields have the same one: `from` and `sender` are two
    // people, the four lists of recipients differ, and so do the three times and the two
    // booleans. A column that was filled from the wrong field would show.
    const id = graph.addMessage('inbox-id', {
      id: 'AQMkAD-quarterly_Numbers=',
      conversationId: 'AAQkAGI2-conversation=',
      internetMessageId: '<CAF1234@mail.example.com>',
      subject: 'Quarterly numbers',
      bodyPreview: 'Here are the numbers',
      body: {
        contentType: 'html',
        content: '<html><body><b>Here</b> are the numbers</body></html>',
      },
      from: { emailAddress: { name: 'Sam Rivera', address: 'sam@example.com' } },
      sender: { emailAddress: { name: 'Office of Sam', address: 'office@example.com' } },
      toRecipients: [
        { emailAddress: { name: 'Some One', address: 'someone@example.com' } },
        { emailAddress: { address: 'second@example.com' } },
      ],
      ccRecipients: [{ emailAddress: { name: 'Copy', address: 'copy@example.com' } }],
      bccRecipients: [{ emailAddress: { name: 'Hidden', address: 'hidden@example.com' } }],
      replyTo: [{ emailAddress: { name: 'Replies', address: 'replies@example.com' } }],
      receivedDateTime: '2026-12-19T14:30:00Z',
      sentDateTime: '2026-12-19T14:29:57Z',
      lastModifiedDateTime: '2026-12-19T15:00:00Z',
      isRead: false,
      hasAttachments: true,
      importance: 'high',
      inferenceClassification: 'focused',
      // Of a flag only its status is kept (6.2).
      flag: {
        flagStatus: 'complete',
        completedDateTime: { dateTime: '2026-12-20T09:00:00.0000000', timeZone: 'UTC' },
      },
      categories: ['Red category', 'Travel'],
      webLink: 'https://outlook.live.com/owa/?ItemID=quarterly',
    });
    const before = Date.now();

    await world.sync().setUpMailbox();

    const row = look.row(id);
    // The 26 columns of 6.1, and no other.
    expect(row).toStrictEqual({
      id: 'AQMkAD-quarterly_Numbers=',
      account_id: accountId,
      conversation_id: 'AAQkAGI2-conversation=',
      internet_message_id: '<CAF1234@mail.example.com>',
      parent_folder_id: 'inbox-id',
      subject: 'Quarterly numbers',
      body_preview: 'Here are the numbers',
      body_content_type: 'html',
      body_content: '<html><body><b>Here</b> are the numbers</body></html>',
      from_recipient: { name: 'Sam Rivera', address: 'sam@example.com' },
      sender: { name: 'Office of Sam', address: 'office@example.com' },
      to_recipients: [
        { name: 'Some One', address: 'someone@example.com' },
        { name: null, address: 'second@example.com' },
      ],
      cc_recipients: [{ name: 'Copy', address: 'copy@example.com' }],
      bcc_recipients: [{ name: 'Hidden', address: 'hidden@example.com' }],
      reply_to: [{ name: 'Replies', address: 'replies@example.com' }],
      received_date_time: '2026-12-19T14:30:00Z',
      sent_date_time: '2026-12-19T14:29:57Z',
      last_modified_date_time: '2026-12-19T15:00:00Z',
      is_read: false,
      has_attachments: true,
      importance: 'high',
      inference_classification: 'focused',
      flag_status: 'complete',
      categories: ['Red category', 'Travel'],
      web_link: 'https://outlook.live.com/owa/?ItemID=quarterly',
      fetched_at: expect.any(String),
    });
    expect(Object.keys(row ?? {})).toHaveLength(26);
    // Two columns are the engine's own: the account, and when it requested this copy (5.12).
    expect(Date.parse(row?.fetched_at ?? '')).toBeGreaterThanOrEqual(before);
    expect(Date.parse(row?.fetched_at ?? '')).toBeLessThanOrEqual(Date.now());
  });

  it('marks the mailbox as set up and requests a catch-up, in one write', async () => {
    addMail(world.graph, 'inbox-id', 3);
    const before = Date.now();

    await world.sync().setUpMailbox();

    const state = look.state();
    expect(Date.parse(state.initial_synced_at ?? '')).toBeGreaterThanOrEqual(before);
    expect(state.catch_up_requested_at).toBe(state.initial_synced_at);
    expect(state.catch_up_started_at).toBeNull();
  });

  it('leaves every other synced folder for the catch-up', async () => {
    const { graph } = world;
    graph.addFolder({ id: 'receipts', displayName: 'Receipts' });
    addMail(graph, 'receipts', 3);
    addMail(graph, 'archive-id', 3);

    await world.sync().setUpMailbox();

    for (const id of ['receipts', 'archive-id']) {
      expect(look.folder(id)).toMatchObject({
        synced: true,
        synced_from: null,
        delta_link: null,
        initial_synced_at: null,
      });
    }
    expect(look.mirrored()).toEqual([]);
  });

  it('does nothing for an account that has completed it', async () => {
    const { graph, mirror } = world;
    addMail(graph, 'inbox-id', 3);
    await world.sync().setUpMailbox();
    const requests = graph.requests.length;
    const states = mirror.syncStates.rows();
    const folders = mirror.folders.rows();

    await world.sync().setUpMailbox();

    expect(graph.requests).toHaveLength(requests);
    expect(mirror.syncStates.rows()).toEqual(states);
    expect(mirror.folders.rows()).toEqual(folders);
  });

  it('is not complete when the folder round fails, and the next sign-in completes it (T2.5)', async () => {
    const { graph, mirror } = world;
    const ids = addMail(graph, 'inbox-id', 3);
    const stop = graph.intercept((request) =>
      request.path === '/v1.0/me/mailFolders/delta' ? refused : undefined,
    );

    const failure = await failureOf(world.sync().setUpMailbox());

    expect(failure).toBeInstanceOf(ProviderError);
    expect(look.state()).toMatchObject({ initial_synced_at: null, catch_up_requested_at: null });
    expect(mirror.folders.rows()).toEqual([]);
    expect(look.mirrored()).toEqual([]);

    stop();
    await world.sync().setUpMailbox();

    expect(look.state().initial_synced_at).not.toBeNull();
    expect(look.mirrored()).toEqual(ids);
  });

  it('is not complete when the Inbox cannot be loaded, and the next sign-in completes it (T2.5)', async () => {
    const { graph } = world;
    const ids = addMail(graph, 'inbox-id', 3);
    const stop = graph.intercept((request) =>
      request.path === '/v1.0/me/mailFolders/inbox-id/messages' ? refused : undefined,
    );

    const failure = await failureOf(world.sync().setUpMailbox());

    expect(failure).toBeInstanceOf(ProviderError);
    expect(look.state()).toMatchObject({ initial_synced_at: null, catch_up_requested_at: null });
    expect(look.folder('inbox-id')).toMatchObject({ synced_from: null, initial_synced_at: null });

    stop();
    await world.sync().setUpMailbox();

    expect(look.state().initial_synced_at).not.toBeNull();
    expect(look.folder('inbox-id').initial_synced_at).not.toBeNull();
    expect(look.mirrored()).toEqual(ids);
  });

  it('is not complete when the baseline of the Inbox cannot be read, and the next sign-in completes it (T2.5)', async () => {
    const { graph } = world;
    const ids = addMail(graph, 'inbox-id', 3);
    const stop = graph.intercept((request) => (isBaseline(request) ? refused : undefined));

    const failure = await failureOf(world.sync().setUpMailbox());

    expect(failure).toBeInstanceOf(ProviderError);
    expect(look.state()).toMatchObject({ initial_synced_at: null, catch_up_requested_at: null });
    // The folder stays without its setup, and its first messages are there already.
    expect(look.folder('inbox-id')).toMatchObject({ delta_link: null, initial_synced_at: null });
    expect(look.mirrored()).toEqual(ids);

    stop();
    await world.sync().setUpMailbox();

    expect(look.state().initial_synced_at).not.toBeNull();
    expect(look.folder('inbox-id').delta_link).toBe(graph.lastLink('delta', 'inbox-id'));
  });

  it('fails when the mailbox has no Inbox', async () => {
    world.graph.removeFolder('inbox-id');

    const failure = await failureOf(world.sync().setUpMailbox());

    expect(failure).toBeInstanceOf(Error);
    expect(failure).not.toBeInstanceOf(ProviderError);
    expect(look.state()).toMatchObject({ initial_synced_at: null, catch_up_requested_at: null });
  });

  it('fails when the Inbox is not a folder to sync', async () => {
    const { graph } = world;
    addMail(graph, 'inbox-id', 3);
    graph.changeFolder('inbox-id', { isHidden: true });

    const failure = await failureOf(world.sync().setUpMailbox());

    expect(failure).toBeInstanceOf(Error);
    expect(failure).not.toBeInstanceOf(ProviderError);
    expect(firstLoads(graph)).toEqual([]);
    expect(look.state()).toMatchObject({ initial_synced_at: null, catch_up_requested_at: null });
  });

  it('leaves the Inbox with a window and a link from the same setup when two first sign-ins overlap (T2.5)', async () => {
    const { graph } = world;
    addMail(graph, 'inbox-id', 60);
    // The first sign-in has loaded its first 50 and waits for its baseline.
    const held = graph.holdFirst(isBaseline);
    const first = world.sync().setUpMailbox();
    await held.arrived;
    // Mail arrives, and a second sign-in runs from start to end.
    addMail(graph, 'inbox-id', 1, 61);
    await world.sync().setUpMailbox();
    const link = graph.lastLink('delta', 'inbox-id');

    held.release();
    const failure = await failureOf(first);

    // The first one sees that the folder is no longer as it left it, and gives up.
    expect(failure).toBeInstanceOf(Error);
    const inbox = look.folder('inbox-id');
    expect(Date.parse(inbox.synced_from ?? '')).toBe(Date.parse(receivedAt(12)));
    expect(inbox.delta_link).toBe(link);
    // Graph gave the first one a link of its own, and that one was not stored.
    expect(graph.lastLink('delta', 'inbox-id')).not.toBe(link);
  });

  it('stops the setup of a folder that other work has set up in the meantime', async () => {
    const { graph } = world;
    addMail(graph, 'inbox-id', 60);
    // One sign-in is about to load the first 50.
    const held = graph.holdFirst(
      (request) => request.path === '/v1.0/me/mailFolders/inbox-id/messages',
    );
    const slow = world.sync().setUpMailbox();
    await held.arrived;
    await world.sync().setUpMailbox();
    const inbox = look.folder('inbox-id');

    held.release();
    await slow;

    expect(look.folder('inbox-id')).toEqual(inbox);
    expect(graph.requests.filter(isBaseline)).toHaveLength(1);
  });
});

describe('folder setup (5.6)', () => {
  let world: SyncWorld;
  let look: SyncLook;

  beforeEach(async () => {
    world = await createSyncWorld();
    look = lookInto(world);
  });

  it('takes the start of the window from the oldest message when the folder holds exactly 50', async () => {
    const { graph } = world;
    const ids = addMail(graph, 'inbox-id', 50);

    await world.sync().setUpMailbox();

    expect(Date.parse(look.folder('inbox-id').synced_from ?? '')).toBe(Date.parse(receivedAt(1)));
    expect(look.mirrored()).toEqual(ids);
  });

  it('lets everything count when the folder holds fewer than 50 messages (5.2)', async () => {
    const { graph } = world;
    const ids = addMail(graph, 'inbox-id', 49);

    await world.sync().setUpMailbox();

    expect(Date.parse(look.folder('inbox-id').synced_from ?? '')).toBe(EPOCH);
    expect(graph.requests.find(isBaseline)?.query.$filter).toBe(
      'receivedDateTime ge 1970-01-01T00:00:00Z',
    );
    expect(look.mirrored()).toEqual(ids);
  });

  it('sets up a folder that is empty', async () => {
    const { graph } = world;

    await world.sync().setUpMailbox();

    const inbox = look.folder('inbox-id');
    expect(Date.parse(inbox.synced_from ?? '')).toBe(EPOCH);
    expect(inbox.delta_link).toBe(graph.lastLink('delta', 'inbox-id'));
    expect(inbox.initial_synced_at).not.toBeNull();
    expect(look.mirrored()).toEqual([]);
  });

  it('reads every page of the baseline and stores the link of the last one', async () => {
    const { graph } = world;
    addMail(graph, 'inbox-id', 60);
    graph.maxPageSize = 7;

    await world.sync().setUpMailbox();

    const pages = graph.links.filter((link) => link.kind === 'next' && link.of === 'inbox-id');
    // The first is the link to more of the Inbox's messages, which the setup leaves alone.
    const followed = pages.filter((page) => page.link.includes('/messages/delta'));
    expect(followed.length).toBeGreaterThan(1);
    const sent = graph.requests.map((request) => request.url);
    for (const page of followed) {
      expect(sent).toContain(page.link);
    }
    expect(look.folder('inbox-id').delta_link).toBe(graph.lastLink('delta', 'inbox-id'));
    expect(messageFetches(graph)).toEqual([]);
  });

  it('ends up as Outlook has it when mail changes between the first 50 and the baseline (T2.8)', async () => {
    const { graph } = world;
    const ids = addMail(graph, 'inbox-id', 60);
    const [changed, moved, deleted, binned] = [ids[59], ids[58], ids[57], ids[56]];
    const held = graph.holdFirst(isBaseline);
    const setup = world.sync().setUpMailbox();
    await held.arrived;

    graph.changeMessage(changed, { isRead: true });
    graph.moveMessage(moved, 'archive-id');
    graph.removeMessage(deleted);
    graph.moveMessage(binned, 'deleteditems-id');
    graph.addMessage('inbox-id', { id: 'just-in', receivedDateTime: receivedAt(61) });
    held.release();
    await setup;

    expect(look.row(changed)).toMatchObject({ parent_folder_id: 'inbox-id', is_read: true });
    expect(look.row(moved)).toMatchObject({ parent_folder_id: 'archive-id' });
    expect(look.row(deleted)).toBeUndefined();
    expect(look.row(binned)).toBeUndefined();
    expect(look.row('just-in')).toMatchObject({ parent_folder_id: 'inbox-id' });
    // Only these five were read again.
    expect(messageFetches(graph).sort()).toEqual(
      [changed, moved, deleted, binned, 'just-in'].sort(),
    );
    expect(look.folder('inbox-id').initial_synced_at).not.toBeNull();
  });

  it('reads a message again when its read state alone differs from the mirror', async () => {
    const { graph } = world;
    const [read] = addMail(graph, 'inbox-id', 3);
    const held = graph.holdFirst(isBaseline);
    const setup = world.sync().setUpMailbox();
    await held.arrived;

    // Marked as read, with the time of its last change as it was.
    graph.changeMessage(read, {
      isRead: true,
      lastModifiedDateTime: graph.message(read).lastModifiedDateTime,
    });
    held.release();
    await setup;

    expect(messageFetches(graph)).toEqual([read]);
    expect(look.row(read)).toMatchObject({ is_read: true });
  });

  it('reads a message again when the time of its last change alone differs from the mirror', async () => {
    const { graph } = world;
    const [changed] = addMail(graph, 'inbox-id', 3);
    const held = graph.holdFirst(isBaseline);
    const setup = world.sync().setUpMailbox();
    await held.arrived;

    graph.changeMessage(changed, { subject: 'Another subject' });
    held.release();
    await setup;

    expect(messageFetches(graph)).toEqual([changed]);
    expect(look.row(changed)).toMatchObject({ subject: 'Another subject', is_read: false });
  });

  it('reads no message again because the store writes a time in another way than Graph does', async () => {
    const { graph, mirror, accountId } = world;
    const ids = addMail(graph, 'inbox-id', 3);
    // The same moments, written the way a database returns them.
    const sync = createSync({
      accountId,
      mailbox: world.mailbox('background'),
      accounts: world.accounts,
      syncStates: mirror.syncStates,
      folders: mirror.folders,
      messages: {
        ...mirror.messages,
        listFolder: async (account, folderId) =>
          (await mirror.messages.listFolder(account, folderId)).map((message) => ({
            ...message,
            lastModifiedDateTime: message.lastModifiedDateTime.replace('Z', '.000+00:00'),
          })),
      },
      deliveries: world.deliveries,
    });

    await sync.setUpMailbox();

    expect(messageFetches(graph)).toEqual([]);
    expect(look.mirrored()).toEqual(ids);
    expect(look.folder('inbox-id').initial_synced_at).not.toBeNull();
  });

  it('fails when Graph stops accepting the link of a baseline before its last page, and the next sign-in completes it', async () => {
    const { graph } = world;
    addMail(graph, 'inbox-id', 20);
    graph.maxPageSize = 7;
    let pages = 0;
    const stop = graph.intercept((request) => {
      if (isBaseline(request)) {
        pages += 1;
        if (pages === 2) {
          graph.expireLinks();
        }
      }
      return undefined;
    });

    const failure = await failureOf(world.sync().setUpMailbox());

    expect(failure).toBeInstanceOf(Error);
    expect(pages).toBe(2);
    expect(look.folder('inbox-id')).toMatchObject({ delta_link: null, initial_synced_at: null });
    expect(look.state().initial_synced_at).toBeNull();

    stop();
    await world.sync().setUpMailbox();

    expect(look.folder('inbox-id').delta_link).toBe(graph.lastLink('delta', 'inbox-id'));
    expect(look.state().initial_synced_at).not.toBeNull();
  });

  it('repairs what a setup that was cut off left behind (T2.8)', async () => {
    const { graph } = world;
    const ids = addMail(graph, 'inbox-id', 60);
    const [binned, deleted, moved] = [ids[59], ids[58], ids[57]];
    const stop = graph.intercept((request) => (isBaseline(request) ? refused : undefined));
    await failureOf(world.sync().setUpMailbox());
    stop();
    expect(look.mirrored()).toEqual(ids.slice(10));

    // No notification tells the engine of these.
    graph.moveMessage(binned, 'deleteditems-id');
    graph.removeMessage(deleted);
    graph.moveMessage(moved, 'archive-id');
    await world.sync().setUpMailbox();

    expect(look.row(binned)).toBeUndefined();
    expect(look.row(deleted)).toBeUndefined();
    expect(look.row(moved)).toMatchObject({ parent_folder_id: 'archive-id' });
    // The Inbox now holds 57 messages, and its newest 50 are in the mirror.
    expect(look.mirroredIn('inbox-id')).toEqual(ids.slice(7, 57));
    expect(look.folder('inbox-id').initial_synced_at).not.toBeNull();
  });

  it('takes out what a setup that was cut off left behind in a folder that is empty now', async () => {
    const { graph } = world;
    const ids = addMail(graph, 'inbox-id', 3);
    const stop = graph.intercept((request) => (isBaseline(request) ? refused : undefined));
    await failureOf(world.sync().setUpMailbox());
    stop();
    expect(look.mirrored()).toEqual(ids);

    // No notification tells the engine of these.
    graph.removeMessage(ids[0]);
    graph.moveMessage(ids[1], 'deleteditems-id');
    graph.moveMessage(ids[2], 'archive-id');
    await world.sync().setUpMailbox();

    expect(look.mirroredIn('inbox-id')).toEqual([]);
    expect(look.mirrored()).toEqual([ids[2]]);
  });

  it('is not finished when the store cannot say what it holds of the folder, and the next setup repairs it (5.6, step 2)', async () => {
    const { graph, mirror, accountId } = world;
    const ids = addMail(graph, 'inbox-id', 5);
    const stop = graph.intercept((request) => (isBaseline(request) ? refused : undefined));
    await failureOf(world.sync().setUpMailbox());
    stop();
    // The setup that was cut off has stored all five. No notification tells the engine of this.
    graph.removeMessage(ids[4]);
    const broken = new Error('The database is away.');
    const sync = createSync({
      accountId,
      mailbox: world.mailbox('background'),
      accounts: world.accounts,
      syncStates: mirror.syncStates,
      folders: mirror.folders,
      messages: {
        ...mirror.messages,
        listFolder: async () => {
          throw broken;
        },
      },
      deliveries: world.deliveries,
    });

    expect(await failureOf(sync.setUpMailbox())).toBe(broken);
    expect(look.folder('inbox-id').initial_synced_at).toBeNull();

    await world.sync().setUpMailbox();
    expect(look.mirrored()).toEqual(ids.slice(0, 4));
  });

  it('keeps a message that an earlier setup left behind when it is older than the new window (5.2)', async () => {
    const { graph } = world;
    const ids = addMail(graph, 'inbox-id', 60);
    const stop = graph.intercept((request) => (isBaseline(request) ? refused : undefined));
    await failureOf(world.sync().setUpMailbox());
    stop();
    // The setup that was cut off has stored the numbers 11 to 60.
    expect(look.mirrored()).toEqual(ids.slice(10));
    const older = ids.slice(10, 13);
    const left = older.map((id) => look.row(id));

    // Three messages arrive, and no notification tells the engine: the newest 50 start at
    // number 14 now.
    const arrived = addMail(graph, 'inbox-id', 3, 61);
    const before = graph.requests.length;
    const startedAt = Date.now();
    await world.sync().setUpMailbox();

    const inbox = look.folder('inbox-id');
    expect(Date.parse(inbox.synced_from ?? '')).toBe(Date.parse(receivedAt(14)));
    expect(inbox.initial_synced_at).not.toBeNull();
    // The baseline starts at the new window, so it does not list the numbers 11 to 13. The
    // mirror holds them in this folder, so each of them was read again, and no other message.
    const baselines = graph.requests.slice(before).filter(isBaseline);
    expect(baselines.map((request) => request.query.$filter)).toEqual([
      `receivedDateTime ge ${receivedAt(14)}`,
    ]);
    expect(messageFetches(graph, before).sort()).toEqual(older);
    // Outlook still has them in the Inbox, so they stay, beside the newest 50.
    expect(look.mirroredIn('inbox-id')).toEqual([...ids.slice(10), ...arrived]);
    // Each row is the copy that was just read, and but for the time of that copy it is as it was.
    const kept = older.map((id) => look.row(id));
    expect(kept).toEqual(left.map((row) => ({ ...row, fetched_at: expect.any(String) })));
    for (const row of kept) {
      expect(Date.parse(row?.fetched_at ?? '')).toBeGreaterThanOrEqual(startedAt);
    }
  });

  it('reads a message again that the baseline lists and then marks as removed', async () => {
    const { graph } = world;
    const [one, two, three] = addMail(graph, 'inbox-id', 3);
    const link =
      "https://graph.microsoft.com/v1.0/me/mailFolders('inbox-id')/messages/delta?$deltatoken=made-up";
    const entry = (id: string): Record<string, unknown> => ({
      id,
      isRead: false,
      lastModifiedDateTime: '2026-12-20T08:00:01Z',
    });
    graph.intercept((request) =>
      isBaseline(request)
        ? {
            status: 200,
            body: {
              value: [
                entry(one),
                entry(two),
                entry(three),
                { id: two, '@removed': { reason: 'deleted' } },
              ],
              '@odata.deltaLink': link,
            },
          }
        : undefined,
    );

    await world.sync().setUpMailbox();

    expect(messageFetches(graph)).toEqual([two]);
    expect(look.mirrored()).toEqual([one, two, three]);
    expect(look.folder('inbox-id').delta_link).toBe(link);
  });

  it('goes by the last entry when the baseline names a message twice', async () => {
    const { graph } = world;
    const [one, two] = addMail(graph, 'inbox-id', 2);
    const link =
      "https://graph.microsoft.com/v1.0/me/mailFolders('inbox-id')/messages/delta?$deltatoken=made-up";
    // As the mirror holds both of them after the first 50.
    const entry = (id: string): Record<string, unknown> => ({
      id,
      isRead: false,
      lastModifiedDateTime: '2026-12-20T08:00:01Z',
    });
    graph.intercept((request) =>
      isBaseline(request)
        ? {
            status: 200,
            body: {
              value: [entry(one), entry(two), { ...entry(two), isRead: true }],
              '@odata.deltaLink': link,
            },
          }
        : undefined,
    );

    await world.sync().setUpMailbox();

    expect(messageFetches(graph)).toEqual([two]);
    expect(look.folder('inbox-id').delta_link).toBe(link);
  });

  it('fails when a message that it has to read again cannot be fetched', async () => {
    const { graph } = world;
    const ids = addMail(graph, 'inbox-id', 3);
    const held = graph.holdFirst(isBaseline);
    const setup = world.sync().setUpMailbox();
    await held.arrived;
    graph.changeMessage(ids[0], { isRead: true });
    graph.intercept((request) =>
      request.path.startsWith('/v1.0/me/messages/') ? refused : undefined,
    );

    held.release();
    const failure = await failureOf(setup);

    expect(failure).toBeInstanceOf(ProviderError);
    expect(look.folder('inbox-id')).toMatchObject({ delta_link: null, initial_synced_at: null });
    expect(look.state().initial_synced_at).toBeNull();
  });

  it('takes the start of the window from what came back when Graph says there is more', async () => {
    const { graph } = world;
    const [, two, three] = addMail(graph, 'inbox-id', 3);
    // A page that is shorter than was asked for, and not the last. Its oldest message comes
    // first: the window starts at the oldest, wherever it stands.
    const stop = graph.intercept((request) =>
      request.path === '/v1.0/me/mailFolders/inbox-id/messages'
        ? {
            status: 200,
            body: {
              value: [graph.message(two), graph.message(three)],
              '@odata.nextLink':
                'https://graph.microsoft.com/v1.0/me/mailFolders/inbox-id/messages?%24top=50&%24skiptoken=made-up',
            },
          }
        : undefined,
    );

    await world.sync().setUpMailbox();
    stop();

    expect(Date.parse(look.folder('inbox-id').synced_from ?? '')).toBe(Date.parse(receivedAt(2)));
    expect(firstLoads(graph)).toEqual(['inbox-id']);
    expect(look.mirrored()).toEqual([two, three]);
  });

  it('fails when Graph returns no message and says there is more', async () => {
    const { graph } = world;
    addMail(graph, 'inbox-id', 3);
    graph.intercept((request) =>
      request.path === '/v1.0/me/mailFolders/inbox-id/messages'
        ? {
            status: 200,
            body: {
              value: [],
              '@odata.nextLink':
                'https://graph.microsoft.com/v1.0/me/mailFolders/inbox-id/messages?%24top=50&%24skiptoken=made-up',
            },
          }
        : undefined,
    );

    const failure = await failureOf(world.sync().setUpMailbox());

    expect(failure).toBeInstanceOf(Error);
    expect(look.folder('inbox-id')).toMatchObject({ synced_from: null, initial_synced_at: null });
    expect(graph.requests.filter(isBaseline)).toEqual([]);
  });
});

describe('applying an id (5.7)', () => {
  let world: SyncWorld;
  let look: SyncLook;
  /** The Inbox's 60 messages, the oldest first. The mirror holds the newest 50: numbers 11 to 60. */
  let inbox: string[];

  beforeEach(async () => {
    world = await createSyncWorld();
    look = lookInto(world);
    inbox = addMail(world.graph, 'inbox-id', 60);
    await world.sync().setUpMailbox();
    // What mailbox setup requested is not what these tests are about.
    await world.mirror.syncStates.clearCatchUpRequest(
      world.accountId,
      look.state().catch_up_requested_at ?? '',
    );
    expect(look.state().catch_up_requested_at).toBeNull();
  });

  /**
   * A change notification for the message (5.8), in a unit of work of its own unless the test
   * gives one. It ends with the failure of the message, if there is one.
   */
  const apply = async (id: string, sync = world.sync()): Promise<void> => {
    const failures = await sync.handleNotifications(changed(id));
    if (failures.length > 0) {
      expect(failures).toEqual([{ step: 'message', folderId: null, error: failures[0].error }]);
      throw failures[0].error;
    }
  };

  describe('a message in a synced folder', () => {
    it('fetches the message and stores it (T3.4)', async () => {
      const { graph } = world;
      const id = graph.addMessage('inbox-id', {
        subject: 'Just in',
        receivedDateTime: receivedAt(61),
      });
      const before = graph.requests.length;

      await apply(id);

      const sent = graph.requests.slice(before);
      expect(sent).toHaveLength(1);
      expect(sent[0]?.path).toBe(`/v1.0/me/messages/${id}`);
      expect(look.row(id)).toMatchObject({ parent_folder_id: 'inbox-id', subject: 'Just in' });
      expect(look.state().catch_up_requested_at).toBeNull();
    });

    it('brings a mirrored message up to date', async () => {
      const { graph } = world;
      const id = inbox[59];
      graph.changeMessage(id, { subject: 'Changed in Outlook', flag: { flagStatus: 'flagged' } });

      await apply(id);

      expect(look.row(id)).toMatchObject({
        subject: 'Changed in Outlook',
        flag_status: 'flagged',
        last_modified_date_time: graph.message(id).lastModifiedDateTime,
      });
    });

    it.each(['inbox-id', 'archive-id', 'receipts'])(
      'takes the read state from Graph, in the folder %s (T5.3)',
      async (folderId) => {
        const { graph } = world;
        graph.addFolder({ id: 'receipts', displayName: 'Receipts' });
        await world.sync().runFolderRound();
        if (folderId !== 'inbox-id') {
          await markSetUp(world, folderId, '1970-01-01T00:00:00Z');
        }
        const id = graph.addMessage(folderId, { receivedDateTime: receivedAt(70) });
        await apply(id);
        expect(look.row(id)).toMatchObject({ parent_folder_id: folderId, is_read: false });

        graph.changeMessage(id, { isRead: true });
        await apply(id);
        expect(look.row(id)?.is_read).toBe(true);

        graph.changeMessage(id, { isRead: false });
        await apply(id);
        expect(look.row(id)?.is_read).toBe(false);
      },
    );
  });

  describe('a message that is gone, or in a folder that is not synced (T3.4)', () => {
    it('removes the row of a message that Graph no longer has', async () => {
      const { graph } = world;
      const id = inbox[59];
      graph.removeMessage(id);

      await apply(id);

      expect(look.row(id)).toBeUndefined();
      expect(look.mirrored()).toHaveLength(49);
    });

    it('does nothing for a message that is gone and was never mirrored', async () => {
      const mirrored = look.mirrored();

      await apply('an-id-nobody-has');

      expect(look.mirrored()).toEqual(mirrored);
      expect(look.state().catch_up_requested_at).toBeNull();
    });

    it.each([
      ['Deleted Items', 'deleteditems-id'],
      ['Drafts', 'drafts-id'],
      ['Junk Email', 'junkemail-id'],
    ])('removes the row of a message that is now in %s', async (_name, folderId) => {
      const { graph } = world;
      const id = inbox[59];
      graph.moveMessage(id, folderId);

      await apply(id);

      expect(look.row(id)).toBeUndefined();
    });

    it('never stores a message that arrives in a folder that is not synced', async () => {
      const { graph } = world;
      const id = graph.addMessage('sentitems-id', { receivedDateTime: receivedAt(70) });

      await apply(id);

      expect(look.row(id)).toBeUndefined();
      expect(messageFetches(graph)).toContain(id);
    });

    it('keeps the row when the mailbox cannot be reached through Graph', async () => {
      const { graph } = world;
      const id = inbox[59];
      graph.mailboxEnabled = false;

      const failure = await failureOf(apply(id));

      // The mailbox answers 404 then, and that never means that the message is gone (3.4).
      expect(failure).toMatchObject({ code: 'MAILBOX_NOT_AVAILABLE' });
      expect(look.row(id)).toBeDefined();
      expect(look.state().catch_up_requested_at).not.toBeNull();
    });
  });

  describe('the window of a folder (T3.5)', () => {
    it('keeps the row of a mirrored message that moves to another synced folder, however old it is', async () => {
      const { graph } = world;
      // The window of the Archive starts long after the message was received.
      await markSetUp(world, 'archive-id', receivedAt(500));
      const id = inbox[10];
      graph.moveMessage(id, 'archive-id');

      await apply(id);

      expect(look.row(id)).toMatchObject({
        parent_folder_id: 'archive-id',
        received_date_time: receivedAt(11),
      });
    });

    it('keeps the row of a mirrored message that moves into a folder that is not loaded yet', async () => {
      const { graph } = world;
      const id = inbox[59];
      graph.moveMessage(id, 'archive-id');

      await apply(id);

      expect(look.folder('archive-id').synced_from).toBeNull();
      expect(look.row(id)).toMatchObject({ parent_folder_id: 'archive-id' });
    });

    it('does not store a message the mirror never held that is older than the window', async () => {
      const { graph } = world;
      const id = inbox[4];
      graph.changeMessage(id, { isRead: true });
      const before = graph.requests.length;

      await apply(id);

      expect(messageFetches(graph, before)).toEqual([id]);
      expect(look.row(id)).toBeUndefined();
    });

    it('does not store a message the mirror never held when its folder is not loaded yet', async () => {
      const { graph } = world;
      const id = graph.addMessage('archive-id', { receivedDateTime: receivedAt(70) });

      await apply(id);

      expect(look.row(id)).toBeUndefined();
    });

    it('stores a message that was received at the very start of the window, and none from the second before', async () => {
      const { graph } = world;
      const start = Date.parse(receivedAt(11));
      graph.addMessage('inbox-id', { id: 'at-the-start', receivedDateTime: receivedAt(11) });
      graph.addMessage('inbox-id', {
        id: 'just-before',
        receivedDateTime: new Date(start - 1000).toISOString(),
      });

      await apply('at-the-start');
      await apply('just-before');

      expect(look.row('at-the-start')).toBeDefined();
      expect(look.row('just-before')).toBeUndefined();
    });
  });

  describe('a folder the store does not know (T3.6)', () => {
    it('runs a folder round, and the folder is then in the store', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      const id = graph.addMessage('travel', { receivedDateTime: receivedAt(70) });
      const before = graph.requests.length;

      await apply(id);

      expect(folderListings(graph, before)).toBe(1);
      expect(look.folder('travel')).toMatchObject({
        display_name: 'Travel',
        synced: true,
        initial_synced_at: null,
      });
      // The folder is not loaded yet. Its setup will bring the message, and is now asked for.
      expect(look.row(id)).toBeUndefined();
      expect(look.state().catch_up_requested_at).not.toBeNull();
    });

    it('keeps the row of a mirrored message that was moved into the new folder', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      const id = inbox[59];
      graph.moveMessage(id, 'travel');

      await apply(id);

      expect(look.row(id)).toMatchObject({ parent_folder_id: 'travel' });
    });

    it('removes the row of a message that was moved into a new folder that is not synced', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'old-mail', displayName: 'Old', parentFolderId: 'deleteditems-id' });
      const id = inbox[59];
      graph.moveMessage(id, 'old-mail');

      await apply(id);

      expect(look.folder('old-mail').synced).toBe(false);
      expect(look.row(id)).toBeUndefined();
    });

    it('finds two new folders in one unit of work when the second was created after the first round', async () => {
      const { graph } = world;
      const sync = world.sync();
      const before = graph.requests.length;
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      await apply(graph.addMessage('travel'), sync);
      graph.addFolder({ id: 'tax', displayName: 'Tax' });
      await apply(graph.addMessage('tax'), sync);

      expect(look.folder('travel').synced).toBe(true);
      expect(look.folder('tax').synced).toBe(true);
      expect(folderListings(graph, before)).toBe(2);
    });

    it('looks for the same folder only once in one unit of work', async () => {
      const { graph } = world;
      const [one, two, three] = [inbox[59], inbox[58], inbox[57]];
      // Graph names a folder for these that its listing of the folders does not contain.
      for (const id of [one, two, three]) {
        graph.changeMessage(id, { parentFolderId: 'not-in-the-listing' });
      }
      const sync = world.sync();
      const before = graph.requests.length;

      await apply(one, sync);
      await apply(two, sync);

      expect(folderListings(graph, before)).toBe(1);
      // A folder that is still unknown counts as not synced.
      expect(look.row(one)).toBeUndefined();
      expect(look.row(two)).toBeUndefined();

      // The next unit of work looks again.
      await apply(three);
      expect(folderListings(graph, before)).toBe(2);
      expect(look.row(three)).toBeUndefined();
    });

    it('looks for it once when the folder round fails, however many messages are in it', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      const mail = addMail(graph, 'travel', 9);
      graph.intercept((request) =>
        request.path === '/v1.0/me/mailFolders/delta' ? refused : undefined,
      );
      const before = graph.requests.length;

      const failures = await world.sync().handleNotifications(changed(...mail));

      expect(failures).not.toEqual([]);
      expect(folderListings(graph, before)).toBe(1);
      expect(look.state().catch_up_requested_at).not.toBeNull();
    });

    it('looks for it once when two of its messages are applied at the same moment', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      const [one, two] = [inbox[59], inbox[58]];
      graph.moveMessage(one, 'travel');
      graph.moveMessage(two, 'travel');
      const sync = world.sync();
      const before = graph.requests.length;

      expect(await sync.handleNotifications(changed(one, two))).toEqual([]);

      expect(folderListings(graph, before)).toBe(1);
      expect(look.row(one)).toMatchObject({ parent_folder_id: 'travel' });
      expect(look.row(two)).toMatchObject({ parent_folder_id: 'travel' });
    });
  });

  describe('a step that fails (step 7)', () => {
    it('requests a catch-up when the message cannot be fetched after its retries (T3.11)', async () => {
      const { graph } = world;
      const id = inbox[59];
      graph.changeMessage(id, { isRead: true });
      for (let tries = 0; tries < 3; tries += 1) {
        graph.answerNext(503, graphError('ServiceUnavailable'));
      }
      const before = graph.requests.length;
      const started = Date.now();

      let failure: unknown;
      jest.useFakeTimers();
      try {
        failure = await throughTheWaits(failureOf(apply(id)));
      } finally {
        jest.useRealTimers();
      }

      expect(failure).toMatchObject({ code: 'PROVIDER_UNAVAILABLE' });
      expect(messageFetches(graph, before)).toEqual([id, id, id]);
      expect(Date.parse(look.state().catch_up_requested_at ?? '')).toBeGreaterThanOrEqual(started);
      // The row is as it was.
      expect(look.row(id)?.is_read).toBe(false);
    });

    it('requests a catch-up when the folder round it needs fails', async () => {
      const { graph } = world;
      const id = inbox[59];
      graph.changeMessage(id, { parentFolderId: 'not-in-the-listing' });
      graph.intercept((request) =>
        request.path === '/v1.0/me/mailFolders/delta' ? refused : undefined,
      );

      const failure = await failureOf(apply(id));

      expect(failure).toBeInstanceOf(ProviderError);
      expect(look.state().catch_up_requested_at).not.toBeNull();
      expect(look.row(id)).toMatchObject({ parent_folder_id: 'inbox-id' });
    });

    type Stores = Pick<SyncOptions, 'folders' | 'messages'>;
    const broken = new Error('The database is away.');
    const isAway = async (): Promise<never> => {
      throw broken;
    };

    it.each<[string, (graph: FakeGraph, id: string) => void, (stores: Stores) => Partial<Stores>]>([
      [
        'write the message',
        (graph, id) => graph.changeMessage(id, { isRead: true }),
        ({ messages }) => ({ messages: { ...messages, upsert: isAway } }),
      ],
      [
        'delete the row of a message that is gone',
        (graph, id) => graph.removeMessage(id),
        ({ messages }) => ({ messages: { ...messages, remove: isAway } }),
      ],
      [
        'delete the row of a message that is in Deleted Items now',
        (graph, id) => graph.moveMessage(id, 'deleteditems-id'),
        ({ messages }) => ({ messages: { ...messages, remove: isAway } }),
      ],
      [
        'say whether it holds the message',
        // The Archive is not loaded yet, so the engine has to ask (step 5).
        (graph, id) => graph.moveMessage(id, 'archive-id'),
        ({ messages }) => ({ messages: { ...messages, holds: isAway } }),
      ],
      [
        'read the folder of the message',
        (graph, id) => graph.changeMessage(id, { isRead: true }),
        ({ folders }) => ({ folders: { ...folders, get: isAway } }),
      ],
      [
        'read the folder that a folder round has just brought',
        (graph, id) => {
          // The Inbox is loaded, and no other folder is synced: the round asks for no catch-up.
          graph.removeFolder('archive-id');
          graph.addFolder({
            id: 'brand-new',
            displayName: 'Brand new',
            parentFolderId: 'deleteditems-id',
          });
          graph.moveMessage(id, 'brand-new');
        },
        ({ folders }) => ({
          folders: {
            ...folders,
            // A folder that the store does not hold is no failure: it leads to the round.
            get: async (account, folderId) =>
              (await folders.get(account, folderId)) === null ? null : isAway(),
          },
        }),
      ],
    ])('keeps the row as it was and requests a catch-up when the store cannot %s', async (_what, change, breakIt) => {
      const { graph, mirror, accountId } = world;
      const id = inbox[59];
      const row = look.row(id);
      change(graph, id);
      const sync = createSync({
        accountId,
        mailbox: world.mailbox('background'),
        accounts: world.accounts,
        syncStates: mirror.syncStates,
        folders: mirror.folders,
        messages: mirror.messages,
        deliveries: world.deliveries,
        ...breakIt(mirror),
      });

      expect(await failureOf(apply(id, sync))).toBe(broken);
      expect(look.row(id)).toEqual(row);
      expect(look.state().catch_up_requested_at).not.toBeNull();
    });

    it('fails, and marks the account, when Microsoft no longer honours the grant', async () => {
      const { graph, accounts, accountId } = world;
      const id = inbox[59];
      graph.refusesEveryToken = true;

      const failure = await failureOf(apply(id));

      expect(failure).toMatchObject({ code: 'REAUTH_REQUIRED' });
      expect((await accounts.getTokens(accountId))?.status).toBe('reauth_required');
      expect(look.row(id)).toBeDefined();
      expect(look.state().catch_up_requested_at).not.toBeNull();
    });
  });

  describe('two copies of one message (T3.17)', () => {
    it('keeps the copy that was requested later when the older one is written last', async () => {
      const { graph } = world;
      const id = inbox[59];
      const old = graph.message(id);
      // The first fetch is on its way and gets no answer yet.
      const release = graph.holdNext();
      const arrived = graph.nextRequest();
      const first = apply(id);
      await arrived;
      await pause(5);
      // The message changes, and a second fetch brings the new copy.
      graph.changeMessage(id, { isRead: true, subject: 'The newer copy' });
      await apply(id);
      expect(look.row(id)).toMatchObject({ is_read: true, subject: 'The newer copy' });

      // Now the first fetch gets its answer: the message as it was before.
      graph.answerNext(200, old);
      release();
      await first;

      expect(look.row(id)).toMatchObject({ is_read: true, subject: 'The newer copy' });
    });

    it('does not delete a newer copy on an older answer that says the message is gone', async () => {
      const { graph } = world;
      const id = inbox[59];
      const release = graph.holdNext();
      const arrived = graph.nextRequest();
      const first = apply(id);
      await arrived;
      await pause(5);
      graph.changeMessage(id, { isRead: true });
      await apply(id);

      graph.answerNext(404, graphError('ErrorItemNotFound'));
      release();
      await first;

      expect(look.row(id)).toMatchObject({ is_read: true });
    });

    it('does not delete a newer copy on an older answer that names a folder that is not synced', async () => {
      const { graph } = world;
      const id = inbox[59];
      const elsewhere = { ...graph.message(id), parentFolderId: 'deleteditems-id' };
      const release = graph.holdNext();
      const arrived = graph.nextRequest();
      const first = apply(id);
      await arrived;
      await pause(5);
      graph.changeMessage(id, { isRead: true });
      await apply(id);

      graph.answerNext(200, elsewhere);
      release();
      await first;

      expect(look.row(id)).toMatchObject({ parent_folder_id: 'inbox-id', is_read: true });
    });
  });
});

describe('two accounts (C-4)', () => {
  it('keeps their mail apart, also where a folder or a message has the same id in both', async () => {
    const one = await createSyncWorld();
    const two = await createSyncWorld(one.mirror);
    const inOne = lookInto(one);
    const inTwo = lookInto(two);
    const ids = addMail(one.graph, 'inbox-id', 3);
    expect(addMail(two.graph, 'inbox-id', 5).slice(0, 3)).toEqual(ids);
    one.graph.changeMessage(ids[0], { subject: 'Of the first account' });
    two.graph.changeMessage(ids[0], { subject: 'Of the second account' });

    await one.sync().setUpMailbox();
    await two.sync().setUpMailbox();

    expect(inOne.mirrored()).toHaveLength(3);
    expect(inTwo.mirrored()).toHaveLength(5);
    expect(inOne.row(ids[0])?.subject).toBe('Of the first account');
    expect(inTwo.row(ids[0])?.subject).toBe('Of the second account');
    expect(inOne.folder('inbox-id').delta_link).toBe(one.graph.lastLink('delta', 'inbox-id'));
    expect(inTwo.folder('inbox-id').delta_link).toBe(two.graph.lastLink('delta', 'inbox-id'));

    // A message is deleted in the first mailbox, and another is changed there.
    one.graph.removeMessage(ids[0]);
    one.graph.changeMessage(ids[1], { isRead: true });
    expect(await one.sync().handleNotifications(changed(ids[0], ids[1]))).toEqual([]);

    expect(inOne.row(ids[0])).toBeUndefined();
    expect(inOne.row(ids[1])?.is_read).toBe(true);
    expect(inTwo.row(ids[0])?.subject).toBe('Of the second account');
    expect(inTwo.row(ids[1])?.is_read).toBe(false);

    // The first account's Inbox stops being a folder to sync.
    one.graph.changeFolder('inbox-id', { isHidden: true });
    await one.sync().runFolderRound();

    expect(inOne.mirrored()).toEqual([]);
    expect(inOne.folder('inbox-id').synced).toBe(false);
    expect(inTwo.mirrored()).toHaveLength(5);
    expect(inTwo.folder('inbox-id')).toMatchObject({ synced: true, is_hidden: false });
    expect(inTwo.folder('inbox-id').initial_synced_at).not.toBeNull();
  });
});
