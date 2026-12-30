import { createInMemoryMirror } from '../../src/db/mirror.memory';
import {
  describeMirrorStores,
  newAccountId,
  storeTestFolder,
  storeTestMessage,
  storeTestTime,
} from '../helpers/mirror-store-suite';

describeMirrorStores('in memory', () => {
  const mirror = createInMemoryMirror();
  return {
    syncStates: mirror.syncStates,
    folders: mirror.folders,
    messages: mirror.messages,
    newAccount: async () => newAccountId(),
  };
});

describe('the in-memory mirror', () => {
  const ISO_UTC = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/;
  const LINK = 'https://graph.microsoft.com/v1.0/me/mailFolders/delta?$deltatoken=first';

  /** A mirror that holds one account with an Inbox. */
  const mirrorWithInbox = async (): Promise<{
    mirror: ReturnType<typeof createInMemoryMirror>;
    accountId: string;
  }> => {
    const mirror = createInMemoryMirror();
    const accountId = newAccountId();
    await mirror.syncStates.create(accountId);
    await mirror.folders.storeTree(accountId, {
      oldLink: null,
      newLink: LINK,
      rootFolderId: 'root',
      folders: [storeTestFolder('inbox', { displayName: 'Inbox', wellKnownName: 'inbox' })],
    });
    return { mirror, accountId };
  };

  test('keeps a sync state with the ten columns of CONTRACT.md 6.6', async () => {
    const mirror = createInMemoryMirror();
    const accountId = newAccountId();

    await mirror.syncStates.create(accountId);
    await mirror.syncStates.completeMailboxSetup(accountId, storeTestTime(1_000));
    await mirror.syncStates.claimCatchUp(accountId, storeTestTime(2_000));

    expect(mirror.syncStates.rows()).toEqual([
      {
        account_id: accountId,
        root_folder_id: null,
        folders_delta_link: null,
        initial_synced_at: storeTestTime(1_000),
        catch_up_requested_at: storeTestTime(1_000),
        catch_up_started_at: storeTestTime(2_000),
        subscription_id: null,
        subscription_expires_at: null,
        client_state_hash: null,
        updated_at: expect.stringMatching(ISO_UTC),
      },
    ]);
  });

  test('keeps a subscription in its three columns, and clears all three', async () => {
    const mirror = createInMemoryMirror();
    const accountId = newAccountId();
    await mirror.syncStates.create(accountId);
    const before = Date.now();

    await mirror.syncStates.storeSubscription(accountId, {
      subscriptionId: 'subscription-1',
      expiresAt: storeTestTime(60_000),
      clientStateHash: 'ab'.repeat(32),
      replaces: [],
      now: storeTestTime(1_000),
    });

    const [stored] = mirror.syncStates.rows();
    expect(stored).toMatchObject({
      subscription_id: 'subscription-1',
      subscription_expires_at: storeTestTime(60_000),
      client_state_hash: 'ab'.repeat(32),
      catch_up_requested_at: null,
    });
    expect(Date.parse(stored.updated_at)).toBeGreaterThanOrEqual(before);

    await mirror.syncStates.clearSubscription(accountId, 'subscription-1');

    expect(mirror.syncStates.rows()[0]).toMatchObject({
      subscription_id: null,
      subscription_expires_at: null,
      client_state_hash: null,
    });
  });

  test('a subscription that was refused leaves the row as it was', async () => {
    const mirror = createInMemoryMirror();
    const accountId = newAccountId();
    await mirror.syncStates.create(accountId);
    await mirror.syncStates.completeMailboxSetup(accountId, storeTestTime(0));
    await mirror.syncStates.storeSubscription(accountId, {
      subscriptionId: 'subscription-1',
      expiresAt: storeTestTime(60_000),
      clientStateHash: 'ab'.repeat(32),
      replaces: [],
      now: storeTestTime(1_000),
    });
    const [before] = mirror.syncStates.rows();

    await mirror.syncStates.storeSubscription(accountId, {
      subscriptionId: 'subscription-2',
      expiresAt: storeTestTime(90_000),
      clientStateHash: 'cd'.repeat(32),
      replaces: [],
      now: storeTestTime(2_000),
    });

    expect(mirror.syncStates.rows()).toEqual([before]);
  });

  test('keeps a folder with the twelve columns of CONTRACT.md 6.4', async () => {
    const { mirror, accountId } = await mirrorWithInbox();

    await mirror.folders.beginSetup(accountId, 'inbox', { syncedFrom: '2026-12-01T00:00:00Z' });
    await mirror.folders.completeSetup(accountId, 'inbox', {
      syncedFrom: '2026-12-01T00:00:00Z',
      deltaLink: 'delta-link-1',
      now: storeTestTime(2_000),
    });
    await mirror.folders.storeDeltaLink(accountId, 'inbox', {
      previousLink: 'delta-link-1',
      deltaLink: 'delta-link-2',
      now: storeTestTime(3_000),
    });

    expect(mirror.folders.rows()).toEqual([
      {
        id: 'inbox',
        account_id: accountId,
        parent_folder_id: 'root',
        display_name: 'Inbox',
        is_hidden: false,
        well_known_name: 'inbox',
        synced: true,
        synced_from: '2026-12-01T00:00:00Z',
        delta_link: 'delta-link-2',
        initial_synced_at: storeTestTime(2_000),
        last_delta_at: storeTestTime(3_000),
        updated_at: expect.stringMatching(ISO_UTC),
      },
    ]);
  });

  test('a stored tree gives its rows the time of the write', async () => {
    const before = Date.now();
    const { mirror } = await mirrorWithInbox();
    const after = Date.now();

    const [state] = mirror.syncStates.rows();
    const [inbox] = mirror.folders.rows();
    expect(state).toMatchObject({ root_folder_id: 'root', folders_delta_link: LINK });
    expect(state.updated_at).toMatch(ISO_UTC);
    expect(Date.parse(state.updated_at)).toBeGreaterThanOrEqual(before);
    expect(Date.parse(state.updated_at)).toBeLessThanOrEqual(after);
    expect(inbox.updated_at).toBe(state.updated_at);
  });

  test('keeps a message with the 26 columns of CONTRACT.md 6.1', async () => {
    const { mirror, accountId } = await mirrorWithInbox();

    await mirror.messages.upsert(accountId, [
      storeTestMessage('message-1', {
        // Two people, so that the row shows which of the two columns holds which.
        from: { name: 'Sam Rivera', address: 'sam@example.com' },
        sender: { name: 'An Assistant', address: 'assistant@example.com' },
        ccRecipients: [{ name: null, address: 'copy@example.com' }],
        bccRecipients: [{ name: 'Hidden', address: 'hidden@example.com' }],
        replyTo: [{ name: 'Replies', address: 'replies@example.com' }],
        // One of the two is true, so that the row shows which of the two columns holds which.
        isRead: false,
        hasAttachments: true,
        importance: 'high',
        inferenceClassification: 'other',
        flagStatus: 'flagged',
        categories: ['Red category', 'Travel'],
        fetchedAt: storeTestTime(4_000),
      }),
    ]);

    expect(mirror.messages.rows()).toEqual([
      {
        id: 'message-1',
        account_id: accountId,
        conversation_id: 'conversation-of-message-1',
        internet_message_id: '<message-1@example.com>',
        parent_folder_id: 'inbox',
        subject: 'Subject of message-1',
        body_preview: 'Hello',
        body_content_type: 'html',
        body_content: '<p>Hello</p>',
        from_recipient: { name: 'Sam Rivera', address: 'sam@example.com' },
        sender: { name: 'An Assistant', address: 'assistant@example.com' },
        to_recipients: [{ name: 'Some One', address: 'someone@example.com' }],
        cc_recipients: [{ name: null, address: 'copy@example.com' }],
        bcc_recipients: [{ name: 'Hidden', address: 'hidden@example.com' }],
        reply_to: [{ name: 'Replies', address: 'replies@example.com' }],
        received_date_time: '2026-12-20T08:00:00Z',
        sent_date_time: '2026-12-20T07:59:58Z',
        last_modified_date_time: '2026-12-20T08:00:01Z',
        is_read: false,
        has_attachments: true,
        importance: 'high',
        inference_classification: 'other',
        flag_status: 'flagged',
        categories: ['Red category', 'Travel'],
        web_link: 'https://outlook.live.com/owa/?ItemID=message-1',
        fetched_at: storeTestTime(4_000),
      },
    ]);
  });

  test('keeps what a message does not have as null', async () => {
    const { mirror, accountId } = await mirrorWithInbox();

    await mirror.messages.upsert(accountId, [
      storeTestMessage('bare', {
        conversationId: null,
        internetMessageId: null,
        subject: null,
        body: { contentType: 'text', content: '' },
        from: null,
        sender: null,
        toRecipients: [],
        sentDateTime: null,
        inferenceClassification: null,
        webLink: null,
      }),
    ]);

    expect(mirror.messages.rows()[0]).toMatchObject({
      conversation_id: null,
      internet_message_id: null,
      subject: null,
      body_content_type: 'text',
      body_content: '',
      from_recipient: null,
      sender: null,
      to_recipients: [],
      sent_date_time: null,
      inference_classification: null,
      web_link: null,
    });
  });

  test('hands out copies: a change to one does not reach the mirror', async () => {
    const { mirror, accountId } = await mirrorWithInbox();
    await mirror.messages.upsert(accountId, [storeTestMessage('message-1')]);

    mirror.syncStates.rows()[0].folders_delta_link = 'changed outside the store';
    mirror.folders.rows()[0].display_name = 'changed outside the store';
    mirror.messages.rows()[0].to_recipients[0].address = 'changed outside the store';
    mirror.messages.rows()[0].categories.push('changed outside the store');
    const listed = await mirror.folders.list(accountId);
    listed[0].displayName = 'changed outside the store';

    expect(mirror.syncStates.rows()[0].folders_delta_link).toBe(LINK);
    expect(mirror.folders.rows()[0].display_name).toBe('Inbox');
    expect(mirror.messages.rows()[0].to_recipients).toEqual([
      { name: 'Some One', address: 'someone@example.com' },
    ]);
    expect(mirror.messages.rows()[0].categories).toEqual([]);
    expect((await mirror.folders.get(accountId, 'inbox'))?.displayName).toBe('Inbox');
  });
});
