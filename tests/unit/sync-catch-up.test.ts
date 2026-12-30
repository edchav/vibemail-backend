import type { FolderStore } from '../../src/db/folders';
import { createSync } from '../../src/sync';
import type { CatchUpResult, SyncFailure } from '../../src/sync';
import { ProviderError } from '../../src/types/provider';
import { graphError } from '../helpers/fake-graph';
import type { GraphRequest } from '../helpers/fake-graph';
import {
  addMail,
  changed,
  createSyncWorld,
  failureOf,
  firstLoads,
  lookInto,
  messageFetches,
  pause,
  receivedAt,
  throughTheWaits,
} from '../helpers/sync-world';
import type { SyncLook, SyncWorld } from '../helpers/sync-world';

// The catch-up (CONTRACT.md 5.10): the one routine that sets up the folders that are not loaded
// yet and brings the others up to date through their delta links. Microsoft is faked at the HTTP
// boundary (2.2) and the stores are in memory. No test here uses a network or a database.
//
// The subscription step of a catch-up (5.10, step 2) and the look for deliveries of the webhook
// that were cut off are tested with the subscription, in sync-subscription.test.ts.

const EPOCH = Date.parse('1970-01-01T00:00:00Z');
const FOLDER_TREE = '/v1.0/me/mailFolders/delta';
const SUBSCRIPTIONS = '/v1.0/subscriptions';

const refused = { status: 403, body: graphError('ErrorAccessDenied') };

/** A request for the changes to the messages of a folder. */
const isMessageChanges = (request: GraphRequest): boolean =>
  request.path.endsWith('/messages/delta');

/** The first request of a baseline (5.6, step 2). */
const isBaseline = (request: GraphRequest): boolean =>
  isMessageChanges(request) && request.query.$filter !== undefined;

/** The first request of a delta round: a stored delta link. */
const isDeltaRound = (request: GraphRequest): boolean =>
  isMessageChanges(request) && request.query.$deltatoken !== undefined;

const isMessageFetch = (request: GraphRequest): boolean =>
  request.path.startsWith('/v1.0/me/messages/');

/** The folder whose messages a request asks about, in either spelling of the path. */
const folderIn = (request: GraphRequest): string | null => {
  const found = /\/mailFolders(?:\/([^/]+)|\('([^']+)'\))\/messages/.exec(
    decodeURIComponent(request.path),
  );
  return found === null ? null : (found[1] ?? found[2] ?? null);
};

/** What makes a catch-up due: a step that failed, or a folder round that found work. */
const requestCatchUp = (world: SyncWorld): Promise<void> =>
  world.mirror.syncStates.requestCatchUp(world.accountId, new Date().toISOString());

/** The first sign-in, and the catch-up that follows it. */
async function signInAndCatchUp(world: SyncWorld): Promise<void> {
  await world.sync().setUpMailbox();
  expect(await world.sync().runCatchUp()).toEqual({ status: 'completed' });
}

/** Makes the claim that a catch-up holds as old as if it had been made this many minutes ago. */
async function ageTheClaim(world: SyncWorld, minutes: number): Promise<void> {
  const { mirror, accountId } = world;
  const claimed = lookInto(world).state().catch_up_started_at;
  if (claimed === null) {
    throw new Error('No catch-up holds a claim.');
  }
  await mirror.syncStates.releaseCatchUp(accountId, claimed);
  const earlier = new Date(Date.now() - minutes * 60_000).toISOString();
  if (!(await mirror.syncStates.claimCatchUp(accountId, earlier))) {
    throw new Error('The claim could not be made older.');
  }
}

function failuresOf(result: CatchUpResult): SyncFailure[] {
  if (result.status !== 'incomplete') {
    throw new Error(`Expected a catch-up that is incomplete, and it is ${result.status}.`);
  }
  return result.failures;
}

let world: SyncWorld;
let look: SyncLook;

beforeEach(async () => {
  world = await createSyncWorld();
  look = lookInto(world);
});

describe('whether a catch-up runs (5.10)', () => {
  it('does not run for an account that has no sync state', async () => {
    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'not-run', reason: 'not-set-up' });
    expect(world.graph.requests).toEqual([]);
  });

  it('does not run for an account that the store of accounts does not have', async () => {
    const { graph, mirror } = world;
    const stranger = 'no-such-account';
    // A sync state without its account, loaded and with a catch-up requested.
    await mirror.syncStates.create(stranger);
    await mirror.syncStates.completeMailboxSetup(stranger, new Date().toISOString());
    const sync = createSync({
      accountId: stranger,
      mailbox: world.mailbox('background'),
      accounts: world.accounts,
      syncStates: mirror.syncStates,
      folders: mirror.folders,
      messages: mirror.messages,
      deliveries: world.deliveries,
    });

    const result = await sync.runCatchUp();

    expect(result).toEqual({ status: 'not-run', reason: 'not-set-up' });
    expect(graph.requests).toEqual([]);
    expect(mirror.folders.rows()).toEqual([]);
  });

  it('does not run before mailbox setup is complete', async () => {
    const { graph } = world;
    addMail(graph, 'inbox-id', 3);
    // A first sign-in that got as far as the first messages of the Inbox.
    graph.intercept((request) => (isBaseline(request) ? refused : undefined));
    await failureOf(world.sync().setUpMailbox());
    await requestCatchUp(world);
    const requested = look.state().catch_up_requested_at;
    const before = graph.requests.length;

    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'not-run', reason: 'not-set-up' });
    expect(graph.requests).toHaveLength(before);
    expect(look.state()).toMatchObject({
      catch_up_requested_at: requested,
      catch_up_started_at: null,
    });
  });

  it('does not run for an account that needs a new sign-in', async () => {
    const { graph, accounts, accountId } = world;
    await world.sync().setUpMailbox();
    const stored = await accounts.getTokens(accountId);
    if (stored === null) {
      throw new Error('The account is not in the store.');
    }
    await accounts.markReauthRequired(accountId, stored.updatedAt);
    const requested = look.state().catch_up_requested_at;
    const before = graph.requests.length;

    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'not-run', reason: 'reauth-required' });
    expect(graph.requests).toHaveLength(before);
    expect(requested).not.toBeNull();
    expect(look.state()).toMatchObject({
      catch_up_requested_at: requested,
      catch_up_started_at: null,
    });
  });

  it('does not run when none is requested', async () => {
    const { graph } = world;
    await signInAndCatchUp(world);
    const before = graph.requests.length;

    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'not-run', reason: 'not-requested' });
    expect(graph.requests).toHaveLength(before);
    expect(look.state().catch_up_started_at).toBeNull();
  });

  it('does not run while the claim of another catch-up is less than five minutes old', async () => {
    const { graph, mirror, accountId } = world;
    await world.sync().setUpMailbox();
    const fourMinutesAgo = new Date(Date.now() - 4 * 60_000).toISOString();
    expect(await mirror.syncStates.claimCatchUp(accountId, fourMinutesAgo)).toBe(true);
    const before = graph.requests.length;

    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'not-run', reason: 'already-running' });
    expect(graph.requests).toHaveLength(before);
    expect(look.state().catch_up_started_at).toBe(fourMinutesAgo);
    expect(look.state().catch_up_requested_at).not.toBeNull();
  });

  it('takes over a claim that is more than five minutes old', async () => {
    const { mirror, accountId } = world;
    await world.sync().setUpMailbox();
    const sixMinutesAgo = new Date(Date.now() - 6 * 60_000).toISOString();
    expect(await mirror.syncStates.claimCatchUp(accountId, sixMinutesAgo)).toBe(true);

    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'completed' });
    expect(look.state()).toMatchObject({ catch_up_requested_at: null, catch_up_started_at: null });
  });
});

describe('the catch-up after the first sign-in (5.3, 5.10)', () => {
  it('sets up every other synced folder, each with a window and a link of its own (T2.3)', async () => {
    const { graph } = world;
    addMail(graph, 'inbox-id', 60);
    const archived = addMail(graph, 'archive-id', 3);
    graph.addFolder({ id: 'receipts', displayName: 'Receipts' });
    const receipts = addMail(graph, 'receipts', 55);
    graph.addFolder({ id: 'receipts-2026', displayName: '2026', parentFolderId: 'receipts' });
    // Mail in folders that are not synced.
    addMail(graph, 'sentitems-id', 3);
    addMail(graph, 'deleteditems-id', 2);
    graph.addFolder({ id: 'put-away', displayName: 'Put away', isHidden: true });
    addMail(graph, 'put-away', 2);
    await world.sync().setUpMailbox();
    const inbox = look.folder('inbox-id');
    const before = graph.requests.length;

    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'completed' });
    const windows: Array<[string, number]> = [
      ['archive-id', EPOCH],
      ['receipts', Date.parse(receivedAt(6))],
      ['receipts-2026', EPOCH],
    ];
    for (const [id, start] of windows) {
      const folder = look.folder(id);
      expect(Date.parse(folder.synced_from ?? '')).toBe(start);
      expect(folder.delta_link).toBe(graph.lastLink('delta', id));
      expect(folder.initial_synced_at).not.toBeNull();
    }
    expect(new Set(windows.map(([id]) => look.folder(id).delta_link)).size).toBe(3);
    expect(look.mirroredIn('archive-id')).toEqual(archived);
    expect(look.mirroredIn('receipts')).toEqual(receipts.slice(5));
    expect(look.mirroredIn('receipts-2026')).toEqual([]);
    expect(look.mirrored()).toHaveLength(50 + 3 + 50);
    // The sign-in has set up the Inbox, and it is not loaded a second time.
    expect(firstLoads(graph, before)).toEqual(['archive-id', 'receipts', 'receipts-2026']);
    expect(look.folder('inbox-id')).toMatchObject({
      synced_from: inbox.synced_from,
      initial_synced_at: inbox.initial_synced_at,
    });
    // No request was made for the messages of a folder that is not synced.
    const asked = new Set(graph.requests.map(folderIn).filter((id) => id !== null));
    expect([...asked].sort()).toEqual(['archive-id', 'inbox-id', 'receipts', 'receipts-2026']);
  });

  it('does the Inbox first', async () => {
    const { graph } = world;
    // The Inbox goes by its well-known name (5.1). What it is called depends on the language (4.7).
    graph.changeFolder('inbox-id', { displayName: 'Bandeja de entrada' });
    graph.changeFolder('archive-id', { displayName: 'Inbox' });
    addMail(graph, 'inbox-id', 3);
    addMail(graph, 'archive-id', 3);
    await world.sync().setUpMailbox();
    const before = graph.requests.length;

    await world.sync().runCatchUp();

    const order = graph.requests
      .slice(before)
      .map(folderIn)
      .filter((id) => id !== null);
    expect(order).toEqual(['inbox-id', 'archive-id', 'archive-id']);
  });

  it('starts with the subscription, and then runs a folder round', async () => {
    const { graph } = world;
    await world.sync().setUpMailbox();
    const link = look.state().folders_delta_link;
    const subscription = look.state().subscription_id;
    const before = graph.requests.length;

    await world.sync().runCatchUp();

    const [first, second] = graph.requests.slice(before);
    expect(`${first?.method} ${first?.path}`).toBe(`PATCH ${SUBSCRIPTIONS}/${subscription}`);
    expect(second?.url).toBe(link);
  });

  it('holds its claim from before its first request to Graph', async () => {
    const { graph } = world;
    await world.sync().setUpMailbox();
    // The first request of all: since step 2 that is the renewal of the subscription.
    const held = graph.holdFirst(() => true);
    const startedAt = Date.now();

    const run = world.sync().runCatchUp();
    await held.arrived;

    const claim = Date.parse(look.state().catch_up_started_at ?? '');
    expect(claim).toBeGreaterThanOrEqual(startedAt);
    expect(claim).toBeLessThanOrEqual(Date.now());
    held.release();
    expect(await run).toEqual({ status: 'completed' });
  });

  it('ends with nothing requested and its claim released', async () => {
    addMail(world.graph, 'inbox-id', 3);
    await world.sync().setUpMailbox();
    expect(look.state().catch_up_requested_at).not.toBeNull();

    await world.sync().runCatchUp();

    expect(look.state()).toMatchObject({ catch_up_requested_at: null, catch_up_started_at: null });
  });

  it('sets up only the folders that are left after a catch-up that was cut off (T2.6)', async () => {
    const { graph, mirror, accountId, accounts } = world;
    addMail(graph, 'inbox-id', 3);
    addMail(graph, 'archive-id', 3);
    graph.addFolder({ id: 'receipts', displayName: 'Receipts' });
    addMail(graph, 'receipts', 3);
    graph.addFolder({ id: 'travel', displayName: 'Travel' });
    addMail(graph, 'travel', 3);
    await world.sync().setUpMailbox();
    // The function that runs the first catch-up dies while it loads the third folder: the work
    // just stops, and nothing is tidied up.
    const mailbox = world.mailbox('background');
    let reached = (): void => undefined;
    const stuck = new Promise<void>((resolve) => {
      reached = resolve;
    });
    const cutOff = createSync({
      accountId,
      accounts,
      syncStates: mirror.syncStates,
      folders: mirror.folders,
      messages: mirror.messages,
      mailbox: {
        ...mailbox,
        listMessages: (request) => {
          if (request.folderId !== 'receipts') {
            return mailbox.listMessages(request);
          }
          reached();
          return new Promise<never>(() => undefined);
        },
      },
      deliveries: world.deliveries,
    });
    void cutOff.runCatchUp();
    await stuck;

    // The folders that were set up keep their state.
    const archive = look.folder('archive-id');
    expect(archive.initial_synced_at).not.toBeNull();
    expect(look.folder('receipts').initial_synced_at).toBeNull();
    expect(look.folder('travel').initial_synced_at).toBeNull();
    // The claim of the catch-up that died is still there.
    expect(await world.sync().runCatchUp()).toEqual({
      status: 'not-run',
      reason: 'already-running',
    });

    // Six minutes later it counts no longer.
    await ageTheClaim(world, 6);
    const before = graph.requests.length;
    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'completed' });
    expect(firstLoads(graph, before)).toEqual(['receipts', 'travel']);
    expect(look.folder('archive-id')).toMatchObject({
      synced_from: archive.synced_from,
      initial_synced_at: archive.initial_synced_at,
    });
    for (const id of ['receipts', 'travel']) {
      expect(look.folder(id).initial_synced_at).not.toBeNull();
      expect(look.folder(id).delta_link).toBe(graph.lastLink('delta', id));
      expect(look.mirroredIn(id)).toHaveLength(3);
    }
    expect(look.mirrored()).toHaveLength(12);
    expect(look.state()).toMatchObject({ catch_up_requested_at: null, catch_up_started_at: null });
  });
});

describe('once the mailbox is loaded', () => {
  /** The ids of each folder's messages, the oldest first. The mirror holds the Inbox's 11 to 60. */
  let inbox: string[];
  let archived: string[];
  let receipts: string[];
  const SYNCED = ['inbox-id', 'archive-id', 'receipts'];

  beforeEach(async () => {
    const { graph } = world;
    inbox = addMail(graph, 'inbox-id', 60);
    archived = addMail(graph, 'archive-id', 3);
    graph.addFolder({ id: 'receipts', displayName: 'Receipts' });
    receipts = addMail(graph, 'receipts', 5);
    await signInAndCatchUp(world);
  });

  describe('a delta round (5.10)', () => {
    it("asks for each synced folder's stored link as it is, and stores the new one", async () => {
      const { graph } = world;
      const tree = look.state().folders_delta_link;
      const links = SYNCED.map((id) => look.folder(id).delta_link);
      const setUpAt = SYNCED.map((id) => look.folder(id).initial_synced_at);
      const renewal = `https://graph.microsoft.com${SUBSCRIPTIONS}/${look.state().subscription_id}`;
      await requestCatchUp(world);
      const before = graph.requests.length;
      const startedAt = Date.now();

      const result = await world.sync().runCatchUp();

      expect(result).toEqual({ status: 'completed' });
      // Nothing has changed in Outlook, so the renewal of the subscription and these four
      // requests are all there is.
      expect(graph.requests.slice(before).map((request) => request.url)).toEqual([
        renewal,
        tree,
        ...links,
      ]);
      for (const [at, id] of SYNCED.entries()) {
        const folder = look.folder(id);
        expect(folder.delta_link).toBe(graph.lastLink('delta', id));
        expect(folder.delta_link).not.toBe(links[at]);
        expect(Date.parse(folder.last_delta_at ?? '')).toBeGreaterThanOrEqual(startedAt);
        expect(Date.parse(folder.last_delta_at ?? '')).toBeLessThanOrEqual(Date.now());
        expect(folder.initial_synced_at).toBe(setUpAt[at]);
      }
    });

    it('applies every entry, those marked as removed too', async () => {
      const { graph } = world;
      const [changed, deleted, moved, binned] = [inbox[59], inbox[58], inbox[57], inbox[56]];
      graph.changeMessage(changed, { isRead: true });
      graph.removeMessage(deleted);
      graph.moveMessage(moved, 'receipts');
      graph.moveMessage(binned, 'deleteditems-id');
      graph.addMessage('inbox-id', { id: 'just-in', receivedDateTime: receivedAt(61) });
      graph.addMessage('archive-id', { id: 'filed', receivedDateTime: receivedAt(2) });
      await requestCatchUp(world);
      const before = graph.requests.length;

      const result = await world.sync().runCatchUp();

      expect(result).toEqual({ status: 'completed' });
      expect(look.row(changed)).toMatchObject({ parent_folder_id: 'inbox-id', is_read: true });
      expect(look.row(deleted)).toBeUndefined();
      expect(look.row(moved)).toMatchObject({ parent_folder_id: 'receipts' });
      expect(look.row(binned)).toBeUndefined();
      expect(look.row('just-in')).toMatchObject({ parent_folder_id: 'inbox-id' });
      expect(look.row('filed')).toMatchObject({ parent_folder_id: 'archive-id' });
      // Each was read as it is now, wherever it is now.
      expect(new Set(messageFetches(graph, before))).toEqual(
        new Set([changed, deleted, moved, binned, 'just-in', 'filed']),
      );
      expect(look.mirrored()).toHaveLength(58 - 2 + 2);
    });

    it('fetches a message once when the listing names it twice', async () => {
      const { graph } = world;
      const id = inbox[59];
      graph.changeMessage(id, { isRead: true });
      graph.changeMessage(id, { flag: { flagStatus: 'flagged' } });
      await requestCatchUp(world);
      const before = graph.requests.length;

      await world.sync().runCatchUp();

      expect(messageFetches(graph, before)).toEqual([id]);
      expect(look.row(id)).toMatchObject({ is_read: true, flag_status: 'flagged' });
    });

    it('reads every page of the changes', async () => {
      const { graph } = world;
      const changed = inbox.slice(50);
      for (const id of changed) {
        graph.changeMessage(id, { isRead: true });
      }
      graph.maxPageSize = 3;
      await requestCatchUp(world);
      const before = graph.requests.length;
      const linksBefore = graph.links.length;

      const result = await world.sync().runCatchUp();

      expect(result).toEqual({ status: 'completed' });
      const pages = graph.links
        .slice(linksBefore)
        .filter((link) => link.kind === 'next' && link.of === 'inbox-id');
      expect(pages).toHaveLength(3);
      const sent = graph.requests.slice(before).map((request) => request.url);
      for (const page of pages) {
        expect(sent).toContain(page.link);
      }
      for (const id of changed) {
        expect(look.row(id)?.is_read).toBe(true);
      }
      expect(look.folder('inbox-id').delta_link).toBe(graph.lastLink('delta', 'inbox-id'));
    });

    it.each([
      ['the folders', (request: GraphRequest) => request.path === FOLDER_TREE],
      ['the baseline of a new folder', isBaseline],
      [
        'the changes to a folder',
        (request: GraphRequest) => isDeltaRound(request) && folderIn(request) === 'receipts',
      ],
    ])('reads on after a page without an entry in the listing of %s', async (_what, isListing) => {
      const { graph } = world;
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      const inTravel = addMail(graph, 'travel', 3);
      graph.changeMessage(receipts[0], { isRead: true });
      // The listing starts with a page that has no entry, and a link to the next page. In the case
      // of the baseline, a message arrives at that moment: only the next page has it.
      let emptyPages = 0;
      graph.intercept((request) => {
        if (!isListing(request) || emptyPages > 0) {
          return undefined;
        }
        emptyPages += 1;
        if (isBaseline(request)) {
          inTravel.push(...addMail(graph, 'travel', 1, 4));
        }
        return { status: 200, body: { value: [], '@odata.nextLink': `${request.url}&page=2` } };
      });
      await requestCatchUp(world);

      expect(await world.sync().runCatchUp()).toEqual({ status: 'completed' });

      expect(emptyPages).toBe(1);
      expect(look.row(receipts[0])?.is_read).toBe(true);
      expect(look.mirroredIn('travel')).toEqual(inTravel);
      expect(look.state().folders_delta_link).toBe(graph.lastLink('delta', 'folders'));
      for (const id of ['receipts', 'travel']) {
        expect(look.folder(id).delta_link).toBe(graph.lastLink('delta', id));
      }
    });

    it('keeps its old link until the last entry is applied', async () => {
      const { graph } = world;
      const old = look.folder('inbox-id').delta_link;
      graph.changeMessage(inbox[59], { isRead: true });
      const held = graph.holdFirst(isMessageFetch);
      await requestCatchUp(world);
      const run = world.sync().runCatchUp();
      await held.arrived;

      // Were the work cut off at this moment, the next round would still get the change.
      expect(look.folder('inbox-id').delta_link).toBe(old);
      held.release();
      expect(await run).toEqual({ status: 'completed' });
      expect(look.folder('inbox-id').delta_link).toBe(graph.lastLink('delta', 'inbox-id'));
    });

    it('applies up to four ids at the same moment', async () => {
      const { graph } = world;
      const changed = inbox.slice(50);
      for (const id of changed) {
        graph.changeMessage(id, { isRead: true });
      }
      graph.intercept(async (request) => {
        if (isMessageFetch(request)) {
          await pause(5);
        }
        return undefined;
      });
      await requestCatchUp(world);
      graph.mostInFlight = 0;

      const result = await world.sync().runCatchUp();

      expect(result).toEqual({ status: 'completed' });
      expect(graph.mostInFlight).toBe(4);
      for (const id of changed) {
        expect(look.row(id)?.is_read).toBe(true);
      }
    });

    it('keeps the old link when an entry could not be applied, and stays requested', async () => {
      const { graph } = world;
      const [stuck, fine] = [inbox[59], inbox[58]];
      graph.changeMessage(stuck, { isRead: true });
      graph.changeMessage(fine, { isRead: true });
      const link = look.folder('inbox-id').delta_link;
      const stop = graph.intercept((request) =>
        request.path === `/v1.0/me/messages/${stuck}` ? refused : undefined,
      );
      await requestCatchUp(world);
      const requested = look.state().catch_up_requested_at;

      const result = await world.sync().runCatchUp();

      expect(failuresOf(result)).toEqual([
        { step: 'folder', folderId: 'inbox-id', error: expect.any(ProviderError) },
      ]);
      // The other entry was applied all the same.
      expect(look.row(fine)?.is_read).toBe(true);
      expect(look.row(stuck)?.is_read).toBe(false);
      expect(look.folder('inbox-id').delta_link).toBe(link);
      expect(look.state()).toMatchObject({
        catch_up_requested_at: requested,
        catch_up_started_at: null,
      });

      // The next catch-up starts from the old link, and gets the entry again.
      stop();
      expect(await world.sync().runCatchUp()).toEqual({ status: 'completed' });
      expect(look.row(stuck)?.is_read).toBe(true);
      expect(look.folder('inbox-id').delta_link).toBe(graph.lastLink('delta', 'inbox-id'));
      expect(look.state().catch_up_requested_at).toBeNull();
    });

    it.each<
      [string, number, number | null, { status: number; body: unknown; headers?: Record<string, string> }]
    >([
      ['one cannot be applied', 1, null, refused],
      ['more cannot be applied than are applied at one time', 5, null, refused],
      ['more cannot be applied than are applied at one time, on several pages', 5, 3, refused],
      [
        'Microsoft limits the engine at some',
        5,
        null,
        { status: 429, body: graphError('ApplicationThrottled'), headers: { 'retry-after': '0' } },
      ],
      [
        'Graph says at some that the mailbox cannot be reached',
        5,
        null,
        { status: 404, body: graphError('MailboxNotEnabledForRESTAPI') },
      ],
    ])('applies every other entry when %s', async (_label, count, pageSize, answer) => {
      const { graph } = world;
      graph.maxPageSize = pageSize;
      const changed = inbox.slice(50);
      for (const id of changed) {
        graph.changeMessage(id, { isRead: true });
      }
      // The entries that the listing names first: when the first of them fails, others are still
      // to be started.
      const stuck = changed.slice(0, count);
      graph.intercept((request) =>
        stuck.some((id) => request.path === `/v1.0/me/messages/${id}`) ? answer : undefined,
      );
      await requestCatchUp(world);

      const result = await world.sync().runCatchUp();

      expect(failuresOf(result)).toEqual([
        { step: 'folder', folderId: 'inbox-id', error: expect.any(ProviderError) },
      ]);
      for (const id of changed) {
        expect(look.row(id)?.is_read).toBe(!stuck.includes(id));
      }
    });

    it('leaves a link in place that other work has stored since the round started', async () => {
      const { graph, mirror, accountId } = world;
      const started = look.folder('inbox-id').delta_link ?? '';
      const other = `${started}-of-other-work`;
      await requestCatchUp(world);
      const held = graph.holdFirst(
        (request) => isDeltaRound(request) && folderIn(request) === 'inbox-id',
      );
      const run = world.sync().runCatchUp();
      await held.arrived;
      const stored = await mirror.folders.storeDeltaLink(accountId, 'inbox-id', {
        previousLink: started,
        deltaLink: other,
        now: new Date().toISOString(),
      });
      expect(stored).toBe(true);

      held.release();
      const result = await run;

      // The round has done its work. That its own link is not stored is no failure.
      expect(result).toEqual({ status: 'completed' });
      expect(look.folder('inbox-id').delta_link).toBe(other);
    });

    it('does the other folders when one of them fails', async () => {
      const { graph } = world;
      graph.changeMessage(archived[0], { isRead: true });
      graph.changeMessage(receipts[0], { isRead: true });
      const archiveLink = look.folder('archive-id').delta_link;
      const receiptsLink = look.folder('receipts').delta_link;
      graph.intercept((request) =>
        isDeltaRound(request) && folderIn(request) === 'archive-id' ? refused : undefined,
      );
      await requestCatchUp(world);

      const result = await world.sync().runCatchUp();

      expect(failuresOf(result)).toEqual([
        { step: 'folder', folderId: 'archive-id', error: expect.any(ProviderError) },
      ]);
      expect(look.folder('archive-id').delta_link).toBe(archiveLink);
      expect(look.row(archived[0])?.is_read).toBe(false);
      // The folder after the Archive was brought up to date.
      expect(look.folder('receipts').delta_link).not.toBe(receiptsLink);
      expect(look.row(receipts[0])?.is_read).toBe(true);
      expect(look.state().catch_up_requested_at).not.toBeNull();
    });

    // Whatever Graph answers for one folder, and whether the folder is to be loaded or has its
    // link, the folders after it get their turn (5.10, step 4).
    it.each<[string, () => { status: number; body: unknown } | Promise<Error>]>([
      ['refuses', () => refused],
      ['limits', () => ({ status: 429, body: graphError('ApplicationThrottled') })],
      [
        'does not answer in time',
        async () => {
          await pause(11_000);
          return new Error('The request was given up.');
        },
      ],
    ])('does the other folders when Graph %s the requests for two of them', async (_label, answer) => {
      const { graph } = world;
      graph.addFolder({ id: 'plans', displayName: 'Plans' });
      addMail(graph, 'plans', 2);
      graph.changeMessage(receipts[0], { isRead: true });
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      const travel = addMail(graph, 'travel', 2);
      // One has its link, and the other is new.
      const failing = ['archive-id', 'plans'];
      graph.intercept((request) =>
        failing.includes(folderIn(request) ?? '') ? answer() : undefined,
      );
      await requestCatchUp(world);
      jest.useFakeTimers();
      try {
        const result = await throughTheWaits(world.sync().runCatchUp());

        expect(failuresOf(result).map((failure) => failure.folderId).sort()).toEqual(failing);
      } finally {
        jest.useRealTimers();
      }
      expect(look.row(receipts[0])?.is_read).toBe(true);
      expect(look.folder('travel').initial_synced_at).not.toBeNull();
      expect(look.mirroredIn('travel')).toEqual(travel);
      expect(look.state().catch_up_requested_at).not.toBeNull();
    });

    it('does the other folders when one of them turns out to be gone', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'plans', displayName: 'Plans' });
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      const travel = addMail(graph, 'travel', 2);
      // It was deleted right after the folder round of this catch-up.
      graph.intercept((request) =>
        folderIn(request) === 'plans'
          ? { status: 404, body: graphError('ErrorItemNotFound') }
          : undefined,
      );
      await requestCatchUp(world);

      expect(await world.sync().runCatchUp()).toEqual({ status: 'completed' });

      expect(look.folders()).not.toContain('plans');
      expect(look.folder('travel').initial_synced_at).not.toBeNull();
      expect(look.mirroredIn('travel')).toEqual(travel);
    });

    it('does the other folders when the store fails at one of them', async () => {
      const { graph, mirror, accountId } = world;
      graph.changeMessage(receipts[0], { isRead: true });
      const sync = createSync({
        accountId,
        mailbox: world.mailbox('background'),
        accounts: world.accounts,
        syncStates: mirror.syncStates,
        folders: {
          ...mirror.folders,
          storeDeltaLink: async (account, folderId, delta) => {
            if (folderId === 'archive-id') {
              throw new Error('The database gave no answer.');
            }
            return mirror.folders.storeDeltaLink(account, folderId, delta);
          },
        },
        messages: mirror.messages,
        deliveries: world.deliveries,
      });
      await requestCatchUp(world);

      const result = await sync.runCatchUp();

      expect(failuresOf(result)).toEqual([
        { step: 'folder', folderId: 'archive-id', error: expect.any(Error) },
      ]);
      expect(look.row(receipts[0])?.is_read).toBe(true);
      expect(look.state().catch_up_requested_at).not.toBeNull();
    });

    it('gives its claim back when the store fails in the middle of it', async () => {
      const { mirror, accountId } = world;
      const sync = createSync({
        accountId,
        mailbox: world.mailbox('background'),
        accounts: world.accounts,
        syncStates: mirror.syncStates,
        folders: {
          ...mirror.folders,
          list: async () => {
            throw new Error('The database is away.');
          },
        },
        messages: mirror.messages,
        deliveries: world.deliveries,
      });
      await requestCatchUp(world);

      await sync.runCatchUp().catch(() => undefined);

      expect(look.state().catch_up_started_at).toBeNull();
      expect(look.state().catch_up_requested_at).not.toBeNull();
      // So the next one need not wait until the claim is five minutes old.
      expect(await world.sync().runCatchUp()).toEqual({ status: 'completed' });
    });

    it('brings what a notified message could not be fetched for (T3.11)', async () => {
      const { graph } = world;
      const id = inbox[59];
      graph.changeMessage(id, { isRead: true });
      for (let tries = 0; tries < 3; tries += 1) {
        graph.answerNext(503, graphError('ServiceUnavailable'));
      }
      jest.useFakeTimers();
      try {
        const failures = await throughTheWaits(world.sync().handleNotifications(changed(id)));
        expect(failures).toHaveLength(1);
      } finally {
        jest.useRealTimers();
      }
      expect(look.row(id)?.is_read).toBe(false);
      expect(look.state().catch_up_requested_at).not.toBeNull();
      const links = SYNCED.map((folderId) => look.folder(folderId).delta_link);
      const before = graph.requests.length;

      const result = await world.sync().runCatchUp();

      expect(result).toEqual({ status: 'completed' });
      const sent = graph.requests.slice(before).map((request) => request.url);
      for (const link of links) {
        expect(sent).toContain(link);
      }
      expect(look.row(id)?.is_read).toBe(true);
      expect(look.state().catch_up_requested_at).toBeNull();
    });

    // A `404` with a mailbox code says that the mailbox cannot be reached, and never that a
    // folder is gone (3.4): the round fails, and the folder keeps everything it has.
    it.each(['MailboxNotEnabledForRESTAPI', 'MailboxNotSupportedForRESTAPI'])(
      'keeps a folder, its link and its messages when its round is answered 404 %s (3.4)',
      async (code) => {
        const { graph } = world;
        const link = look.folder('receipts').delta_link;
        expect(look.mirroredIn('receipts')).toEqual(receipts);
        graph.intercept((request) =>
          isDeltaRound(request) && folderIn(request) === 'receipts'
            ? { status: 404, body: graphError(code) }
            : undefined,
        );
        await requestCatchUp(world);

        const result = await world.sync().runCatchUp();

        expect(failuresOf(result)).toEqual([
          {
            step: 'folder',
            folderId: 'receipts',
            error: expect.objectContaining({ code: 'MAILBOX_NOT_AVAILABLE' }),
          },
        ]);
        expect(look.folders()).toContain('receipts');
        expect(look.folder('receipts').delta_link).toBe(link);
        expect(look.mirroredIn('receipts')).toEqual(receipts);
        // A later catch-up takes the folder up again.
        expect(look.state().catch_up_requested_at).not.toBeNull();
      },
    );
  });

  describe('a folder that is new (T3.6)', () => {
    it('sets up the folder that a notified message led to', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      const mail = addMail(graph, 'travel', 2);
      // The notification: a message in a folder the store does not know.
      expect(await world.sync().handleNotifications(changed(mail[1]))).toEqual([]);
      expect(look.folder('travel')).toMatchObject({ synced: true, initial_synced_at: null });
      expect(look.state().catch_up_requested_at).not.toBeNull();
      const before = graph.requests.length;

      const result = await world.sync().runCatchUp();

      expect(result).toEqual({ status: 'completed' });
      expect(firstLoads(graph, before)).toEqual(['travel']);
      const travel = look.folder('travel');
      expect(travel.initial_synced_at).not.toBeNull();
      expect(travel.delta_link).toBe(graph.lastLink('delta', 'travel'));
      expect(look.mirroredIn('travel')).toEqual(mail);
      expect(look.state().catch_up_requested_at).toBeNull();
    });

    it('sets up a folder once more whose setup failed after it had its window (5.6)', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      const mail = addMail(graph, 'travel', 2);
      const stop = graph.intercept((request) =>
        isBaseline(request) && folderIn(request) === 'travel' ? refused : undefined,
      );
      await requestCatchUp(world);
      expect(failuresOf(await world.sync().runCatchUp())).toHaveLength(1);
      // The first messages and the window are stored. The setup is not finished.
      expect(look.folder('travel').synced_from).not.toBeNull();
      expect(look.folder('travel').initial_synced_at).toBeNull();
      stop();

      const result = await world.sync().runCatchUp();

      expect(result).toEqual({ status: 'completed' });
      expect(look.folder('travel').initial_synced_at).not.toBeNull();
      expect(look.folder('travel').delta_link).toBe(graph.lastLink('delta', 'travel'));
      expect(look.mirroredIn('travel')).toEqual(mail);
    });

    it('stores what arrives while it loads a folder, also after a message of the folder was applied before', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      const [first] = addMail(graph, 'travel', 1);
      await world.sync().runFolderRound();
      const sync = world.sync();
      // A delivery names a message of the folder, which is not loaded yet, and the catch-up of
      // the same unit of work loads it (4.8, step 5).
      expect(await sync.handleNotifications(changed(first))).toEqual([]);
      expect(look.row(first)).toBeUndefined();
      let arrived = false;
      graph.intercept((request) => {
        if (isBaseline(request) && folderIn(request) === 'travel' && !arrived) {
          arrived = true;
          graph.addMessage('travel', { id: 'just-in', receivedDateTime: receivedAt(61) });
        }
        return undefined;
      });

      expect(await sync.runCatchUp()).toEqual({ status: 'completed' });

      expect(look.mirroredIn('travel').sort()).toEqual([first, 'just-in'].sort());
    });

    it('loads a folder that turned up while the catch-up was at the messages', async () => {
      const { graph } = world;
      // The user makes a folder and moves a message into it, right after the folder round.
      let made = false;
      graph.intercept((request) => {
        if (isDeltaRound(request) && !made) {
          made = true;
          graph.addFolder({ id: 'travel', displayName: 'Travel' });
          graph.addMessage('travel', { id: 'ticket', receivedDateTime: receivedAt(1) });
          graph.moveMessage(inbox[59], 'travel');
        }
        return undefined;
      });
      await requestCatchUp(world);

      await world.sync().runCatchUp();
      // What asks for a catch-up is served by the next one.
      await world.sync().runCatchUp();

      expect(look.folder('travel').initial_synced_at).not.toBeNull();
      expect(look.mirroredIn('travel').sort()).toEqual([inbox[59], 'ticket'].sort());
      expect(look.state().catch_up_requested_at).toBeNull();
    });

    it.each<[string, (folders: FolderStore) => FolderStore]>([
      [
        'the start of its window',
        (folders) => ({
          ...folders,
          beginSetup: async () => {
            throw new Error('The database is away.');
          },
        }),
      ],
      [
        'the end of its setup',
        (folders) => ({
          ...folders,
          completeSetup: async () => {
            throw new Error('The database is away.');
          },
        }),
      ],
    ])('keeps the request when the store cannot write %s, and the next catch-up sets it up (5.6)', async (_what, change) => {
      const { graph, mirror, accountId } = world;
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      await requestCatchUp(world);
      const requested = look.state().catch_up_requested_at;
      const sync = createSync({
        accountId,
        mailbox: world.mailbox('background'),
        accounts: world.accounts,
        syncStates: mirror.syncStates,
        folders: change(mirror.folders),
        messages: mirror.messages,
        deliveries: world.deliveries,
      });

      const result = await sync.runCatchUp().catch((error: unknown) => error);

      expect(result).not.toEqual({ status: 'completed' });
      expect(look.folder('travel').initial_synced_at).toBeNull();
      expect(look.state().catch_up_requested_at).toBe(requested);

      expect(await world.sync().runCatchUp()).toEqual({ status: 'completed' });
      expect(look.folder('travel').initial_synced_at).not.toBeNull();
    });

    it('sets up a folder that its own folder round finds, and asks for no second catch-up', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      const mail = addMail(graph, 'travel', 2);
      await requestCatchUp(world);

      const result = await world.sync().runCatchUp();

      expect(result).toEqual({ status: 'completed' });
      expect(look.folder('travel').initial_synced_at).not.toBeNull();
      expect(look.mirroredIn('travel')).toEqual(mail);
      expect(look.state().catch_up_requested_at).toBeNull();
    });
  });

  describe('two catch-ups (T3.12)', () => {
    it('lets one run and stops the other at the claim when both start at the same moment', async () => {
      const { graph } = world;
      graph.changeMessage(inbox[59], { isRead: true });
      await requestCatchUp(world);
      const before = graph.requests.length;

      const results = await Promise.all([world.sync().runCatchUp(), world.sync().runCatchUp()]);

      expect(results).toContainEqual({ status: 'completed' });
      expect(results).toContainEqual({ status: 'not-run', reason: 'already-running' });
      // The work was done once.
      expect(graph.requests.slice(before).filter(isDeltaRound)).toHaveLength(3);
      expect(messageFetches(graph, before)).toEqual([inbox[59]]);
      expect(look.state()).toMatchObject({
        catch_up_requested_at: null,
        catch_up_started_at: null,
      });
    });

    it('leaves a request standing that was made while it ran', async () => {
      const { graph } = world;
      await requestCatchUp(world);
      const held = graph.holdFirst(isDeltaRound);
      const run = world.sync().runCatchUp();
      await held.arrived;
      // Other work asks for a catch-up in the meantime.
      await pause(5);
      await requestCatchUp(world);
      const later = look.state().catch_up_requested_at;

      held.release();
      const result = await run;

      expect(result).toEqual({ status: 'completed' });
      expect(later).not.toBeNull();
      expect(look.state()).toMatchObject({
        catch_up_requested_at: later,
        catch_up_started_at: null,
      });
      // The next catch-up serves it.
      expect(await world.sync().runCatchUp()).toEqual({ status: 'completed' });
      expect(look.state().catch_up_requested_at).toBeNull();
    });

    it('clears a request that was made between its look and its claim', async () => {
      const { mirror, accountId } = world;
      await requestCatchUp(world);
      const sync = createSync({
        accountId,
        mailbox: world.mailbox('background'),
        accounts: world.accounts,
        syncStates: {
          ...mirror.syncStates,
          claimCatchUp: async (account, startedAt) => {
            await pause(2);
            await mirror.syncStates.requestCatchUp(account, new Date().toISOString());
            return mirror.syncStates.claimCatchUp(account, startedAt);
          },
        },
        folders: mirror.folders,
        messages: mirror.messages,
        deliveries: world.deliveries,
      });

      const result = await sync.runCatchUp();

      // All the work of this catch-up came after that request, so it is served as well.
      expect(result).toEqual({ status: 'completed' });
      expect(look.state().catch_up_requested_at).toBeNull();
    });

    it('releases only a claim that is still its own', async () => {
      const { graph, mirror, accountId } = world;
      await requestCatchUp(world);
      const held = graph.holdFirst(isDeltaRound);
      const run = world.sync().runCatchUp();
      await held.arrived;
      // Its claim grows too old, and another catch-up takes over. That one starts at a later
      // moment: a claim made in the same millisecond could not be told from the first.
      await pause(5);
      await ageTheClaim(world, 6);
      const other = new Date().toISOString();
      expect(await mirror.syncStates.claimCatchUp(accountId, other)).toBe(true);

      held.release();
      await run;

      expect(look.state().catch_up_started_at).toBe(other);
    });
  });

  describe('a folder whose delta link Graph no longer knows (T3.14)', () => {
    /**
     * Graph no longer knows the link that the store holds for the Inbox. Every other link is
     * still good, so the Inbox is the one folder that the next catch-up loads afresh.
     */
    const loseTheLinkOfTheInbox = (): void => {
      const lost = look.folder('inbox-id').delta_link;
      world.graph.intercept((request) =>
        request.url === lost ? { status: 410, body: graphError('SyncStateNotFound') } : undefined,
      );
    };

    it('stores the newest 50 with the moment their request was sent, however long the answer takes (5.12)', async () => {
      const { graph } = world;
      loseTheLinkOfTheInbox();
      await requestCatchUp(world);
      const held = graph.holdFirst((request) => request.path === '/v1.0/me/mailFolders/inbox-id/messages');
      const before = Date.now();
      const run = world.sync().runCatchUp();
      await held.arrived;
      const sent = Date.now();
      await pause(25);
      held.release();
      await run;

      const fetchedAt = Date.parse(look.row(inbox[59])?.fetched_at ?? '');
      expect(fetchedAt).toBeGreaterThanOrEqual(before);
      expect(fetchedAt).toBeLessThanOrEqual(sent);
    });

    it("puts the folder's newest 50 messages in place of its messages, and stores a new link", async () => {
      const { graph } = world;
      const old = look.folder('inbox-id');
      // While the link was of no use, mail arrived and a message was deleted.
      const arrived = addMail(graph, 'inbox-id', 5, 61);
      graph.removeMessage(inbox[59]);
      graph.expireLinks();
      await requestCatchUp(world);
      const before = graph.requests.length;

      const result = await world.sync().runCatchUp();

      expect(result).toEqual({ status: 'completed' });
      const sent = graph.requests.slice(before);
      // The stored link was tried.
      expect(sent.map((request) => request.url)).toContain(old.delta_link);
      // The Inbox holds the numbers 1 to 59 and 61 to 65 now. Its newest 50 start at 15.
      expect(look.mirroredIn('inbox-id')).toEqual([...inbox.slice(14, 59), ...arrived]);
      const load = sent.find((request) => request.path === '/v1.0/me/mailFolders/inbox-id/messages');
      expect(load?.query).toMatchObject({ $top: '50', $orderby: 'receivedDateTime desc' });
      const baseline = sent.find(
        (request) => isBaseline(request) && folderIn(request) === 'inbox-id',
      );
      expect(baseline?.query.$filter).toBe(`receivedDateTime ge ${receivedAt(15)}`);
      const now = look.folder('inbox-id');
      expect(Date.parse(now.synced_from ?? '')).toBe(Date.parse(receivedAt(15)));
      expect(now.delta_link).toBe(graph.lastLink('delta', 'inbox-id'));
      expect(now.delta_link).not.toBe(old.delta_link);
      expect(now.initial_synced_at).not.toBeNull();
      // The links of the other folders were lost as well.
      for (const id of ['archive-id', 'receipts']) {
        expect(look.folder(id).delta_link).toBe(graph.lastLink('delta', id));
      }
      expect(look.mirroredIn('archive-id')).toEqual(archived);
      expect(look.mirroredIn('receipts')).toEqual(receipts);
    });

    it.each([
      ['three', 3],
      ['none', 0],
    ])('lets everything count in a folder of whose messages %s are left (5.2)', async (_left, left) => {
      const { graph } = world;
      // The Inbox held 60 messages, so its window starts at the 11th.
      expect(Date.parse(look.folder('inbox-id').synced_from ?? '')).toBe(Date.parse(receivedAt(11)));
      for (const id of inbox.slice(0, inbox.length - left)) {
        graph.removeMessage(id);
      }
      loseTheLinkOfTheInbox();
      await requestCatchUp(world);

      expect(await world.sync().runCatchUp()).toEqual({ status: 'completed' });

      const now = look.folder('inbox-id');
      expect(Date.parse(now.synced_from ?? '')).toBe(EPOCH);
      expect(now.delta_link).toBe(graph.lastLink('delta', 'inbox-id'));
      expect(look.mirroredIn('inbox-id')).toEqual(inbox.slice(inbox.length - left));
    });

    it('keeps the old link until the new baseline is stored', async () => {
      const { graph } = world;
      const old = look.folder('inbox-id');
      const arrived = addMail(graph, 'inbox-id', 5, 61);
      graph.expireLinks();
      const stop = graph.intercept((request) =>
        isBaseline(request) && folderIn(request) === 'inbox-id' ? refused : undefined,
      );
      await requestCatchUp(world);

      const result = await world.sync().runCatchUp();

      expect(failuresOf(result)).toEqual([
        { step: 'folder', folderId: 'inbox-id', error: expect.any(ProviderError) },
      ]);
      const between = look.folder('inbox-id');
      expect(between.delta_link).toBe(old.delta_link);
      // The newest 50 are in place already: the numbers 16 to 65.
      expect(look.mirroredIn('inbox-id')).toEqual([...inbox.slice(15), ...arrived]);
      expect(Date.parse(between.synced_from ?? '')).toBe(Date.parse(receivedAt(16)));
      expect(look.state().catch_up_requested_at).not.toBeNull();

      stop();
      expect(await world.sync().runCatchUp()).toEqual({ status: 'completed' });
      const after = look.folder('inbox-id');
      expect(after.delta_link).toBe(graph.lastLink('delta', 'inbox-id'));
      expect(after.delta_link).not.toBe(old.delta_link);
      expect(look.mirroredIn('inbox-id')).toEqual([...inbox.slice(15), ...arrived]);
    });

    it('writes nothing until it has the newest 50, and then puts them in place and sets the window in one write (5.10)', async () => {
      const { graph, mirror, accountId } = world;
      const old = look.folder('inbox-id');
      // Mail arrived in the meantime, so the newest 50 are the numbers 16 to 65 now.
      const arrived = addMail(graph, 'inbox-id', 5, 61);
      const newest = [...inbox.slice(15), ...arrived];

      // What the catch-up does, in order: where it starts to read the messages of the Inbox, and
      // every write that reaches the message store, for whichever folder.
      const steps: string[] = [];
      graph.intercept((request) => {
        if (folderIn(request) === 'inbox-id') {
          if (isDeltaRound(request)) {
            steps.push('Graph is asked for the changes since the stored link');
          } else if (isBaseline(request)) {
            steps.push('Graph is asked for a new baseline');
          } else if (!isMessageChanges(request)) {
            steps.push(`Graph is asked for the newest ${request.query.$top}`);
          }
        }
        return undefined;
      });
      loseTheLinkOfTheInbox();
      // What each replacement was given, and what the mirror held of the folder when it came.
      const replacements: unknown[] = [];
      const sync = createSync({
        accountId,
        mailbox: world.mailbox('background'),
        accounts: world.accounts,
        syncStates: mirror.syncStates,
        folders: mirror.folders,
        messages: {
          ...mirror.messages,
          async upsert(account, messages) {
            steps.push(`the store upserts ${messages.length}`);
            return mirror.messages.upsert(account, messages);
          },
          async replaceFolder(account, folderId, replacement) {
            steps.push(
              `the store replaces the messages of ${folderId} by ${replacement.messages.length}`,
            );
            replacements.push({
              messages: replacement.messages.map((message) => message.id).sort(),
              syncedFrom: Date.parse(replacement.syncedFrom),
              found: {
                messages: look.mirroredIn(folderId),
                syncedFrom: look.folder(folderId).synced_from,
              },
            });
            return mirror.messages.replaceFolder(account, folderId, replacement);
          },
          async remove(account, messageId, requestedAt) {
            steps.push(`the store removes ${messageId}`);
            return mirror.messages.remove(account, messageId, requestedAt);
          },
          async setRead(account, messageId, confirmed) {
            steps.push(`the store sets the read state of ${messageId}`);
            return mirror.messages.setRead(account, messageId, confirmed);
          },
        },
        deliveries: world.deliveries,
      });
      await requestCatchUp(world);

      const result = await sync.runCatchUp();

      expect(result).toEqual({ status: 'completed' });
      // One write, and it comes when the newest 50 are there. Nothing is written ahead of it,
      // and nothing is emptied first. Nothing changed while the baseline was read, so nothing
      // is written after it either.
      expect(steps).toEqual([
        'Graph is asked for the changes since the stored link',
        'Graph is asked for the newest 50',
        'the store replaces the messages of inbox-id by 50',
        'Graph is asked for a new baseline',
      ]);
      // That write carries all 50 and the new window together, as `replace_folder_messages`
      // takes them (6.8). Until it came, the mirror held the folder as it was.
      expect(replacements).toEqual([
        {
          messages: newest,
          syncedFrom: Date.parse(receivedAt(16)),
          found: { messages: inbox.slice(10), syncedFrom: old.synced_from },
        },
      ]);
      expect(look.mirroredIn('inbox-id')).toEqual(newest);
      expect(Date.parse(look.folder('inbox-id').synced_from ?? '')).toBe(
        Date.parse(receivedAt(16)),
      );
    });

    it('leaves the folder as it was when the write that replaces its messages fails, and the next catch-up loads it again (5.10)', async () => {
      const { graph, mirror, accountId } = world;
      const arrived = addMail(graph, 'inbox-id', 5, 61);
      loseTheLinkOfTheInbox();
      const broken = new Error('The database is away.');
      const sync = createSync({
        accountId,
        mailbox: world.mailbox('background'),
        accounts: world.accounts,
        syncStates: mirror.syncStates,
        folders: mirror.folders,
        messages: {
          ...mirror.messages,
          // A transaction that fails has written nothing (6.8).
          replaceFolder: async () => {
            throw broken;
          },
        },
        deliveries: world.deliveries,
      });
      await requestCatchUp(world);
      const requested = look.state().catch_up_requested_at;
      const old = look.folder('inbox-id');
      const rows = mirror.messages.rows();

      const result = await sync.runCatchUp();

      expect(failuresOf(result)).toEqual([{ step: 'folder', folderId: 'inbox-id', error: broken }]);
      // The newest 50 had not been written ahead of the replacement: every row is as it was,
      // and the folder has its old window and its old link.
      expect(mirror.messages.rows()).toEqual(rows);
      expect(look.folder('inbox-id')).toMatchObject({
        delta_link: old.delta_link,
        synced_from: old.synced_from,
        initial_synced_at: old.initial_synced_at,
        last_delta_at: old.last_delta_at,
      });
      expect(look.state()).toMatchObject({
        catch_up_requested_at: requested,
        catch_up_started_at: null,
      });

      // The next catch-up gets the same answer for the old link, and loads the folder again.
      expect(await world.sync().runCatchUp()).toEqual({ status: 'completed' });
      expect(look.mirroredIn('inbox-id')).toEqual([...inbox.slice(15), ...arrived]);
      const after = look.folder('inbox-id');
      expect(after.delta_link).toBe(graph.lastLink('delta', 'inbox-id'));
      expect(after.delta_link).not.toBe(old.delta_link);
      expect(look.state().catch_up_requested_at).toBeNull();
    });

    it('fails the round, and loads nothing anew, when a link is lost on a later page', async () => {
      const { graph } = world;
      for (const id of inbox.slice(50)) {
        graph.changeMessage(id, { isRead: true });
      }
      graph.maxPageSize = 3;
      const old = look.folder('inbox-id');
      graph.intercept((request) =>
        isMessageChanges(request) && request.query.$skiptoken !== undefined
          ? { status: 410, body: graphError('SyncStateNotFound') }
          : undefined,
      );
      await requestCatchUp(world);
      const before = graph.requests.length;

      const result = await world.sync().runCatchUp();

      expect(failuresOf(result)).toEqual([
        { step: 'folder', folderId: 'inbox-id', error: expect.any(Error) },
      ]);
      expect(firstLoads(graph, before)).toEqual([]);
      expect(look.folder('inbox-id')).toMatchObject({
        delta_link: old.delta_link,
        synced_from: old.synced_from,
        initial_synced_at: old.initial_synced_at,
        last_delta_at: old.last_delta_at,
      });
      expect(look.mirroredIn('inbox-id')).toEqual(inbox.slice(10));
    });
  });

  describe('a folder that Graph no longer has (5.10)', () => {
    it('deletes its row and its messages when it is gone at its delta round', async () => {
      const { graph } = world;
      expect(look.mirroredIn('receipts')).toEqual(receipts);
      await requestCatchUp(world);
      const held = graph.holdFirst(
        (request) => isDeltaRound(request) && folderIn(request) === 'receipts',
      );
      const run = world.sync().runCatchUp();
      await held.arrived;
      // The catch-up's folder round has seen the folder, and now it is deleted.
      graph.removeFolder('receipts');

      held.release();
      const result = await run;

      // A folder that is gone is not a failure.
      expect(result).toEqual({ status: 'completed' });
      expect(look.folders()).not.toContain('receipts');
      expect(look.mirroredIn('receipts')).toEqual([]);
      expect(look.mirrored()).toHaveLength(53);
      expect(look.state().catch_up_requested_at).toBeNull();
    });

    it('deletes its row when it is gone at the start of its setup', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      addMail(graph, 'travel', 2);
      await requestCatchUp(world);
      const held = graph.holdFirst(
        (request) => request.path === '/v1.0/me/mailFolders/travel/messages',
      );
      const run = world.sync().runCatchUp();
      await held.arrived;
      expect(look.folders()).toContain('travel');
      graph.removeFolder('travel');

      held.release();
      const result = await run;

      expect(result).toEqual({ status: 'completed' });
      expect(look.folders()).not.toContain('travel');
      expect(look.mirrored()).toHaveLength(58);
    });

    it('deletes its row and its messages when it goes while its lost baseline is replaced', async () => {
      const { graph } = world;
      graph.expireLinks();
      await requestCatchUp(world);
      // Its stored link is of no use any more, so its newest messages are asked for.
      const held = graph.holdFirst(
        (request) => request.path === '/v1.0/me/mailFolders/receipts/messages',
      );
      const run = world.sync().runCatchUp();
      await held.arrived;
      graph.removeFolder('receipts');

      held.release();
      const result = await run;

      expect(result).toEqual({ status: 'completed' });
      expect(look.folders()).not.toContain('receipts');
      expect(look.mirroredIn('receipts')).toEqual([]);
    });

    // A 404 says that a folder is gone, and this code that only its link is. So the folder is
    // loaded again, and what Graph answers to that decides (5.10, D35).
    it.each([
      ['loads it again when it is still there', false],
      ['deletes its row and its messages when it is gone', true],
    ])('after a 404 with the code syncStateNotFound: %s', async (_what, gone) => {
      const { graph } = world;
      const old = look.folder('receipts').delta_link;
      const arrived = gone ? [] : addMail(graph, 'receipts', 1, 61);
      graph.intercept((request) => {
        if (isDeltaRound(request) && folderIn(request) === 'receipts') {
          return { status: 404, body: graphError('syncStateNotFound') };
        }
        return gone && folderIn(request) === 'receipts'
          ? { status: 404, body: graphError('ErrorItemNotFound') }
          : undefined;
      });
      await requestCatchUp(world);

      expect(await world.sync().runCatchUp()).toEqual({ status: 'completed' });

      if (gone) {
        expect(look.folders()).not.toContain('receipts');
        expect(look.mirroredIn('receipts')).toEqual([]);
      } else {
        expect(look.folder('receipts').delta_link).not.toBe(old);
        expect(look.mirroredIn('receipts')).toEqual([...receipts, ...arrived]);
      }
    });

    it('deletes its row and its first messages when it goes before its baseline', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      addMail(graph, 'travel', 2);
      await requestCatchUp(world);
      const held = graph.holdFirst(
        (request) => isBaseline(request) && folderIn(request) === 'travel',
      );
      const run = world.sync().runCatchUp();
      await held.arrived;
      expect(look.mirroredIn('travel')).toHaveLength(2);
      graph.removeFolder('travel');

      held.release();
      const result = await run;

      expect(result).toEqual({ status: 'completed' });
      expect(look.folders()).not.toContain('travel');
      expect(look.mirroredIn('travel')).toEqual([]);
      expect(look.mirrored()).toHaveLength(58);
    });
  });

  describe('a catch-up that cannot do all of its work (5.10)', () => {
    it('goes on to the folders when its folder round fails, and stays requested', async () => {
      const { graph } = world;
      graph.changeMessage(inbox[59], { isRead: true });
      graph.intercept((request) => (request.path === FOLDER_TREE ? refused : undefined));
      await requestCatchUp(world);
      const requested = look.state().catch_up_requested_at;

      const result = await world.sync().runCatchUp();

      expect(failuresOf(result)).toEqual([
        { step: 'folders', folderId: null, error: expect.any(ProviderError) },
      ]);
      expect(look.row(inbox[59])?.is_read).toBe(true);
      expect(look.folder('inbox-id').delta_link).toBe(graph.lastLink('delta', 'inbox-id'));
      expect(look.state()).toMatchObject({
        catch_up_requested_at: requested,
        catch_up_started_at: null,
      });
    });

    it('loses nothing when the store cannot say which folders there are after its folder round', async () => {
      const { graph, mirror, accountId } = world;
      graph.changeMessage(inbox[59], { isRead: true });
      await requestCatchUp(world);
      const before = graph.requests.length;
      const sync = createSync({
        accountId,
        mailbox: world.mailbox('background'),
        accounts: world.accounts,
        syncStates: mirror.syncStates,
        folders: {
          ...mirror.folders,
          // The round reads them before its first request, and has them.
          list: async (account) => {
            if (graph.requests.slice(before).some((request) => request.path === FOLDER_TREE)) {
              throw new Error('The database is away.');
            }
            return mirror.folders.list(account);
          },
        },
        messages: mirror.messages,
        deliveries: world.deliveries,
      });

      // Whether it rejects or says what failed is the engine's own choice.
      await sync.runCatchUp().catch(() => undefined);
      // The next one runs only when the first has left its request standing.
      await world.sync().runCatchUp();

      expect(look.row(inbox[59])?.is_read).toBe(true);
    });

    it('ends its remaining steps when Microsoft no longer honours the grant', async () => {
      const { graph, accounts, accountId } = world;
      graph.changeMessage(inbox[59], { isRead: true });
      // The grant ends after the subscription step: its end in that step is tested with it.
      graph.intercept((request) => {
        if (request.path === FOLDER_TREE) {
          graph.refusesEveryToken = true;
        }
        return undefined;
      });
      await requestCatchUp(world);
      const requested = look.state().catch_up_requested_at;
      const subscription = look.state().subscription_id;
      const before = graph.requests.length;

      const result = await world.sync().runCatchUp();

      expect(failuresOf(result)).toEqual([
        {
          step: 'folders',
          folderId: null,
          error: expect.objectContaining({ code: 'REAUTH_REQUIRED' }),
        },
      ]);
      // The folder round was tried, and once more with a new token. Nothing came after it.
      expect(graph.requests.slice(before).map((request) => request.path)).toEqual([
        `${SUBSCRIPTIONS}/${subscription}`,
        FOLDER_TREE,
        FOLDER_TREE,
      ]);
      expect((await accounts.getTokens(accountId))?.status).toBe('reauth_required');
      expect(look.state()).toMatchObject({
        catch_up_requested_at: requested,
        catch_up_started_at: null,
      });
      // And no catch-up runs for the account until the user has signed in again.
      expect(await world.sync().runCatchUp()).toEqual({
        status: 'not-run',
        reason: 'reauth-required',
      });
    });

    it('applies no further id, and does no further folder, once the grant has ended', async () => {
      const { graph } = world;
      for (const id of inbox.slice(50)) {
        graph.changeMessage(id, { isRead: true });
      }
      graph.changeMessage(archived[0], { isRead: true });
      graph.intercept((request) =>
        isMessageFetch(request)
          ? { status: 401, body: graphError('InvalidAuthenticationToken') }
          : undefined,
      );
      await requestCatchUp(world);
      const before = graph.requests.length;

      const result = await world.sync().runCatchUp();

      expect(failuresOf(result)).toEqual([
        {
          step: 'folder',
          folderId: 'inbox-id',
          error: expect.objectContaining({ code: 'REAUTH_REQUIRED' }),
        },
      ]);
      // Four ids were under way when the first of them failed. The other six were not started.
      expect(new Set(messageFetches(graph, before)).size).toBe(4);
      expect(
        graph.requests
          .slice(before)
          .filter(isDeltaRound)
          .map(folderIn),
      ).toEqual(['inbox-id']);
      expect(look.state().catch_up_started_at).toBeNull();
    });

    it('does no further folder once the grant has ended, although another entry failed before', async () => {
      const { graph } = world;
      for (const id of inbox.slice(50)) {
        graph.changeMessage(id, { isRead: true });
      }
      graph.changeMessage(archived[0], { isRead: true });
      // The message that is asked for first is refused at once. The others learn, one request
      // later, that Microsoft no longer honours the grant.
      let first: string | null = null;
      graph.intercept((request) => {
        if (!isMessageFetch(request)) {
          return undefined;
        }
        first = first ?? request.path;
        return request.path === first
          ? refused
          : { status: 401, body: graphError('InvalidAuthenticationToken') };
      });
      await requestCatchUp(world);
      const before = graph.requests.length;

      const result = await world.sync().runCatchUp();

      expect(failuresOf(result)).toEqual([
        {
          step: 'folder',
          folderId: 'inbox-id',
          error: expect.objectContaining({ code: 'REAUTH_REQUIRED' }),
        },
      ]);
      expect(
        graph.requests
          .slice(before)
          .filter(isDeltaRound)
          .map(folderIn),
      ).toEqual(['inbox-id']);
    });
  });
});

describe('two accounts (C-4)', () => {
  it("leaves the other account's mirror as it is, whatever a catch-up replaces or deletes", async () => {
    const one = world;
    const two = await createSyncWorld(one.mirror);
    for (const each of [one, two]) {
      addMail(each.graph, 'inbox-id', 60);
      each.graph.addFolder({ id: 'receipts', displayName: 'Receipts' });
      addMail(each.graph, 'receipts', 3);
      await signInAndCatchUp(each);
    }
    const ofTwo = (): unknown => ({
      states: one.mirror.syncStates.rows().filter((row) => row.account_id === two.accountId),
      folders: one.mirror.folders.rows().filter((row) => row.account_id === two.accountId),
      messages: one.mirror.messages.rows().filter((row) => row.account_id === two.accountId),
    });
    const before = ofTwo();

    // In the first mailbox the links are lost, mail arrives, and a folder is deleted while the
    // catch-up is at work on it.
    addMail(one.graph, 'inbox-id', 5, 61);
    one.graph.expireLinks();
    await requestCatchUp(one);
    const held = one.graph.holdFirst(
      (request) => isMessageChanges(request) && folderIn(request) === 'receipts',
    );
    const run = one.sync().runCatchUp();
    await held.arrived;
    one.graph.removeFolder('receipts');
    held.release();

    expect(await run).toEqual({ status: 'completed' });
    expect(look.folders()).not.toContain('receipts');
    expect(look.mirroredIn('receipts')).toEqual([]);
    expect(look.mirroredIn('inbox-id')).toHaveLength(50);
    expect(look.row('inbox-id-mail-0065')).toBeDefined();
    expect(look.row('inbox-id-mail-0015')).toBeUndefined();
    expect(ofTwo()).toEqual(before);
  });
});
