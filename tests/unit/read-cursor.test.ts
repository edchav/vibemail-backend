import * as cursorModule from '../../src/read/cursor';
import { folderCursor, isId, messageCursor, readFolderCursor, readMessageCursor } from '../../src/read/cursor';

// The cursors of the two lists (CONTRACT.md 3.1). A cursor marks a place in a list. A client
// passes it back as it got it, so the engine reads one as what it is: text that anybody may
// have written.

const encode = (value: unknown): string => Buffer.from(JSON.stringify(value), 'utf8').toString('base64url');

const PLACE = { receivedDateTime: '2026-12-14T09:30:12Z', id: 'AQMkADAwATM0MDAAMS1iNTcwLWI2NTEtMDACLTAwCgBGAAAD' };

// So long that any end that a cursor could have been given has come.
const A_CENTURY_MS = 100 * 365 * 24 * 60 * 60 * 1000;

describe('the cursor of the message list', () => {
  test('gives back the place it was made from', () => {
    expect(readMessageCursor(messageCursor(PLACE))).toEqual(PLACE);
  });

  test('does not expire: a hundred years on it still gives back its place (3.1)', () => {
    jest.useFakeTimers();
    try {
      const cursor = messageCursor(PLACE);

      jest.advanceTimersByTime(A_CENTURY_MS);

      expect(readMessageCursor(cursor)).toEqual(PLACE);
    } finally {
      jest.useRealTimers();
    }
  });

  test('is text that a query can carry as it is', () => {
    expect(messageCursor(PLACE)).toMatch(/^[A-Za-z0-9_-]+$/);
  });

  test.each([
    ['an id with characters of every kind', { receivedDateTime: '2026-12-14T09:30:12Z', id: 'a/b+c=d&e f"g\'h,i(j)k%l\\m\n' }],
    ['an id that is not ASCII', { receivedDateTime: '2026-12-14T09:30:12Z', id: 'Grüße-メール-📬' }],
    ['a moment with a fraction of a second', { receivedDateTime: '2026-12-14T09:30:12.4567891Z', id: 'an-id' }],
    ['the longest id', { receivedDateTime: '2026-12-14T09:30:12Z', id: 'A'.repeat(1_024) }],
  ])('carries %s unchanged', (_what, place) => {
    expect(readMessageCursor(messageCursor(place))).toEqual(place);
  });

  describe('cannot be read', () => {
    const cases: Array<[string, string]> = [
      ['when it is empty', ''],
      ['when it is no base64url', 'not a cursor!'],
      ['when it is base64 with padding', `${encode(['m', PLACE.receivedDateTime, 'ab'])}=`],
      ['when it holds no JSON', Buffer.from('not json', 'utf8').toString('base64url')],
      ['when it holds no list', encode({ receivedDateTime: PLACE.receivedDateTime, id: PLACE.id })],
      [
        'when it holds an object that only looks like a list',
        encode({ 0: 'm', 1: PLACE.receivedDateTime, 2: PLACE.id, length: 3 }),
      ],
      ['when it is the cursor of the folder list', folderCursor(PLACE.id)],
      ['when it names another list', encode(['x', PLACE.receivedDateTime, PLACE.id])],
      ['when a part is missing', encode(['m', PLACE.receivedDateTime])],
      ['when it has a part too many', encode(['m', PLACE.receivedDateTime, PLACE.id, 'more'])],
      ['when the moment is no text', encode(['m', 1_765_704_612_000, PLACE.id])],
      ['when the moment is no time', encode(['m', 'yesterday', PLACE.id])],
      ['when the moment is a date without a time', encode(['m', '2026-12-14', PLACE.id])],
      ['when the moment is not in UTC', encode(['m', '2026-12-14T09:30:12+01:00', PLACE.id])],
      ['when the moment is in UTC, written as an offset', encode(['m', '2026-12-14T09:30:12+00:00', PLACE.id])],
      ['when the moment names no zone', encode(['m', '2026-12-14T09:30:12', PLACE.id])],
      ['when the moment ends in a small z', encode(['m', '2026-12-14T09:30:12z', PLACE.id])],
      ['when the moment names no real day', encode(['m', '2026-13-45T09:30:12Z', PLACE.id])],
      ['when the moment names a day that its month does not have', encode(['m', '2026-02-30T09:30:12Z', PLACE.id])],
      ['when the moment names an hour that no day has', encode(['m', '2026-12-14T24:00:00Z', PLACE.id])],
      ['when the moment is in the year 0', encode(['m', '0000-01-01T00:00:00Z', PLACE.id])],
      ['when the moment carries more than a time', encode(['m', '2026-12-14T09:30:12Z,id.gt.0', PLACE.id])],
      ['when the moment has a line break after it', encode(['m', '2026-12-14T09:30:12Z\n', PLACE.id])],
      ['when the id is no text', encode(['m', PLACE.receivedDateTime, 7])],
      ['when the id is a list', encode(['m', PLACE.receivedDateTime, ['a']])],
      ['when the id is an object with a length', encode(['m', PLACE.receivedDateTime, { length: 2 }])],
      ['when the id is empty', encode(['m', PLACE.receivedDateTime, ''])],
      ['when the id is longer than any id', encode(['m', PLACE.receivedDateTime, 'A'.repeat(1_025)])],
      // Text that no database holds, so no id is it. A store that was asked for it could only fail.
      ['when the id holds a NUL', encode(['m', PLACE.receivedDateTime, 'a\u0000b'])],
      ['when the id holds half of a surrogate pair', encode(['m', PLACE.receivedDateTime, 'a\ud83db'])],
    ];

    test.each(cases)('%s', (_when, text) => {
      expect(readMessageCursor(text)).toBeNull();
    });
  });
});

describe('the cursor of the folder list', () => {
  test('gives back the id it was made from', () => {
    expect(readFolderCursor(folderCursor(PLACE.id))).toBe(PLACE.id);
  });

  test('does not expire: a hundred years on it still gives back its id (3.1)', () => {
    jest.useFakeTimers();
    try {
      const cursor = folderCursor(PLACE.id);

      jest.advanceTimersByTime(A_CENTURY_MS);

      expect(readFolderCursor(cursor)).toBe(PLACE.id);
    } finally {
      jest.useRealTimers();
    }
  });

  test('is text that a query can carry as it is', () => {
    expect(folderCursor('a/b+c=d&e f')).toMatch(/^[A-Za-z0-9_-]+$/);
  });

  test.each(['a/b+c=d&e f"g\'h,i(j)k%l\\m\n', 'Grüße-メール-📬', 'A'.repeat(1_024)])(
    'carries any id unchanged: %#',
    (id) => {
      expect(readFolderCursor(folderCursor(id))).toBe(id);
    },
  );

  describe('cannot be read', () => {
    const cases: Array<[string, string]> = [
      ['when it is empty', ''],
      ['when it is no base64url', 'not a cursor!'],
      ['when it holds no JSON', Buffer.from('not json', 'utf8').toString('base64url')],
      ['when it holds text alone', encode(PLACE.id)],
      ['when it holds an object that only looks like a list', encode({ 0: 'f', 1: PLACE.id, length: 2 })],
      ['when it is the cursor of the message list', messageCursor(PLACE)],
      ['when it names another list', encode(['x', PLACE.id])],
      ['when the id is missing', encode(['f'])],
      ['when it has a part too many', encode(['f', PLACE.id, 'more'])],
      ['when the id is no text', encode(['f', 7])],
      ['when the id is a list', encode(['f', ['a']])],
      ['when the id is empty', encode(['f', ''])],
      ['when the id is longer than any id', encode(['f', 'A'.repeat(1_025)])],
      ['when the id holds a NUL', encode(['f', 'a\u0000b'])],
      ['when the id holds half of a surrogate pair', encode(['f', 'a\ud83db'])],
    ];

    test.each(cases)('%s', (_when, text) => {
      expect(readFolderCursor(text)).toBeNull();
    });
  });
});

// What can be an id of the mirror (3.1). An id is opaque, so nearly any text can be one. The
// endpoints do not ask a store for text that cannot: an id in a path, in `folderId` or in a
// cursor is checked with this.
describe('isId', () => {
  test.each([
    ['a single letter', 'a'],
    ['the longest id', 'A'.repeat(1_024)],
    ['an id with a sign and a space', 'AQMkAD-with_a=sign and a space'],
    ['an id with characters of every kind', 'a/b+c=d&e f"g\'h,i(j)k%l\\m\n'],
    ['an id that is not ASCII', 'Grüße-メール'],
    ['a whole surrogate pair, which is one character', '\ud83d\udcec'],
    ['the name of a function file', 'index'],
  ])('%s can be an id', (_what, text) => {
    expect(isId(text)).toBe(true);
  });

  test.each<[string, unknown]>([
    ['empty text', ''],
    ['text that is longer than any id', 'A'.repeat(1_025)],
    ['a NUL, which Postgres stores in no text', '\u0000'],
    ['text that holds a NUL', 'a\u0000b'],
    ['text that ends in the first half of a surrogate pair', 'a\ud83d'],
    ['text that begins with the second half of a surrogate pair', '\udcecb'],
    ['the two halves of a surrogate pair the wrong way round', '\udcec\ud83d'],
    ['a number', 7],
    ['null', null],
    ['nothing', undefined],
    ['a list', ['a']],
    ['an object with a length', { length: 1 }],
  ])('%s cannot be one', (_what, value) => {
    expect(isId(value)).toBe(false);
  });
});

describe('what the module gives away', () => {
  test('the four functions of the cursors, and the check of an id', () => {
    expect(Object.keys(cursorModule).sort()).toEqual([
      'folderCursor',
      'isId',
      'messageCursor',
      'readFolderCursor',
      'readMessageCursor',
    ]);
  });
});
