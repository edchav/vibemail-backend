import crypto from 'node:crypto';

import { sameText } from '../../src/middleware/constant-time';

// The comparison that the callback uses for the `state` of a sign-in (CONTRACT.md 4.1) and the
// cron endpoint for its secret (4.9). That it takes the same time wherever two texts differ
// cannot be measured in a test. What a test can hold is how the comparison is made: both texts
// are hashed, and the two digests go to `timingSafeEqual`.

describe('sameText', () => {
  test.each<[string, string]>([
    ['two empty texts', ''],
    ['one character', 'a'],
    ['a header as the cron endpoint compares it', 'Bearer a-secret-of-some-length'],
    ['a text outside ASCII', 'ünïcödé 秘密'],
    ['a long text', 'x'.repeat(10_000)],
  ])('says of %s that they are the same', (_what, text) => {
    // Two strings of their own, not one string twice.
    expect(sameText(text, `${text.slice(0, 1)}${text.slice(1)}`)).toBe(true);
  });

  test.each<[string, string, string]>([
    ['another character', 'a', 'b'],
    ['the other case', 'a', 'A'],
    ['an empty text and one that is not', '', 'a'],
    ['a space at the end', 'a-secret', 'a-secret '],
    ['the last character missing', 'a-secret', 'a-secre'],
    ['the first character missing', 'a-secret', '-secret'],
    ['one character more among ten thousand', 'x'.repeat(10_000), 'x'.repeat(10_001)],
    // The same letter to a reader, and other text to the engine: composed, and in two parts.
    ['two ways to write one letter', '\u00e9', 'e\u0301'],
  ])('says of %s that they differ', (_what, one, other) => {
    expect(sameText(one, other)).toBe(false);
    expect(sameText(other, one)).toBe(false);
  });

  test('gives timingSafeEqual two digests of one length, whatever the lengths of the texts', () => {
    const compared = jest.spyOn(crypto, 'timingSafeEqual');

    const answers = [
      sameText('short', 'x'.repeat(5_000)),
      sameText('', 'x'),
      sameText('the same', 'the same'),
    ];

    expect(answers).toEqual([false, false, true]);
    // One comparison for each call. Compared directly, two texts of other lengths would make
    // `timingSafeEqual` throw, and a check of the length before it would end the comparison
    // early.
    expect(compared).toHaveBeenCalledTimes(3);
    for (const [one, other] of compared.mock.calls) {
      expect([one.byteLength, other.byteLength]).toEqual([32, 32]);
    }
  });
});
