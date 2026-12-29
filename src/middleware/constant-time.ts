/**
 * A comparison in constant time, for a value that an outsider must not be able to guess piece by
 * piece: the `state` of a sign-in (CONTRACT.md 4.1) and the secret of the cron endpoint (4.9).
 */
import { createHash, timingSafeEqual } from 'node:crypto';

/**
 * Whether two texts are the same, in a time that does not depend on where they differ. Both are
 * hashed first, so that two values of one length are compared: no difference ends the
 * comparison early, not even one in length. The hashing itself takes as long as each text is.
 */
export function sameText(one: string, other: string): boolean {
  const digest = (text: string): Buffer => createHash('sha256').update(text, 'utf8').digest();
  return timingSafeEqual(digest(one), digest(other));
}
