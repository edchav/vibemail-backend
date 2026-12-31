/**
 * Text as Postgres can hold it. Neither a `text` column nor `jsonb` takes the character U+0000 or
 * one half of a surrogate pair, and JSON can carry both.
 *
 * The contract does not say what becomes of them (6.1). Refusing is no way out: messages are stored
 * up to 50 at a time (6.8), so one such character in one message would keep the other 49 out of the
 * mirror, each time the sync came to it. Each of them is therefore stored as U+FFFD, the character
 * that stands for one that could not be shown.
 */

// With the flag `u` a whole pair is one character, so only a half on its own is a surrogate.
const NOT_STORABLE = /[\u0000\p{Surrogate}]/gu;

export function storableText(text: string): string;
export function storableText(text: string | null): string | null;
export function storableText(text: string | null): string | null {
  return text === null ? null : text.replace(NOT_STORABLE, '\uFFFD');
}
