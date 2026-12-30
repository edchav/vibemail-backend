/**
 * The sealed token cache as CONTRACT.md 3.3 describes it, written for the tests without any of
 * the engine's code: AES-256-GCM, a 12-byte IV, the additional authenticated data
 * `<account id>:token-cache`, and the text `v1.<iv>.<ciphertext>.<tag>` with each part
 * base64url. A test that opens what the engine sealed therefore checks the format itself.
 */
import { createCipheriv, createDecipheriv, randomBytes } from 'node:crypto';

const associatedData = (accountId: string): Buffer =>
  Buffer.from(`${accountId}:token-cache`, 'utf8');

export function openSealedTokenCache(
  sealed: string,
  accountId: string,
  keyInBase64: string,
): string {
  const parts = sealed.split('.');
  if (parts.length !== 4 || parts[0] !== 'v1') {
    throw new Error('Not a sealed token cache.');
  }
  const [, iv, ciphertext, tag] = parts.map((part) => Buffer.from(part, 'base64url'));
  const decipher = createDecipheriv('aes-256-gcm', Buffer.from(keyInBase64, 'base64'), iv);
  decipher.setAAD(associatedData(accountId));
  decipher.setAuthTag(tag);
  return Buffer.concat([decipher.update(ciphertext), decipher.final()]).toString('utf8');
}

export function sealTokenCache(plaintext: string, accountId: string, keyInBase64: string): string {
  const iv = randomBytes(12);
  const cipher = createCipheriv('aes-256-gcm', Buffer.from(keyInBase64, 'base64'), iv);
  cipher.setAAD(associatedData(accountId));
  const ciphertext = Buffer.concat([cipher.update(plaintext, 'utf8'), cipher.final()]);
  return ['v1', iv, ciphertext, cipher.getAuthTag()]
    .map((part) => (typeof part === 'string' ? part : part.toString('base64url')))
    .join('.');
}

/** The parts of MSAL's serialised cache that the tests look at. */
export interface SerializedTokenCache {
  Account: Record<string, Record<string, unknown>>;
  IdToken: Record<string, { secret: string }>;
  AccessToken: Record<string, { secret: string; target: string }>;
  RefreshToken: Record<string, { secret: string }>;
  AppMetadata: Record<string, Record<string, unknown>>;
}

export function parseTokenCache(text: string): SerializedTokenCache {
  return JSON.parse(text) as SerializedTokenCache;
}

/** The tokens a serialised cache holds, by kind. */
export function tokensIn(text: string): {
  accessTokens: string[];
  refreshTokens: string[];
  idTokens: string[];
} {
  const cache = parseTokenCache(text);
  const secrets = (section: Record<string, { secret: string }>): string[] =>
    Object.values(section).map((entry) => entry.secret);
  return {
    accessTokens: secrets(cache.AccessToken),
    refreshTokens: secrets(cache.RefreshToken),
    idTokens: secrets(cache.IdToken),
  };
}
