import { takeNetworkAttempts } from './no-network';

// Not a test of the engine, and no file of `npm test`: tests/unit/no-network.test.ts starts a
// Jest of its own on this file, with jest.config.js, and reads its report. The first test below
// has to fail there, although its own code lets the refused call pass: that is what tests/setup.ts
// is for. The host ends in `.invalid`, a name that never resolves.

test('swallows the refusal of a call to another machine', async () => {
  await fetch('https://graph.microsoft.com.invalid/v1.0/me').catch(() => undefined);
});

test('comes after it, and is not failed for it', () => {
  expect(takeNetworkAttempts()).toEqual([]);
});
