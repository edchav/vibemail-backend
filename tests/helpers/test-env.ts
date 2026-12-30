/**
 * The variables of CONTRACT.md 8.1 as a test sets them: every required one, with a value the
 * engine accepts. Nothing here is a real credential, and the keys are made anew for every call,
 * so that none is written down anywhere.
 */
import { randomBytes } from 'node:crypto';

export const TEST_CLIENT_ID = '11111111-2222-4333-8444-555555555555';
export const TEST_CLIENT_SECRET = 'client-secret-of-the-test-app';
export const TEST_REDIRECT_URI = 'http://localhost:3000/api/v1/auth/microsoft/callback';
export const TEST_WEBHOOK_URL = 'https://engine.example.com/webhook/graph';
/** A page of the UI, with a path, so that a test can tell the page from its origin. */
export const TEST_FRONTEND_URL = 'https://mail.example.com/app';
export const TEST_FRONTEND_ORIGIN = 'https://mail.example.com';

export type TestEnv = Record<string, string | undefined>;

export function testEnv(changes: TestEnv = {}): TestEnv {
  return {
    MICROSOFT_CLIENT_ID: TEST_CLIENT_ID,
    MICROSOFT_CLIENT_SECRET: TEST_CLIENT_SECRET,
    MICROSOFT_TENANT: 'consumers',
    MICROSOFT_REDIRECT_URI: TEST_REDIRECT_URI,
    GRAPH_WEBHOOK_URL: TEST_WEBHOOK_URL,
    CRON_SECRET: randomBytes(24).toString('base64url'),
    SUPABASE_URL: 'https://the-test-project.supabase.co',
    SUPABASE_SERVICE_ROLE_KEY: `key-of-the-test-project-${randomBytes(12).toString('hex')}`,
    JWT_SECRET: randomBytes(32).toString('base64'),
    ENCRYPTION_KEY: randomBytes(32).toString('base64'),
    FRONTEND_URL: TEST_FRONTEND_URL,
    ...changes,
  };
}
