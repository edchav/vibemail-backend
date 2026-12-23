/**
 * Errors as responses (CONTRACT.md 3.1, 3.4, 3.5). A handler throws a typed error, and the one
 * wrapper here turns it into a response in the error envelope. A failure at the provider is
 * answered under its own code. Any other failure becomes `500 INTERNAL_ERROR`. Every answer is
 * in words of the engine's own: no response carries a stack trace, SQL, a token or the text of
 * what failed.
 */
import { ProviderError } from '../types/provider';
import type { ProviderErrorCode } from '../types/provider';
import { consoleLog, failureFields } from './log';
import type { Log } from './log';

// Every code a JSON response can carry, with its status (3.5).
const STATUS_OF = {
  VALIDATION_ERROR: 400,
  PROVIDER_REJECTED: 400,
  UNAUTHENTICATED: 401,
  REAUTH_REQUIRED: 401,
  PROVIDER_FORBIDDEN: 403,
  MAILBOX_NOT_AVAILABLE: 403,
  MESSAGE_NOT_FOUND: 404,
  FOLDER_NOT_FOUND: 404,
  NOT_FOUND: 404,
  PAYLOAD_TOO_LARGE: 413,
  RATE_LIMITED: 429,
  INTERNAL_ERROR: 500,
  PROVIDER_UNAVAILABLE: 502,
  PROVIDER_TIMEOUT: 504,
} as const;

export type ErrorCode = keyof typeof STATUS_OF;

/** One problem of a request that failed validation. The path is empty for the body as a whole. */
export interface ErrorDetail {
  path: string;
  message: string;
}

export class ApiError extends Error {
  readonly code: ErrorCode;
  readonly status: number;
  /** One item for each problem of a `VALIDATION_ERROR`. Empty for every other code. */
  readonly details: ErrorDetail[];

  constructor(code: ErrorCode, message: string, details: ErrorDetail[] = []) {
    super(message);
    this.name = 'ApiError';
    this.code = code;
    this.status = STATUS_OF[code];
    this.details = details;
  }
}

/** The answer to a path or a method that the contract does not define (section 4). */
export const noSuchRoute = (): ApiError => new ApiError('NOT_FOUND', 'No such route.');

export function errorResponse(error: ApiError): Response {
  const envelope = {
    error: { code: error.code, message: error.message, details: error.details },
  };
  return new Response(JSON.stringify(envelope), {
    status: error.status,
    headers: { 'Content-Type': 'application/json; charset=utf-8' },
  });
}

// The codes that a provider can cause and a JSON response can carry. The two of a sign-in are
// not among them: they travel in a redirect (4.1).
type ProviderResponseCode = Extract<ProviderErrorCode, ErrorCode>;

// What a caller is told of a failure at the provider. The words are written here and not taken
// from the error, so that nothing a provider puts into its message can reach a caller (3.1).
const PROVIDER_FAILURES: Record<ProviderResponseCode, string> = {
  REAUTH_REQUIRED: 'The mail provider no longer honours the sign-in of this account. Sign in again.',
  PROVIDER_REJECTED: 'The mail provider did not accept the request.',
  PROVIDER_FORBIDDEN: 'The mail provider does not allow this operation for the account.',
  MAILBOX_NOT_AVAILABLE: 'The mailbox cannot be used through the mail provider.',
  PAYLOAD_TOO_LARGE: 'The request is too large for the mail provider.',
  RATE_LIMITED: 'The mail provider is limiting the requests of this mailbox.',
  PROVIDER_UNAVAILABLE: 'The mail provider failed or could not be reached.',
  PROVIDER_TIMEOUT: 'The mail provider did not answer within 10 seconds.',
};

/**
 * The answer for an account that needs a new sign-in (3.2, A14). The words are the same
 * whether the provider has just refused the account or the store says that it did before.
 */
export const reauthRequired = (): ApiError =>
  new ApiError('REAUTH_REQUIRED', PROVIDER_FAILURES.REAUTH_REQUIRED);

const isProviderResponseCode = (code: ProviderErrorCode): code is ProviderResponseCode =>
  Object.prototype.hasOwnProperty.call(PROVIDER_FAILURES, code);

/** The answer to a failure at the provider (3.4), or null when no response has a code for it. */
function providerFailureResponse(error: ProviderError): Response | null {
  if (!isProviderResponseCode(error.code)) {
    return null;
  }
  const response = errorResponse(new ApiError(error.code, PROVIDER_FAILURES[error.code]));
  if (error.code === 'RATE_LIMITED' && error.retryAfter !== null) {
    try {
      // Copied as the provider sent it (3.4).
      response.headers.set('Retry-After', error.retryAfter);
    } catch {
      // Not a value that a header can hold. The answer goes out without it.
    }
  }
  return response;
}

/** A handler as a function file exports it (8.5). */
export type Handler = (request: Request) => Promise<Response>;

/**
 * Answers for a handler that throws. A typed error is not logged. A failure at the provider is,
 * with the provider's code and its id for the request (3.7), and so is any other failure.
 */
export function withErrors(handler: Handler, log: Log = consoleLog): Handler {
  return async (request) => {
    try {
      return await handler(request);
    } catch (error) {
      if (error instanceof ApiError) {
        return errorResponse(error);
      }
      const answer = error instanceof ProviderError ? providerFailureResponse(error) : null;
      if (answer !== null) {
        log('warn', 'provider-failed', failureFields(error));
        return answer;
      }
      log('error', 'request-failed', failureFields(error));
      return errorResponse(
        new ApiError('INTERNAL_ERROR', 'The engine could not handle the request.'),
      );
    }
  };
}
