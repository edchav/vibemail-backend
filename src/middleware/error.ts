/**
 * Errors as responses (CONTRACT.md 3.1, 3.5). A handler throws a typed error, and the one wrapper
 * here turns it into a response in the error envelope. Any other failure becomes
 * `500 INTERNAL_ERROR` in words of the engine's own: no response carries a stack trace, SQL or
 * the text of what failed.
 */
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

export function errorResponse(error: ApiError): Response {
  const envelope = {
    error: { code: error.code, message: error.message, details: error.details },
  };
  return new Response(JSON.stringify(envelope), {
    status: error.status,
    headers: { 'Content-Type': 'application/json; charset=utf-8' },
  });
}

/** A handler as a function file exports it (8.5). */
export type Handler = (request: Request) => Promise<Response>;

/** Answers for a handler that throws. Only a failure that is not a typed error is logged. */
export function withErrors(handler: Handler, log: Log = consoleLog): Handler {
  return async (request) => {
    try {
      return await handler(request);
    } catch (error) {
      if (error instanceof ApiError) {
        return errorResponse(error);
      }
      log('error', 'request-failed', failureFields(error));
      return errorResponse(
        new ApiError('INTERNAL_ERROR', 'The engine could not handle the request.'),
      );
    }
  };
}
