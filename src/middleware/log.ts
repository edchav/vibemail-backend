/**
 * The engine's log (CONTRACT.md 3.7): one line of JSON for each event, on the console, where
 * Vercel collects it. A caller names the event and adds ids, types and counts. What the log may
 * hold of a failure is decided here and nowhere else, so that no token, no clientState and no
 * piece of a payload gets into it through the words of an error.
 */
import { ProviderError } from '../types/provider';

/** `info` is for what is no failure: the one line that the daily run ends with (5.13). */
export type LogLevel = 'info' | 'warn' | 'error';
export type LogFields = Record<string, string | number | boolean | null>;
/** A handler takes its log as an argument, so that a test can read what was written (7.2). */
export type Log = (level: LogLevel, event: string, fields?: LogFields) => void;

export const consoleLog: Log = (level, event, fields = {}) => {
  const line = JSON.stringify({ event, ...fields });
  if (level === 'error') {
    console.error(line);
  } else if (level === 'warn') {
    console.warn(line);
  } else {
    console.info(line);
  }
};

// The name of an error's class is a short word. Anything else is not a name.
const CLASS_NAME = /^[A-Za-z][A-Za-z0-9]{0,39}$/;
const LONGEST_MESSAGE = 300;

/**
 * What the log holds of a failure.
 * - A failure at the provider: the engine's code, with Graph's own code and request id (3.7).
 * - An `Error` of no other class: its words. The engine words those itself.
 * - An error of any other class: the name of the class alone. What the runtime or a library
 *   throws can quote the data it failed on.
 * - Anything else that was thrown: nothing of it.
 */
export function failureFields(error: unknown): LogFields {
  if (error instanceof ProviderError) {
    return {
      failure: error.code,
      providerCode: error.providerCode ?? null,
      providerRequestId: error.providerRequestId ?? null,
    };
  }
  if (!(error instanceof Error) || !CLASS_NAME.test(error.name)) {
    return { failure: 'unknown' };
  }
  if (error.name === 'Error' && Object.getPrototypeOf(error) === Error.prototype) {
    return { failure: 'Error', message: error.message.slice(0, LONGEST_MESSAGE) };
  }
  return { failure: error.name };
}
