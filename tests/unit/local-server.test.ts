import { randomUUID } from 'node:crypto';
import { createServer, request as httpRequest } from 'node:http';
import type { RequestOptions, Server } from 'node:http';
import { connect, Server as NetServer } from 'node:net';
import type { AddressInfo } from 'node:net';
import { networkInterfaces } from 'node:os';
import { join } from 'node:path';

import { FUNCTIONS, portOf } from '../../scripts/dev';
import { start } from '../../scripts/local-server';
import type { Functions } from '../../scripts/local-server';
import type { Handler } from '../../src/middleware/error';
import { createApiWorld } from '../helpers/api-world';
import { FUNCTION_FILES } from '../helpers/http-server';
import { filesBelow, ROOT, textOf } from '../helpers/repository';

// The local server (CONTRACT.md 8.5, D37), which runs the engine on the owner's machine. How it
// routes a request is tested in `api-http.test.ts`, whose requests all go through it. Here are the
// things that those tests cannot show, because they start no server of their own: what reaches a
// function to the letter, what the server answers by itself, and where it listens. What it serves
// from the real function files is shown in `function-files.test.ts`.

const WEBHOOK = '/webhook/graph';
const FOLDERS = '/api/v1/folders';

let servers: Server[] = [];

afterEach(async () => {
  await Promise.all(
    servers.map((server) => {
      server.closeAllConnections();
      return new Promise((closed) => server.close(closed));
    }),
  );
  servers = [];
});

const addressOf = (server: Server): AddressInfo => server.address() as AddressInfo;

/** Starts the server with these functions, and with an empty answer from every other. Gives its port. */
async function started(functions: Functions = {}, port = 0): Promise<number> {
  const empty: Handler = async () => new Response(null, { status: 204 });
  const every = Object.fromEntries(FUNCTION_FILES.map(([file]) => [file, functions[file] ?? empty]));
  const opened = await start({ root: ROOT, functions: every }, port);
  servers.push(...opened);
  return addressOf(opened[0]).port;
}

/** A request by Node's own client, which sends the path and the body as they are written here. */
const ask = (options: RequestOptions, pieces: Buffer[] = []): Promise<{ status: number; text: string }> =>
  new Promise((resolve, reject) => {
    const asking = httpRequest({ host: '127.0.0.1', agent: false, ...options }, (response) => {
      const chunks: Buffer[] = [];
      response.on('data', (chunk: Buffer) => chunks.push(chunk));
      response.on('end', () => {
        resolve({ status: response.statusCode ?? 0, text: Buffer.concat(chunks).toString('utf8') });
      });
    });
    asking.on('error', reject);
    pieces.forEach((piece) => asking.write(piece));
    asking.end();
  });

describe('what reaches a function', () => {
  // Microsoft writes the spaces of its token as `+`. `vercel dev` made `%2B` of them, and the
  // handshake failed. That is why the engine has a server of its own (D37).
  test('the handshake is answered with the text of the token that Microsoft sent, its spaces included (4.8)', async () => {
    const written = jest.spyOn(console, 'error');
    const port = await started({ 'api/webhook/graph.ts': createApiWorld().handlers.webhook });
    const id = randomUUID();

    const answer = await ask({
      port,
      method: 'POST',
      path: `${WEBHOOK}?validationToken=Validation%3a+Testing+client+application+reachability+for+subscription+Request-Id%3a+${id}`,
      headers: { 'content-type': 'text/plain; charset=utf-8', 'content-length': 0 },
    });

    expect(answer).toEqual({
      status: 200,
      text: `Validation: Testing client application reachability for subscription Request-Id: ${id}`,
    });
    expect(written).not.toHaveBeenCalled();
  });

  test('the path and the query arrive to the letter', async () => {
    const telling: Handler = async ({ url }) => new Response(url);
    const port = await started({ 'api/v1/messages/item.ts': telling });
    const sent = '/api/v1/messages/AQMk%2Bab%2Fc=?a=1+2&b=%2B&c=%20&d=%3a&empty=&bare';

    const answer = await ask({ port, path: sent });

    expect(answer.text).toBe(`http://localhost${sent}`);
  });

  // `vercel dev` answered a body in chunks with a `500` of its own (8.5).
  test.each<[string, Record<string, string>]>([
    ['with its length', { 'content-length': '7' }],
    ['in chunks', { 'transfer-encoding': 'chunked' }],
  ])('a body that is sent %s arrives unchanged, byte for byte', async (_how, headers) => {
    const telling: Handler = async (asked) =>
      new Response(Buffer.from(await asked.arrayBuffer()).toString('hex'));
    const port = await started({ 'api/webhook/graph.ts': telling });

    // Bytes that are no text in UTF-8, and a line break of each kind.
    const answer = await ask({ port, method: 'POST', path: WEBHOOK, headers }, [
      Buffer.from([0x00, 0xff, 0xc3]),
      Buffer.from([0x28, 0x0d, 0x0a, 0x0a]),
    ]);

    expect(answer).toEqual({ status: 200, text: '00ffc3280d0a0a' });
  });
});

describe('what the server answers by itself', () => {
  // The tunnel makes the server reachable from outside (8.2). A body without an end must not fill
  // the memory of the machine.
  test('a body over 4.5 MB is refused with a 413 that has no envelope, as Vercel refuses it (3.6)', async () => {
    const taken: number[] = [];
    const counting: Handler = async (asked) => {
      taken.push((await asked.arrayBuffer()).byteLength);
      return new Response(null, { status: 204 });
    };
    const port = await started({ 'api/webhook/graph.ts': counting });
    const most = 4.5 * 1024 * 1024;
    const post = { port, method: 'POST', path: WEBHOOK };

    const atTheLimit = await ask(post, [Buffer.alloc(most)]);
    const overIt = await ask(post, [Buffer.alloc(most), Buffer.alloc(1)]);

    expect(atTheLimit.status).toBe(204);
    expect(overIt).toEqual({ status: 413, text: 'The request body is over 4.5 MB.' });
    expect(taken).toEqual([most]);
  });

  test('a function that throws is answered 500 without a word of what failed, and the next request is served', async () => {
    const written = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    const port = await started({
      'api/webhook/graph.ts': async () => {
        throw new TypeError('the words of the failure');
      },
    });

    const failed = await ask({ port, method: 'POST', path: WEBHOOK });
    const next = await ask({ port, path: FOLDERS });

    expect(failed).toEqual({ status: 500, text: 'The function failed. The log names the failure.' });
    // The log holds of it what the engine's own log would (3.7).
    expect(written.mock.calls).toEqual([['{"event":"function-failed","failure":"TypeError"}']]);
    expect(next.status).toBe(204);
  });

  test('a caller that goes away in the middle of its body is no failure, and the next request is served', async () => {
    const written = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    const asked: string[] = [];
    const port = await started({
      'api/webhook/graph.ts': async ({ url }) => {
        asked.push(url);
        return new Response(null, { status: 204 });
      },
    });
    const [server] = servers;
    const left = new Promise<void>((closed) => {
      server.once('connection', (socket) => socket.once('close', () => closed()));
    });

    // Ten bytes are announced, and three are sent.
    const caller = connect(port, '127.0.0.1', () => {
      caller.write(`POST ${WEBHOOK} HTTP/1.1\r\nHost: localhost\r\nContent-Length: 10\r\n\r\nabc`, () => {
        caller.destroy();
      });
    });
    await left;
    const next = await ask({ port, path: FOLDERS });

    expect(next.status).toBe(204);
    expect(asked).toEqual([]);
    expect(written).not.toHaveBeenCalled();
  });
});

describe('where the server listens', () => {
  /** The addresses of `localhost` that this machine has. Not every machine has the second. */
  const own = ['127.0.0.1', '::1'].filter((address) =>
    Object.values(networkInterfaces()).some((entries) => entries?.some((entry) => entry.address === address)),
  );

  // Some callers try both addresses of `localhost`, and some only the first.
  test('at every address of localhost and at no other, at one port', async () => {
    const port = await started();

    expect(servers.map(addressOf).map(({ address }) => address)).toEqual(own);
    expect(servers.map((server) => addressOf(server).port)).toEqual(own.map(() => port));
    for (const host of own) {
      expect((await ask({ host, port, path: FOLDERS })).status).toBe(204);
    }
  });

  test('on a machine without the second address, at the first alone', async () => {
    const listen = NetServer.prototype.listen as (this: NetServer, ...given: unknown[]) => NetServer;
    jest.spyOn(NetServer.prototype, 'listen').mockImplementation(function (this: NetServer, ...given: unknown[]) {
      if ((given[0] as { host?: string }).host !== '::1') {
        return listen.apply(this, given);
      }
      const missing = Object.assign(new Error('listen EADDRNOTAVAIL'), { code: 'EADDRNOTAVAIL' });
      process.nextTick(() => this.emit('error', missing));
      return this;
    });

    const port = await started();

    expect(servers.map(addressOf).map(({ address }) => address)).toEqual(['127.0.0.1']);
    expect((await ask({ port, path: FOLDERS })).status).toBe(204);
  });

  test.each(own)('a port that another program has at %s is an error, and nothing stays open', async (address) => {
    const other = createServer();
    await new Promise<void>((listening) => {
      other.listen(0, address, listening);
    });
    try {
      const { port } = addressOf(other);

      await expect(started({}, port)).rejects.toThrow(`EADDRINUSE: address already in use ${address}:${port}`);

      for (const free of own.filter((candidate) => candidate !== address)) {
        await expect(ask({ host: free, port, path: FOLDERS })).rejects.toThrow('ECONNREFUSED');
      }
    } finally {
      await new Promise((closed) => other.close(closed));
    }
  });
});

describe('npm run dev', () => {
  test('serves every file of api/, and gives each path the handler of its own file', async () => {
    expect(Object.keys(FUNCTIONS).sort()).toEqual(filesBelow('api').sort());

    for (const [file, handler] of Object.entries(FUNCTIONS)) {
      const loaded = (await import(join(ROOT, file))) as { default: { fetch: Handler } };
      expect(handler).toBe(loaded.default.fetch);
    }
  });

  test.each<[string, Record<string, string>, number]>([
    ['no PORT', {}, 3000],
    ['an empty PORT', { PORT: '' }, 3000],
    ['a PORT', { PORT: '4321' }, 4321],
  ])('with %s, the port is the one of 8.5', (_what, env, port) => {
    expect(portOf(env)).toBe(port);
  });

  test('compiles the engine, then starts the server with the variables of .env (8.1)', () => {
    const { scripts } = JSON.parse(textOf('package.json')) as { scripts: Record<string, string> };

    expect(scripts.build).toBe('npx tsc');
    expect(scripts.dev).toBe('npm run build && node --env-file=.env dist/scripts/dev.js');
  });

  test.each(['tsconfig.json', 'tsconfig.test.json'])('%s covers the folder of the server', (file) => {
    const { include } = JSON.parse(textOf(file)) as { include: string[] };

    expect(include).toEqual(expect.arrayContaining(['src/**/*', 'api/**/*', 'scripts/**/*']));
  });
});
