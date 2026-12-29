# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

The sections from "What this project is" to "Coding conventions" are the owner's rules, dictated on 2026-12-15. Lines that start with "Note:" were added when the rules were checked against the documentation and the installed packages. Numbers in parentheses are sections of [CONTRACT.md](CONTRACT.md).

## What this project is

VibeMail Engine is a data liberation sync engine. It extracts Outlook mail via Microsoft Graph (OAuth2, delegated, personal Microsoft account) into Supabase, exposes a REST API at `/api/v1`, and is deployed to Vercel serverless functions.

Note: its client is the VibeMail web UI, which is built separately (1).

Note: the project is built alongside a course, whose finished backend is [JacintoDesign/vibemail-backend](https://github.com/JacintoDesign/vibemail-backend). It does for Gmail what this engine does for Outlook. The folder layout here follows it. Look there before you add a folder or a script, and give the reason wherever this project differs (D29 in 10.1).

## Stack

Node 26, TypeScript strict mode, `@azure/msal-node`, `@microsoft/microsoft-graph-client`, the Supabase JS client, Jest with supertest, Vercel.

Note: the owner first named Node 20 and then agreed to 26, because Vercel no longer accepts 20 and the Supabase and Graph clients need 22 or later (D13 in 10.1).

Note: TypeScript 7 is the only TypeScript version (D30). `ts-jest` does not run on it, so `@swc/jest` compiles the tests. It does not check types, so a passing test can still contain a type error. The type check has to cover `tests/` as well.

## The two-session architecture

- The **server logic session** works on the `main` branch and owns `src/` and `api/`.
- The **schema session** works on the `schema` branch and owns `supabase/` and the file `src/types/database.ts`.

Note: the owner first named `migrations/` and `types/`. The migrations are in `supabase/migrations/` instead, because the Supabase CLI reads them from no other folder (D26 in 10.1). The generated types are in `src/types/database.ts`, where the course has them, and that is the only file in `src/` that the schema session writes (D28). The contract gives every other file, such as `tests/`, `package.json` and `vercel.json`, to the server logic session. The schema session leaves them alone (7.1).

## Sequencing rule

The schema session cannot be merged until the server logic tests pass.

## Never-do rules

- Never use `any` as a TypeScript type.
- Never poll Graph for new messages. Use change-notification webhooks. (Delta fetches triggered by a notification are allowed.)
- Never store OAuth access or refresh tokens in plaintext, and always persist the rotated refresh token after every refresh.
- Never call Graph except through the token layer (MSAL plus the Supabase token store) that handles refresh.
- Never write to `src/db/` from the schema session.
- Never merge the schema session before `npm test` exits 0.
- Never hardcode credentials.
- Never skip the webhook `validationToken` handshake or the `clientState` check.
- Never let a subscription expire. Renewal runs from the cron endpoint.

Note: there is one case the engine cannot prevent. When Microsoft no longer honours an account's grant, there is no token to renew its subscription with. That subscription runs out, and the next sign-in creates a new one (5.13).

## Coding conventions

- All errors use the CONTRACT.md error envelope shape (3.1).
- Cursor-based pagination on all list endpoints.
- `/api/v1` base path on all client endpoints.
- JWT Bearer token authentication on all endpoints except the OAuth callback.
- The Graph webhook endpoint lives at `/webhook/graph`, not under `/api/v1`.

Note: three more routes cannot carry a user's JWT and are authenticated in their own way. The login route that starts sign-in is public, because the user has no JWT yet. The webhook is called by Microsoft and is checked by `clientState`. The cron endpoint is called by Vercel and is checked by `CRON_SECRET`.

## The contract and the build sequence

- [CONTRACT.md](CONTRACT.md) is the specification for everything the rules above do not settle. Only the owner changes it. If something cannot be built as written, stop and tell the owner.
- [build_sequence.md](build_sequence.md) lists the eight units of the build in order, with one check each. The owner confirms a unit's check before the next unit starts.

The contract is about 1,700 lines long, so read the sections a task needs: 3 for any endpoint or call to Microsoft, 4 for the endpoint itself, 5 for anything that changes the stored mail, 6 for anything that touches the database, 7 and 8.1 to 8.4 before starting a build session, and 8.5 for the function files and `vercel.json`. Section 10 gives the reason for each choice.

## State of the repository, 2026-12-28

The source code so far is the provider interface of unit 1 (the types in `src/types/`), and most of units 2 to 6. Of unit 2: the sign-in with Microsoft and the token layer (`src/providers/graph/auth.ts`) with the account store they use (`src/db/accounts.ts`), the JWT (`src/middleware/jwt.ts`), the login route and the callback with the cookie of a sign-in attempt (`src/auth/`), the reader of the variables in 8.1 (`src/middleware/config.ts`), and the answer to unknown paths (`src/middleware/not-found.ts`). Of unit 3: the sync of folders and messages (`src/sync/`), the five methods of the mailbox that read and the one that marks a message read (`src/providers/graph/mailbox.ts`, and `normalize.ts`, which turns Graph's JSON into the engine's shapes), the stores for the sync state, the folders and the messages (`src/db/sync-states.ts`, `folders.ts` and `messages.ts`), and the read endpoints with mark-as-read (`src/read/`, which also holds the cursors of the two lists). Of unit 4: the subscription (`src/sync/subscription.ts`, with the four methods of the mailbox that create, renew, list and stop one), the webhook's handler (`src/webhook/graph.ts`), what the sync does with a delivery (`src/sync/notifications.ts`), and the store of deliveries (`src/db/webhook-deliveries.ts`). Of unit 5: the daily run over every account and the handler of the cron endpoint (`src/cron/maintenance.ts`), what the run does for one account (`runDailySteps` in `src/sync/index.ts`), the list of the accounts that the run goes through (`listIds` in `src/db/accounts.ts`), and the schedule in `vercel.json`. Of unit 6: the logic of the send endpoint (`src/send/index.ts`, which checks the request against 4.3), with the method of the mailbox that sends. Mailbox setup and the catch-up have their subscription steps, and a catch-up looks for deliveries that were cut off. The refresh script of unit 2 (7.7) is not written.

What the endpoints share is in `src/middleware/`: reading a body, which an endpoint that takes a JWT has to be sent as `application/json` (3.1); the two envelopes; the wrapper that answers a failure at the provider under its own code, with `Retry-After` on a `429` (3.4); the log; the comparison of two texts in constant time, for the `state` of a sign-in and for the secret of the cron endpoint; the work that follows an answer; and `endpoint.ts`, which gives every endpoint with a JWT its preflight, its method check, its JWT check and its headers for cross-origin calls (3.2). `src/handlers.ts` builds the eight handlers of 8.5 from the variables of the process, the stores, `fetch` and `waitUntil` (7.2). It is the only file that imports the Graph provider (`src/providers/graph/index.ts`), and it reads the variables at the first request that needs them (8.1). Outside `src/providers/` no other file imports from the provider, but for one type that the reader of the variables takes from the token layer, and no file imports a package of Microsoft. A test holds both. Every function looks first at the path it is asked at, and answers any other path as `api/not-found.ts` does. The login route, the callback, the folder list and the cron endpoint have one path each. The webhook has two: `/webhook/graph`, and the path of its file, `/api/webhook/graph` (8.5). The two function files of the messages get one handler, which answers the path of the list and the path of one message, whichever file the platform asks: so `/api/v1/messages/index` is the message with the id `index`, as section 4 has it. The cron endpoint looks at the method first, then at the settings, then at the secret: another method is answered `404`, settings that cannot be read `500`, and an `Authorization` header that is not `Bearer <CRON_SECRET>` to the letter `401`. A failure on one account, at the provider or in the store, is logged and counted, and never becomes the answer (A24). The reader of the variables takes a value as it is written (8.1): white space around it or a control character in it makes it malformed, and so does an address that is not in ASCII or has no `//` after its scheme, and a `CRON_SECRET` that is not in ASCII: only ASCII is sure to arrive in a header as it is written. `src/auth/`, `src/read/` and `src/handlers.ts` are in neither the contract's list of folders (3) nor the course's layout, where this logic is inside the function files. `src/cron/maintenance.ts` holds the handler of its endpoint too, where the course's `src/cron/renewWatch.ts` holds the job alone. The header of each file gives the reason (D29).

Every store exists in memory only (`accounts.memory.ts`, `mirror.memory.ts`, `webhook-deliveries.memory.ts`): its version on Supabase waits for the tables, and the comments of its interface say what that version has to heed. One thing more holds for all of them: the log takes the words of a plain `Error` as they are (`failureFields` in `src/middleware/log.ts`), so a store on Supabase words its own errors and puts the database's message into none, because that message can quote a row (3.7). So `api/` holds one function file, `api/not-found.ts`, which needs no store. Each of the other seven that 8.5 lists for units 2 to 6 will be a few lines: it gives `createHandlers` the variables of the process, the stores on Supabase, `fetch` and `waitUntil`, and exports one handler as `{ fetch }`. They wait for those stores and for `@vercel/functions`. A store in memory never goes behind a function file: every instance of a function would hold a mailbox of its own, and lose it. What a function file gives as `stores` sends nothing to the database when it is called: the handlers ask for the stores before the cron endpoint has checked its secret, and nothing may be read for a wrong one (4.9). `vercel.json` has the final form of 8.5, with the schedule of the daily run, and `public/` holds `robots.txt`. The schedule names a path whose function file is not written: a deployment made in this state would have Vercel call the path once a day, and the last rewrite would answer `404 NOT_FOUND`. By Vercel's documentation of Schedules, the `CRON_SECRET` that a schedule sends is the one its deployment had when it became current, so a secret that is set or changed later reaches the schedule only with the next deployment. That has not been tried.

The tests are in `tests/unit/`, and what they share is in `tests/helpers/`: the fake Microsoft, the fake Graph, the worlds that a test of the provider, of the sync, of the webhook, of the daily run or of an endpoint starts from (a test of the send handler builds its own on the provider's), the suites that every version of a store has to pass, the sealed token cache as a test writes and opens it without the engine's code, and `http-server.ts`. That helper puts the handlers behind a local server at the paths of 8.5, with the rewrites of `vercel.json`, so that supertest can call them. It routes as Vercel's documentation says Vercel does, by the path that the function is handed. Its tests therefore show that the engine answers rightly if Vercel routes that way, and not that Vercel does: the stub check of 8.5 has not been run (see the last line below). When it runs, it should also ask a function at the path of its file with the ending `.ts` and with a slash at the end, and at a path with `//`, `..` or a backslash in it. The client has to send such a path as it is written: curl resolves `..` unless it is given `--path-as-is`. What Vercel does with those is not known. The stub should also print the method, the address and the names of the headers of a call made by `vercel schedules invoke maintenance --local`: the cron function answers at its exact path alone, and what the scheduler hands a function has not been seen. The code of the installed CLI (69.2.0) shows what its local scheduler sends to a path: `POST` unless the schedule names another method, `user-agent: vercel-cron/1.0`, `x-vercel-cron-schedule`, headers that start with `ce-`, and `Authorization: Bearer <CRON_SECRET>` when the variable is set.

`docs/` holds `vibemail-api.postman_collection.json`, the requests of section 4 for the Postman app: a folder for each endpoint, with one or more happy paths and a request for each of its error codes, and a last folder for any other path or method. The course keeps a file of this name there. The contract names neither the folder nor the file. `tests/unit/postman-collection.test.ts` sends every request of the file to the handlers and compares each answer that a description shows in a block of JSON with what the engine answers. A change to a path, a code or the message of an error therefore has to be made in the collection too. Most sentences of the descriptions are held by no test (its header says which parts are). Read them against section 4 when the contract or the engine changes. The file is kept by hand, and the test allows it only the keys that it has. An export from the Postman app adds others by its format, so it would not pass as it comes (no export was made to see this). One part of the file waits for a later step. Its description says that no endpoint is served yet: when the seven function files are written, that paragraph goes, and the test holds the note for exactly as long as it is true. On 2026-12-28 the Postman app turned the collection into YAML files of its own, in `docs/VibeMail API/`, and the JSON file was gone afterwards. It was put back, because the test reads it. The YAML files are not in git and have not followed the JSON file since: their folder of the cron endpoint still says that the endpoint is not built. `.gitignore` names their folder and the two others that the app wrote, `.postman/` and `postman/`. The second holds an environment file. Its values can be secrets, and the server logic session has not read them. Newman has not run the collection.

Commit `c543970` added dependencies and configuration. Most of what follows is settled by unit 1 (7.7). Remove a line from this section once it is.

- The rest of the intended layout exists only as empty folders in the owner's working copy, because git does not track empty folders: `api/v1/auth/microsoft/`, `api/v1/messages/`, `api/webhook/` and `api/cron/`; and `tests/integration/`. There is also `src/providers/imap/`, although Graph is the only provider the contract builds (7.6).
- `.env.example` and the table in 8.1 use the same names. The file still lacks `ALLOWED_EMAILS` and the three `TEST_SUPABASE_…` variables, and it lists one that the engine does not read: `GRAPH_WEBHOOK_CLIENT_STATE` is a single fixed value, while each subscription gets its own random one (5.4).
- `.gitignore` covers `.env` but not `.env.local`, and its fifth line is a stray `EOF`. Widen it before anything writes secrets to that file. It names `.vercel/`, which has to stay out of git (8.5), on its fourth line, and `.vercel` on its sixth.
- There is no linter. `@vercel/functions`, which provides `waitUntil`, is not installed.
- The `dev` script cannot run. There is no `src/index.ts`, and `ts-node` does not run on TypeScript 7. The course has the same line and does not use it either. Use `npx vercel dev`.
- `typeRoots` in `tsconfig.json` is there because of a fault in Vercel's builder, which does not find the Node types without it (TS2688, [open at Vercel](https://github.com/vercel/vercel/issues/17846)). Keep it until that is fixed.
- `vercel dev` and `vercel build` stopped on the owner's machine with `EPERM: operation not permitted, symlink`, because Windows Developer Mode was off (8.2). Only the owner changes Windows settings. On 2026-12-28 a symlink could be made there, and the working tree had a `.vercel/` folder with the `project.json` of a linked project and a `dev` folder. The server logic session did neither, has not run `vercel dev` or `vercel build`, and does not know how they go now. As far as it knows, nothing in 8.5 has been tried under `vercel dev`, and the stub check that 8.5 asks for before the function files are written has not been run.

## Commands

```bash
npx tsc --noEmit                                   # type check
npx tsc --noEmit -p tsconfig.test.json             # type check that covers tests/ too
npx jest                                           # tests
npx jest path/to/file.test.ts                      # one file
npx jest path/to/file.test.ts -t "name of a test"  # one test
npx vercel dev                                     # run the engine locally
```

- The contract fixes two script names. `npm test` needs no database and no network, which is what lets it pass before the schema is merged. `npm run test:db` runs the database tests on a Supabase instance kept for tests, which they may empty (7.2, 8.3).
- `npm run db:push` and `npm run db:types` work on the hosted Supabase project that the working tree is linked to. Only the development project is ever linked, never production (8.2).
- `vercel schedules invoke <name>` runs a schedule in production unless `--local` is given.
- `vercel pull` and `vercel env pull` write secrets to disk. Run them only when the owner asks, and only into a git-ignored path (8.1, 8.5).

## Architecture

Each endpoint is a Vercel function in `api/`, and the logic behind it is in `src/`. The files, their paths and `vercel.json` are in 8.5. A handler takes a web-standard `Request` and returns a `Response`. Two boundaries matter:

- **The provider**, in `src/providers/`, is the only code that sends requests to Microsoft. The token layer is part of it: MSAL, with its cache encrypted in the database (3.3). It covers the fourteen operations in 7.6, takes and returns the engine's own shapes, and keeps Graph's JSON and status codes to itself. Tests fake Microsoft below it, at the HTTP boundary, so the Graph implementation is tested too. Only webhook payloads are read outside it. Its interface is `src/types/provider.ts`: `EmailProvider` for sign-in, and `Mailbox` for one account's mail during one unit of work.
- **The database code**, in `src/db/`, is the only code that uses the Supabase client. It sits behind interfaces with in-memory versions for the tests (7.2). Until the schema is merged, the two sessions meet only in section 6 and in the development and test databases, which carry the draft migrations.

How mail moves:

- **The mirror.** The database holds the Inbox, Archive and the folders the user created, each from its newest 50 messages onward. Sent Items, Drafts, Deleted Items and Junk Email are never synced (5.1, 5.2).
- **Reading.** The message list, a single message and the folder list come from the database and never call Graph (4.2, 4.6, 4.7).
- **Writing.** Send goes to Graph and stores nothing (4.3). Mark-as-read changes Outlook first, then the row (4.4).
- **Changes in Outlook.** Each account has one subscription, and it covers the whole mailbox (5.4). A notification, like a delta entry, only says which message changed. The engine fetches that message by id, then stores it or removes its row, whatever the change type. The contract calls this "applying an id" (5.7).
- **The first sign-in.** The callback loads the folder tree, creates the subscription and syncs the Inbox before it redirects. A catch-up then loads the other folders in the background (5.3).
- **Catch-up.** One routine renews the subscription, sets up the folders that are not loaded yet, and brings the others up to date through their delta links. It runs only when something has requested it. Nothing polls for messages (5.10).
- **The cron endpoint.** Once a day it renews the subscriptions and refreshes the folder tree, because Graph sends no notifications for folders (4.9, 5.13).

Naming, validation and typed errors follow the owner's `my-standards:api-endpoints` skill. Its router layout (`src/routes/`, `src/controllers/`) and its page-based pagination do not apply here.

## Contract rules that are easy to break

- Every request for messages or folders, and every subscription creation, carries `Prefer: IdType="ImmutableId"`. Without it a message gets a new id when it moves to another folder (3.4).
- The webhook notes a delivery in the database, answers `202`, and only then sends requests to Graph. Microsoft does not send an accepted delivery again. Work that follows a response is kept alive with `waitUntil` (4.8).
- While serving the UI, a Graph call is not retried, except once after a `401`. This matters most for a send, because the message could go out twice. `@microsoft/microsoft-graph-client` breaks this by default: its retry middleware repeats `429`, `503` and `504` up to three times, `POST` included (3.4, 4.3).
- The `nonce` of a sign-in goes into the request object of MSAL's `acquireTokenByCode`. Without it there, every sign-in fails with `nonce_mismatch` (4.1).
- MSAL never hands out the refresh token. What is stored is its whole cache, encrypted, and it is saved before the new access token is used (3.3).
- MSAL is asked for a token with the scopes as Microsoft returned them, from `accounts.granted_scopes`. With any other spelling it finds no cached token and refreshes on every call, without an error (3.3).
- Every write of a message carries `fetchedAt`. An older copy never replaces a newer one, and a removal that rests on an older answer never deletes one (5.12).
- The Supabase client sends one statement per call and has no transactions. The upsert of messages, the replacement of a folder's messages and the storing of the folder tree therefore go through the three SQL functions in 6.8. Any other write that depends on a condition is one `update` or `delete` with a filter. The client also returns at most 1,000 rows and does not say that it has cut off the rest (6.7).
- Every query on `messages` or `folders` filters by `account_id` (6.7). The Supabase service role bypasses Row Level Security, so nothing else enforces this.
- A table, column or SQL function that section 6 does not list needs the owner's word first.
- No file in `api/` has a parameter in its name, such as `[id].ts`. The rewrite that answers unknown paths would take its requests (8.5).
- Tokens, cookies, secrets, `clientState`, `validationToken` and message bodies are never logged (3.7).
- `.skip`, `.todo` and `.only` do not appear in the tests (2.2).
- The owner approves the merge of the schema branch, every migration of the production database and every production deployment. A session pushes only when the owner asks (7.1, 8.4). `vercel.json` keeps a push from deploying anything: `git.deploymentEnabled` is `false` there, and a test holds it so (8.5).
- `main` is a single line of history. The schema branch is rebased onto it and merged by fast-forward. Commit messages follow Conventional Commits, and no fixup or work-in-progress commit reaches `main` (7.4).
