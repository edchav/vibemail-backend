# VibeMail Engine: Contract

Version 1.8, 2026-12-31. It adds one decision of the owner to version 1.7: the production deployment and the engine on the owner's machine share one database, one app registration and one `ENCRYPTION_KEY` (8.2, 8.3, D39). The database tests keep a database of their own.

This contract defines what the VibeMail Engine must do, before any of its code exists. Two build sessions work from it in parallel: one builds the server logic, the other builds the database schema. [build_sequence.md](build_sequence.md) gives the order of the build and the check that ends each unit (7.7). If code and contract disagree, the contract is right until the project owner changes it. Only the owner changes this file, and both sessions rebase onto a change before continuing.

Two kinds of statement carry a tag, and section 10 lists them all:

- **(A1)** to **(A31)** are defaults chosen while drafting, not requirements the owner stated. Each is listed with the alternative that was considered. To change a default, edit section 10 and the section it points to.
- (D1) to (D39) are the owner's decisions.

## Contents

1. Purpose and scope
2. Acceptance criteria
3. Conventions
4. Endpoint contracts
5. Sync rules
6. Data model
7. Two-session sequencing rule
8. Environment and prerequisites
9. Out of scope
10. Assumptions and decisions

## 1. Purpose and scope

The VibeMail Engine is a data liberation sync engine, and the backend for the VibeMail web UI. A user signs in with a personal Outlook.com account. The engine keeps a copy of the mail in that account's Inbox, Archive and the user's own folders in Supabase, keeps the copy current through Microsoft Graph change notifications, and gives the UI a small JSON API to list folders, list and read messages, send a message and change read state.

| Term | Meaning |
|---|---|
| Engine | This backend. |
| UI | The VibeMail web front end, a browser app built separately. |
| Graph | Microsoft Graph v1.0 at `https://graph.microsoft.com/v1.0`. The engine never calls the beta endpoint. |
| Account | One signed-in Microsoft user and their mailbox. |
| Store | The engine's database on Supabase. |
| Token layer | MSAL together with the encrypted token cache in the store. The only source of Microsoft access tokens (3.3). |
| Synced folder | A mail folder the engine copies (5.1). |
| Mirror | The copy of an account's messages held in the store (5.2). |
| Catch-up | The repair routine that brings the mirror back in line with Outlook (5.10). |

Stack: Node.js 26, TypeScript 7 in strict mode, `@azure/msal-node`, `@microsoft/microsoft-graph-client`, `@supabase/supabase-js`, Jest with supertest, deployed to Vercel as functions. (D2, D13, D30)

## 2. Acceptance criteria

### 2.1 The project is complete when all of this is true

The owner's nine criteria, word for word:

- **AC-1** Users authenticate via OAuth2 (Microsoft identity platform, authorization code flow with PKCE, delegated scopes). Access and refresh tokens are stored encrypted in Supabase, and the rotated refresh token is persisted on every refresh.
- **AC-2** Initial sync fetches the 50 most recent messages on first auth, then stores a delta baseline for the synced folder.
- **AC-3** New messages arrive via a Microsoft Graph change-notification webhook, with no polling. The engine answers the validation handshake, verifies clientState, and fetches the changed message after each notification. Subscriptions are renewed before they expire.
- **AC-4** The engine sends messages through Graph on behalf of authenticated users.
- **AC-5** Read state synchronises both ways: marking read in VibeMail sets isRead in Outlook, and a read or unread change in Outlook updates VibeMail.
- **AC-6** Authentication failures produce typed errors with clear recovery paths.
- **AC-7** The test suite passes with no skipped tests.
- **AC-8** The backend is deployed to Vercel and reachable through its API.
- **AC-9** Git history is clean and sequential.

AC-2 speaks of one synced folder. The owner has since decided that several folders are synced (D7 in section 10). AC-2 therefore applies to each synced folder: each starts with its own 50 most recent messages and its own delta baseline. The Inbox is synced during the first sign-in and the other folders straight after it (D8).

Seven more follow from this contract:

- **C-1** Every JSON response uses the envelope in 3.1. The only exceptions are the ones listed in 3.6.
- **C-2** Every row of every error table in section 4 has a test that triggers it.
- **C-3** A fixture Graph message maps to a stored row and to the API shape field by field, exactly as 6.1 says. A fixture Graph folder does the same for 6.4.
- **C-4** One account can never read or change another account's messages or folders.
- **C-5** `GET /api/v1/folders` returns exactly the account's synced folders in the shape of 4.7, and `GET /api/v1/messages` with a `folderId` returns only that folder's messages.
- **C-6** On both list endpoints, following `meta.nextCursor` until it is `null` returns every item that was in the list at the start and still is, exactly once, even when a message arrives between two pages.
- **C-7** A page on the UI's origin can call the endpoints that take a JWT, preflight included. A page on any other origin cannot read their responses (3.2).

Each criterion is met when its automated proof (2.2) passes and, where one is listed, its live step (2.3 or 2.4) succeeds.

### 2.2 Automated proof

The tests fake Graph and the Microsoft token endpoint at the HTTP boundary. No test in this table needs a network or a database. A test's id carries the number of the criterion it proves: T3.4 is part of the proof of AC-3. C-1 to C-7 describe their own tests, and the suite contains them.

| ID | The test suite proves that |
|---|---|
| T1.1 | The login route redirects to `https://login.microsoftonline.com/consumers/oauth2/v2.0/authorize` with `response_type=code`, the scopes in 3.3, `state`, `nonce`, `code_challenge` and `code_challenge_method=S256`. Parameters that MSAL adds are allowed. |
| T1.2 | The callback redeems the code with the `code_verifier` whose SHA-256 hash is the `code_challenge` sent at login, and with the same `redirect_uri`. |
| T1.3 | After sign-in, no token Microsoft returned (access, refresh or ID token) appears anywhere in the store in plaintext, and the stored token cache decrypts to exactly those tokens. |
| T1.4 | When the access token is within 5 minutes of expiry, the next Graph call is preceded by a refresh, and the store holds the new refresh token before that Graph call is sent. The refresh after that sends the rotated token, not the original. If saving the refreshed tokens fails, the Graph call is not sent. |
| T1.5 | Encrypting the same token cache twice gives different ciphertexts, and a ciphertext copied to another account fails to decrypt. |
| T1.6 | While the access token is valid for more than 5 minutes, Graph calls made in separate requests cause no token request. This holds when Microsoft returned the scopes as short names (`Mail.Read`) and when it returned them as URLs (`https://graph.microsoft.com/Mail.Read`). |
| T2.1 | The first sign-in loads the folder tree and treats as synced exactly the folders 5.1 defines. The fixture has an Inbox, a folder two levels below it, Archive, a top-level folder of the user's, Sent Items, Drafts, Junk Email, Deleted Items with a subfolder, and a hidden folder. |
| T2.2 | Before the callback redirects, the Inbox has been requested with `$top=50` and `$orderby=receivedDateTime desc`, the mirror holds exactly the messages returned, and the Inbox's `delta_link` equals the `@odata.deltaLink` Graph returned, character for character. |
| T2.3 | When the background work settles, every other synced folder has been through the same two steps and has its own `synced_from`, `delta_link` and `initial_synced_at`. No request was made for the messages of a folder that is not synced. |
| T2.4 | A later sign-in by the same account, with a live subscription and no catch-up requested, sends no Graph request. |
| T2.5 | If the folder round, the subscription or the Inbox setup fails, no JWT is handed out, and the next sign-in completes setup. Two first sign-ins that overlap leave the Inbox with a `synced_from` and a `delta_link` from the same setup. |
| T2.6 | If the background work stops part-way, the folders already set up keep their state, and the next catch-up sets up only the folders that are left. |
| T2.7 | A folder round stores its whole result or nothing. One that is cut off leaves the stored tree as it was, and the next one does its work. One that another round has overtaken starts again, and does not overwrite the newer tree. |
| T2.8 | A message that is changed, moved to another synced folder or deleted between a folder's first 50 and its baseline ends up in the mirror as Outlook has it. So does one that is moved or deleted, without a notification, after a setup that was cut off and before the setup that replaces it. |
| T3.1 | A `POST` to `/webhook/graph` carrying `validationToken` gets `200`, `Content-Type: text/plain`, and the URL-decoded token as the whole body. |
| T3.2 | A notification whose `subscriptionId` or `clientState` matches no stored subscription causes no Graph request and no store change, and still gets `202`. |
| T3.3 | A valid `created` notification gets `202` before any Graph request is sent. When the background work settles, the message Graph returned is in the mirror under its folder. |
| T3.4 | For every change type the engine fetches the message. A `404` from Graph removes the row. A message that is now in Deleted Items, Drafts or any other folder that is not synced is removed, or never stored. |
| T3.5 | A mirrored message that moves to another synced folder keeps its row, with the new `parentFolderId`, even when it is older than that folder's `synced_from`. A message the mirror never held is not stored when it is older than its folder's `synced_from`, or when its folder has not been loaded yet. |
| T3.6 | A notification for a message in a folder the store does not know causes a folder round. The new folder then appears in the folder list and is set up. When one delivery leads to two such folders, and the second was created after the first round, both are found. |
| T3.7 | The daily run sends `PATCH /subscriptions/{id}` with a later `expirationDateTime` for every active subscription and stores the new expiry. A `404` from Graph leads to a new subscription and a catch-up. |
| T3.8 | `reauthorizationRequired` leads to the same `PATCH`, `subscriptionRemoved` to a new subscription and a catch-up, and `missed` to a catch-up. |
| T3.9 | With no inbound request and no scheduled run, advancing the clock 24 hours produces zero Graph requests. |
| T3.10 | For an account with a live subscription, an unchanged folder tree and no catch-up requested, the daily run sends only the subscription `PATCH` and the folder delta request. No request path contains `/messages`. |
| T3.11 | When fetching a notified message fails after its retries, a catch-up is requested. The same delivery runs it, or the next one if that fails too: each synced folder's stored delta link is requested and every entry is applied. |
| T3.12 | Of two catch-ups started at the same moment, one runs and the other stops at the claim. A catch-up requested while one is running is still requested when that one ends. |
| T3.13 | When the folder delta reports a synced folder as removed, or as moved under Deleted Items, the folder leaves the folder list and its messages leave the mirror. |
| T3.14 | When a folder's delta link is answered with `410 Gone` or `syncStateNotFound`, the folder's messages are replaced by its newest 50 and a new delta link is stored. |
| T3.15 | A call to the cron endpoint without the right `CRON_SECRET` gets `401 UNAUTHENTICATED`, sends no Graph request and changes nothing in the store. |
| T3.16 | When the work after a `202` is cut off before anything is fetched, the next delivery, sign-in or daily run more than 5 minutes later runs a catch-up, and the change reaches the mirror. |
| T3.17 | Of two copies of one message, the one that was requested later stays, whichever is written first. A removal that rests on an older answer does not delete a newer copy. A copy whose folder has stopped being synced before it is written removes the message's row instead. |
| T3.18 | A catch-up renews the subscription before it reads folders or messages, unless the same work has already renewed or created it. |
| T4.1 | A valid send request produces `POST /me/sendMail` with the payload mapped as in 4.3 and `saveToSentItems: true`, and the response is `202` with `status: "accepted"`. |
| T4.2 | With two accounts signed in, each send carries its own account's access token. |
| T4.3 | When Graph answers a send with `429`, `503` or `504`, exactly one request has been sent to `/me/sendMail`. |
| T5.1 | `PATCH` with `isRead: true` sends `PATCH /me/messages/{id}` with `{"isRead": true}` to Graph. On success the mirror and the response both show `isRead: true`. The same holds for `false`. |
| T5.2 | If Graph refuses or fails, the stored `isRead` is unchanged and the mapped error is returned. |
| T5.3 | An `updated` notification for a message Graph now reports as read sets `isRead: true` in the mirror, and one for a message now unread sets it to `false`. This holds in every synced folder. |
| T6.1 | Each of the eight callback error codes in 4.1 is produced by its trigger, as a `302` to `FRONTEND_URL` with `error=<CODE>` in the fragment and no JWT. |
| T6.2 | Every endpoint that takes a JWT answers `401 UNAUTHENTICATED` when the JWT is missing, malformed, expired, signed with another key or another algorithm (`none` included), issued for another audience, or names an account that does not exist. The value of a `vm_oauth` cookie is refused as well. |
| T6.3 | A refresh that Microsoft rejects with `invalid_grant` or `interaction_required`, or that finds no refresh token in the stored cache, marks the account `reauth_required`. Every endpoint that takes a JWT then answers `401 REAUTH_REQUIRED` until the next successful sign-in. That sign-in requests a catch-up before it makes the account `active` again. |
| T6.4 | A Graph `403` is returned as `403 PROVIDER_FORBIDDEN`. |
| T6.5 | A refresh that fails for any other reason, such as `invalid_client` or a `503`, gives `502 PROVIDER_UNAVAILABLE` and leaves the account as it was. A failed refresh that was already under way does not undo a newer sign-in. |

**AC-7** is met when `npm test` (no database) and `npm run test:db` (database, 7.2) both exit `0` and the runner reports zero skipped, pending, todo or focused tests. `.skip`, `.todo` and `.only` do not appear in the test code.

**AC-9** is met when `main` has a single line of history with no merge commits, the schema branch's commits come after the server session's commits that gate 1 covers, every commit message from unit 1 on follows Conventional Commits, and no commit contains a secret (7.4). What is committed after gate 2 comes after both and does not break the order (7.3).

### 2.3 Live check, local

Run once with a real Outlook.com account that has at least one folder nested two levels deep, with mail in it. The engine runs on the local server (8.5), from the schema branch before that branch is merged (7.3), against the development database (8.3). That database is emptied first, so that L1 is a first sign-in. The owner carries the check out (8.4). Microsoft must be able to reach it, so `GRAPH_WEBHOOK_URL` points at a public HTTPS tunnel (8.2). From L3 on, every call to the API carries the JWT from L1 as `Authorization: Bearer <jwt>`. **(A18)**

| Step | Do this | Expect | Proves |
|---|---|---|---|
| L1 | Open `/api/v1/auth/microsoft/login`, sign in, accept the permissions. | The browser lands on `FRONTEND_URL` with `#token=<jwt>` at the end of the address. It does not wait for every folder. | AC-1 |
| L2 | Look at the account's row in Supabase. | `token_cache_ciphertext` starts with `v1.`, and no readable token is anywhere in the row. | AC-1 |
| L3 | `GET /api/v1/folders`, and again two minutes later. | The Inbox, Archive and the account's own folders are listed, the nested ones included. Sent Items, Drafts, Deleted Items and Junk Email are not. On the second call every folder has a `syncedAt`. | AC-2 |
| L4 | `GET /api/v1/messages?folderId=…&pageSize=50` for the Inbox and for one nested folder. | Each shows the same newest 50 messages (or fewer) that Outlook shows in that folder. Both folders' rows have a `delta_link`. | AC-2 |
| L5 | Send an email to the account from another address. Restart nothing. | Within 3 minutes the message is in the Inbox list. | AC-3 |
| L6 | In Outlook, move that message into a nested folder. Then delete it. | Within 3 minutes it is listed under the nested folder with the same `id`, and no longer under the Inbox. After the delete it is gone. | AC-3 |
| L7 | In Outlook, create a folder and move a message into it. | Within 3 minutes the folder is in `GET /api/v1/folders` and the message is listed under it. | AC-3 |
| L8 | `POST /api/v1/messages` to an address you control. | `202`. The message arrives and is in Outlook's Sent Items. | AC-4 |
| L9 | `PATCH` an unread message with `{"isRead": true}`. | `200`. Outlook shows the message as read. | AC-5 |
| L10 | In Outlook, mark that message unread, then read again. | Within 3 minutes each time, `GET /api/v1/messages/{id}` shows `isRead` `false`, then `true`. | AC-5 |
| L11 | Run the refresh script (7.7) twice for the account, then repeat L9 on another message. | Both runs report a new refresh token, stored exactly as Microsoft returned it. The `PATCH` answers `200`. | AC-1 |
| L12 | Rename a folder in Outlook, then call `POST /api/cron/maintenance`, with `CRON_SECRET` in place of the JWT (4.9). | `200`. `subscription_expires_at` is later than before, and the folder list shows the new name. | AC-3 |
| L13 | Call `GET /api/v1/messages` with no `Authorization` header. Then open the callback URL by hand with a made-up `state`. | `401 UNAUTHENTICATED`. Then a redirect to `FRONTEND_URL` with `#error=OAUTH_STATE_INVALID`. | AC-6 |
| L14 | Remove the app's access in the Microsoft account's privacy settings. Run the refresh script, then call `GET /api/v1/messages`. Sign in again. | The script reports that Microsoft refused the refresh, and the call answers `401 REAUTH_REQUIRED`. After signing in, the endpoints work. | AC-6 |

Three minutes is Microsoft's stated maximum delay for message notifications. The average is under one minute.

### 2.4 Deployed check

This is the check for AC-8. On the production Vercel deployment: **(A18)**

| Step | Do this | Expect |
|---|---|---|
| V1 | `GET /api/v1/messages` with no `Authorization` header. | `401` with `error.code` `UNAUTHENTICATED` in the envelope. |
| V2 | `GET /api/v1/auth/microsoft/login` without following redirects. | `302` with a `Location` that starts with `https://login.microsoftonline.com/consumers/oauth2/v2.0/authorize`. |
| V3 | `vercel schedules list` | The `maintenance` schedule is active in production and shows a next run time. |
| V4 | `POST /api/cron/maintenance` with no `Authorization` header. | `401` with `error.code` `UNAUTHENTICATED` in the envelope. |
| V5 | `GET /api/v1/nothing`, `GET /CONTRACT.md` and `GET /package.json` | `404` each time, in the envelope. No file of the repository can be downloaded (8.5). |

## 3. Conventions

Each endpoint is a Vercel function: a file in `api/` that only builds its handler from `src/` and exports it (8.5). The logic is in `src/`, by subject: `providers/` (everything that talks to Microsoft), `sync/`, `send/`, `webhook/`, `cron/`, `db/` (the only code that uses the Supabase client), `middleware/` (what several handlers share: the JWT check, CORS, input validation, and turning errors into responses) and `types/` (the engine's own types and, from gate 2 on, the generated `database.ts`). The layout follows the course's project. (D2, D20, D28, D29)

Naming, validation and typed errors follow the owner's `my-standards:api-endpoints`: handlers throw typed errors, and one shared wrapper turns them into responses. Section 3.6 lists every place this contract departs from those standards.

### 3.1 Requests and responses

- The base path of every endpoint a client calls is `/api/v1`. The webhook (4.8) and the cron endpoint (4.9) are outside it, because Microsoft and Vercel call them. (D18)
- Bodies are JSON in UTF-8. Timestamps are ISO 8601 in UTC, for example `2026-12-14T09:30:12Z`.
- Success:

  ```json
  { "data": { }, "meta": { } }
  ```

- Error:

  ```json
  { "error": { "code": "VALIDATION_ERROR", "message": "pageSize must be between 1 and 50", "details": [] } }
  ```

- `error.code` is stable and is what clients switch on. `error.message` is for people and may change.
- `details` is an array. For `VALIDATION_ERROR` each item is `{ "path": "toRecipients[0].address", "message": "must be an email address" }`. For every other code it is `[]`.
- All input is validated against a schema before any other work, except that the JWT is checked first. On the endpoints that take a JWT, a request body must be `application/json`, and unknown body properties are rejected with `VALIDATION_ERROR`. Neither rule applies to the webhook and the cron endpoint, because Microsoft and Vercel decide what they send (4.8, 4.9). Unknown query parameters are ignored everywhere.
- Message and folder ids are opaque, case-sensitive strings. In a path or a query string they are percent-encoded.
- No response carries a stack trace, SQL, a Microsoft token, or the text of a Graph error.

**Lists.** Every list endpoint is paginated with a cursor. (D17) The request takes `pageSize` and `cursor`, and the response's `meta` is `{ "pageSize": 20, "nextCursor": "…" }`. (D23)

- `nextCursor` is `null` on the last page. Otherwise the client reads on by repeating the request with `cursor` set to that value.
- A cursor is opaque. Clients pass it back unchanged and never build one.
- It marks a position in the list, not a page number. An item is therefore never returned twice when something new arrives between two pages.
- It does not expire and grants nothing: every query still filters by the account in the JWT.
- A cursor the engine cannot read is a `VALIDATION_ERROR`.

### 3.2 Client authentication

A client authenticates with a JSON Web Token (JWT) that the engine issued at sign-in (4.1), in the header `Authorization: Bearer <jwt>`. (D16) The engine signs it with HS256 and the key in `JWT_SECRET`.

| Claim | Value |
|---|---|
| `sub` | The account id |
| `aud` | `vibemail-api` |
| `iat` | The time it was issued |
| `exp` | 24 hours after `iat` (D22) |

It carries nothing else: no email address, and nothing from Microsoft.

- "Authenticated by JWT" in section 4 means that all of this holds: the header is there; the signature is right for HS256, the only algorithm the engine accepts; `aud` is `vibemail-api`; `exp` is in the future; and the account in `sub` exists. Otherwise the answer is `401 UNAUTHENTICATED`.
- If the account's status is `reauth_required`, the answer is `401 REAUTH_REQUIRED`, on every endpoint that takes a JWT, including the ones that only read the store. **(A14)**
- The engine keeps no list of the tokens it has issued, so a single JWT cannot be revoked. It ends when it expires. Changing `JWT_SECRET` ends all of them at once. **(A2)**

Four routes cannot carry a user's JWT:

| Route | Why | What protects it |
|---|---|---|
| Login (4.5) | The user has no JWT yet. | Nothing. It is public, and all it does is start a sign-in. |
| Callback (4.1) | Microsoft's redirect brings the browser here. | `state` and the `vm_oauth` cookie |
| Webhook (4.8) | Microsoft calls it and sends no credentials. | `clientState` |
| Cron endpoint (4.9) | Vercel calls it. | `CRON_SECRET` |

**The sign-in cookie.** The engine sets one cookie, `vm_oauth`, and it lives for one sign-in attempt. The login route sets it and the callback clears it. It holds `state`, the PKCE `code_verifier` and `nonce`, signed like the JWT above but with `aud` `vibemail-oauth`, so that neither can stand in for the other. Its attributes are `HttpOnly`, `Secure`, `SameSite=Lax`, `Path=/api/v1/auth/microsoft` and `Max-Age=600`. `Secure` is left out only when the scheme of `MICROSOFT_REDIRECT_URI` is `http` and its host is exactly `localhost`, with any port and in upper or lower case. A cookie that is missing, expired or fails its signature is treated as absent.

**Cross-origin calls.** The UI runs on its own origin, so the browser asks the engine for permission first. On the endpoints that take a JWT, the engine allows exactly one origin, the origin of `FRONTEND_URL`. It allows the methods `GET`, `POST` and `PATCH` and the headers `Authorization` and `Content-Type`, exposes `Retry-After`, and does not allow credentials, because these endpoints use no cookie. The responses that report an error carry the same headers, so the UI can read the error's code. A preflight request (`OPTIONS`) is answered `204` without a JWT and without touching the store. **(A30)**

**Caching.** Every response of the endpoints that take a JWT carries `Cache-Control: no-store`, the ones that report an error and the preflight included. Neither the browser nor anything between it and the engine then keeps a copy of the user's mail. (D34)

Because the browser never attaches a JWT by itself, another site cannot make a user's browser act on the API. The risk lies elsewhere: a script that runs inside the UI's page can read the JWT. That is why the UI must never insert a message's HTML into its own document (4.6).

### 3.3 Microsoft identity platform and the token layer

- Authority `https://login.microsoftonline.com/{MICROSOFT_TENANT}`, where `MICROSOFT_TENANT` is `consumers`: personal accounts only. The engine accepts no other value, because the checks in 4.1 are the ones for personal accounts.
- The engine is a confidential web client. It sends `client_secret` on every token request and also uses PKCE with `S256`.
- Every dealing with the identity platform goes through `@azure/msal-node`, with its `ConfidentialClientApplication`. The engine builds no token request itself. (D14)
- Scopes requested at login, and again when the code is redeemed: `openid profile email offline_access Mail.Read Mail.ReadWrite Mail.Send`. **(A6)**

  | Scope | Needed for |
  |---|---|
  | `openid`, `profile`, `email` | An ID token carrying `oid`, `name` and `email` |
  | `offline_access` | A refresh token |
  | `Mail.Read` | Creating the change-notification subscription (the permission Microsoft documents for it), reading messages and folders, delta |
  | `Mail.ReadWrite` | Setting `isRead` |
  | `Mail.Send` | `sendMail` |

**The token layer** is the only source of access tokens. It is MSAL together with a token store: the column `token_cache_ciphertext` in `accounts` (6.5). Nothing calls Graph with a token from anywhere else.

- **What is stored.** MSAL keeps an account's access token, refresh token and ID token together in one cache, and it never hands out the refresh token. So the engine stores that cache as a whole, serialised and encrypted, one per account. **(A4)**
- **Tokens at rest.** The engine encrypts the cache before it reaches the store: AES-256-GCM, key from `ENCRYPTION_KEY`, a fresh random 12-byte IV for every encryption, and additional authenticated data `<account id>:token-cache`. The stored value is text of the form `v1.<iv>.<ciphertext>.<tag>` with each part base64url. `v1` names the key so it can be rotated later. The store never holds a plaintext token or the key. **(A3)**
- **Loading and saving.** Each unit of work (a request from the UI, the mailbox work of a sign-in, one account after a webhook delivery, one account in the daily run) has an MSAL application object of its own, for one account, with a cache plugin. The plugin loads and decrypts the stored cache at the start. Whenever MSAL has changed its cache, the plugin encrypts and saves it, and MSAL waits for that before it returns the token. A rotated refresh token is therefore in the store before the new access token is used. If saving fails, the Graph call is not made. No MSAL object outlives its unit of work or serves two accounts.
- **Refresh.** MSAL's `acquireTokenSilent` returns the cached access token while that token is valid for more than 5 minutes, and refreshes first otherwise. Calls that need a token at the same moment within one unit of work share one refresh.
- **Scopes must be spelled as Microsoft returned them.** MSAL finds a cached access token only when the scopes it is asked for match the ones in the token response as text. If the response says `https://graph.microsoft.com/Mail.Read` and the engine asks for `Mail.Read`, MSAL finds nothing and refreshes on every single call, without an error. So the engine stores the scopes of the last token response in `accounts.granted_scopes` and asks with those.
- **Two refreshes at once** in different units of work are safe, because Microsoft does not revoke the previous refresh token when it issues a new one. The last write wins.
- **Graph `401`.** The token layer refreshes once with `forceRefresh`, and the Graph call is repeated once. A second `401` is treated like a failed refresh.
- **Failed refresh.** Microsoft no longer honours the grant when MSAL throws an `InteractionRequiredAuthError`, when it throws a `ServerError` whose `errorCode` is `invalid_grant`, or when the stored cache holds no account. The engine then sets the account's status to `reauth_required` and clears `token_cache_ciphertext`, and the request fails with `401 REAUTH_REQUIRED`. It makes this change only if nobody else has written the row in the meantime: its `updated_at` must be the one this unit of work last read or wrote. A failed refresh that was already under way therefore cannot undo a sign-in that has just succeeded. If the store fails while the engine makes this change, the request fails with `500 INTERNAL_ERROR`, like any other store failure. The account is then not marked, and the next request that needs a new token finds the grant ended again. (D33)
- **Any other failure of a token request** is `502 PROVIDER_UNAVAILABLE` and leaves the account unchanged. That includes a wrong client secret (`invalid_client`), which MSAL also reports as a `ServerError`. If the stored cache cannot be read, decrypted or saved, the answer is `500 INTERNAL_ERROR`, and the account is left unchanged as well.
- **Time limit.** MSAL's own HTTP client waits without a limit. The engine therefore gives MSAL a network client that stops after 10 seconds (3.4).

### 3.4 Calling Graph

- Graph is called with `@microsoft/microsoft-graph-client`, and only inside the provider (7.6). Every request carries `Authorization: Bearer <the account's access token>`, with a token from the token layer (3.3).
- The client's own retry middleware is switched off. Left on, it repeats `429`, `503` and `504` up to three times, `POST` included, so one send could go out several times. The rules below are the only retries.
- Every request to `/me/messages…`, `/me/mailFolders…` and every subscription creation carries `Prefer: IdType="ImmutableId"`, so a message keeps its id when it moves between folders. Requests that return a body add the second preference in the same header: `Prefer: IdType="ImmutableId", outlook.body-content-type="html"`. The engine never sends `outlook.allow-unsafe-html`.
- `FIELDS` is the `$select` list used whenever the engine reads a full message:

  ```text
  id,conversationId,internetMessageId,parentFolderId,subject,bodyPreview,body,from,sender,toRecipients,ccRecipients,bccRecipients,replyTo,receivedDateTime,sentDateTime,lastModifiedDateTime,isRead,hasAttachments,importance,inferenceClassification,flag,categories,webLink
  ```

- Each request to Graph or the token endpoint times out after 10 seconds. **(A20)**
- One unit of work (3.3) never has more than four Graph requests in flight, which is Microsoft's limit for one app and one mailbox. Units of work that overlap can exceed it together. Graph then answers `429`, and the rules below apply.
- While serving a request from the UI (4.2 to 4.4, 4.6, 4.7) the engine does not retry a Graph call, apart from the single retry after a `401`.
- Background work, the daily run and the mailbox work inside the callback try a Graph call, with the token request it may need, up to 3 times on `429`, `5xx`, a network error or a timeout, and when Microsoft refuses the token request for another reason than an ended grant (3.3). They wait for `Retry-After` when Graph sends it, and otherwise 1 second, then 2. When `Retry-After` asks for more than 60 seconds, the call fails at once and is not tried again. **(A20)**
- Graph errors are mapped by HTTP status and `error.code`, never by message text. For requests from the UI:

  | Graph answers | The engine returns |
  |---|---|
  | `400` | `400 PROVIDER_REJECTED` |
  | `401`, twice (3.3) | `401 REAUTH_REQUIRED`, and the account is marked `reauth_required` |
  | `403` | `403 PROVIDER_FORBIDDEN` |
  | `404` with code `MailboxNotEnabledForRESTAPI` or `MailboxNotSupportedForRESTAPI` | `403 MAILBOX_NOT_AVAILABLE` |
  | `404`, any other code, on a message | `404 MESSAGE_NOT_FOUND`, and the row is removed from the mirror |
  | `413` | `413 PAYLOAD_TOO_LARGE` |
  | `429` | `429 RATE_LIMITED`, with Graph's `Retry-After` header copied |
  | `5xx`, a network error, or any status not listed here | `502 PROVIDER_UNAVAILABLE` |
  | No answer within 10 seconds | `504 PROVIDER_TIMEOUT` |

  The error tables in section 4 list the rows that are expected at each endpoint. If Graph answers with a status that an endpoint's table leaves out, this table still decides the response.

- A `404` with one of the two mailbox codes in that table never means that a message or a folder is gone. Background work treats it as a failed request.

### 3.5 Error taxonomy

These are all the codes a JSON response can carry. The callback's codes travel in a redirect instead and are listed in 4.1.

| Status | `error.code` | Meaning | What the caller does |
|---|---|---|---|
| 400 | `VALIDATION_ERROR` | The request failed schema validation. `details` lists the problems. For a send, 4.3 limits how many. | Fix the request. |
| 400 | `PROVIDER_REJECTED` | Graph refused a request that passed the engine's validation, for example a recipient it will not accept. | Change the input. Do not retry unchanged. |
| 401 | `UNAUTHENTICATED` | No valid JWT. On the cron endpoint: not the right secret. | Send the browser to the login route. |
| 401 | `REAUTH_REQUIRED` | The JWT is valid, but Microsoft no longer honours the account's grant. | Send the browser to the login route and sign in with the same Microsoft account. |
| 403 | `PROVIDER_FORBIDDEN` | Graph refused the operation for this account. | Sign in again and accept every permission. If it repeats, Microsoft is blocking that operation for the account. |
| 403 | `MAILBOX_NOT_AVAILABLE` | Graph reports that the mailbox cannot be used through its API. | Nothing to retry with this account. |
| 404 | `MESSAGE_NOT_FOUND` | The account's mirror has no such message, or Outlook no longer has it. | Refresh the list. |
| 404 | `FOLDER_NOT_FOUND` | The account has no synced folder with that id. | Refresh the folder list. |
| 404 | `NOT_FOUND` | No such route. Returned for any path or method this contract does not define. | Fix the URL. |
| 413 | `PAYLOAD_TOO_LARGE` | The request body is over 1 MB, or Graph says the message is too large. | Send less. |
| 429 | `RATE_LIMITED` | Graph is throttling this mailbox. The response carries `Retry-After`. | Wait that long, then retry. |
| 502 | `PROVIDER_UNAVAILABLE` | Graph or the Microsoft token endpoint failed, could not be reached, or answered in a way this contract does not cover. | Retry later. |
| 504 | `PROVIDER_TIMEOUT` | Graph did not answer within 10 seconds. For a send, the outcome is unknown. | Retry later. For a send, tell the user the message may have gone. |
| 500 | `INTERNAL_ERROR` | Anything else, including a store failure. | Retry later. Report it if it repeats. |

The authentication failures of AC-6 are `UNAUTHENTICATED`, `REAUTH_REQUIRED`, `PROVIDER_FORBIDDEN` and the eight callback codes in 4.1. Each has exactly one recovery, stated in its table.

### 3.6 Departures from `my-standards:api-endpoints`

1. The login and callback routes answer with `302` redirects, not JSON, because the browser navigates to them. Their paths are OAuth protocol endpoints, not plural nouns.
2. The webhook validation handshake answers with a `text/plain` body, because Microsoft requires it.
3. A webhook delivery that is accepted gets `202` with an empty body.
4. Send answers `202`, not `201`: the engine creates no resource, and Graph only accepts the message for delivery.
5. Status codes `413`, `429`, `502` and `504` are used in addition to the standards' list, for failures that come from the provider. **(A19)**
6. Lists are paginated with a cursor. Their `meta` carries `pageSize` and `nextCursor`, not `page` and `total` (3.1). (D17)
7. There are no routers and controllers, and no `src/schemas/`. Each endpoint is a function file in `api/` (8.5), and its logic is in `src/`, validation schemas included (3). (D2)
8. `/webhook/graph` and the cron endpoint have no version prefix, because no client calls them. (D18, D19)
9. Vercel refuses a request body over 4.5 MB before the engine sees it, with a `413` of its own that has no envelope.

### 3.7 Logging

The engine never logs a Microsoft token, a JWT, an `Authorization` header, a cookie, the `CRON_SECRET`, a `clientState`, a `validationToken`, a message body, or a webhook payload beyond its ids and types. MSAL's option to log personal data stays off. Graph's `error.code` and request id may be logged.

## 4. Endpoint contracts

| | Method and path | Purpose | Authenticated by |
|---|---|---|---|
| Core | `GET /api/v1/auth/microsoft/callback` | OAuth redirect target (4.1) | `state` and the `vm_oauth` cookie |
| Core | `GET /api/v1/messages` | List messages (4.2) | JWT |
| Core | `POST /api/v1/messages` | Send a message (4.3) | JWT |
| Core | `PATCH /api/v1/messages/{id}` | Mark as read (4.4) | JWT |
| Supporting | `GET /api/v1/auth/microsoft/login` | Start sign-in (4.5) | Public |
| Supporting | `GET /api/v1/messages/{id}` | Get one message with its body (4.6) | JWT |
| Supporting | `GET /api/v1/folders` | List the synced folders (4.7) | JWT |
| Supporting | `POST /webhook/graph` | Change notifications and lifecycle events (4.8) | `clientState` |
| Supporting | `POST /api/cron/maintenance` | The daily run (4.9) | `CRON_SECRET` |

`Message`, `MessageSummary`, `Recipient` and `Folder` are defined in 6.3. Any other path or method is answered `404 NOT_FOUND`. The only exception is the `OPTIONS` preflight (3.2).

### 4.1 OAuth callback: `GET /api/v1/auth/microsoft/callback`

Microsoft redirects the user's browser here after sign-in. The UI's own code never calls it.

**Request**

| Where | Name | Type | Notes |
|---|---|---|---|
| Query | `code` | string | Present when sign-in succeeded. |
| Query | `state` | string | Echo of the value sent at login. |
| Query | `error` | string | Present instead of `code` when sign-in failed. |
| Query | `error_description` | string | Optional. Logged, never forwarded. |
| Cookie | `vm_oauth` | signed | Set by the login route (4.5). |

**Behaviour.** The steps run in this order, and the first failure ends the request with that step's error.

1. Read and verify `vm_oauth`. Compare its `state` with the query `state` in constant time.
2. If the query has `error`, stop with the matching error. If it has neither `code` nor `error`, stop.
3. Redeem the code with MSAL's `acquireTokenByCode`. Give it the `code`, the scopes and the `redirect_uri` sent at login, and the `code_verifier` and the `nonce` from `vm_oauth`, all in the request object. If the `nonce` is missing there, MSAL refuses every sign-in with `nonce_mismatch`, even when its second argument carries one. MSAL must return an access token and the ID token's claims, and its cache must hold a refresh token. Until step 7 that cache exists only in memory.
4. Check the ID token's claims: `aud` is the client id; `tid` is `9188040d-6c67-4c5b-b112-36a304b66dad`, the tenant of all personal Microsoft accounts; `iss` is `https://login.microsoftonline.com/{tid}/v2.0`; `exp` is in the future; `nonce` equals the one in `vm_oauth`; `oid` is present; and `email` or `preferred_username` is present. The engine makes these checks itself, because MSAL checks only the `nonce`. The signature is not verified, because the token comes straight from Microsoft's token endpoint over TLS, which OpenID Connect Core 3.1.3.7 allows. **(A5)**
5. Check the granted scopes: the scopes MSAL returns must include `Mail.ReadWrite` and `Mail.Send`. Compare the last path segment of each entry, ignoring case.
6. If `ALLOWED_EMAILS` is set, the account's email (lower-cased `email` claim, else `preferred_username`) must be in it. Nothing is stored for an account that is not. **(A1)**
7. Create or update the account, keyed by `oid`: the encrypted token cache (3.3), the granted scopes, email, display name, and status `active`. If its status was `reauth_required`, request a catch-up before this write (5.11).
8. Prepare the mailbox. For an account that has not completed mailbox setup, run it (5.3). Otherwise run repair (5.11).
9. Issue a JWT for the account (3.2) and redirect to `FRONTEND_URL` with the JWT in the fragment. (D21)
10. After the response is sent, run a catch-up if one is requested (5.10). The work is kept alive with `waitUntil` from `@vercel/functions`.

The browser gets a JWT once the tokens are stored, the folder tree is loaded, the subscription is live and the Inbox is synced. The other folders are synced in step 10, and the folder list (4.7) shows which ones are still loading. (D8)

**Response.** `302` with `Cache-Control: no-store`, and `vm_oauth` is cleared. The one exception is a missing or malformed variable: the engine may then not know where to redirect, and answers `500 INTERNAL_ERROR` (8.1).

| Outcome | `Location` |
|---|---|
| Success | `{FRONTEND_URL}#token=<jwt>` |
| Failure | `{FRONTEND_URL}#error=<CODE>` |

The fragment is the part of an address after `#`. A browser never sends it to a server, so the JWT ends up in no access log and no `Referer` header. Three things are left to the UI: (D21)

- It reads the fragment when the page loads, and removes it from the address bar at once with `history.replaceState`, so the JWT does not stay in the browser's history.
- It accepts a token only if it has just sent this browser to the login route itself. Otherwise a link made by someone else could put the user into a stranger's account unnoticed.
- It decides where to keep the JWT, and sends it with every call (3.2).

A failed sign-in does not affect a JWT the UI already holds.

**Typed errors.** The code is the value of `error` in the fragment.

| Code | When | Recovery: what the UI does |
|---|---|---|
| `OAUTH_STATE_INVALID` | Step 1: `state` is missing or different, or `vm_oauth` is missing, older than 10 minutes or tampered with. | Start again at the login route. |
| `OAUTH_ACCESS_DENIED` | Step 2: Microsoft sent `error=access_denied`, which means the user declined. | Explain that VibeMail needs access to the mailbox, and offer sign-in again. |
| `OAUTH_PROVIDER_ERROR` | Step 2: Microsoft sent any other `error`, or neither `code` nor `error`. | Offer sign-in again. If it repeats, try later. |
| `OAUTH_CODE_EXCHANGE_FAILED` | Steps 3 and 4: the token endpoint refused the code (expired after about a minute, already used, PKCE mismatch, wrong client secret), could not be reached, or returned a response or ID token that fails the checks. | Start again at the login route. If it repeats, the operator checks the client secret and redirect URI. |
| `OAUTH_INSUFFICIENT_SCOPE` | Step 5: `Mail.ReadWrite` or `Mail.Send` was not granted. | Sign in again and accept every permission. |
| `ACCOUNT_NOT_ALLOWED` | Step 6: the account is not on the allowlist. | Sign in with an allowed account. |
| `MAILBOX_NOT_AVAILABLE` | Step 8: Graph answered `MailboxNotEnabledForRESTAPI` or `MailboxNotSupportedForRESTAPI`. | Nothing to retry. That account has no mailbox Graph can use. |
| `SYNC_SETUP_FAILED` | Steps 7 and 8: anything else failed, such as Graph unavailable or throttling, Microsoft unable to reach the webhook URL, or a store error. | Sign in again. The mailbox work starts again, and tokens that were stored are kept. |

A failure in step 10 does not change the response, which has already been sent. The catch-up stays requested and runs again later (5.10).

### 4.2 Message list: `GET /api/v1/messages`

Returns messages from the account's mirror, newest first. It reads the store and never calls Graph.

**Request**

| Where | Name | Type | Default | Rule |
|---|---|---|---|---|
| Query | `folderId` | string | none | The id of a synced folder, as the folder list returns it. When it is left out, messages from every synced folder are returned. |
| Query | `pageSize` | integer | `20` | 1 to 50 |
| Query | `cursor` | string | none | The `meta.nextCursor` of the page before this one (3.1). Left out for the first page. |

**Response: `200 OK`**

```json
{
  "data": [
    {
      "id": "AQMkADAwATM0MDAAMS1iNTcwLWI2NTEtMDACLTAwCgBGAAAD",
      "conversationId": "AQQkADAwATM0MDAAMS1iNTcwLWI2NTEtMDACLTAwCgAQAL8",
      "internetMessageId": "<CAB12345@mail.example.com>",
      "parentFolderId": "AQMkADAwATM0MDAAMS1iNTcwLWI2NTEtMDACLTAwCgAuAAAD",
      "subject": "Lunch on Friday?",
      "bodyPreview": "Are you free at 12:30? I booked the place on Main Street.",
      "from": { "name": "Sam Rivera", "address": "sam@example.com" },
      "sender": { "name": "Sam Rivera", "address": "sam@example.com" },
      "toRecipients": [{ "name": "Alex Kim", "address": "alex@example.com" }],
      "ccRecipients": [],
      "bccRecipients": [],
      "replyTo": [],
      "receivedDateTime": "2026-12-14T09:30:12Z",
      "sentDateTime": "2026-12-14T09:30:05Z",
      "lastModifiedDateTime": "2026-12-14T09:30:13Z",
      "isRead": false,
      "hasAttachments": false,
      "importance": "normal",
      "inferenceClassification": "focused",
      "flagStatus": "notFlagged",
      "categories": [],
      "webLink": "https://outlook.live.com/owa/?ItemID=AQMkADAw",
      "fetchedAt": "2026-12-14T09:30:20.412Z"
    }
  ],
  "meta": { "pageSize": 20, "nextCursor": "bmV4dC1wYWdl" }
}
```

- `data` is an array of `MessageSummary`: every field of `Message` except `body`.
- Order: `receivedDateTime` descending, then `id` descending.
- The cursor stands for the `receivedDateTime` and `id` of the last message on the page, and the next page starts right after that position. `nextCursor` is `null` when nothing comes after the page, even if the page is full.
- The response carries no total. The UI reads on until `nextCursor` is `null`.
- A folder that is still loading (4.7) returns what the mirror holds so far, which may be nothing.

**Typed errors**

| Status | Code | When |
|---|---|---|
| 400 | `VALIDATION_ERROR` | `pageSize` is not an integer in range, `cursor` cannot be read, or `folderId` is empty. |
| 401 | `UNAUTHENTICATED` | No valid JWT (3.2). |
| 401 | `REAUTH_REQUIRED` | The account is marked `reauth_required`. |
| 404 | `FOLDER_NOT_FOUND` | `folderId` is not a synced folder of this account, including an id that belongs to another account. |
| 500 | `INTERNAL_ERROR` | Anything else. |

### 4.3 Message send: `POST /api/v1/messages`

Sends a new message from the account through Graph. New messages only: no replies with threading, no attachments. **(A12)**

**Request body**

```json
{
  "subject": "Lunch on Friday?",
  "body": { "contentType": "text", "content": "Are you free at 12:30?" },
  "toRecipients": [{ "address": "sam@example.com", "name": "Sam Rivera" }],
  "ccRecipients": [],
  "bccRecipients": []
}
```

| Field | Type | Required | Rule |
|---|---|---|---|
| `subject` | string | Yes | 0 to 255 characters |
| `body.contentType` | string | Yes | `text` or `html` |
| `body.content` | string | Yes | May be empty. HTML is passed to Graph unchanged. |
| `toRecipients` | array | Yes | At least 1 item |
| `ccRecipients`, `bccRecipients` | array | No | Default `[]` |
| Recipient `address` | string | Yes | An email address, at most 320 characters |
| Recipient `name` | string | No | At most 256 characters |
| All recipients together | | | At most 500 |
| Whole request body | | | At most 1 MB, otherwise `413` |

A request that breaks these rules is answered `400 VALIDATION_ERROR`, except where the table says `413`, and `details` lists each problem, with two limits. After 100 problems it ends with one more item, which says that there are more. And when there are more than 500 recipients in all, it names that limit and does not look at the recipients one by one.

**Behaviour.** The engine sends one request to Graph and passes on the result:

```http
POST https://graph.microsoft.com/v1.0/me/sendMail
Content-Type: application/json

{
  "message": {
    "subject": "Lunch on Friday?",
    "body": { "contentType": "text", "content": "Are you free at 12:30?" },
    "toRecipients": [{ "emailAddress": { "address": "sam@example.com", "name": "Sam Rivera" } }],
    "ccRecipients": [],
    "bccRecipients": []
  },
  "saveToSentItems": true
}
```

- Graph answers `202 Accepted` with an empty body and no message id. So the engine's response carries no id either.
- Outlook keeps the sent message in Sent Items. Sent Items is not a synced folder (D7), so the message does not appear in VibeMail.
- The engine never repeats a send on its own, because a repeat could deliver the message twice. The one exception is the retry after a Graph `401`, which means the first attempt was not accepted.

**Response: `202 Accepted`**

```json
{ "data": { "status": "accepted" }, "meta": {} }
```

"Accepted" means Microsoft took the message for delivery. It does not mean the message was delivered.

**Typed errors**

| Status | Code | When |
|---|---|---|
| 400 | `VALIDATION_ERROR` | The body breaks a rule in the table above. |
| 400 | `PROVIDER_REJECTED` | Graph answered `400`. |
| 401 | `UNAUTHENTICATED` | No valid JWT (3.2). |
| 401 | `REAUTH_REQUIRED` | The account is marked `reauth_required`, or becomes so during this request (3.3). |
| 403 | `PROVIDER_FORBIDDEN` | Graph answered `403`. |
| 403 | `MAILBOX_NOT_AVAILABLE` | Graph reports the mailbox as unusable (3.4). |
| 413 | `PAYLOAD_TOO_LARGE` | The body is over 1 MB, or Graph answered `413`. |
| 429 | `RATE_LIMITED` | Graph answered `429`. |
| 502 | `PROVIDER_UNAVAILABLE` | Graph failed or could not be reached. |
| 504 | `PROVIDER_TIMEOUT` | Graph did not answer in 10 seconds. The message may or may not have been sent. |
| 500 | `INTERNAL_ERROR` | Anything else. |

### 4.4 Mark as read: `PATCH /api/v1/messages/{id}`

Sets the read state of one message in Outlook, then in the mirror. It works for a message in any synced folder.

**Request body**

```json
{ "isRead": true }
```

`isRead` is required and must be a boolean. `true` marks the message read, which is the behaviour AC-5 requires. `false` marks it unread through the same path. **(A13)** No other property is accepted.

**Behaviour**

1. Find the message in the account's mirror. If it is not there, stop with `MESSAGE_NOT_FOUND`. The engine does not call Graph for an id it does not hold.
2. Send `PATCH https://graph.microsoft.com/v1.0/me/messages/{id}` with body `{ "isRead": <value> }`. Graph answers `200` with the updated message.
3. Write `isRead` from Graph's response to the row, under the write rule in 5.12. The other fields stay as they are, `lastModifiedDateTime` included, until the notification of this change brings the whole message.
4. Return the stored message, without its body.

The request is idempotent: marking a read message read again succeeds. If Graph refuses or fails, the row is not changed. Outlook is changed first, so the mirror never shows a state Outlook does not have.

**Response: `200 OK`**

```json
{ "data": { "id": "AQMkADAwATM0MDAAMS1iNTcwLWI2NTEtMDACLTAwCgBGAAAD", "isRead": true }, "meta": {} }
```

`data` is a `MessageSummary` (6.3). The example shows two of its fields. The body is left out because the UI already has it when it marks a message read. **(A13)**

**Typed errors**

| Status | Code | When |
|---|---|---|
| 400 | `VALIDATION_ERROR` | The body is not exactly `{ "isRead": boolean }`. |
| 400 | `PROVIDER_REJECTED` | Graph answered `400`. |
| 401 | `UNAUTHENTICATED` | No valid JWT (3.2). |
| 401 | `REAUTH_REQUIRED` | The account is marked `reauth_required`, or becomes so during this request. |
| 403 | `PROVIDER_FORBIDDEN` | Graph answered `403`. |
| 403 | `MAILBOX_NOT_AVAILABLE` | Graph reports the mailbox as unusable. |
| 404 | `MESSAGE_NOT_FOUND` | The account's mirror has no message with this id, including an id that belongs to another account. Or Graph answered `404`, in which case the row is removed. |
| 429 | `RATE_LIMITED` | Graph answered `429`. |
| 502 | `PROVIDER_UNAVAILABLE` | Graph failed or could not be reached. |
| 504 | `PROVIDER_TIMEOUT` | Graph did not answer in 10 seconds. |
| 500 | `INTERNAL_ERROR` | Anything else. |

### 4.5 Start sign-in: `GET /api/v1/auth/microsoft/login`

The UI sends the browser here to sign in, and again whenever it receives `UNAUTHENTICATED` or `REAUTH_REQUIRED`. It is a page load, not a call from the UI's code. Public: it is the entry point for users who have no JWT yet.

**Request.** No parameters and no body.

**Behaviour**

1. Generate `state` (32 random bytes, base64url), a PKCE `code_verifier` (32 random bytes, base64url, 43 characters), and `nonce` (16 random bytes, base64url).
2. Set `vm_oauth` holding the three values (3.2).
3. Let MSAL build the address of the authorize endpoint with `getAuthCodeUrl`, and redirect to it. This sends no request to Microsoft.

**Response: `302 Found`**, with `Cache-Control: no-store` and this `Location`:

```text
https://login.microsoftonline.com/consumers/oauth2/v2.0/authorize
  ?client_id={MICROSOFT_CLIENT_ID}
  &response_type=code
  &redirect_uri={MICROSOFT_REDIRECT_URI}
  &response_mode=query
  &scope=openid profile email offline_access Mail.Read Mail.ReadWrite Mail.Send
  &state={state}
  &nonce={nonce}
  &code_challenge={BASE64URL(SHA256(code_verifier))}
  &code_challenge_method=S256
```

Each value is percent-encoded. The line breaks are for reading only. The order of the parameters does not matter, and MSAL adds a few of its own.

**Typed errors**

| Status | Code | When |
|---|---|---|
| 500 | `INTERNAL_ERROR` | Anything goes wrong. Returned in the JSON envelope. |

### 4.6 Get one message: `GET /api/v1/messages/{id}`

Returns one message from the account's mirror with its full HTML body. It reads the store and never calls Graph. This endpoint exists because the list omits bodies: Vercel caps a response at 4.5 MB, and a page of full bodies can exceed that.

**Request.** Path parameter `id`. No body.

**Response: `200 OK`**

```json
{
  "data": {
    "id": "AQMkADAwATM0MDAAMS1iNTcwLWI2NTEtMDACLTAwCgBGAAAD",
    "subject": "Lunch on Friday?",
    "bodyPreview": "Are you free at 12:30? I booked the place on Main Street.",
    "body": { "contentType": "html", "content": "<html><body><p>Are you free at 12:30?</p></body></html>" },
    "isRead": false
  },
  "meta": {}
}
```

`data` is the full `Message` (6.3). The example shows five of its fields.

`body.content` is HTML written by the sender. Outlook has removed what it considers unsafe, such as scripts, but the UI must still treat it as untrusted: render it in a sandboxed frame and never insert it into the UI's own document.

**Typed errors**

| Status | Code | When |
|---|---|---|
| 401 | `UNAUTHENTICATED` | No valid JWT (3.2). |
| 401 | `REAUTH_REQUIRED` | The account is marked `reauth_required`. |
| 404 | `MESSAGE_NOT_FOUND` | The account's mirror has no message with this id, including an id that belongs to another account. |
| 500 | `INTERNAL_ERROR` | Anything else. |

### 4.7 Folder list: `GET /api/v1/folders`

Returns the account's synced folders as a flat list. The UI reads every page, then builds the tree from `parentFolderId`. This endpoint reads the store and never calls Graph. **(A22)**

**Request**

| Where | Name | Type | Default | Rule |
|---|---|---|---|---|
| Query | `pageSize` | integer | `100` | 1 to 100 |
| Query | `cursor` | string | none | The `meta.nextCursor` of the page before this one (3.1). Left out for the first page. |

With the default page size, a mailbox with up to 100 synced folders fits on one page.

**Response: `200 OK`**

```json
{
  "data": [
    {
      "id": "AQMkADAwATM0MDAAMS1iNTcwLWI2NTEtMDACLTAwCgAuAAAD",
      "parentFolderId": null,
      "displayName": "Inbox",
      "wellKnownName": "inbox",
      "syncedAt": "2026-12-14T09:28:41Z"
    },
    {
      "id": "AQMkADAwATM0MDAAMS1iNTcwLWI2NTEtMDACLTAwCgAuAAAE",
      "parentFolderId": "AQMkADAwATM0MDAAMS1iNTcwLWI2NTEtMDACLTAwCgAuAAAD",
      "displayName": "Projects",
      "wellKnownName": null,
      "syncedAt": "2026-12-14T09:28:55Z"
    },
    {
      "id": "AQMkADAwATM0MDAAMS1iNTcwLWI2NTEtMDACLTAwCgAuAAAF",
      "parentFolderId": "AQMkADAwATM0MDAAMS1iNTcwLWI2NTEtMDACLTAwCgAuAAAE",
      "displayName": "Alpha",
      "wellKnownName": null,
      "syncedAt": null
    }
  ],
  "meta": { "pageSize": 100, "nextCursor": null }
}
```

- `data` is an array of `Folder` (6.3), ordered by `id`. That order means nothing to a person, but it stays the same when a folder is renamed between two pages. The UI sorts the folders by name itself. Folders that are not synced are never listed.
- `parentFolderId` is `null` for a top-level folder. Otherwise it is the id of another folder in the list, which may be on another page.
- `wellKnownName` is `inbox` or `archive` for those two folders and `null` for the user's own. `displayName` is in the mailbox's language, so the UI finds the Inbox by `wellKnownName`.
- `syncedAt` is `null` while the folder's first 50 messages are still loading, and the time that load finished afterwards. The UI calls this endpoint again to see when loading has ended.
- There are no unread or total counts (section 9).

**Typed errors**

| Status | Code | When |
|---|---|---|
| 400 | `VALIDATION_ERROR` | `pageSize` is not an integer in range, or `cursor` cannot be read. |
| 401 | `UNAUTHENTICATED` | No valid JWT (3.2). |
| 401 | `REAUTH_REQUIRED` | The account is marked `reauth_required`. |
| 500 | `INTERNAL_ERROR` | Anything else. |

### 4.8 Microsoft's notifications: `POST /webhook/graph`

Microsoft calls this endpoint for two things: a change in a mailbox, and a warning that a subscription needs attention, which it calls a lifecycle event. Both arrive at this one URL. (D18, D25) The endpoint is public because Microsoft sends no credentials. Each item is authenticated by its `clientState`. Three forms of request arrive here.

**Request, form 1: validation handshake.** Sent by Microsoft while a subscription is being created.

| Where | Name | Type |
|---|---|---|
| Query | `validationToken` | string |

Response: **`200 OK`**, `Content-Type: text/plain; charset=utf-8`, and a body that is exactly the URL-decoded token. Microsoft requires this within 10 seconds, so the handler touches neither the store nor Graph.

**Request, form 2: change notifications.** No `validationToken`; `Content-Type: application/json`.

```json
{
  "value": [
    {
      "subscriptionId": "7f105c7d-2dc5-4530-97cd-4e7ae6534c07",
      "clientState": "c0ffee00c0ffee00c0ffee00c0ffee00c0ffee00c0ffee00c0ffee00c0ffee00",
      "changeType": "created",
      "resource": "Users/00000000-0000-0000-0000-000000000000/Messages/AQMkADAwATM0MDAAMS1iNTcwLWI2NTEtMDACLTAwCgBGAAAD",
      "resourceData": {
        "@odata.type": "#Microsoft.Graph.Message",
        "@odata.id": "Users/00000000-0000-0000-0000-000000000000/Messages/AQMkADAwATM0MDAAMS1iNTcwLWI2NTEtMDACLTAwCgBGAAAD",
        "@odata.etag": "W/\"CQAAABYAAADkrWGo7bouTKlsgTZMr9KwAAAUWRHf\"",
        "id": "AQMkADAwATM0MDAAMS1iNTcwLWI2NTEtMDACLTAwCgBGAAAD"
      },
      "subscriptionExpirationDateTime": "2026-12-20T09:00:00Z",
      "tenantId": "9188040d-6c67-4c5b-b112-36a304b66dad"
    }
  ]
}
```

The engine uses `subscriptionId`, `clientState` and `resourceData.id`. It ignores every other property, including `changeType` (5.8).

**Request, form 3: lifecycle events.** The same outer shape. An item is a lifecycle event when it has the property `lifecycleEvent` with a value other than `null`. With `null` it is a change notification.

```json
{
  "value": [
    {
      "subscriptionId": "7f105c7d-2dc5-4530-97cd-4e7ae6534c07",
      "clientState": "c0ffee00c0ffee00c0ffee00c0ffee00c0ffee00c0ffee00c0ffee00c0ffee00",
      "lifecycleEvent": "reauthorizationRequired",
      "subscriptionExpirationDateTime": "2026-12-20T09:00:00Z",
      "tenantId": "9188040d-6c67-4c5b-b112-36a304b66dad"
    }
  ]
}
```

`lifecycleEvent` is `reauthorizationRequired`, `subscriptionRemoved` or `missed`. An item with any other value but `null` is ignored and logged.

One request can carry items for several subscriptions. The engine decides for each item by itself which of the two it is.

**Behaviour**

1. Validate the shape: a JSON object with a `value` array.
2. For each item, find the `sync_states` row with that `subscription_id`, hash the item's `clientState` with SHA-256, and compare it to `client_state_hash` in constant time. An item with an unknown subscription or a wrong `clientState` is dropped and logged without its contents.
3. Note the delivery: write a row to `webhook_deliveries` (6.6) for every account with an item that passed. Microsoft does not send an accepted delivery again, so from here on this row is the only sign that there is work to finish. (D27)
4. Answer `202`. This happens before any Graph request, so the reply lands inside the 3 seconds Microsoft allows.
5. After the response is sent, process the items that passed step 2: change notifications as described in 5.8, lifecycle events as described in 5.9. The work is kept alive with `waitUntil` from `@vercel/functions`. **(A8)** An item is handled when its work is done or a catch-up has been requested for it. When all items of an account are handled, delete its row. Only then run a catch-up, if one is requested.

A dropped item does not change the status: the response is `202` whether or not any item passed, so a forged request learns nothing.

**Response: `202 Accepted`**, empty body.

**Typed errors**

| Status | Code | When |
|---|---|---|
| 400 | `VALIDATION_ERROR` | The body is not JSON, or has no `value` array. |
| 500 | `INTERNAL_ERROR` | The engine cannot check `clientState` or note the delivery, for example because the store is unreachable. Microsoft retries a non-`2xx` delivery for up to 4 hours. |

### 4.9 The cron endpoint: `POST /api/cron/maintenance`

Vercel Schedules calls this endpoint once a day (8.5). It does the daily run (5.13), which renews the subscriptions before they expire and refreshes the folder trees. (D19, D24)

**Request.** The header `Authorization: Bearer <CRON_SECRET>`. Vercel adds it by itself when the project has a variable of that name. Everything else in the request is ignored.

**Behaviour**

1. Compare the secret in constant time. If it is wrong or missing, stop: nothing is read and nothing is changed.
2. Do the daily run (5.13).
3. Answer when the run has finished. **(A24)**

**Response: `200 OK`**

```json
{ "data": { "renewed": 1, "recreated": 0, "failed": 0, "skipped": 0 }, "meta": {} }
```

The four counts are explained in 5.13. A run in which an account failed still answers `200`, and `failed` says how many did. **(A24)**

**Typed errors**

| Status | Code | When |
|---|---|---|
| 401 | `UNAUTHENTICATED` | The `Authorization` header is missing or carries another secret. |
| 500 | `INTERNAL_ERROR` | The run could not go through the accounts, for example because the store is unreachable. |

## 5. Sync rules

### 5.1 Which folders are synced

The owner's decision (D7): the Inbox, Archive, and every folder the user created, with subfolders at any depth. Sent Items, Drafts, Deleted Items and Junk Email are not synced.

Graph v1.0 does not say on a folder whether it is the Inbox or Drafts. So the engine asks for each well-known folder in the table by name, `GET /me/mailFolders/{name}?$select=id`, and records which id belongs to which name. A `404` whose code is not one of the two mailbox codes in 3.4 means the mailbox has no such folder.

| Well-known name | Role |
|---|---|
| `msgfolderroot` | The root of the folder tree. It is the parent of every top-level folder and is never synced itself. |
| `inbox`, `archive` | Synced, and named in the API through `wellKnownName`. |
| `drafts`, `sentitems`, `deleteditems`, `junkemail`, `outbox`, `conversationhistory`, `syncissues`, `conflicts`, `localfailures`, `serverfailures`, `searchfolders`, `recoverableitemsdeletions` | Excluded. |

Two of Microsoft's names are left out on purpose: `clutter`, and `scheduled`, the folder that Outlook shows as Snoozed. After the first live sign-in both were new folders in the owner's Outlook, and asking for them by name is the most likely cause (D38).

**The rule.** A folder is synced when every folder on the path from it up to the root, itself included, is known to the engine, is not hidden, and is not an excluded folder. **(A23)**

What follows from the rule:

- Subfolders are synced at any depth, as long as nothing above them is excluded or hidden.
- A folder the user deletes in Outlook moves under Deleted Items. It stops being synced, and its messages leave the mirror.
- Any other folder Outlook shows counts as the user's own, including one that Outlook created. Clutter and Snoozed are such folders, in a mailbox that has them.

### 5.2 What the mirror holds

For each synced folder the mirror holds:

- the messages in the folder that were received at or after the folder's `syncedFrom`; and
- messages that were already in the mirror when they were moved into the folder.

`syncedFrom` is set by folder setup (5.6): the `receivedDateTime` of the oldest of the folder's first 50 messages. If the folder held fewer than 50, it is `1970-01-01T00:00:00Z`, so everything counts.

A message leaves the mirror when it is deleted, when it is moved to a folder that is not synced (Deleted Items is one), or when its folder stops being synced. Mail older than a folder's `syncedFrom` does not enter the mirror unless the mirror already held it in another folder. **(A9)**

In two rare cases the mirror drops mail that Outlook still has:

- A lost baseline reduces a folder to its 50 newest messages (5.10).
- While the engine is missing notifications, the user moves old mail out of a folder and then deletes that folder. The next catch-up finds the old folder gone and drops its messages. Those that are older than their new folder's `syncedFrom` do not come back.

### 5.3 Mailbox setup at the first sign-in

Runs inside the callback (4.1, step 8) while `sync_states.initial_synced_at` is empty.

1. **Folders.** Run a folder round (5.5). It loads the folder tree, resolves the well-known names and marks the synced folders.
2. **Subscription.** Make sure the account has a live subscription (5.4).
3. **Inbox.** Run folder setup (5.6) for the Inbox.
4. In one statement, set `initial_synced_at` to now and request a catch-up (5.10).

The callback then issues the JWT and redirects. After its response is sent it runs the requested catch-up, which sets up every other synced folder. **(A7)**

- Every step is safe to repeat. If a step fails, the callback ends with `SYNC_SETUP_FAILED` and the next sign-in starts again at step 1.
- The subscription comes before any folder is read. A change that happens while a folder is loading is either applied through its notification (5.8) or picked up by that folder's baseline (5.6), so nothing is lost.

### 5.4 The subscription

Each account has at most one, and it covers the whole mailbox. **(A11)** "Make sure the account has a live subscription" means: if `subscription_id` is set and `subscription_expires_at` is in the future, keep it; otherwise create one.

To create one, generate a `clientState` (32 random bytes as 64 hexadecimal characters) and send, with the header `Prefer: IdType="ImmutableId"`:

```http
POST https://graph.microsoft.com/v1.0/subscriptions
Content-Type: application/json

{
  "changeType": "created,updated,deleted",
  "notificationUrl": "{GRAPH_WEBHOOK_URL}",
  "lifecycleNotificationUrl": "{GRAPH_WEBHOOK_URL}",
  "resource": "me/messages",
  "expirationDateTime": "<now + 6 days, ISO 8601 UTC>",
  "clientState": "<the generated value>"
}
```

- Both addresses are the same, which Microsoft allows. (D25) Before it answers, Graph checks them with a validation handshake (4.8), and the engine answers it as often as Graph asks.
- On `201 Created`, store Graph's `id` as `subscription_id`, its `expirationDateTime` as `subscription_expires_at`, and the SHA-256 hash of `clientState` as `client_state_hash`. The `clientState` itself is not stored.
- On `409 Conflict`, Graph already has a subscription with the same change types and resource. Call `GET /subscriptions`, send `DELETE /subscriptions/{id}` for each one it lists, and create again. With a delegated token that list holds only this app's subscriptions for this user, and the engine keeps one per account.
- Six days is under Microsoft's maximum for Outlook messages, 10,080 minutes. Notifications do not include resource data.
- Graph delivers notifications for every folder in the mailbox, including folders that are not synced. Applying the id (5.7) sorts them out.
- When a subscription is created for an account that has already completed mailbox setup, a catch-up is requested in the same statement that stores the subscription: changes may have gone unseen while there was none.

### 5.5 The folder round

Graph has no change notifications for folders, so the engine refreshes the folder tree itself. A round first reads, then works out the new tree in memory, and then stores all of it in one transaction.

1. **Stored tree.** Read `folders_delta_link` and `root_folder_id`, and after them the account's rows in `folders`.
2. **Changes.** `GET {folders_delta_link}`, or `GET /me/mailFolders/delta?$select=id,displayName,parentFolderId,isHidden` when there is no link yet. Follow each `@odata.nextLink` until the response carries `@odata.deltaLink`.
3. **New tree.** Apply the changes to the folders from step 1. An entry marked `@removed` takes its folder out. Any other entry adds a folder or updates one. If one is added, resolve the well-known names again (5.1), and take the root's id and the name of every folder from the answers. Then decide `synced` for every folder by the rule in 5.1.
4. **Store.** Hand the whole tree to `store_folder_tree` (6.8), with the link from step 1 and the new `@odata.deltaLink` URL, whole and unchanged. In one transaction it deletes every folder that is no longer in the tree, together with its messages, and empties every folder that is not synced. It writes nothing if another round has stored its tree since step 1. In that case start again at step 1. When this happens for the third time, the round has failed.
5. **Folders to load.** If the account has completed mailbox setup and any synced folder is not set up (`initial_synced_at` empty), request a catch-up, unless this round is part of a catch-up (5.10), which sets those folders up itself.

A round that fails or is cut off before step 4 has changed nothing, and the next one does its work.

If Graph answers the link with `410 Gone`, or with an error whose code is `syncStateNotFound`, the link is no longer valid: repeat step 2 without a link. The answer then lists every folder there is, so a folder from step 1 that it does not contain is taken out as well.

A folder round runs:

| When | Where |
|---|---|
| During mailbox setup | 5.3 |
| In every catch-up, before messages are read | 5.10 |
| When a notification names a folder the store does not know | 5.7 |
| Once a day | 5.13 |

So a new folder shows up as soon as mail lands in it. A folder that is renamed, moved or deleted in Outlook, or created and left empty, shows up at the next daily run at the latest. **(A21)**

### 5.6 Folder setup

Loads one synced folder for the first time.

1. **First 50.** `GET /me/mailFolders/{folderId}/messages?$top=50&$orderby=receivedDateTime desc&$select={FIELDS}`. Upsert every message returned. Then set the folder's `synced_from` as in 5.2, but only while the folder is not set up. If other work has set it up in the meantime, stop: nothing is left to do.
2. **Delta baseline.** `GET /me/mailFolders/{folderId}/messages/delta?$select=id,isRead,lastModifiedDateTime&$filter=receivedDateTime ge {synced_from}`. Follow each `@odata.nextLink` until the response carries `@odata.deltaLink`, collecting the entries. Then apply the id (5.7) of:
   - every message the baseline lists that the mirror does not hold in this folder, or holds with another `isRead` or `lastModifiedDateTime`, because it arrived or was changed in the meantime; and
   - every message the mirror holds in this folder and the baseline does not list. It was deleted or moved in the meantime, or it is older than the folder's `synced_from` and stays (5.2). The mirror decides here, and not the answer to step 1, because an earlier setup that was cut off may have left messages behind.
3. **Finish.** In one statement, store the `@odata.deltaLink` URL whole and unchanged as the folder's `delta_link`, and set its `initial_synced_at` to now, but only if the folder is still synced and still has the `synced_from` that this setup gave it. Otherwise other work has changed the folder in the meantime, and this setup has failed.

If a step fails, the folder stays without `initial_synced_at`, and setup starts again at step 1 the next time.

The delta query leaves out the content on purpose: delta tells the engine which messages changed, and each one is then read in full through one write path (5.7). **(A10)** There is a second reason to select `isRead` and `lastModifiedDateTime`. For users and groups, Graph reports only changes to the selected properties, and Microsoft does not say whether the same holds for messages. With these two selected, the engine is safe either way: `lastModifiedDateTime` is the time of a message's last change, and `isRead` is the change AC-5 depends on.

### 5.7 Applying an id

This is the one path by which a notification or a delta entry changes the mirror. It takes an account and a message id.

1. `GET /me/messages/{id}?$select={FIELDS}`.
2. Graph answers `404`, and not with a mailbox code (3.4): remove the row, if there is one, under the write rule in 5.12. Done.
3. Find the message's `parentFolderId` among the account's folders. If the store does not know that folder, run a folder round (5.5) and look again. Within one unit of work (3.3) the same folder is looked for only once. A folder that is still unknown counts as not synced.
4. The folder is not synced: remove the row in the same way. Done.
5. The mirror does not hold the message, and the folder has no `synced_from` yet or the message's `receivedDateTime` is before it: do not store it. Done. In the first case the folder has not been loaded, and folder setup will load it (5.6). In the second the message is outside the mirror (5.2).
6. Otherwise upsert the message, under the write rule in 5.12.
7. If a step fails, request a catch-up (5.10). The request in step 1 gets its retries first (3.4).

Graph's `GET` returns the message as it is now, wherever it is now. That is why one rule covers arrivals, changes, moves between folders and deletions.

### 5.8 Processing change notifications

For the change notifications that passed the checks in 4.8, after the `202` has been sent, the engine does this for each account:

1. If the account is `reauth_required`, request a catch-up and stop. Repair runs it after the next sign-in (5.11).
2. Apply the id of each item (5.7), whatever its `changeType`. Several items for one message need only one fetch.
3. If a catch-up is requested for the account, run it (5.10).

An account that is still in mailbox setup is handled the same way. Step 5 of 5.7 keeps a notification from storing anything in a folder that has not been loaded.

AC-3 says the engine fetches the changed message after each notification. Step 2 is that fetch, and it is the same for `created`, `updated` and `deleted`. Microsoft does not document which change type a move between folders produces, so the engine does not depend on it.

### 5.9 Lifecycle events

For each lifecycle event that passed the checks in 4.8, after the `202` has been sent:

| `lifecycleEvent` | The engine does |
|---|---|
| `reauthorizationRequired` | `PATCH /subscriptions/{id}` with `{ "expirationDateTime": "<now + 6 days>" }` and stores the new expiry. This one request both reauthorises and renews. If Graph answers `404`, the engine does the same as for `subscriptionRemoved`. |
| `subscriptionRemoved` | Clears the stored subscription, creates a new one (5.4), then runs the catch-up that creation requested. |
| `missed` | Requests a catch-up and runs it. |

If a request to Graph still fails after its retries (3.4), the engine requests a catch-up. Every catch-up begins by renewing the subscription, or by creating the one that is missing (5.10).

After a `PATCH` that succeeded the engine does not request a catch-up. The event can come every few minutes, and a catch-up after each one would amount to polling. What this can miss is described in 5.10.

If the account is `reauth_required`, the engine can only record the event: it clears the stored subscription on `subscriptionRemoved` and requests a catch-up. Repair at the next sign-in does the rest (5.11).

The engine never calls `POST /subscriptions/{id}/reauthorize`. Microsoft forbids mixing it with `PATCH` on the same subscription within 10 minutes, and `PATCH` alone does both jobs. **(A11)**

### 5.10 Catch-up

A catch-up brings one account's mirror back in line with Outlook after something may have been missed, and loads the folders that are not set up yet.

**Requesting a catch-up** sets `sync_states.catch_up_requested_at` to now. These events request one:

| Event | Where |
|---|---|
| Mailbox setup completes | 5.3 |
| A subscription is created after mailbox setup | 5.4 |
| A message could not be fetched | 5.7 |
| A folder round finds a synced folder that is not set up | 5.5 |
| Microsoft sends `missed` or `subscriptionRemoved`, or a lifecycle event cannot be handled | 5.9 |
| A notification arrives for an account that is `reauth_required` | 5.8 |
| An account signs in again after being `reauth_required` | 4.1, 5.11 |
| A webhook delivery was cut off before its work was done | Below |

**Running a catch-up.** A requested catch-up is run by the callback after its response (4.1), by notification and lifecycle processing after they handle a delivery (5.8, 5.9), and by the daily run (5.13). It never runs for an account that is `reauth_required` or has not completed mailbox setup.

**Deliveries that were cut off.** Each of these three first looks for rows of the account in `webhook_deliveries` that are more than 5 minutes old. No function runs longer than that, so the work of such a delivery was cut off. If there are any, the engine requests a catch-up and then deletes them. Only after that does it see whether there is a catch-up to run. (D27)

The steps of a catch-up:

1. **Claim.** Continue only if `catch_up_started_at` is empty or more than 5 minutes old, and set it to now in the same statement. Otherwise stop: another catch-up is running.
2. **Subscription.** Renew it, or create the one that is missing, as in step 1 of the daily run (5.13). Leave this out if the same unit of work (3.3) has already done it. Microsoft can hold notifications back until it gets the reauthorization it asked for (5.9), and what changes after this catch-up would then go unseen. A failure here does not stop the catch-up. Then remember the current value of `catch_up_requested_at`. This comes last, because creating a subscription requests a catch-up (5.4), and this one is already the answer.
3. **Folders.** Run a folder round (5.5).
4. **Each synced folder, the Inbox first.** If the folder is not set up, run folder setup (5.6). If it is, run a delta round (below). A failure in one folder does not stop the others.
5. **Finish.** Clear `catch_up_started_at`. If every step succeeded, clear `catch_up_requested_at`, but only if it still has the value remembered in step 2. A request made while the catch-up was running therefore stays.

The claim keeps two catch-ups from loading the same folders at once. Its 5 minutes match Vercel's default time limit for a function. If that limit is raised, these 5 minutes and the ones for deliveries are raised with it. Work that the time limit cuts off is finished by the next catch-up, which finds the folders that are already set up and only runs a delta round on them. **(A7)**

**Delta round** for one folder:

1. `GET {delta_link}`. Follow each `@odata.nextLink` until the response carries `@odata.deltaLink`.
2. Apply the id of every entry (5.7), including entries marked `@removed`. The fetch shows whether the message is gone or has moved to another synced folder.
3. If every entry was handled, store the new `@odata.deltaLink` as the folder's `delta_link` and set `last_delta_at` to now. Otherwise keep the old link. The round is then repeated by the next catch-up, which is safe because applying an id twice changes nothing.

**What a delta round does not see.** The baseline is filtered by `synced_from`. For a message that is older, which the mirror holds because it was moved into the folder, Graph reports only that it was read, marked unread, or has left the folder. If the notification of any other change is lost, such as a flag or a category, the mirror shows the old value until the message changes again.

**Lost baseline.** If Graph answers a folder's delta link with `410 Gone`, or with an error whose code is `syncStateNotFound`, whatever its status, `404` included, only the link is lost. The folder is loaded afresh: fetch its 50 newest messages (5.6, step 1, without writing them yet); put them in place of the folder's messages and set `synced_from`, in one transaction, with `replace_folder_messages` (6.8); then build and store a new baseline (5.6, steps 2 and 3). Until that is done the folder keeps its old link, so if the work is cut off, the next catch-up gets the same answer and loads the folder again. If this loading shows that the folder no longer exists, the next rule applies and it is deleted. (D35)

**Folder gone.** If Graph answers `404` for a folder during folder setup, a delta round or the loading after a lost baseline, and neither with a mailbox code (3.4) nor, for a delta link, with `syncStateNotFound`, the folder no longer exists: delete its row, and its messages go with it.

**No polling.** A catch-up runs only after one of the events in the table above. Nothing asks Graph for messages on a schedule. The daily run (5.13) renews subscriptions and refreshes the folder tree, which Graph cannot push. It reads messages only when a catch-up has been requested.

This has a price. If Microsoft loses a notification and does not send `missed`, the change stays unseen until the message changes again or something else requests a catch-up. The same is true of a change made while Microsoft was holding notifications back because `reauthorizationRequired` had not been answered yet: the engine is not told that this has happened.

### 5.11 Repair at sign-in

Runs inside the callback (4.1, step 8) when the account has already completed mailbox setup. It makes sure the account has a live subscription (5.4).

If the account was `reauth_required` before this sign-in, a catch-up is already requested: step 7 of the callback does that before it sets the status to `active`. In the other order, a sign-in that is cut off between the two would leave an active account with a gap that nothing knows about.

After its response the callback runs a catch-up if one is requested. With a live subscription and nothing requested, repair sends no Graph request.

### 5.12 The write rule

Every write of a message carries `fetchedAt`: the moment the engine sent the Graph request that produced the copy.

- An upsert is applied only if no row exists or the stored `fetched_at` is not later than the incoming one.
- The removal of a message (5.7, and a `404` to the `PATCH` in 4.4) is applied only if the stored `fetched_at` is not later than the moment the engine sent the request that led to it.
- When the message's folder has been deleted or has stopped being synced in the meantime, an upsert stores nothing. If the mirror still holds a row for the message, it removes that row, under the same condition as any removal. The messages of such a folder are removed without a condition (5.5).

The database applies these conditions itself, in the same statement as the write: upserts go through `upsert_messages` (6.8), and mark-as-read (4.4) and removals are an `update` and a `delete` that compare `fetched_at`. A check in the engine before the write would leave a gap between the two.

Graph can replay changes, and a notification, a delta round and a `PATCH` can touch the same message at almost the same time. With this rule the most recent observation wins, and an older copy can never overwrite a newer one.

Mark-as-read writes only `isRead`. It leaves `lastModifiedDateTime` alone, because folder setup takes that value as a sign that the whole row is up to date (5.6). It still counts as a new copy, so a full copy that was fetched just before it is refused. That corrects itself: Graph reports the `PATCH` as a change, and the fetch that follows brings the whole row up to date. The exception is a `PATCH` that changed nothing, because the message already had that read state. Graph may then report nothing, and a flag or a category that was changed at the same moment can stay out of date until the message changes again.

One narrow race remains. A copy can be fetched before its message is removed, or before its folder is loaded, and be written only afterwards. The mirror then holds a row that Outlook no longer agrees with. It is corrected the next time anything makes the engine fetch the message. In most cases that is the notification of the very change the copy missed.

### 5.13 The daily run

The cron endpoint (4.9) does this run, and Vercel Schedules calls it once a day (8.5). (D19) For each account whose status is `active` and whose mailbox setup has completed, one after another:

1. **Subscription.** If the account has none, or it has expired, create one (5.4). Otherwise send `PATCH https://graph.microsoft.com/v1.0/subscriptions/{id}` with `{ "expirationDateTime": "<now + 6 days>" }` and store the expiry Graph returns. If Graph answers `404`, create a new one.
2. **Folders and gaps.** If a catch-up is requested, run it. Otherwise run a folder round (5.5), and if that round requests a catch-up, run it.

A failure on one account is logged and counted, and the run goes on to the next account. A failed refresh marks that account `reauth_required` as in 3.3.

The run ends with four counts, which the endpoint returns and logs in one line. Every account counts exactly once:

| Count | Accounts |
|---|---|
| `renewed` | The subscription was extended, and everything else succeeded. |
| `recreated` | The subscription was created anew, and everything else succeeded. |
| `failed` | Any step failed. |
| `skipped` | The account is `reauth_required`, or its mailbox setup has not completed. |

The run logs nothing else about an account's mail.

Vercel may start a run more than once, and two runs may overlap. Every step above is safe to repeat. Vercel does not repeat a run that failed. The next day's run does the work.

Subscriptions are kept alive in two ways, and either alone would do it:

- The daily run extends the subscription of every account it does not skip to 6 days from now. A subscription therefore survives five missed runs.
- Microsoft's `reauthorizationRequired` event (5.9) triggers the same extension at once.

Only an account that the daily run skips can lose its subscription. When it is `reauth_required`, the engine has no token to renew it with. The next sign-in creates a new one (5.3, 5.11).

## 6. Data model

Five tables, `messages`, `folders`, `accounts`, `sync_states` and `webhook_deliveries`, and three SQL functions (6.8). No other table, column or function exists without a change to this contract. Indexes beyond the ones named here are the schema session's call. API fields are camelCase; columns are snake_case.

### 6.1 `messages`: the stored message

One row per message per account. Primary key (`account_id`, `id`). Foreign key (`account_id`, `parent_folder_id`) to `folders`, cascade on delete. Two indexes for the list: (`account_id`, `received_date_time` descending, `id` descending) and (`account_id`, `parent_folder_id`, `received_date_time` descending, `id` descending).

| API field | Column | Postgres type | Graph `message` source | Notes |
|---|---|---|---|---|
| `id` | `id` | `text`, not null | `id` | The immutable form, obtained with `Prefer: IdType="ImmutableId"`. It stays the same when the message moves between folders. Opaque and case-sensitive. |
| (internal) | `account_id` | `uuid`, not null | None: set by the engine | References `accounts(id)`, cascade on delete. Never returned by the API. |
| `conversationId` | `conversation_id` | `text`, null | `conversationId` | |
| `internetMessageId` | `internet_message_id` | `text`, null | `internetMessageId` | |
| `parentFolderId` | `parent_folder_id` | `text`, not null | `parentFolderId` | The synced folder that holds the message now. |
| `subject` | `subject` | `text`, null | `subject` | |
| `bodyPreview` | `body_preview` | `text`, not null | `bodyPreview` | The first 255 characters of the body, as text. |
| `body.contentType` | `body_content_type` | `text`, not null | `body.contentType` | `html` or `text`. |
| `body.content` | `body_content` | `text`, not null | `body.content` | As returned with `outlook.body-content-type="html"`, after Outlook's default removal of unsafe HTML. |
| `from` | `from_recipient` | `jsonb`, null | `from.emailAddress` | A `Recipient` (6.3). |
| `sender` | `sender` | `jsonb`, null | `sender.emailAddress` | A `Recipient`. |
| `toRecipients` | `to_recipients` | `jsonb`, not null | `toRecipients[].emailAddress` | Array of `Recipient`; `[]` when empty. |
| `ccRecipients` | `cc_recipients` | `jsonb`, not null | `ccRecipients[].emailAddress` | Same. |
| `bccRecipients` | `bcc_recipients` | `jsonb`, not null | `bccRecipients[].emailAddress` | Same. |
| `replyTo` | `reply_to` | `jsonb`, not null | `replyTo[].emailAddress` | Same. |
| `receivedDateTime` | `received_date_time` | `timestamptz`, not null | `receivedDateTime` | |
| `sentDateTime` | `sent_date_time` | `timestamptz`, null | `sentDateTime` | |
| `lastModifiedDateTime` | `last_modified_date_time` | `timestamptz`, not null | `lastModifiedDateTime` | |
| `isRead` | `is_read` | `boolean`, not null | `isRead` | |
| `hasAttachments` | `has_attachments` | `boolean`, not null | `hasAttachments` | Graph does not count inline attachments. |
| `importance` | `importance` | `text`, not null | `importance` | `low`, `normal` or `high`. |
| `inferenceClassification` | `inference_classification` | `text`, null | `inferenceClassification` | `focused` or `other`. |
| `flagStatus` | `flag_status` | `text`, not null | `flag.flagStatus` | `notFlagged`, `complete` or `flagged`. `notFlagged` when Graph sends no `flag`. |
| `categories` | `categories` | `text[]`, not null | `categories` | `{}` when empty. |
| `webLink` | `web_link` | `text`, null | `webLink` | Opens the message in Outlook on the web. |
| `fetchedAt` | `fetched_at` | `timestamptz`, not null | None: set by the engine | When the engine requested this copy from Graph (5.12). |

The column for `from` is named `from_recipient` because `from` is a reserved word in SQL.

### 6.2 Graph `message` properties that are not stored

Together with 6.1 this accounts for all 31 properties of the Graph `message` resource.

| Graph property | Why it is not stored |
|---|---|
| `changeKey` | A version marker. The engine orders writes by `fetchedAt` instead. |
| `conversationIndex` | Binary thread position. Conversation views are out of scope. |
| `createdDateTime` | For received mail it adds nothing to `receivedDateTime`. |
| `flag.completedDateTime`, `flag.dueDateTime`, `flag.startDateTime` | Follow-up dates. Only the flag's status is kept. |
| `internetMessageHeaders` | Large, returned only on request, and not used by the UI. |
| `isDeliveryReceiptRequested`, `isReadReceiptRequested` | Receipts are out of scope. |
| `isDraft` | Drafts is not a synced folder, and drafts are out of scope. |
| `uniqueBody` | Only returned on request. `body` is kept whole instead. |
| Relationships: `attachments`, `extensions`, `singleValueExtendedProperties`, `multiValueExtendedProperties` | Attachments and extensions are out of scope. |

### 6.3 API shapes

```ts
type Recipient = { name: string | null; address: string | null };

type MessageSummary = {
  id: string;
  conversationId: string | null;
  internetMessageId: string | null;
  parentFolderId: string;
  subject: string | null;
  bodyPreview: string;
  from: Recipient | null;
  sender: Recipient | null;
  toRecipients: Recipient[];
  ccRecipients: Recipient[];
  bccRecipients: Recipient[];
  replyTo: Recipient[];
  receivedDateTime: string;       // ISO 8601 UTC
  sentDateTime: string | null;
  lastModifiedDateTime: string;
  isRead: boolean;
  hasAttachments: boolean;
  importance: "low" | "normal" | "high";
  inferenceClassification: "focused" | "other" | null;
  flagStatus: "notFlagged" | "complete" | "flagged";
  categories: string[];
  webLink: string | null;
  fetchedAt: string;
};

type Message = MessageSummary & {
  body: { contentType: "html" | "text"; content: string };
};

type Folder = {
  id: string;
  parentFolderId: string | null;  // null for a top-level folder
  displayName: string;
  wellKnownName: "inbox" | "archive" | null;
  syncedAt: string | null;        // null while the first 50 messages are loading
};
```

A `Recipient` is Graph's `emailAddress` object flattened: `{ "emailAddress": { "name": "Sam Rivera", "address": "sam@example.com" } }` becomes `{ "name": "Sam Rivera", "address": "sam@example.com" }`. In a send request (4.3) `address` is required and `name` is optional.

### 6.4 `folders`

One row per mail folder the folder round has reported for the account, synced or not. Primary key (`account_id`, `id`). The API returns only the rows where `synced` is true.

| API field | Column | Postgres type | Graph `mailFolder` source | Notes |
|---|---|---|---|---|
| `id` | `id` | `text`, not null | `id` | Graph keeps a folder's id constant, also when the folder is renamed or moved. |
| (internal) | `account_id` | `uuid`, not null | None: set by the engine | References `accounts(id)`, cascade on delete. |
| `parentFolderId` | `parent_folder_id` | `text`, null | `parentFolderId` | Stored as Graph gives it. The API returns `null` when it equals `sync_states.root_folder_id`. |
| `displayName` | `display_name` | `text`, not null | `displayName` | In the mailbox's language. |
| (internal) | `is_hidden` | `boolean`, not null | `isHidden` | A hidden folder is never synced. |
| `wellKnownName` | `well_known_name` | `text`, null | None: the engine asks Graph for each well-known name (5.1) | One of the names in 5.1, or null. The API returns it only for `inbox` and `archive`. |
| (internal) | `synced` | `boolean`, not null, default `false` | None: decided by the rule in 5.1 | Recomputed in every folder round. |
| (internal) | `synced_from` | `timestamptz`, null | None: set by folder setup | The start of the folder's window (5.2). |
| (internal) | `delta_link` | `text`, null | None: the `@odata.deltaLink` of the folder's message delta | Stored whole. |
| `syncedAt` | `initial_synced_at` | `timestamptz`, null | None: set by folder setup | When the folder's first load finished. Null means it has not. |
| (internal) | `last_delta_at` | `timestamptz`, null | None | When the folder's last delta round finished. |
| (internal) | `updated_at` | `timestamptz`, not null | None | Bookkeeping. |

Graph's `mailFolder` has seven properties. The three that are not stored are `childFolderCount`, which the tree already shows, and `totalItemCount` and `unreadItemCount`, which change with every message while Graph sends no notification for folders. Counts are out of scope.

### 6.5 `accounts`

One row per signed-in Microsoft user.

| Column | Postgres type | Holds |
|---|---|---|
| `id` | `uuid`, primary key | Generated by the engine, not by the database, because it is bound into the encryption of the token cache (3.3). |
| `microsoft_user_id` | `text`, not null, unique | The ID token's `oid` claim. The account's identity. |
| `email` | `text`, not null | The lower-cased `email` claim, else `preferred_username`. Used for display and the allowlist only, never as a key. |
| `display_name` | `text`, null | The `name` claim. |
| `status` | `text`, not null | `active` or `reauth_required`. |
| `token_cache_ciphertext` | `text`, null | The encrypted MSAL cache, which holds the account's access, refresh and ID token (3.3). Null only while the status is `reauth_required`. |
| `granted_scopes` | `text`, not null | The scopes of the last token response, separated by spaces and spelled exactly as Microsoft returned them. The token layer asks with these (3.3). |
| `created_at`, `updated_at` | `timestamptz`, not null | `updated_at` changes with every write to the row. The token layer relies on that (3.3). |

### 6.6 `sync_states` and `webhook_deliveries`

`sync_states` has one row per account, created when mailbox setup starts.

| Column | Postgres type | Holds |
|---|---|---|
| `account_id` | `uuid`, primary key | References `accounts(id)`, cascade on delete. |
| `root_folder_id` | `text`, null | Graph's id for `msgfolderroot`, the root of the folder tree. |
| `folders_delta_link` | `text`, null | The last `@odata.deltaLink` of the folder round, whole. |
| `initial_synced_at` | `timestamptz`, null | When mailbox setup (5.3) completed. Null means it has not. |
| `catch_up_requested_at` | `timestamptz`, null | Set when a catch-up is requested, cleared when one completes (5.10). |
| `catch_up_started_at` | `timestamptz`, null | Set while a catch-up is running (5.10). |
| `subscription_id` | `text`, null, unique | Graph's subscription id. |
| `subscription_expires_at` | `timestamptz`, null | When the subscription expires. |
| `client_state_hash` | `text`, null | SHA-256 of the subscription's `clientState`, in hexadecimal. |
| `updated_at` | `timestamptz`, not null | Bookkeeping. |

`webhook_deliveries` has one row for each account in a webhook delivery that is still being worked on (4.8). Most of the time it is empty. (D27)

| Column | Postgres type | Holds |
|---|---|---|
| `id` | `uuid`, primary key | Generated by the engine, so that it can delete exactly this row when the work is done. |
| `account_id` | `uuid`, not null | References `accounts(id)`, cascade on delete. |
| `received_at` | `timestamptz`, not null | When the engine noted the delivery. A row that is more than 5 minutes old belongs to a delivery that was cut off (5.10). |

### 6.7 Rules for all five tables

**Access**

- The engine reaches the store through `@supabase/supabase-js`, and only the code in `src/db/` uses it. (D15) The client signs in with `SUPABASE_SERVICE_ROLE_KEY`, so the database sees the role `service_role`. Supabase Auth, Realtime and Storage are not used. **(A15)**
- Row Level Security is enabled on every table, with no policies. Supabase exposes tables through a public Data API, and this keeps anyone who has only the project's public key from reading or writing any of them.
- `service_role` is not bound by Row Level Security. So every query that touches `messages` or `folders` filters by `account_id`. Nothing else keeps one account's mail from another, and this is what C-4 tests.
- The migrations grant `service_role` the rights it needs on the five tables, and take every right on them away from `anon` and `authenticated`.

**What the Supabase client does not do**

- It sends one statement per call and cannot join several into a transaction. Where changes must happen together, the engine calls an SQL function (6.8). Everywhere else the steps in section 5 are written so that work cut off halfway is repeated safely.
- It returns at most 1,000 rows per request, which is Supabase's default, and gives no sign that it has cut off the rest. Code that needs every row of an account reads in pages.
- It puts filters into the address of the request. A lookup of many ids is therefore split into small groups.
- It returns a `timestamptz` with the offset `+00:00`. `src/db/` turns that into the form of 3.1, which ends in `Z`.

**Columns**

- The columns that hold a Graph id (`id` and `parent_folder_id` in `messages` and `folders`) are declared `collate "C"`. The database then orders ids the way JavaScript does, so the in-memory stores (7.2) and the real one return lists in the same order.
- The engine sets the timestamps, `created_at` and `updated_at` included. The database has no triggers.

### 6.8 SQL functions

Three writes are more than one plain call of the client can do: the upsert of messages, which depends on the row that is already there, and the replacement of a folder's messages and the storing of a folder tree, which each need a transaction. The schema session writes them as SQL functions, and the engine calls them with `rpc()`. **(A29)** Every other write that depends on a condition is one `update` or `delete` with a filter.

| Function | What it does |
|---|---|
| `upsert_messages(p_account_id uuid, p_messages jsonb)` | Writes each message under the rule in 5.12: inserts it when there is no row, updates the row when the stored `fetched_at` is not later than the new one, and otherwise leaves it alone. A message whose folder has no row for this account, or is not synced, is not written. Its own row, if there is one, is deleted when its `fetched_at` is not later than the new one. |
| `replace_folder_messages(p_account_id uuid, p_folder_id text, p_synced_from timestamptz, p_messages jsonb)` | In one transaction: deletes the folder's messages that are not among the given ones, writes the given ones as `upsert_messages` does, and sets the folder's `synced_from`, and its `updated_at` to the current time. |
| `store_folder_tree(p_account_id uuid, p_old_link text, p_new_link text, p_root_folder_id text, p_folders jsonb)` | In one transaction: locks the account's row in `sync_states` and compares its `folders_delta_link` with `p_old_link`. Either may be null. If they differ, it writes nothing and returns `false`. Otherwise it deletes the account's folders that are not among the given ones, and inserts or updates the given ones. It deletes all messages of every folder that is not synced, and clears that folder's `synced_from`, `delta_link`, `initial_synced_at` and `last_delta_at`. In a folder that is synced it leaves these four alone. Then it stores `root_folder_id` and the new link, and returns `true`. |

- The first two return nothing (`void`), the third a `boolean`.
- `p_messages` is an array of objects whose keys are the column names in 6.1, without `account_id`. The engine passes at most 50 messages in one call.
- `p_folders` is the complete tree: one object for each folder of the account, with the keys `id`, `parent_folder_id`, `display_name`, `is_hidden`, `well_known_name` and `synced`.
- The two that write messages read the folder's row with `for share`. A folder round that takes the folder out of the sync at the same moment then waits, and removes the new messages too. For that, `store_folder_tree` deletes messages in a statement that comes after the one that updates the folders.
- All three are in the schema `public`, like the tables, with `security invoker` and an empty `search_path`.
- PostgreSQL lets everyone execute a new function, and Supabase publishes functions through its Data API. So the migration takes the right to execute them away from `public`, `anon` and `authenticated`, and grants it to `service_role`.

## 7. Two-session sequencing rule

**The rule, as the owner stated it: the schema session cannot be merged until the server logic tests pass.** The owner's first wording added that the schema is not reviewed before then either. Both hold here.

The owner has also decided the branches and the main folders of the two sessions (D20). The rest of this section is this contract's proposal for making the rule work, and can be amended. **(A16)**

### 7.1 The two sessions

| | Server session | Schema session |
|---|---|---|
| Branch | `main` | `schema` |
| Builds | All code: the functions, sign-in and the token layer, the provider (7.6), sync, send, the webhook, the daily run, and the stores in `src/db/`. | The database: the migrations that create the tables, rights and SQL functions of section 6, and the TypeScript types generated from them. |
| Owns | `src/` (without `src/types/database.ts`), `api/`, and everything the owner has not assigned: `tests/`, `scripts/`, `public/`, `package.json`, `tsconfig.json`, `vercel.json`, `.env.example`, `.gitignore`, the Jest and linter configuration and the API documentation. | `supabase/`, with the migrations in `supabase/migrations/` (D26), and the file `src/types/database.ts` (D28). Nothing else. It never writes to `src/db/`. |
| Tests | Writes all of them. Those in `tests/unit/` need no database and no network: Microsoft is faked at the HTTP boundary. Those in `tests/integration/` run against the Supabase instance kept for tests (8.3). | Writes none. It proves its migrations by applying them to an empty database and by the tests in `tests/integration/`. |

The build starts from `main` as it is, with the documents and the project skeleton. The `schema` branch starts from the same commit.

The sessions work in one local repository, each in its own working tree, so each can read the other's branch without a push. A session pushes a branch only when the owner asks. Whether the schema is reviewed as a pull request or locally is the owner's choice.

### 7.2 The seam between them

- The seam is section 6: the tables, columns and SQL functions, by name. Both sessions work from it, so neither waits for the other's code.
- Server code reaches the store only through store interfaces. The server session writes them from section 6 in unit 1 (7.7). Each has two versions, both in `src/db/`: one in memory and one on Supabase, written in the unit that first needs it.
- One store test suite is written against the interfaces alone. `npm test` runs it on the in-memory stores, and `npm run test:db` runs it on the Supabase stores.
- The handlers and the daily run are built by functions that take the stores as arguments. The files in `api/` pass in the Supabase stores, and the tests pass in the in-memory ones. Handlers that go on working after their response take `waitUntil` in the same way. Outside Vercel the real one does nothing, so the tests pass in one that lets them wait for the work.
- The schema session writes the migrations, and generates `src/types/database.ts` from them with the Supabase CLI (`npm run db:types`).
- Neither is on `main` before gate 2. Until then `src/db/` uses row types of its own, written by hand from section 6. After gate 2 the server session puts the generated types in their place, in a commit that changes nothing but types. From then on the type check fails wherever the code and the schema disagree.
- Until gate 2 the two sides meet in the databases: the development and the test database carry the draft migrations of the `schema` branch (8.2). That is how the server session can run `npm run test:db` and the unit checks from `main`.

### 7.3 The gates, in order

1. **The server logic is done.** The checks of units 1 to 7 are confirmed (7.7), and `npm test`, the linter and the type check pass on `main` with no skipped tests.
2. **Only then is the schema reviewed and merged.** The `schema` branch is rebased onto `main` and reviewed. It is merged, by fast-forward, when all of this holds: its migrations apply to an empty database; the check of unit 8 is confirmed, which includes `npm run test:db` (7.7); `npm test`, the linter and the type check still pass; and the local live check (2.3) has passed on the branch.
3. **Then the engine is deployed** to Vercel, once `src/db/` uses the generated types (7.2), and the deployed check (2.4) is run.

Each gate needs the owner's approval (8.4).

Until gate 1 is passed:

- The `schema` branch stays a draft. Nobody reviews it, and it is not merged. Applying its migrations to the development and test databases is not reviewing them.
- `npm test` does not depend on a migration or on a running database.
- If the schema session finds that section 6 cannot be built as written, it stops and tells the owner. It does not change the contract, and it does not work around the problem in the server session's files.

Defects found along the way:

- **In the server session's paths.** Fixed on `main`, with a test that fails without the fix, and the check of the unit concerned is repeated. If the `schema` branch has already been rebased, it is rebased again.
- **In the schema session's paths, before gate 2.** Fixed in the draft migration itself. The development and test databases are then rebuilt from it.
- **In the schema session's paths, after gate 2.** Fixed with a new migration on the `schema` branch, which is first brought up to `main` and then merged by fast-forward. A migration that has been merged is never edited.
- **When a fix needs this contract to change,** the owner amends the contract first, in a commit of its own.

### 7.4 Git history

AC-9 says history is clean and sequential. This contract reads that as: **(A17)**

- `main` is a single line with no merge commits. The `schema` branch is rebased onto it and merged by fast-forward.
- The order on `main` is: what was there before the build, then the server session's commits, then the `schema` branch's commits, then whatever follows gate 2, such as the generated types and later fixes.
- From unit 1 on, each commit builds, passes the tests that exist at that commit, and has a message that follows Conventional Commits (`feat:`, `fix:`, `test:`, `docs:`, `chore:`). The commits made before that stay as they are.
- No fixup, squash-me or work-in-progress commits reach `main`. The server session commits there directly, so it commits a step only when the step is finished.
- No commit contains a secret. From unit 1 on, `.gitignore` covers `.env` and every `.env.*` file except `.env.example`.
- A push deploys nothing (8.5).

### 7.5 Left to the builders

This contract does not choose, and the sessions decide for themselves: the validation library, the logger, the linter, file names inside `src/`, the names and signatures of the store interfaces and of the provider interface, the page size of delta requests, how many Graph requests run at once (never more than four in one unit of work), and whether to add CI. JWTs are signed and checked with `jsonwebtoken`, which the skeleton already contains.

### 7.6 The provider interface

Unit 1 of `build_sequence.md` is a provider abstraction interface: the one place through which server code reaches the mail provider. Microsoft Graph is the only provider this contract builds. **(A27)**

- Server code sends requests to Microsoft only through this interface. Nothing else in `src/` builds a request to Graph or uses MSAL.
- The interface has a method for each of the fourteen operations in the table. These are the "required methods" in unit 1's check.
- Its methods take and return the engine's own shapes (section 6), and plain strings for delta links and subscription ids. Graph's JSON does not cross it, so the code that calls it does not depend on Graph's request and response formats.
- The Graph implementation, in `src/providers/graph/`, contains the token layer (3.3): MSAL runs there, and it loads and saves the encrypted cache through a store interface (7.2). The methods that call Graph fetch their access token from it themselves.
- The Graph implementation applies the calling rules of 3.4. It reports Microsoft's answers in the engine's terms, such as a message that is gone, a delta link that is no longer valid, or a subscription that already exists, so no caller reads a Graph status code.
- The tests still fake Microsoft at the HTTP boundary (2.2), which is below this interface. The Graph implementation is therefore under test as well.
- The names and signatures of the methods are left to the server session (7.5).

| Operation | Request to Microsoft | Defined in |
|---|---|---|
| Build the sign-in URL | None. MSAL puts together the address that the login route redirects to. | 3.3, 4.5 |
| Redeem an authorization code | `POST` to the token endpoint with `grant_type=authorization_code`, sent by MSAL | 4.1, steps 3 to 5 |
| Get an access token, with a forced refresh when the caller asks for one | None while the stored token is valid for more than 5 minutes. Otherwise `POST` to the token endpoint with `grant_type=refresh_token`, sent by MSAL | 3.3 |
| Find a well-known folder | `GET /me/mailFolders/{name}` | 5.1 |
| Read folder changes | `GET /me/mailFolders/delta`, or a stored link | 5.5 |
| Read a folder's newest messages | `GET /me/mailFolders/{folderId}/messages` | 5.6 |
| Read message changes in a folder | `GET /me/mailFolders/{folderId}/messages/delta`, or a stored link | 5.6, 5.10 |
| Read one message | `GET /me/messages/{id}` | 5.7 |
| Send a message | `POST /me/sendMail` | 4.3 |
| Set a message's read state | `PATCH /me/messages/{id}` | 4.4 |
| Create a subscription | `POST /subscriptions` | 5.4 |
| Renew a subscription | `PATCH /subscriptions/{id}` | 5.9, 5.10, 5.13 |
| List subscriptions | `GET /subscriptions` | 5.4 |
| Delete a subscription | `DELETE /subscriptions/{id}` | 5.4 |

The webhook endpoint is the exception. It receives Graph's own payloads, which 4.8 specifies, and reads them outside this interface.

### 7.7 Build order and unit checks

The owner's decision (D9, D10): the engine is built in the eight units of [build_sequence.md](build_sequence.md), in that order. Each unit has one check there. The owner confirms it, and only then does the next unit start. If `build_sequence.md` and this contract disagree, a session stops and tells the owner.

The order binds the server session, and the order in which the checks are confirmed. It does not bind the schema session, which works ahead of it: the checks of units 2 to 7 cannot run without its tables and SQL functions.

| Unit | Built by | Its check is run |
|---|---|---|
| 1 | Server session | On `main`. It needs no database. |
| 2 to 7 | Server session | On `main`, in the four steps below. |
| 8 | Both: the server session's tests on the schema session's migrations | On the `schema` branch, rebased onto `main`, after gate 1 and before gate 2 (7.3). |

What each unit brings: **(A28)**

- **Unit 1.** The provider interface (7.6), and with it the store interfaces (7.2). Before that, the toolchain: the type check, which covers `tests/` as well (D30), the linter and a first test run; `npm ci` works with npm's default settings, because Vercel installs the same way; `engines` in `package.json` says Node 26; `.gitignore` is as 7.4 says; and a first `vercel.json` switches off automatic deployments (8.5).
- **Unit 2.** The JWT, sign-in and the token layer (3.2, 3.3), the login route (4.5), and the callback (4.1) without its steps 8 and 10. Also the rest of `vercel.json` except the schedule, the answer to unknown paths and the local server (8.5), and the refresh script described below.
- **Unit 3.** The sync of folders and messages (5.1, 5.2, 5.5 to 5.7, 5.10, 5.12). "Read" covers the message list, one message, the folder list and mark-as-read (4.2, 4.4, 4.6, 4.7). The callback gains steps 8 and 10. Mailbox setup (5.3) and the catch-up (5.10) still lack their subscription steps.
- **Unit 4.** The subscription (5.4), the webhook endpoint (4.8), the processing of notifications and lifecycle events (5.8, 5.9), the look for deliveries that were cut off (5.10), and repair at sign-in (5.11), with the request that step 7 of the callback makes for it. Mailbox setup and the catch-up gain their subscription steps, in the order 5.3 and 5.10 give.
- **Unit 5.** The daily run (5.13), the cron endpoint (4.9), and the schedule in `vercel.json`.
- **Unit 6.** Send (4.3).
- **Unit 7.** Nothing new: each function file has arrived with its unit (8.5). Unit 7 confirms the four core endpoints (4.1 to 4.4) together on the local server.
- **Unit 8.** The whole suite on the finished engine: `npm test` and `npm run test:db` with nothing skipped, which is AC-7 (2.2). The database tests run on the Supabase instance kept for tests (8.3). They are written along with the Supabase stores, not at unit 8.

The checks of units 2 to 7 need a real sign-in and real tables, so they run in these four steps:

1. The server session finishes the unit. `npm test`, `npm run test:db`, the linter and the type check pass, the work is committed, and the session gives the owner the steps of the check.
2. The development database carries the draft migrations that the unit needs (8.2).
3. The owner starts the engine with `npm run dev` (8.5) in the server session's working tree, or asks the session to. It runs against the development database (8.3) with the app registration of 8.2. For every check from unit 4 on, the owner's tunnel is running as well.
4. The owner runs the check and confirms it (8.4). The server session then starts the next unit.

Rules for the checks:

- The schema session works alongside from the start, and writes first what the next check needs: the `accounts` table for unit 2; `messages`, `folders`, `sync_states` and the three SQL functions for unit 3; and `webhook_deliveries` for unit 4.
- If the migrations for a unit are not ready, the server session waits. It does not start the next unit.
- The checks of units 3 and 4 start by emptying the development database and signing in again (L1). Mailbox setup runs only inside the callback, and only for an account that has not completed it (5.3). The JWT from the check before ends with its account (3.2).
- If a check fails, the session that owns the affected paths fixes it (7.3), and the check is run again.
- **The refresh script.** At unit 2 nothing calls Graph yet, so a refresh cannot be seen from outside. The server session therefore writes a script, in `scripts/`, that takes an account's email address and forces a refresh through the token layer. It reports whether Microsoft issued a new refresh token and whether the store now holds exactly that one, or that Microsoft refused (3.3). It reads its variables as 8.1 says and prints no token. It is committed, because the live check uses it again (L11 and L14).
- The steps of the local live check (2.3) can serve as the steps of a unit's check: L1, L2 and two runs of the refresh script for unit 2; L1, L3 and L4 for unit 3; L1 and L5 to L7 for unit 4; L12 for unit 5; L8 for unit 6; and L1, L4, L8 and L9 for unit 7. For unit 3, also compare one message returned by 4.6 with the shape in 6.3, field by field.
- No step of 2.3 shows a delta round recovering a missed change, which unit 4's check asks for. Stop the tunnel, so that no notification can reach the engine. Change the read state of a mirrored message in Outlook, set `catch_up_requested_at` to now in the account's `sync_states` row, and sign in again. The check passes when the mirror shows the changed read state and the folder's `last_delta_at` is later than before. Then start the tunnel again.

The unit checks are steps of the build. They do not replace the acceptance criteria: section 2 still decides when the project is complete, and the local live check (2.3) is still run once on the finished engine before gate 2.

## 8. Environment and prerequisites

### 8.1 Environment variables

The names are those of `.env.example`. If a required variable is missing or malformed, every endpoint answers `500 INTERNAL_ERROR`, and the log names the variable but never its value.

| Variable | Required | Holds |
|---|---|---|
| `MICROSOFT_CLIENT_ID` | Yes | The app registration's application (client) id. |
| `MICROSOFT_CLIENT_SECRET` | Yes | The app registration's client secret. |
| `MICROSOFT_TENANT` | Yes | `consumers`. The engine accepts no other value (3.3). |
| `MICROSOFT_REDIRECT_URI` | Yes | The full address of the callback, ending in `/api/v1/auth/microsoft/callback`, exactly as the app registration has it. |
| `GRAPH_WEBHOOK_URL` | Yes | The full public HTTPS address of the webhook, ending in `/webhook/graph`. In local development it is the tunnel's address. |
| `CRON_SECRET` | Yes | At least 16 random characters. Vercel sends it to the cron endpoint (4.9). |
| `SUPABASE_URL` | Yes | The address of the Supabase project. |
| `SUPABASE_SERVICE_ROLE_KEY` | Yes | The project's secret key (`sb_secret_…`), or its older `service_role` key. Either one can read and write everything, so it never leaves the server. |
| `JWT_SECRET` | Yes | At least 32 random bytes, base64. Signs the JWTs and the sign-in cookie (3.2). |
| `ENCRYPTION_KEY` | Yes | Exactly 32 random bytes, base64. Encrypts the stored token caches (3.3). |
| `FRONTEND_URL` | Yes | The page of the UI that the browser returns to after sign-in (4.1). Its origin is the only one that may call the API (3.2). |
| `ALLOWED_EMAILS` | No | Comma-separated email addresses. When set, only these accounts may sign in. **(A1)** |
| `TEST_SUPABASE_URL`, `TEST_SUPABASE_SERVICE_ROLE_KEY`, `TEST_SUPABASE_ANON_KEY` | Tests only | The address and the two keys of the Supabase instance kept for tests, for `npm run test:db` (8.3). The last one is the public key, with which the tests prove that it can read and change nothing (6.7). The engine never reads these three. |

`GRAPH_WEBHOOK_CLIENT_STATE`, which `.env.example` also lists, is not used: every subscription gets a random `clientState` of its own (5.4). The server session removes it from that file in unit 1, and adds `ALLOWED_EMAILS` and the three test variables.

Where the values come from:

- On Vercel, from the Vercel project's variables (8.2).
- On the owner's machine, from a git-ignored `.env` in the working tree, where the course's project has them as well. The local server (8.5) and the refresh script (7.7) read it.
- `npm run test:db` reads the three test variables from a git-ignored `.env.local` in the working tree.
- The owner creates both files. A session never prints their contents.
- Until the UI exists, `FRONTEND_URL` is a placeholder in development, such as `http://localhost:3001`. The checks look at where the browser is sent, not at what that address shows.
- Nothing uses `GRAPH_WEBHOOK_URL` before unit 4, so a placeholder will do until then.

### 8.2 What must exist, and by when

Each item says when it is first needed. The units are those of `build_sequence.md` (7.7), and the gates are those of 7.3.

- **A Microsoft Entra app registration** whose supported account types include personal Microsoft accounts, with a Web platform, a client secret, and a redirect URI equal to `MICROSOFT_REDIRECT_URI`. Microsoft requires an exact match. Local development and production use the same registration (D39), so it carries the redirect URI of each: one at `http://localhost:<port>`, needed before the check of unit 2, and one at the address of the deployment, needed before gate 3.
- **Two databases** (8.3): the one that local development and production share, and the one for the database tests. Both are needed in unit 2. They carry the `schema` branch's draft migrations, which are applied before that unit's check and again whenever they change. Until the engine is deployed, neither holds anything that must be kept, so both can be emptied and rebuilt. Gate 3 needs the merged migrations on the shared one. From then on it is the database of production, and every migration of it needs the owner's approval (8.4). Migrations are applied with the Supabase CLI. It reaches a hosted project through a sign-in of its own, which the owner does with `supabase login`, and uses none of the variables in 8.1. `npm run db:push` changes the hosted project that the working tree is linked to, and only the shared project is ever linked. Any other database is named with `--remote=<ref>`.
- **A Vercel project** with the variables above as its Production variables, needed before gate 3. Browsers and Microsoft must be able to reach the production deployment without signing in to Vercel. A local run uses neither the project nor its variables (8.1).
- **A public HTTPS tunnel** to the local server (8.5), running for every check from unit 4 on and for the local live check. Microsoft only delivers notifications to a public HTTPS URL. Use a tunnel whose address stays the same. If the address changes, update `GRAPH_WEBHOOK_URL`, take the stored subscription out of the database and sign in again (8.3), because that subscription still points at the old address and the engine keeps it until it expires (5.4).
- **A test mailbox**, needed before the check of unit 2. From unit 3 on it needs at least one folder nested two levels deep, with mail in it.

### 8.3 The databases

Production and local development share one database (D39). The database tests have their own. **(A25)**

| Database | What it is | Used by |
|---|---|---|
| Shared | One hosted Supabase project | The Vercel deployment, local runs, the unit checks (7.7) and the local live check (2.3) |
| Test | A Supabase instance of its own, which the tests may empty: another hosted project, or the Supabase CLI's local stack | `npm run test:db` |

Where this contract speaks of the development database or of the production database, it means the shared one.

- **What both engines have in common.** They use one app registration (8.2) and one `ENCRYPTION_KEY`. A refresh token works only with the app registration that obtained it, and a stored token cache decrypts only with the key that encrypted it. With another registration or another key, one engine could not use the tokens that the other has stored, and production's daily run would fail.
- **What each has for itself.** Its own `JWT_SECRET`, so that a token of one engine does not open the other; its own `CRON_SECRET`; and its own `MICROSOFT_REDIRECT_URI`, `GRAPH_WEBHOOK_URL` and `FRONTEND_URL`.
- **New mail is announced to one of them.** An account has one subscription, and it points at the engine that created it. A sign-in on the other engine keeps it (5.4). That engine gets no notifications, and reads the new mail from the shared database. When the subscription has ended, the engine that creates the next one gets the notifications from then on. To move a live subscription to the other engine, set `subscription_id`, `subscription_expires_at` and `client_state_hash` in the account's row of `sync_states` to null, and sign in there.
- **Emptying the shared database** empties what the deployment serves, and every account has to sign in again. Once the engine is deployed, it is done only when the owner says so. That holds for the checks that start with it as well (2.3, 7.7).
- `npm run test:db` connects with the three `TEST_SUPABASE_…` variables and nothing else. It refuses to run when one of them is missing, or when `TEST_SUPABASE_URL` is equal to `SUPABASE_URL`.
- The test database is a Supabase instance and not a plain PostgreSQL server, because unit 8 of `build_sequence.md` asks for a live Supabase instance (D11). "Live" is read as real and running, so the database tests meet the same kind of database as production.

### 8.4 Who does what

Some steps need a person, or the owner's accounts. **(A26)**

| Step | Who |
|---|---|
| Create the app registration, the databases and the Vercel project, enter their secrets, and sign in the command line tools of Supabase and Vercel | The owner. A session may prepare the commands and list the values that are needed. It never types, prints or commits a secret. |
| Apply the `schema` branch's draft migrations to the development and test databases, and empty the development database when a check needs it (7.7, 8.2) | The owner, or the schema session when the owner asks |
| Link a working tree to the Vercel project with `vercel link`, and run `vercel pull` or `vercel env pull` where a step needs it (8.5) | The owner, or a session when the owner asks |
| Start the engine with `npm run dev` for a check, and run the tunnel (7.7) | The owner. The server session may start the engine when the owner asks. |
| Run and confirm the check of each unit (7.7) | The owner. A session may run the parts that need no Microsoft sign-in when the owner asks, and the owner still confirms the check. |
| Approve each gate in 7.3: that the server logic is done, the review and merge of the `schema` branch, the migration of the production database, and the production deployment | The owner. A session merges into `main`, migrates the production database or deploys to production only after that approval. |
| Sign in to Microsoft, and act inside Outlook during the live check (2.3) | The owner. A session never enters a Microsoft password. |
| The other steps of the live check, and the deployed check (2.4) | The owner, or a session the owner asks, with 2.3 and 2.4 as the script |

A build plan made from this contract therefore stops and waits for the owner at each unit's check and at each gate. The live check is something the owner does, not something a session can finish alone.

### 8.5 The functions and `vercel.json`

Vercel turns every file in `api/` into a function. These are the files: **(A31)**

| Path and methods | File | Arrives with |
|---|---|---|
| `GET /api/v1/auth/microsoft/login` | `api/v1/auth/microsoft/login.ts` | Unit 2 |
| `GET /api/v1/auth/microsoft/callback` | `api/v1/auth/microsoft/callback.ts` | Unit 2 |
| Every path that is not in this table | `api/not-found.ts`, through a rewrite | Unit 2 |
| `GET` and `POST /api/v1/messages` | `api/v1/messages/index.ts` | Unit 3, and unit 6 for `POST` |
| `GET` and `PATCH /api/v1/messages/{id}` | `api/v1/messages/item.ts`, through a rewrite | Unit 3 |
| `GET /api/v1/folders` | `api/v1/folders.ts` | Unit 3 |
| `POST /webhook/graph` | `api/webhook/graph.ts`, through a rewrite | Unit 4 |
| `POST /api/cron/maintenance` | `api/cron/maintenance.ts` | Unit 5 |

`vercel.json`, in its final form:

```json
{
  "$schema": "https://openapi.vercel.sh/vercel.json",
  "framework": null,
  "installCommand": "npm install",
  "buildCommand": "",
  "outputDirectory": "public",
  "git": { "deploymentEnabled": false },
  "rewrites": [
    { "source": "/webhook/graph", "destination": "/api/webhook/graph" },
    { "source": "/api/v1/messages/:id", "destination": "/api/v1/messages/item" },
    { "source": "/(.*)", "destination": "/api/not-found" }
  ],
  "schedules": {
    "maintenance": { "schedule": "0 3 * * *", "path": "/api/cron/maintenance" }
  }
}
```

- **Handlers.** A handler takes a web-standard `Request` and returns a `Response`, and its file exports it as `export default { fetch: handler }`. In this form the engine reads the request body itself, so the size limit and the answer to a malformed body (3.5) are its own. A body over the limit is read to its end, without being kept, and only then refused. An answer in the middle of an upload breaks the connection, and the client sees a network error instead of the `413`. In the older `(req, res)` form Vercel parses the body, which the tests could not reproduce. Each handler checks the method itself, and answers any other method with `404 NOT_FOUND`.
- **Tests.** A small helper in `tests/` puts the handlers behind the local server described below, so that supertest can call them.
- **Fixed file names.** No file name contains a parameter, such as `[id].ts`. Vercel matches such files only after the rewrites, so the last rewrite would answer their requests with a `404`. The function for one message takes the id from the path of the request.
- **`public/`** holds a single `robots.txt` that keeps search engines out. If the folder did not exist, Vercel would serve the root of the repository, and with it the source code and these documents.
- **No build script.** Vercel compiles the files in `api/` itself. Without the empty `buildCommand` it would also run the `build` script in `package.json`, whose output nothing uses. (D31)
- **The install command.** `installCommand` names `npm install`, as the course's file does. Vercel runs the same command by itself, because the repository has a `package-lock.json`, so the line changes nothing in a deployment. An empty value would skip the installation. (D32)
- **Deployments.** A push deploys nothing, not even a push to `main`. Once the owner has approved it (8.4), a production deployment is made with `vercel deploy --prod`. **(A17)**
- **The schedule** runs at 03:00 UTC. It calls the path with `POST` and sends `CRON_SECRET` by itself. Its name stays `maintenance`, because renaming it resets its history.
- The functions behind the first two rewrites also answer at their own paths, `/api/webhook/graph` and `/api/v1/messages/item`. That does no harm, because the same checks apply there.

**The local server.** `npm run dev` compiles the engine and starts it on the owner's machine, for the unit checks (7.7) and the local live check (2.3). The server is a small program in `scripts/`. It loads the function files above into one process and routes by the rewrites of `vercel.json`. A function gets the path, the query string and the body as the caller sent them. (D37)

- It answers at `http://localhost:3000`, or at the port that the variable `PORT` names, and only to the machine it runs on. Microsoft reaches it through the tunnel (8.2).
- It reads the variables from `.env` when it starts (8.1). A change to that file or to the code takes effect after a restart.
- It runs no schedule. The daily run starts when the cron endpoint is called, as in L12.
- Work that follows an answer needs no `waitUntil` there, because the process goes on running.

**The stub check.** Part of this section rested on the documentation alone. Before the function files were written, a throwaway stub was therefore tried: the `vercel.json` above, with function files that only report what they receive. That was on 2026-12-30, with version 69.2.0 of Vercel's CLI, and the stub is not committed. It showed that:

1. `vercel build` succeeds with TypeScript 7, runs no build script, and turns every file in `api/` into a function;
2. under `vercel dev`, each path in the table reaches its function, and after a rewrite the function still sees the path that the caller sent, but every `+` in the query string has become `%2B`;
3. the body of a `POST` reaches the handler unchanged, unless it is sent in chunks: `vercel dev` answers that with a `500` of its own;
4. an unknown path reaches `api/not-found.ts`, and `/package.json` is not served;
5. `vercel schedules invoke maintenance --local` reaches the cron function with the `Authorization` header; and
6. work passed to `waitUntil` still finishes after the response has been sent.

Points 2 and 3 did not pass in full. Microsoft writes the spaces of its `validationToken` as `+`. Under `vercel dev` the handshake (4.8) is therefore answered with the wrong text, Graph creates no subscription, and the sign-in ends with `SYNC_SETUP_FAILED`. An answer also takes 2 to 5 seconds there, because `vercel dev` starts a process for every request, and Microsoft gives a notification 3 seconds. That is why the engine runs on the local server. (D37) What a deployment does with a `+` has not been tried (10.3).

`vercel build` works from the `.vercel/` folder, which `vercel pull` fills from the linked project, variables included. A session runs `vercel pull` only when the owner asks, and `.vercel/` stays out of git.

## 9. Out of scope

None of these is built, and none is needed for the acceptance criteria.

- Sent Items, Drafts, Deleted Items, Junk Email and the other excluded folders in 5.1. Mail sent from VibeMail is therefore not visible in VibeMail.
- Choosing folder by folder what is synced.
- Unread and total counts for folders.
- Creating, renaming, moving or deleting folders from VibeMail, and moving messages between folders from VibeMail.
- A way for the UI to refresh the folder tree on demand. A folder renamed, moved or deleted in Outlook can take up to a day to show (5.5).
- Mail older than each folder's first 50 messages. There is no backfill.
- Looking for changes that Microsoft neither reported nor announced with `missed` (5.10).
- Search, filters and conversation views.
- Attachments, whether reading or sending.
- Replies and forwards that thread correctly in Outlook.
- Drafts.
- Deleting, flagging or categorising messages from VibeMail.
- Sign-out and disconnecting an account. A connected mailbox keeps syncing until its Microsoft grant ends.
- Ending a single JWT before it expires (3.2).
- Work or school accounts.
- Rate limiting of the engine's own API.
- Idempotency keys for send. A client that retries after `504 PROVIDER_TIMEOUT` may send the message twice.
- A message whose body is larger than Vercel's 4.5 MB response cap. It is stored but cannot be returned by 4.6.
- More accounts than one daily run can cover within Vercel's time limit for a function.
- Rotating `ENCRYPTION_KEY`. The `v1` prefix leaves room for it.
- The UI.

## 10. Assumptions and decisions

### 10.1 Decided by the owner

| | Decision |
|---|---|
| D1 | The engine is the backend for the owner's own web UI. The callback hands that UI what it needs to call the API: since D16, a JWT. |
| D2 | The stack is Node.js, TypeScript in strict mode, `@azure/msal-node`, `@microsoft/microsoft-graph-client`, the Supabase JS client, Jest with supertest, and Vercel functions. It replaced an earlier answer that named Express and PostgreSQL. |
| D3 | The nine acceptance criteria in 2.1, and "tests green plus a live check locally". |
| D4 | The sequencing rule in section 7. "Schema" means the database schema, and the sessions run in parallel. |
| D5 | The list reads from the synced store, and a separate endpoint returns one message with its body. This replaced two earlier answers (fetch the list live from Graph; put full bodies in the list) once the criteria required a synced store and Vercel's 4.5 MB response cap applied. |
| D6 | For messages, `pageSize` defaults to 20 and is at most 50. |
| D7 | The synced folders are the Inbox, Archive, and every folder the owner created, with subfolders at any depth. Sent Items, Drafts, Deleted Items and Junk Email are not synced. Each synced folder starts with its own 50 most recent messages and its own delta baseline, and one mailbox-wide subscription covers them all. |
| D8 | The first sign-in waits for the Inbox and the subscription only. The other folders are synced in the background, and the folder list tells the UI which ones are still loading. |
| D9 | The engine is built in the eight units of `build_sequence.md`, in that order, and the owner confirms each unit's check before the next unit starts. (7.7) |
| D10 | The unit checks are made against real services while the build is under way: the owner's Microsoft account and the development database. The schema is still reviewed and merged only after the server logic is done. Since D20 the checks run from `main`, on a database that carries the draft migrations. (7.3, 7.7) |
| D11 | The database tests run against a Supabase instance kept for tests. This is how unit 8's "live Supabase instance" is read. (8.3) |
| D12 | A notification is handled by fetching the notified message by id, and delta is used for catch-up (5.8, 5.10). The owner kept this default (A10) on 2026-12-15, and the check of unit 4 was reworded to say so. |
| D13 | Node.js 26. The owner's rules first named Node 20, which Vercel no longer accepts and which the Supabase and Graph clients do not support. |
| D14 | Microsoft's tokens are handled by MSAL with a token store in Supabase, and Graph is never called except through that layer. No token is stored in plaintext, and the rotated refresh token is saved after every refresh. (3.3) |
| D15 | The store is reached with the Supabase JS client, from `src/db/`. (6.7) |
| D16 | Clients authenticate with a JWT as a bearer token, on every endpoint except the OAuth callback. Section 3.2 lists the three other routes that cannot carry one. |
| D17 | Every list endpoint is paginated with a cursor. (3.1) |
| D18 | Client endpoints are under `/api/v1`. Graph's webhook is at `/webhook/graph`. (4.8) |
| D19 | Subscriptions are renewed from a cron endpoint. (4.9, 5.13) |
| D20 | The server session works on `main` and owns `src/` and `api/`. The schema session works on `schema`, owns the migrations and the generated types, and never writes to `src/db/`. It is not merged before `npm test` passes. (7) |
| D21 | After sign-in, the callback hands the JWT to the UI in the fragment of the address, `FRONTEND_URL#token=<jwt>`. That needs no extra endpoint and no extra table, and a browser never sends a fragment to a server. The cost is that the JWT stands in the address bar for a moment, until the UI removes it. (4.1) |
| D22 | A JWT is valid for 24 hours. A script in the UI's page could read it, and a stolen one cannot be revoked by itself, so it should not live long. Signing in again takes little effort while the browser is still signed in to Microsoft. (3.2) |
| D23 | The cursor parameter is called `cursor`. The field in `meta` is `nextCursor`, which is `null` on the last page. (3.1, 4.2, 4.7) |
| D24 | The cron endpoint is `POST /api/cron/maintenance`. Vercel prefers a private function for new schedules, because it has no public address and needs no secret. The owner's rules name a cron endpoint, though. (4.9, 8.5) |
| D25 | Microsoft's lifecycle events also arrive at `/webhook/graph`. The owner's rules name one webhook endpoint, Microsoft allows the same address for both, and every item says which kind it is. (4.8, 5.4) |
| D26 | The migrations live in `supabase/migrations/`, and the schema session owns the folder `supabase/` in place of `migrations/`, which the owner's rules first named. The Supabase CLI reads migrations from no other folder. (7.1) |
| D27 | Before the engine answers a webhook delivery, it notes it in a small table, `webhook_deliveries`. If the work is then cut off, the next event finds the note and runs a catch-up. Nothing else would show that mail is missing, because Microsoft does not send an accepted delivery again and the engine never polls. The cost is a fifth table, and one read and two short writes for each delivery. (4.8, 5.10, 6.6) |
| D28 | The generated database types live in `src/types/database.ts`, where the course's project has them, in place of a folder `types/` at the top level, which the owner's rules first named. It is the only file in `src/` that the schema session writes. (7.1, 7.2) |
| D29 | The folder layout follows the course this project is built alongside, [JacintoDesign/vibemail-backend](https://github.com/JacintoDesign/vibemail-backend), which does for Gmail what this engine does for Outlook. Where it differs, this contract gives the reason: the migrations are in `supabase/migrations/` (D26), no file in `api/` has a parameter in its name (A31), and `scripts/` holds the local server (D37) and the refresh script for the check of unit 2 (7.7). (3) |
| D30 | TypeScript 7 is the only TypeScript version. `ts-jest` does not run on it, so `@swc/jest` compiles the tests. It does not check types, so the type check covers `tests/` as well, through a `tsconfig.test.json` like the one in the course's project. (7.7) |
| D31 | Vercel runs no build script. `buildCommand` is empty in `vercel.json`, as in the course's project, and the `build` script in `package.json` is for local use. (8.5) |
| D32 | `vercel.json` names the install command, `npm install`, as in the course's project. Vercel runs the same command by itself where there is a `package-lock.json`, so a deployment installs as before. (8.5) |
| D33 | When the store fails while the engine marks an account whose grant has ended, the answer is `500 INTERNAL_ERROR` and not `401 REAUTH_REQUIRED`. Every store failure then has the same answer, and the user is not sent to a sign-in that needs the same store. Nothing is lost, because the next request that needs a new token finds the grant ended again. (3.3) |
| D34 | Every response of the endpoints that take a JWT carries `Cache-Control: no-store`, so no cache keeps mail. (3.2) |
| D35 | A delta link that Graph answers with `syncStateNotFound` is only a lost link, also with the status `404`: the folder is loaded again, and it is deleted when that shows that it is gone. (5.10) |
| D36 | Seven places were worded as the engine works: a `lifecycleEvent` of `null` (4.8); no wait for a `Retry-After` of more than 60 seconds, and another try after a refused token request (3.4); the two limits of `details` (4.3); and the host `localhost`, in any case and to the letter, for a cookie without `Secure` (3.2). |
| D37 | On the owner's machine the engine runs on a small server of its own, `npm run dev`, which loads the function files into one process. It was to run under `vercel dev`, as the course's project does. The stub check showed that Microsoft's handshake fails there, and that an answer takes longer than Microsoft allows for a notification. (8.5) |
| D38 | The engine does not ask for the folders `clutter` and `scheduled` by name, because that most likely makes Outlook create them. In a mailbox that has them, they count as the user's own folders. (5.1) |
| D39 | The production deployment and the engine on the owner's machine share one Supabase project, one app registration and one `ENCRYPTION_KEY`. Each has its own `JWT_SECRET`, `CRON_SECRET` and addresses, and the database tests keep a database of their own. Before, production and development were to have one of each for themselves. (8.2, 8.3) |

D13 to D20 are the owner's rules of 2026-12-15. They replaced the defaults A2, A4, A15 and A24 of version 1.1, and those four numbers now stand for other defaults on the same subjects. D21 to D26 settle what those rules left open, and D27 closes a gap that a review found. The owner confirmed all seven as proposed, on the same day. D28 to D31 were made on 2026-12-17, after a comparison with the course's project. D32 was made on 2026-12-28, D33 to D36 on 2026-12-30, and D37 to D39 on 2026-12-31.

### 10.2 Defaults chosen while drafting

| | Default | Alternative considered | Why this one | Where |
|---|---|---|---|---|
| A1 | Any personal Microsoft account may sign in. `ALLOWED_EMAILS` can restrict it. | Hard-wire one account. | AC-1 says "users". The allowlist keeps a public deployment closed while there is one user. | 4.1, 8.1 |
| A2 | The engine keeps no list of the JWTs it has issued, so a single one cannot be revoked. | A table of sessions that every request checks; short-lived JWTs with a refresh endpoint. | It needs no table and no extra endpoint. Every request already checks that the account exists and has not lost its grant. | 3.2 |
| A3 | Tokens are encrypted in the engine with AES-256-GCM before they are stored. | Supabase Vault. | The key never enters the database, and the server session can test encryption before any schema exists. Vault would move decryption into SQL. | 3.3 |
| A4 | MSAL's cache is stored whole, as one encrypted value per account. | Take the tokens out of the cache and store each in a column of its own. | MSAL never hands out the refresh token; it only offers its cache as text. Storing that text unchanged does not depend on how MSAL arranges it, and one write saves every token together. | 3.3, 6.5 |
| A5 | ID token claims are checked; the signature is not. | Verify the signature against Microsoft's published keys. | The token arrives directly from the token endpoint over TLS, which OpenID Connect permits as validation. It removes a network dependency from sign-in. | 4.1 |
| A6 | `Mail.Read` is requested alongside `Mail.ReadWrite`. | Request `Mail.ReadWrite` only. | Microsoft's subscription documentation names `Mail.Read`. Asking for it keeps the engine on the documented path. | 3.3 |
| A7 | The background work after sign-in is a catch-up. A claim in the store keeps two from running at once, and an interrupted one is finished by the next notification, sign-in or daily run. | A job queue; one long request that loads everything. | It reuses the routine that gap recovery needs anyway and adds two columns, with no new infrastructure. | 5.3, 5.10 |
| A8 | The webhook answers `202` first and processes afterwards. | Process before answering. | Microsoft allows 3 seconds, and slow endpoints lose notifications. A catch-up recovers a failed fetch, and with D27 also a delivery that was cut off. | 4.8, 5.8 |
| A9 | Each folder's mirror starts at its `syncedFrom`. Deleted messages leave it. A mirrored message that moves to another synced folder stays, even if it is older than that folder's window. | Keep everything ever seen; drop any moved message that falls outside the destination's window. | The list keeps one clear meaning, and filing a message you can see does not make it disappear, apart from the two rare cases in 5.2. | 5.2 |
| A10 | Every notification and every delta entry ends in the same step: fetch the message by id, then store or remove it. Delta only tells which messages changed. | Take full messages from delta responses; treat `deleted` notifications without a fetch. | One write path that is right for moves between folders, whatever change type Graph reports. | 5.6, 5.7, 5.10 |
| A11 | One subscription per mailbox on `me/messages`. It lasts 6 days, is renewed daily and by every catch-up, and is never reauthorised with `/reauthorize`. | One subscription per folder; renew only near expiry. | New folders are covered without any work, there is one thing to renew, and it survives five missed runs. The cost is that changes in folders that are not synced also arrive and are fetched once before being discarded. | 5.4, 5.9, 5.10, 5.13 |
| A12 | Send covers new messages only, answers `202`, and is never retried by the engine. | Replies, attachments, draft-then-send to obtain an id. | It is what AC-4 asks for. Graph's `sendMail` returns no id, and a retry could send twice. | 4.3 |
| A13 | Mark-as-read accepts `isRead` `true` or `false` and returns the message without its body. | Accept `true` only; return the full message. | It is the natural shape of the update. Leaving the body out keeps the response small and well under Vercel's cap. | 4.4 |
| A14 | While an account is `reauth_required`, every endpoint that takes a JWT answers `401 REAUTH_REQUIRED`. | Keep serving the stored list with a warning flag. | One rule, and the user learns at once that new mail has stopped arriving. | 3.2 |
| A15 | Supabase serves as the database only: no Supabase Auth, and Row Level Security on with no policies. | Let Supabase Auth issue the JWT; policies per user. | The user signs in with Microsoft, and the engine issues the JWT itself. The browser never talks to Supabase, so there is nothing a policy would have to allow. | 6.7 |
| A16 | Every file the owner's rules do not assign belongs to the server session. The sessions meet in section 6 and in the databases that carry the draft migrations. The local live check runs on the `schema` branch before that branch is merged. | The schema session writes the database tests; draft migrations are copied to `main` early; the live check after everything is merged. | The owner's rules keep the schema session to its own folders. With the draft migrations in the databases only, no unreviewed schema reaches `main`. A live check before the merge means that what it finds is fixed before the merge. | 7 |
| A17 | "Clean and sequential" means linear history, the server session's commits before the `schema` branch's, later fixes last, and Conventional Commits from unit 1 on. A push deploys nothing. | Squash each branch into one commit; rewrite the commits made before the build; let Vercel deploy every push to `main`. | It keeps each step reviewable and makes the sequencing rule visible in the log. The server session commits to `main`, so automatic deployments would reach production without the owner's approval. | 7.4, 8.5 |
| A18 | The local live check runs on the local server (D37) with a tunnel. The deployed check proves only that the API is reachable and closed to strangers, and that the schedule is active. | Run the whole live check against the deployment. | The owner asked for a local live check, and for the deployment to be reachable. | 2.3, 2.4 |
| A19 | Statuses `413`, `429`, `502` and `504` are used for provider failures. | Fold them into `400` and `500`. | The UI needs to tell "wait and retry" from "broken". | 3.5, 3.6 |
| A20 | Limits: 10-second timeouts, 3 attempts for background requests, no wait of more than 60 seconds between them, subject 255 characters, 500 recipients, 1 MB send body. | Other values. | 500 recipients is Exchange Online's per-message limit. The rest are conservative starting points. | 3.4, 4.3 |
| A21 | The folder tree is refreshed during setup, in every catch-up, when a notification names an unknown folder, and once a day. | A refresh endpoint for the UI; refreshing every few minutes. | Graph cannot push folder changes. These triggers catch new folders as soon as mail lands in them, and the daily run already exists. A rename can take up to a day to show. | 5.5 |
| A22 | Folders reach the UI as a flat list of the synced folders, with `syncedAt` and without counts, up to 100 on a page and ordered by `id`. The message list takes an optional `folderId`. | A nested tree; counts from Graph; one list endpoint per folder; order by name. | A flat list with parent ids is the simplest thing a tree can be built from. Graph's counts would go stale, because folders have no notifications. In an order by name, a folder renamed between two pages could be missed or appear twice. | 4.2, 4.7 |
| A23 | "The owner's own folders" means: every folder under the root that is not hidden and is not one of 12 named system folders or inside one. | List the user's folders by hand; a pick list. | It needs no configuration and follows the folder tree as it changes. | 5.1 |
| A24 | The cron endpoint answers when the run has finished: `200` with four counts, even if an account failed. | Answer at once and work in the background; answer `500` when any account failed. | Vercel records the status of every run. A `500` then always means that the run itself broke, and the counts show which accounts need a look. | 4.9, 5.13 |
| A25 | The database tests have a database of their own, and variables of their own. | The database that production and local development share. | The tests need a database they may empty. | 8.3 |
| A26 | The owner creates the accounts, approves every gate, and does the sign-in and Outlook steps of the live check. | Sessions merge, migrate and deploy on their own once the checks pass. | Those steps are hard to undo, are visible outside the repository, or need the owner's password. | 8.4 |
| A27 | The provider interface covers the fourteen operations the engine asks of Microsoft, in the engine's own shapes. Webhook payloads are read outside it, and only the Graph implementation is built. | An interface that also reads webhook deliveries; an interface with no fixed list of operations. | Unit 1's check asks for "all required methods", which needs a list to count against. The webhook payloads are already specified as Graph's own. | 7.6 |
| A28 | How the sessions carry out the build sequence. Unit 1 also makes the toolchain work. Mark-as-read and the read endpoints belong to unit 3, and the callback grows across units 2 to 4. Each function file arrives with its unit, so unit 7 confirms the four core endpoints together and adds nothing. Every check runs on the local server (D37), the checks of units 3 and 4 start from an emptied development database, and the refresh script is committed. | Leave the division to the sessions; start the engine some other way until unit 7. | The build sequence names layers, not endpoints or files, and both sessions need the same answer. The checks of units 2 to 6 need a running engine, and one way of running it locally keeps the unit checks and the live check alike. | 7.7 |
| A29 | Three SQL functions do the upsert of messages, the replacement of a folder's messages and the storing of a folder tree. | Read, compare in the engine, then write; delete and insert in separate calls. | Between two calls another delivery can write the same message, work that is cut off can leave a folder empty, and two folder rounds that overlap can leave a mixture of both. | 6.8 |
| A30 | One origin may call the API from a browser, the origin of `FRONTEND_URL`, and it does so without cookies. | A list of origins; a proxy that puts the UI and the API on one origin. | There is one UI, and a JWT in a header needs neither cookies nor a shared origin. | 3.2 |
| A31 | Every function file has a fixed name. Handlers take a web-standard `Request` and return a `Response`. | `[id].ts` for one message; the `(req, res)` form; one function that does the routing for all paths. | Files with a parameter in their name cannot be combined with a rewrite that answers unknown paths. The web-standard form is the one Vercel documents first, and it leaves the request body to the engine. | 8.5 |

### 10.3 Facts this contract relies on

Checked against the documentation of Microsoft, Supabase and Vercel on 2026-12-14 and 2026-12-15. What is said about the behaviour of an installed package was checked on 2026-12-15 in the package itself. The facts about TypeScript 7, the Supabase CLI's `--remote` and Vercel's `build` script were checked on 2026-12-17. Vercel's install command was checked on 2026-12-28. What is said about `vercel dev` was seen in the stub check on 2026-12-30 (8.5).

**Microsoft Graph**

- Graph `message` has 31 properties. Its `id` stays the same across folder moves only with `Prefer: IdType="ImmutableId"`, which also works on subscription creation and delta. Folder ids are constant without it.
- `POST /me/sendMail` answers `202` with an empty body. `PATCH /me/messages/{id}` answers `200` with the message.
- Message delta works on one folder at a time. It supports `$select` and `$filter=receivedDateTime ge`, reports read-state changes and removals even for messages outside the filter, can replay changes, and can lose its token (`syncStateNotFound`, `410 Gone`). A filtered delta returns at most 5,000 messages; a baseline here returns about 50. For users and groups, a delta query reports only changes to the properties in its `$select`. For messages the documentation does not say, which is why 5.6 selects more than the id.
- Graph `mailFolder` has seven properties in v1.0, and none of them names a well-known folder. A well-known name can be used in place of a folder id. `GET /me/mailFolders` returns only the root's children. Microsoft's guidance for syncing a mailbox is the folder delta at the root, then the message delta for each folder. The folder delta supports `$select` and personal accounts. It can answer `403 ErrorQuotaExceeded` when the mailbox is full, which sign-in reports as `SYNC_SETUP_FAILED`.
- Among Outlook resources only messages, events and contacts have change notifications. Folders do not.
- A subscription on `me/messages` covers all messages in the mailbox and works for personal accounts with `Mail.Read`. It lasts at most 10,080 minutes and is renewed with `PATCH`. A second subscription with the same change types and resource answers `409`. With a delegated token, `GET /subscriptions` lists only this app's subscriptions for the signed-in user. The address for lifecycle events may be the same as the one for notifications.
- The validation handshake must be answered within 10 seconds and a notification within 3 seconds. Non-`2xx` deliveries are retried for up to 4 hours.
- Lifecycle events are `reauthorizationRequired`, `subscriptionRemoved` and `missed`. While a `reauthorizationRequired` event is not answered, Graph can stop sending notifications, and it does not send them later. The event can come every few minutes.
- Graph throttles per app and mailbox with `429` and `Retry-After`, and allows four concurrent requests.
- `@microsoft/microsoft-graph-client` 3.1.0 repeats `429`, `503` and `504` up to three times by default, `POST` included. The retries are a middleware of their own that can be left out.

**Microsoft's tokens**

- A refresh returns a new refresh token, and the previous one is not revoked by use.
- `@azure/msal-node` 7.2.4, run against a faked token endpoint: it never returns the refresh token, but its serialised cache holds the access, refresh and ID token in clear text. It waits for the cache plugin to save before it returns a token, and passes on an error from that save. It refreshes a token that is valid for 290 more seconds, and not one that is valid for 310. It replaces the old refresh token with the new one, and keeps the old one when a response brings none. It finds a cached token only when the scopes match as text. It compares the ID token's `nonce` with the one in the request, refuses the token when the request has none, and checks no other claim. It reports `invalid_grant` and `invalid_client` with the same class of error, told apart by `errorCode`. Its HTTP client has no time limit.

**Supabase**

- The secret key's role, `service_role`, bypasses Row Level Security. The public roles do not.
- A request returns at most 1,000 rows by default. The JS client has no transactions across calls, and SQL functions are called with `rpc()`.
- In PostgreSQL, an `update` waits for a row that another transaction has read with `for share`, and the reverse. After the wait, the condition is checked again on the new version of the row.
- A function in `public` can be executed by every role unless that right is taken away. A table needs an explicit grant before `service_role` can use it.
- The Supabase CLI reads migrations only from `supabase/migrations/`. It reaches a hosted project with the access token from `supabase login`. Version 3 works on the local database unless `--remote` is given, and `--remote` without a value means the linked project.

**Vercel**

- Node.js 22, 24 and 26 are available, and 26 is the default. A deployment that asks for Node.js 20 fails.
- A file in `api/` can export its handler as `export default { fetch }`, with a web-standard `Request` and `Response`.
- A rewrite applies only when no file or function has the requested path. Files with a parameter in their name are matched after the rewrites. Without an output directory, the root of the repository is served.
- A schedule with a path sends a `POST`, with `Authorization: Bearer <CRON_SECRET>` when that variable is set. Failed runs are not repeated, and a run can arrive more than once.
- A request body over 4.5 MB is refused with Vercel's own `413`, and a response is limited to 4.5 MB as well.
- `waitUntil` keeps work alive after the response, up to the function's time limit, which is 300 seconds by default. Outside Vercel it does nothing.
- `git.deploymentEnabled: false` in `vercel.json` stops a push from creating deployments.
- `vercel dev` 69.2.0 gives a function the variables of `.env`, and never those of `.env.local`. A `.env` that sets any variable takes the place of the linked project's variables. `vercel pull` stores project settings and variables under `.vercel/` for `vercel build`.
- The `build` script in `package.json` runs in a deployment unless `buildCommand` in `vercel.json` overrides it.
- Where there is a `package-lock.json` and no lockfile of another package manager, Vercel installs with `npm install`. `installCommand` in `vercel.json` overrides the install command of the project's settings, and an empty value skips the installation.

**TypeScript 7**

- It loads no type packages unless `types` in `tsconfig.json` names them. Without `"types": ["node"]`, `process` and `Response` are unknown.
- `ts-jest` 29.4.15 stops on it, because the package no longer contains the JavaScript interface of the compiler.
- Vercel's builder uses the project's own TypeScript 7, but with a configuration file in a temporary folder. `"types": ["node"]` then fails with TS2688 unless `typeRoots` is set as well. The fault is [open at Vercel](https://github.com/vercel/vercel/issues/17846).

**Not confirmed**

- What a deployment does with a `+` in a query string. If it becomes `%2B`, as under `vercel dev` (8.5), Microsoft's handshake fails there too, and the first sign-in of an account ends with `SYNC_SETUP_FAILED`.
- That Microsoft writes the spaces of a `validationToken` as `+`. Its documentation does not say, but the requests that people quote in public bug reports have it so. The engine reads `+` and `%20` alike.
- How Microsoft spells the scopes in the token response for a personal account. The engine works with either spelling (3.3, T1.6).
- That the folder delta at the root returns nested subfolders in one list. Microsoft's guide says it synchronises all mail folders, and live check L3 proves it. If it does not, Graph's per-folder form (`/me/mailFolders/{id}/childFolders/delta`) is the alternative, and the owner amends 5.5. The owner can settle this before the build starts: sign in to Microsoft's Graph Explorer with the mailbox's account, run the request in step 1 of 5.5, and look for a folder that sits inside another folder.
- That asking for a folder by its well-known name makes Outlook create it. Microsoft's documentation does not say so. It is the most likely reason why Clutter and Snoozed appeared (5.1). If it is right, the other names in 5.1 could do the same, but only these two have been seen.
- Which change type Graph reports when a message moves between folders. The engine does not depend on it (5.8).
- That Graph applies its duplicate-subscription rule per app registration. The documentation does not say so. If Graph counts the subscriptions of other apps as well, such an app can keep the engine from creating its own, because the engine can delete only those of its own app (5.4).
