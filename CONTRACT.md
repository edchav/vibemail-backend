# VibeMail Engine: Contract

Version 1.1, 2026-12-15. It adds to version 1.0 of 2026-12-14: the provider interface (7.6), the build order and unit checks (7.7), when each prerequisite is needed (8.2) and the Supabase test database (8.3).

This contract defines what the VibeMail Engine must do, before any code exists. Two build sessions work from it in parallel: one builds the server logic, the other builds the database schema. [build_sequence.md](build_sequence.md) gives the order of the build and the check that ends each unit (7.7). If code and contract disagree, the contract is right until the project owner changes it. Only the owner changes this file, and both sessions rebase onto a change before continuing.

Statements tagged **(A1)** to **(A28)** are defaults chosen while drafting, not requirements the owner stated. Section 10 lists each one with the alternative that was considered. To change a default, edit section 10 and the section it points to.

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

The VibeMail Engine is the backend for the VibeMail web UI. A user signs in with a personal Outlook.com account. The engine keeps a copy of the mail in that account's Inbox, Archive and the user's own folders in Supabase, keeps the copy current through Microsoft Graph change notifications, and gives the UI a small JSON API to list folders, list and read messages, send a message and change read state.

| Term | Meaning |
|---|---|
| Engine | This backend. |
| UI | The VibeMail web front end, a browser app built separately. |
| Graph | Microsoft Graph v1.0 at `https://graph.microsoft.com/v1.0`. The engine never calls the beta endpoint. |
| Account | One signed-in Microsoft user and their mailbox. |
| Store | The engine's PostgreSQL database on Supabase. |
| Synced folder | A mail folder the engine copies (5.1). |
| Mirror | The copy of an account's messages held in the store (5.2). |
| Catch-up | The repair routine that brings the mirror back in line with Outlook (5.10). |

Stack: Node.js, Express, TypeScript, PostgreSQL on Supabase, deployed to Vercel.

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

Five more follow from this contract:

- **C-1** Every JSON response uses the envelope in 3.1. The only exceptions are the ones listed in 3.6.
- **C-2** Every row of every error table in section 4 has a test that triggers it.
- **C-3** A fixture Graph message maps to a stored row and to the API shape field by field, exactly as 6.1 says. A fixture Graph folder does the same for 6.4.
- **C-4** One account can never read or change another account's messages or folders.
- **C-5** `GET /api/v1/folders` returns exactly the account's synced folders in the shape of 4.7, and `GET /api/v1/messages` with a `folderId` returns only that folder's messages.

Each criterion is met when its automated proof (2.2) passes and, where one is listed, its live step (2.3 or 2.4) succeeds.

### 2.2 Automated proof

The tests fake Graph and the Microsoft token endpoint at the HTTP boundary. No test in this table needs a network or a database. A test's id carries the number of the criterion it proves: T3.4 is part of the proof of AC-3. C-1 to C-5 describe their own tests, and the suite contains them.

| ID | The test suite proves that |
|---|---|
| T1.1 | The login route redirects to `https://login.microsoftonline.com/consumers/oauth2/v2.0/authorize` with `response_type=code`, the scopes in 3.3, `state`, `nonce`, `code_challenge` and `code_challenge_method=S256`. |
| T1.2 | The callback redeems the code with the `code_verifier` whose SHA-256 hash is the `code_challenge` sent at login, and with the same `redirect_uri`. |
| T1.3 | After sign-in, neither token appears anywhere in the store in plaintext, and the stored ciphertexts decrypt to the tokens Microsoft returned. |
| T1.4 | When the access token is within 5 minutes of expiry, the next Graph call is preceded by a refresh, and the store holds the new refresh token before that Graph call is sent. The refresh after that sends the rotated token, not the original. |
| T1.5 | Encrypting the same token twice gives different ciphertexts, and a ciphertext copied to another account fails to decrypt. |
| T2.1 | The first sign-in loads the folder tree and treats as synced exactly the folders 5.1 defines. The fixture has an Inbox, a folder two levels below it, Archive, a top-level folder of the user's, Sent Items, Drafts, Junk Email, Deleted Items with a subfolder, and a hidden folder. |
| T2.2 | Before the callback redirects, the Inbox has been requested with `$top=50` and `$orderby=receivedDateTime desc`, the mirror holds exactly the messages returned, and the Inbox's `delta_link` equals the `@odata.deltaLink` Graph returned, character for character. |
| T2.3 | When the background work settles, every other synced folder has been through the same two steps and has its own `synced_from`, `delta_link` and `initial_synced_at`. No request was made for the messages of a folder that is not synced. |
| T2.4 | A later sign-in by the same account, with a live subscription and no catch-up requested, sends no Graph request. |
| T2.5 | If the folder round, the subscription or the Inbox setup fails, no session cookie is set, and the next sign-in completes setup. |
| T2.6 | If the background work stops part-way, the folders already set up keep their state, and the next catch-up sets up only the folders that are left. |
| T3.1 | On both webhook endpoints, a `POST` carrying `validationToken` gets `200`, `Content-Type: text/plain`, and the URL-decoded token as the whole body. |
| T3.2 | A notification whose `subscriptionId` or `clientState` matches no stored subscription causes no Graph request and no store change, and still gets `202`. |
| T3.3 | A valid `created` notification gets `202` before any Graph request is sent. When the background work settles, the message Graph returned is in the mirror under its folder. |
| T3.4 | For every change type the engine fetches the message. A `404` from Graph removes the row. A message that is now in Deleted Items, Drafts or any other folder that is not synced is removed, or never stored. |
| T3.5 | A mirrored message that moves to another synced folder keeps its row, with the new `parentFolderId`, even when it is older than that folder's `synced_from`. A message the mirror never held is not stored when it is older than its folder's `synced_from`, or when its folder has not been loaded yet. |
| T3.6 | A notification for a message in a folder the store does not know causes one folder round. The new folder then appears in the folder list and is set up. |
| T3.7 | The daily run sends `PATCH /subscriptions/{id}` with a later `expirationDateTime` for every active subscription and stores the new expiry. A `404` from Graph leads to a new subscription and a catch-up. |
| T3.8 | `reauthorizationRequired` leads to the same `PATCH`, `subscriptionRemoved` to a new subscription and a catch-up, and `missed` to a catch-up. |
| T3.9 | With no inbound request and no scheduled run, advancing the clock 24 hours produces zero Graph requests. |
| T3.10 | For an account with a live subscription, an unchanged folder tree and no catch-up requested, the daily run sends only the subscription `PATCH` and the folder delta request. No request path contains `/messages`. |
| T3.11 | When fetching a notified message fails after its retries, a catch-up is requested. The next delivery for that account runs it: each synced folder's stored delta link is requested and every entry is applied. |
| T3.12 | Of two catch-ups started at the same moment, one runs and the other stops at the claim. A catch-up requested while one is running is still requested when that one ends. |
| T3.13 | When the folder delta reports a synced folder as removed, or as moved under Deleted Items, the folder leaves the folder list and its messages leave the mirror. |
| T3.14 | When a folder's delta link is answered with `410 Gone` or `syncStateNotFound`, the folder's messages are replaced by its newest 50 and a new delta link is stored. |
| T4.1 | A valid send request produces `POST /me/sendMail` with the payload mapped as in 4.3 and `saveToSentItems: true`, and the response is `202` with `status: "accepted"`. |
| T4.2 | With two accounts signed in, each send carries its own account's access token. |
| T5.1 | `PATCH` with `isRead: true` sends `PATCH /me/messages/{id}` with `{"isRead": true}` to Graph. On success the mirror and the response both show `isRead: true`. The same holds for `false`. |
| T5.2 | If Graph refuses or fails, the stored `isRead` is unchanged and the mapped error is returned. |
| T5.3 | An `updated` notification for a message Graph now reports as read sets `isRead: true` in the mirror, and one for a message now unread sets it to `false`. This holds in every synced folder. |
| T6.1 | Each of the eight callback error codes in 4.1 is produced by its trigger, as a `302` to `AUTH_ERROR_REDIRECT_URL` with `error=<CODE>` and no session cookie. |
| T6.2 | A request without a valid session gets `401 UNAUTHENTICATED` on every authenticated endpoint. |
| T6.3 | A refresh rejected with `invalid_grant` marks the account `reauth_required`. Every authenticated endpoint then answers `401 REAUTH_REQUIRED` until the next successful sign-in. |
| T6.4 | A Graph `403` is returned as `403 PROVIDER_FORBIDDEN`. |

**AC-7** is met when `npm test` (no database) and `npm run test:db` (database, 7.2) both exit `0` and the runner reports zero skipped, pending, todo or focused tests. `.skip`, `.todo` and `.only` do not appear in the test code.

**AC-9** is met when `main` has a single line of history with no merge commits, every commit of the schema branch comes after every commit of the server branch, every commit message follows Conventional Commits, and no commit contains a secret (7.4). A fix made after gate 2 comes after both and does not break the order (7.3).

### 2.3 Live check, local

Run once with a real Outlook.com account that has at least one folder nested two levels deep, with mail in it. The engine runs locally under `vercel dev`, from the schema branch before that branch is merged (7.3), against the development database (8.3). The owner carries it out (8.4). Microsoft must be able to reach it, so `WEBHOOK_BASE_URL` points at a public HTTPS tunnel (section 8). **(A18)**

| Step | Do this | Expect | Proves |
|---|---|---|---|
| L1 | Open `/api/v1/auth/microsoft/login`, sign in, accept the permissions. | The browser lands on `AUTH_SUCCESS_REDIRECT_URL` and holds a `vm_session` cookie. It does not wait for every folder. | AC-1 |
| L2 | Look at the account's row in Supabase. | Both token columns start with `v1.` and contain neither token. | AC-1 |
| L3 | `GET /api/v1/folders`, and again two minutes later. | The Inbox, Archive and the account's own folders are listed, the nested ones included. Sent Items, Drafts, Deleted Items and Junk Email are not. On the second call every folder has a `syncedAt`. | AC-2 |
| L4 | `GET /api/v1/messages?folderId=…&pageSize=50` for the Inbox and for one nested folder. | Each shows the same newest 50 messages (or fewer) that Outlook shows in that folder. Both folders' rows have a `delta_link`. | AC-2 |
| L5 | Send an email to the account from another address. Restart nothing. | Within 3 minutes the message is in the Inbox list. | AC-3 |
| L6 | In Outlook, move that message into a nested folder. Then delete it. | Within 3 minutes it is listed under the nested folder with the same `id`, and no longer under the Inbox. After the delete it is gone. | AC-3 |
| L7 | In Outlook, create a folder and move a message into it. | Within 3 minutes the folder is in `GET /api/v1/folders` and the message is listed under it. | AC-3 |
| L8 | `POST /api/v1/messages` to an address you control. | `202`. The message arrives and is in Outlook's Sent Items. | AC-4 |
| L9 | `PATCH` an unread message with `{"isRead": true}`. | `200`. Outlook shows the message as read. | AC-5 |
| L10 | In Outlook, mark that message unread, then read again. | Within 3 minutes each time, `GET /api/v1/messages/{id}` shows `isRead` `false`, then `true`. | AC-5 |
| L11 | Set the account's `access_token_expires_at` to a past time, then repeat L9 on another message. | `200`, and `refresh_token_ciphertext` has changed. | AC-1 |
| L12 | Rename a folder in Outlook, then run `vercel schedules invoke maintenance --local`. | `subscription_expires_at` is later than before, and the folder list shows the new name. | AC-3 |
| L13 | Call `GET /api/v1/messages` with no cookie. Then open the callback URL by hand with a made-up `state`. | `401 UNAUTHENTICATED`. Then a redirect to `AUTH_ERROR_REDIRECT_URL` with `error=OAUTH_STATE_INVALID`. | AC-6 |
| L14 | Remove the app's access in the Microsoft account's privacy settings. Set `access_token_expires_at` to a past time, `PATCH` a message, then call `GET /api/v1/messages`. Sign in again. | Both calls answer `401 REAUTH_REQUIRED`. After signing in, the endpoints work. | AC-6 |

Three minutes is Microsoft's stated maximum delay for message notifications. The average is under one minute.

### 2.4 Deployed check

This is the check for AC-8. On the production Vercel deployment: **(A18)**

| Step | Do this | Expect |
|---|---|---|
| D1 | `GET /api/v1/messages` with no cookie. | `401` with `error.code` `UNAUTHENTICATED` in the envelope. |
| D2 | `GET /api/v1/auth/microsoft/login` without following redirects. | `302` with a `Location` that starts with `https://login.microsoftonline.com/consumers/oauth2/v2.0/authorize`. |
| D3 | `vercel schedules list` | The `maintenance` schedule is active in production and shows a next run time. |

## 3. Conventions

Code layout, naming, envelopes and error handling follow the owner's `my-standards:api-endpoints`: routes in `src/routes/` (one file per resource, registered in `src/routes/index.ts`), handlers in `src/controllers/`, validation schemas in `src/schemas/`, typed errors thrown by controllers and turned into responses by one error middleware. Section 3.6 lists every place this contract departs from those standards.

### 3.1 Requests and responses

- Base path `/api/v1`. Bodies are JSON in UTF-8. Timestamps are ISO 8601 in UTC, for example `2026-12-14T09:30:12Z`.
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
- All input is validated against a schema before any other work. Request bodies must be `application/json`. Unknown body properties are rejected with `VALIDATION_ERROR`. Unknown query parameters are ignored.
- Message and folder ids are opaque, case-sensitive strings. In a path or a query string they are percent-encoded.
- No response carries a stack trace, SQL, a token, or the text of a Graph error.

### 3.2 Sessions and cookies

| Cookie | Set by | Holds | Attributes |
|---|---|---|---|
| `vm_oauth` | Login route | `state`, the PKCE `code_verifier` and `nonce` for one sign-in attempt | Signed, `HttpOnly`, `Secure`, `SameSite=Lax`, `Path=/api/v1/auth/microsoft`, `Max-Age=600` |
| `vm_session` | Callback, on success | The account id and an expiry time, nothing else | Signed, `HttpOnly`, `Secure`, `SameSite=Lax`, `Path=/`, `Max-Age=604800` (7 days) |

- Both are signed with `SESSION_SECRET` (HMAC-SHA256 or stronger). A cookie that is missing, expired or fails its signature is treated as absent.
- `Secure` is omitted only when `PUBLIC_BASE_URL` starts with `http://localhost`.
- Sessions are stateless: there is no sessions table. **(A2)**
- "Authenticated by session" in section 4 means: a valid `vm_session` whose account exists. Otherwise the answer is `401 UNAUTHENTICATED`. If the account's status is `reauth_required`, the answer is `401 REAUTH_REQUIRED`, on every authenticated endpoint, including the ones that only read the store. **(A14)**
- The UI must reach the API same-site: the same origin through a proxy or rewrite, or a sibling subdomain of one registrable domain. Two `*.vercel.app` hosts are not same-site. The engine allows credentialed CORS for exactly one origin, `UI_ORIGIN`, on the session-authenticated endpoints. **(A2)**
- Protection against cross-site requests rests on three things together: `SameSite=Lax`, the single allowed origin, and the rule that `POST` and `PATCH` accept only `application/json`, which a cross-site form cannot send.

### 3.3 Microsoft identity platform

- Authority `https://login.microsoftonline.com/consumers` (personal accounts only). Authorize endpoint `/oauth2/v2.0/authorize`, token endpoint `/oauth2/v2.0/token`.
- The engine is a confidential web client. It sends `client_secret` on every token request and also uses PKCE with `S256`.
- The engine calls the token endpoint itself. It does not use MSAL or any library that keeps its own token cache, so the refresh token in the store is always the last one Microsoft issued. **(A4)**
- Scopes requested at login: `openid profile email offline_access Mail.Read Mail.ReadWrite Mail.Send`. **(A6)**

  | Scope | Needed for |
  |---|---|
  | `openid`, `profile`, `email` | An ID token carrying `oid`, `name` and `email` |
  | `offline_access` | A refresh token |
  | `Mail.Read` | Creating the change-notification subscription (the permission Microsoft documents for it), reading messages and folders, delta |
  | `Mail.ReadWrite` | Setting `isRead` |
  | `Mail.Send` | `sendMail` |

- **Tokens at rest.** Access and refresh tokens are encrypted by the engine before they reach the store: AES-256-GCM, key from `TOKEN_ENCRYPTION_KEY`, a fresh random 12-byte IV for every encryption, and additional authenticated data `<account id>:access` or `<account id>:refresh`. The stored value is text of the form `v1.<iv>.<ciphertext>.<tag>` with each part base64url. `v1` names the key so it can be rotated later. The store never holds a plaintext token or the key. **(A3)**
- **Refresh.** Before a Graph call, if the access token expires within 5 minutes, the engine refreshes it: `POST` to the token endpoint with `grant_type=refresh_token`, `refresh_token`, `client_id`, `client_secret` and `scope`. The new access token, its expiry (`now + expires_in`), the new refresh token and the returned `scope` are written in one statement before the new access token is used. If the response carries no `refresh_token`, the stored one is kept. Two refreshes at once are safe, because Microsoft does not revoke the previous refresh token when it issues a new one; the last write wins.
- **Graph `401`.** The engine refreshes once and retries the Graph call once. A second `401` is treated like a failed refresh.
- **Failed refresh.** If the token endpoint answers `invalid_grant`, `interaction_required` or `consent_required`, the engine sets the account's status to `reauth_required`, clears both token columns, and the request fails with `401 REAUTH_REQUIRED`. Any other refresh failure is `502 PROVIDER_UNAVAILABLE` and leaves the account unchanged.

### 3.4 Calling Graph

- Every request carries `Authorization: Bearer <the account's access token>`.
- Every request to `/me/messages…`, `/me/mailFolders…` and every subscription creation carries `Prefer: IdType="ImmutableId"`, so a message keeps its id when it moves between folders. Requests that return a body add the second preference in the same header: `Prefer: IdType="ImmutableId", outlook.body-content-type="html"`. The engine never sends `outlook.allow-unsafe-html`.
- `FIELDS` is the `$select` list used whenever the engine reads a full message:

  ```text
  id,conversationId,internetMessageId,parentFolderId,subject,bodyPreview,body,from,sender,toRecipients,ccRecipients,bccRecipients,replyTo,receivedDateTime,sentDateTime,lastModifiedDateTime,isRead,hasAttachments,importance,inferenceClassification,flag,categories,webLink
  ```

- Each request to Graph or the token endpoint times out after 10 seconds. **(A20)**
- The engine never has more than four Graph requests in flight for one mailbox. That is Microsoft's limit for one app and one mailbox.
- While serving a request from the UI (4.2 to 4.4, 4.6, 4.7) the engine does not retry a Graph call, apart from the single retry after a `401`.
- Background work, the daily run and the mailbox work inside the callback try a request up to 3 times on `429`, `5xx` or a network error. They wait for `Retry-After` when Graph sends it, and otherwise 1 second, then 2. **(A20)**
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

### 3.5 Error taxonomy

These are all the codes a JSON response can carry. The callback's codes travel in a redirect instead and are listed in 4.1.

| Status | `error.code` | Meaning | What the caller does |
|---|---|---|---|
| 400 | `VALIDATION_ERROR` | The request failed schema validation. `details` lists each problem. | Fix the request. |
| 400 | `PROVIDER_REJECTED` | Graph refused a request that passed the engine's validation, for example a recipient it will not accept. | Change the input. Do not retry unchanged. |
| 401 | `UNAUTHENTICATED` | No valid session cookie. | Send the browser to the login route. |
| 401 | `REAUTH_REQUIRED` | The session is valid, but Microsoft no longer honours the account's grant. | Send the browser to the login route and sign in with the same Microsoft account. |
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
6. `GET /api/v1/folders` is not paginated: a folder tree is only useful whole. Its `meta` carries `total`.

### 3.7 Logging

The engine never logs a token, a cookie, a `clientState`, a `validationToken`, a message body, or a webhook payload beyond its ids and types. Graph's `error.code` and request id may be logged.

## 4. Endpoint contracts

| | Method and path | Purpose | Authenticated by |
|---|---|---|---|
| Core | `GET /api/v1/auth/microsoft/callback` | OAuth redirect target (4.1) | `state` and the `vm_oauth` cookie |
| Core | `GET /api/v1/messages` | List messages (4.2) | Session |
| Core | `POST /api/v1/messages` | Send a message (4.3) | Session |
| Core | `PATCH /api/v1/messages/{id}` | Mark as read (4.4) | Session |
| Supporting | `GET /api/v1/auth/microsoft/login` | Start sign-in (4.5) | Public |
| Supporting | `GET /api/v1/messages/{id}` | Get one message with its body (4.6) | Session |
| Supporting | `GET /api/v1/folders` | List the synced folders (4.7) | Session |
| Supporting | `POST /api/v1/webhooks/graph-notifications` | Change notifications (4.8) | `clientState` |
| Supporting | `POST /api/v1/webhooks/graph-lifecycle-events` | Lifecycle events (4.9) | `clientState` |

`Message`, `MessageSummary`, `Recipient` and `Folder` are defined in 6.3. The daily run (5.13) is not an endpoint: it is a private scheduled function with no URL.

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
3. Redeem the code: `POST` to the token endpoint, form-encoded, with `grant_type=authorization_code`, `code`, `redirect_uri` (identical to the one sent at login), `client_id`, `client_secret` and `code_verifier`. The response must be `200` and carry `access_token`, `refresh_token`, `id_token` and `expires_in`.
4. Check the ID token's claims: `aud` is the client id; `tid` is `9188040d-6c67-4c5b-b112-36a304b66dad`, the tenant of all personal Microsoft accounts; `iss` is `https://login.microsoftonline.com/{tid}/v2.0`; `exp` is in the future; `nonce` equals the one in `vm_oauth`; `oid` is present; and `email` or `preferred_username` is present. The signature is not verified, because the token comes straight from Microsoft's token endpoint over TLS, which OpenID Connect Core 3.1.3.7 allows. **(A5)**
5. Check the granted scopes: the token response's `scope` must include `Mail.ReadWrite` and `Mail.Send`. Compare the last path segment of each entry, ignoring case.
6. If `ALLOWED_EMAILS` is set, the account's email (lower-cased `email` claim, else `preferred_username`) must be in it. Nothing is stored for an account that is not. **(A1)**
7. Create or update the account, keyed by `oid`: encrypted tokens, expiry, scopes, email, display name, status `active`.
8. Prepare the mailbox. For an account that has not completed mailbox setup, run it (5.3). Otherwise run repair (5.11).
9. Set `vm_session` and redirect to `AUTH_SUCCESS_REDIRECT_URL`.
10. After the response is sent, run a catch-up if one is requested (5.10). On Vercel the work is kept alive with `waitUntil` from `@vercel/functions`.

The browser gets a session once the tokens are stored, the folder tree is loaded, the subscription is live and the Inbox is synced. The other folders are synced in step 10, and the folder list (4.7) shows which ones are still loading. (D8)

**Response.** Always `302` with `Cache-Control: no-store`, and `vm_oauth` is cleared.

| Outcome | `Location` | `vm_session` |
|---|---|---|
| Success | `AUTH_SUCCESS_REDIRECT_URL` | Set |
| Failure | `AUTH_ERROR_REDIRECT_URL` with `error=<CODE>` added to its query string | Not set, and an existing one is left alone |

**Typed errors.** The code is the value of the `error` query parameter on the redirect.

| Code | When | Recovery: what the UI does |
|---|---|---|
| `OAUTH_STATE_INVALID` | Step 1: `state` is missing or different, or `vm_oauth` is missing, older than 10 minutes or tampered with. | Start again at the login route. |
| `OAUTH_ACCESS_DENIED` | Step 2: Microsoft sent `error=access_denied`, which means the user declined. | Explain that VibeMail needs access to the mailbox, and offer sign-in again. |
| `OAUTH_PROVIDER_ERROR` | Step 2: Microsoft sent any other `error`, or neither `code` nor `error`. | Offer sign-in again. If it repeats, try later. |
| `OAUTH_CODE_EXCHANGE_FAILED` | Steps 3 and 4: the token endpoint refused the code (expired after about a minute, already used, PKCE mismatch, wrong client secret), could not be reached, or returned a response or ID token that fails the checks. | Start again at the login route. If it repeats, the operator checks the client secret and redirect URI. |
| `OAUTH_INSUFFICIENT_SCOPE` | Step 5: `Mail.ReadWrite` or `Mail.Send` was not granted. | Sign in again and accept every permission. |
| `ACCOUNT_NOT_ALLOWED` | Step 6: the account is not on the allowlist. | Sign in with an allowed account. |
| `MAILBOX_NOT_AVAILABLE` | Step 8: Graph answered `MailboxNotEnabledForRESTAPI` or `MailboxNotSupportedForRESTAPI`. | Nothing to retry. That account has no mailbox Graph can use. |
| `SYNC_SETUP_FAILED` | Step 8: anything else failed, such as Graph unavailable or throttling, Microsoft unable to reach the webhook URLs, or a store error. | Sign in again. The mailbox work starts again, and the stored tokens are kept. |

A failure in step 10 does not change the response, which has already been sent. The catch-up stays requested and runs again later (5.10).

### 4.2 Message list: `GET /api/v1/messages`

Returns messages from the account's mirror, newest first. It reads the store and never calls Graph.

**Request**

| Where | Name | Type | Default | Rule |
|---|---|---|---|---|
| Query | `folderId` | string | none | The id of a synced folder, as the folder list returns it. When it is left out, messages from every synced folder are returned. |
| Query | `page` | integer | `1` | 1 or more |
| Query | `pageSize` | integer | `20` | 1 to 50 |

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
  "meta": { "page": 1, "pageSize": 20, "total": 51 }
}
```

- `data` is an array of `MessageSummary`: every field of `Message` except `body`.
- Order: `receivedDateTime` descending, then `id` descending.
- `meta.total` is the number of mirrored messages that match the request: in that folder, or in all synced folders. A `page` past the end returns `200` with an empty `data`.
- A folder that is still loading (4.7) returns what the mirror holds so far, which may be nothing.

**Typed errors**

| Status | Code | When |
|---|---|---|
| 400 | `VALIDATION_ERROR` | `page` or `pageSize` is not an integer in range, or `folderId` is empty. |
| 401 | `UNAUTHENTICATED` | No valid session. |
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
| 401 | `UNAUTHENTICATED` | No valid session. |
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
3. Write `isRead` and `lastModifiedDateTime` from Graph's response to the row, under the write rule in 5.12.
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
| 401 | `UNAUTHENTICATED` | No valid session. |
| 401 | `REAUTH_REQUIRED` | The account is marked `reauth_required`, or becomes so during this request. |
| 403 | `PROVIDER_FORBIDDEN` | Graph answered `403`. |
| 403 | `MAILBOX_NOT_AVAILABLE` | Graph reports the mailbox as unusable. |
| 404 | `MESSAGE_NOT_FOUND` | The account's mirror has no message with this id, including an id that belongs to another account. Or Graph answered `404`, in which case the row is removed. |
| 429 | `RATE_LIMITED` | Graph answered `429`. |
| 502 | `PROVIDER_UNAVAILABLE` | Graph failed or could not be reached. |
| 504 | `PROVIDER_TIMEOUT` | Graph did not answer in 10 seconds. |
| 500 | `INTERNAL_ERROR` | Anything else. |

### 4.5 Start sign-in: `GET /api/v1/auth/microsoft/login`

The UI sends the browser here to sign in, and again whenever it receives `UNAUTHENTICATED` or `REAUTH_REQUIRED`. Public: it is the entry point for users who have no session.

**Request.** No parameters and no body.

**Behaviour**

1. Generate `state` (32 random bytes, base64url), a PKCE `code_verifier` (32 random bytes, base64url, 43 characters), and `nonce` (16 random bytes, base64url).
2. Set `vm_oauth` holding the three values (3.2).
3. Redirect to the authorize endpoint.

**Response: `302 Found`**, with `Cache-Control: no-store` and this `Location`:

```text
https://login.microsoftonline.com/consumers/oauth2/v2.0/authorize
  ?client_id={MICROSOFT_CLIENT_ID}
  &response_type=code
  &redirect_uri={PUBLIC_BASE_URL}/api/v1/auth/microsoft/callback
  &response_mode=query
  &scope=openid profile email offline_access Mail.Read Mail.ReadWrite Mail.Send
  &state={state}
  &nonce={nonce}
  &code_challenge={BASE64URL(SHA256(code_verifier))}
  &code_challenge_method=S256
```

Each value is percent-encoded. The line breaks are for reading only.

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
| 401 | `UNAUTHENTICATED` | No valid session. |
| 401 | `REAUTH_REQUIRED` | The account is marked `reauth_required`. |
| 404 | `MESSAGE_NOT_FOUND` | The account's mirror has no message with this id, including an id that belongs to another account. |
| 500 | `INTERNAL_ERROR` | Anything else. |

### 4.7 Folder list: `GET /api/v1/folders`

Returns every synced folder of the account as a flat list. The UI builds the tree from `parentFolderId`. It reads the store and never calls Graph. **(A22)**

**Request.** No parameters and no body.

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
  "meta": { "total": 3 }
}
```

- `data` is an array of `Folder` (6.3), ordered by `displayName` without regard to case, then by `id`. Folders that are not synced are never listed.
- `parentFolderId` is `null` for a top-level folder. Otherwise it is the id of another folder in the list.
- `wellKnownName` is `inbox` or `archive` for those two folders and `null` for the user's own. `displayName` is in the mailbox's language, so the UI finds the Inbox by `wellKnownName`.
- `syncedAt` is `null` while the folder's first 50 messages are still loading, and the time that load finished afterwards. The UI calls this endpoint again to see when loading has ended.
- There are no unread or total counts (section 9).

**Typed errors**

| Status | Code | When |
|---|---|---|
| 401 | `UNAUTHENTICATED` | No valid session. |
| 401 | `REAUTH_REQUIRED` | The account is marked `reauth_required`. |
| 500 | `INTERNAL_ERROR` | Anything else. |

### 4.8 Change notifications: `POST /api/v1/webhooks/graph-notifications`

Microsoft calls this endpoint. It is public because Microsoft sends no credentials. Each notification is authenticated by its `clientState`. The same URL serves two kinds of request.

**Request, form 1: validation handshake.** Sent by Microsoft while a subscription is being created.

| Where | Name | Type |
|---|---|---|
| Query | `validationToken` | string |

Response: **`200 OK`**, `Content-Type: text/plain; charset=utf-8`, and a body that is exactly the URL-decoded token. Microsoft requires this within 10 seconds, so the handler touches neither the store nor Graph.

**Request, form 2: notification delivery.** No `validationToken`; `Content-Type: application/json`.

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

The engine uses `subscriptionId`, `clientState` and `resourceData.id`. It ignores every other property, including `changeType` (5.8). One request can carry notifications for several subscriptions.

**Behaviour**

1. Validate the shape: a JSON object with a `value` array.
2. For each item, find the `sync_states` row with that `subscription_id`, hash the item's `clientState` with SHA-256, and compare it to `client_state_hash` in constant time. An item with an unknown subscription or a wrong `clientState` is dropped and logged without its contents.
3. Answer `202`. This happens before any Graph request, so the reply lands inside the 3 seconds Microsoft allows.
4. After the response is sent, process the items that passed step 2 as described in 5.8. On Vercel the work is kept alive with `waitUntil` from `@vercel/functions`. **(A8)**

A dropped item does not change the status: the response is `202` whether or not any item passed, so a forged request learns nothing.

**Response: `202 Accepted`**, empty body.

**Typed errors**

| Status | Code | When |
|---|---|---|
| 400 | `VALIDATION_ERROR` | The body is not JSON, or has no `value` array. |
| 500 | `INTERNAL_ERROR` | The engine cannot check `clientState`, for example because the store is unreachable. Microsoft retries a non-`2xx` delivery for up to 4 hours. |

### 4.9 Lifecycle events: `POST /api/v1/webhooks/graph-lifecycle-events`

Microsoft calls this endpoint to warn that a subscription needs attention. Public, for the same reason as 4.8.

**Request, form 1: validation handshake.** Identical to 4.8: answer `200`, `text/plain`, the decoded `validationToken`.

**Request, form 2: lifecycle delivery**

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

`lifecycleEvent` is `reauthorizationRequired`, `subscriptionRemoved` or `missed`. An item with any other value is ignored and logged.

**Behaviour.** Steps 1 to 3 are the same as in 4.8. After the response is sent, each accepted item is handled as described in 5.9.

**Response: `202 Accepted`**, empty body.

**Typed errors.** The same two as 4.8.

## 5. Sync rules

### 5.1 Which folders are synced

The owner's decision (D7): the Inbox, Archive, and every folder the user created, with subfolders at any depth. Sent Items, Drafts, Deleted Items and Junk Email are not synced.

Graph v1.0 does not say on a folder whether it is the Inbox or Drafts. So the engine asks for each well-known folder by name, `GET /me/mailFolders/{name}?$select=id`, and records which id belongs to which name. A `404` whose code is not one of the two mailbox codes in 3.4 means the mailbox has no such folder.

| Well-known name | Role |
|---|---|
| `msgfolderroot` | The root of the folder tree. It is the parent of every top-level folder and is never synced itself. |
| `inbox`, `archive` | Synced, and named in the API through `wellKnownName`. |
| `drafts`, `sentitems`, `deleteditems`, `junkemail`, `outbox`, `conversationhistory`, `syncissues`, `conflicts`, `localfailures`, `serverfailures`, `scheduled`, `clutter`, `searchfolders`, `recoverableitemsdeletions` | Excluded. |

**The rule.** A folder is synced when every folder on the path from it up to the root, itself included, is known to the engine, is not hidden, and is not an excluded folder. **(A23)**

What follows from the rule:

- Subfolders are synced at any depth, as long as nothing above them is excluded or hidden.
- A folder the user deletes in Outlook moves under Deleted Items. It stops being synced, and its messages leave the mirror.
- Any other folder Outlook shows counts as the user's own, including one that Outlook created.

### 5.2 What the mirror holds

For each synced folder the mirror holds:

- the messages in the folder that were received at or after the folder's `syncedFrom`; and
- messages that were already in the mirror when they were moved into the folder.

`syncedFrom` is set by folder setup (5.6): the `receivedDateTime` of the oldest of the folder's first 50 messages. If the folder held fewer than 50, it is `1970-01-01T00:00:00Z`, so everything counts.

A message leaves the mirror when it is deleted, when it is moved to a folder that is not synced (Deleted Items is one), or when its folder stops being synced. Mail older than a folder's `syncedFrom` does not enter the mirror unless the mirror already held it in another folder. **(A9)**

### 5.3 Mailbox setup at the first sign-in

Runs inside the callback (4.1, step 8) while `sync_states.initial_synced_at` is empty.

1. **Folders.** Run a folder round (5.5). It loads the folder tree, resolves the well-known names and marks the synced folders.
2. **Subscription.** Make sure the account has a live subscription (5.4).
3. **Inbox.** Run folder setup (5.6) for the Inbox.
4. Set `initial_synced_at` to now and request a catch-up (5.10).

The callback then sets the session and redirects. After its response is sent it runs the requested catch-up, which sets up every other synced folder. **(A7)**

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
  "notificationUrl": "{WEBHOOK_BASE_URL}/api/v1/webhooks/graph-notifications",
  "lifecycleNotificationUrl": "{WEBHOOK_BASE_URL}/api/v1/webhooks/graph-lifecycle-events",
  "resource": "me/messages",
  "expirationDateTime": "<now + 6 days, ISO 8601 UTC>",
  "clientState": "<the generated value>"
}
```

- Before it answers, Graph calls both URLs with a validation handshake (4.8, 4.9).
- On `201 Created`, store Graph's `id` as `subscription_id`, its `expirationDateTime` as `subscription_expires_at`, and the SHA-256 hash of `clientState` as `client_state_hash`. The `clientState` itself is not stored.
- On `409 Conflict`, Graph already has a subscription with the same change types and resource. Call `GET /subscriptions`, send `DELETE /subscriptions/{id}` for each one it lists, and create again. With a delegated token that list holds only this app's subscriptions for this user, and the engine keeps one per account.
- Six days is under Microsoft's maximum for Outlook messages, 10,080 minutes. Notifications do not include resource data.
- Graph delivers notifications for every folder in the mailbox, including folders that are not synced. Applying the id (5.7) sorts them out.
- When a subscription is created for an account that has already completed mailbox setup, a catch-up is requested: changes may have gone unseen while there was no subscription.

### 5.5 The folder round

Graph has no change notifications for folders, so the engine refreshes the folder tree itself.

1. Request the changes: `GET {folders_delta_link}`, or `GET /me/mailFolders/delta?$select=id,displayName,parentFolderId,isHidden` when there is no link yet. Follow each `@odata.nextLink` until the response carries `@odata.deltaLink`.
2. Apply each entry. An entry marked `@removed` deletes that folder's row, and its messages go with it. Any other entry inserts or updates the folder's row.
3. If the round brought a folder the store did not know, resolve the well-known names again (5.1) and record them, including `root_folder_id`.
4. Decide `synced` for every folder of the account, by the rule in 5.1.
5. For each folder that was synced and no longer is, delete its messages and clear its `synced_from`, `delta_link`, `initial_synced_at` and `last_delta_at`.
6. Store the new `@odata.deltaLink` URL whole and unchanged as `folders_delta_link`.
7. If the account has completed mailbox setup and any synced folder is not set up (`initial_synced_at` empty), request a catch-up.

If Graph answers the link with `410 Gone`, or with an error whose code is `syncStateNotFound`, the link is no longer valid: run the round again without a link, and delete every stored folder that the fresh list does not contain.

A folder round runs:

| When | Where |
|---|---|
| During mailbox setup | 5.3 |
| At the start of every catch-up | 5.10 |
| When a notification names a folder the store does not know | 5.7 |
| Once a day | 5.13 |

So a new folder shows up as soon as mail lands in it. A folder that is renamed, moved or deleted in Outlook, or created and left empty, shows up at the next daily run at the latest. **(A21)**

### 5.6 Folder setup

Loads one synced folder for the first time.

1. **First 50.** `GET /me/mailFolders/{folderId}/messages?$top=50&$orderby=receivedDateTime desc&$select={FIELDS}`. Upsert every message returned. Set the folder's `synced_from` as in 5.2.
2. **Delta baseline.** `GET /me/mailFolders/{folderId}/messages/delta?$select=id&$filter=receivedDateTime ge {synced_from}`. Follow each `@odata.nextLink` until the response carries `@odata.deltaLink`, collecting the ids. Then:
   - apply every collected id that is not in the mirror (5.7); and
   - remove every message that step 1 returned and the baseline does not list, because it was deleted or moved in the meantime.
3. Store the `@odata.deltaLink` URL whole and unchanged as the folder's `delta_link`, and set the folder's `initial_synced_at` to now.

If a step fails, the folder stays without `initial_synced_at`, and setup starts again at step 1 the next time.

The delta query asks for ids only, on purpose: delta tells the engine which messages changed, and each one is then read in full through one write path (5.7). **(A10)**

### 5.7 Applying an id

This is the one path by which a notification or a delta entry changes the mirror. It takes an account and a message id.

1. `GET /me/messages/{id}?$select={FIELDS}`.
2. Graph answers `404`: remove the row, if there is one. Done.
3. Find the message's `parentFolderId` among the account's folders. If the store does not know that folder, run a folder round (5.5) and look again. One such folder round per account is enough for each webhook delivery or catch-up. A folder that is still unknown counts as not synced.
4. The folder is not synced: remove the row, if there is one. Done.
5. The mirror does not hold the message, and the folder has no `synced_from` yet or the message's `receivedDateTime` is before it: do not store it. Done. In the first case the folder has not been loaded, and folder setup will load it (5.6). In the second the message is outside the mirror (5.2).
6. Otherwise upsert the message, under the write rule in 5.12.
7. If the request in step 1 still fails after its retries (3.4), request a catch-up (5.10).

Graph's `GET` returns the message as it is now, wherever it is now. That is why one rule covers arrivals, changes, moves between folders and deletions.

### 5.8 Processing change notifications

For the items that passed the checks in 4.8, after the `202` has been sent, the engine does this for each account:

1. If the account is `reauth_required`, request a catch-up and stop. Repair runs it after the next sign-in (5.11).
2. Apply the id of each item (5.7), whatever its `changeType`. Several items for one message need only one fetch.
3. If a catch-up is requested for the account, run it (5.10).

An account that is still in mailbox setup is handled the same way. Step 5 of 5.7 keeps a notification from storing anything in a folder that has not been loaded.

AC-3 says the engine fetches the changed message after each notification. Step 2 is that fetch, and it is the same for `created`, `updated` and `deleted`. Microsoft does not document which change type a move between folders produces, so the engine does not depend on it.

### 5.9 Lifecycle events

For each accepted item (4.9), after the `202` has been sent:

| `lifecycleEvent` | The engine does |
|---|---|
| `reauthorizationRequired` | `PATCH /subscriptions/{id}` with `{ "expirationDateTime": "<now + 6 days>" }` and stores the new expiry. This one request both reauthorises and renews. |
| `subscriptionRemoved` | Clears the stored subscription, creates a new one (5.4), then runs the catch-up that creation requested. |
| `missed` | Requests a catch-up and runs it. |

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
| Microsoft sends `missed` or `subscriptionRemoved` | 5.9 |
| A notification arrives for an account that is `reauth_required` | 5.8 |
| An account signs in again after being `reauth_required` | 5.11 |

**Running a catch-up.** A requested catch-up is run by the callback after its response (4.1), by notification and lifecycle processing after they handle a delivery (5.8, 5.9), and by the daily run (5.13). It never runs for an account that is `reauth_required` or has not completed mailbox setup.

1. **Claim.** Continue only if `catch_up_started_at` is empty or more than 5 minutes old, and set it to now in the same statement. Otherwise stop: another catch-up is running. Remember the current value of `catch_up_requested_at`.
2. **Folders.** Run a folder round (5.5).
3. **Each synced folder, the Inbox first.** If the folder is not set up, run folder setup (5.6). If it is, run a delta round (below). A failure in one folder does not stop the others.
4. **Finish.** Clear `catch_up_started_at`. If every step succeeded, clear `catch_up_requested_at`, but only if it still has the value remembered in step 1. A request made while the catch-up was running therefore stays.

The claim keeps two catch-ups from loading the same folders at once. Its 5 minutes match Vercel's default time limit for a function; if that limit is raised, the 5 minutes are raised with it. Work that the time limit cuts off is finished by the next catch-up, which finds the folders that are already set up and only runs a delta round on them. **(A7)**

**Delta round** for one folder:

1. `GET {delta_link}`. Follow each `@odata.nextLink` until the response carries `@odata.deltaLink`.
2. Apply the id of every entry (5.7), including entries marked `@removed`. The fetch shows whether the message is gone or has moved to another synced folder.
3. If every entry was handled, store the new `@odata.deltaLink` as the folder's `delta_link` and set `last_delta_at` to now. Otherwise keep the old link. The round is then repeated by the next catch-up, which is safe because applying an id twice changes nothing.

**Lost baseline.** If Graph answers a folder's delta link with `410 Gone`, or with an error whose code is `syncStateNotFound`, the folder is loaded afresh: fetch its 50 newest messages (5.6, step 1, without writing them yet); in one transaction delete the folder's messages, insert the fetched ones and set `synced_from`; then build and store a new baseline (5.6, steps 2 and 3).

**Folder gone.** If Graph answers `404` for a folder during folder setup or a delta round, the folder no longer exists: delete its row, and its messages go with it.

**No polling.** A catch-up runs only after one of the events in the table above. Nothing asks Graph for messages on a schedule. The daily run (5.13) renews subscriptions and refreshes the folder tree, which Graph cannot push. It reads messages only when a catch-up has been requested.

### 5.11 Repair at sign-in

Runs inside the callback (4.1, step 8) when the account has already completed mailbox setup.

1. Make sure the account has a live subscription (5.4).
2. If the account was `reauth_required` before this sign-in, request a catch-up.

After its response the callback runs a catch-up if one is requested. With a live subscription and nothing requested, repair sends no Graph request.

### 5.12 The write rule

Every write of a message carries `fetchedAt`: the moment the engine sent the Graph request that produced the copy.

- An upsert is applied only if no row exists or the stored `fetched_at` is not later than the incoming one.
- A removal is unconditional.
- An upsert whose folder row has been deleted in the meantime is dropped.

Graph can replay changes, and a notification, a delta round and a `PATCH` can touch the same message at almost the same time. With this rule the most recent observation wins, and an older copy can never overwrite a newer one.

One narrow race remains. An upsert whose fetch came before a removal, but which is written after it, brings the row back. Such a row is removed the next time anything touches the message: a notification, a delta round, or a `PATCH` from the UI, which then answers `404 MESSAGE_NOT_FOUND`.

### 5.13 The daily run

Vercel Schedules starts the run once a day (8.2). **(A24)** For each account whose status is `active` and whose mailbox setup has completed, one after another:

1. **Subscription.** If the account has none, or it has expired, create one (5.4). Otherwise send `PATCH https://graph.microsoft.com/v1.0/subscriptions/{id}` with `{ "expirationDateTime": "<now + 6 days>" }` and store the expiry Graph returns. If Graph answers `404`, create a new one.
2. **Folders and gaps.** If a catch-up is requested, run it. Otherwise run a folder round (5.5), and if that round requests a catch-up, run it.

A failure on one account is logged and counted, and the run goes on to the next account. A failed refresh marks that account `reauth_required` as in 3.3. The run ends by logging one line with four counts: `renewed`, `recreated`, `failed`, and `skipped` for the accounts that are `reauth_required` or not set up. It logs nothing else about an account's mail.

Vercel may start a run more than once, and two runs may overlap. Every step above is safe to repeat.

Subscriptions are kept alive in two ways, and either alone would do it:

- The daily run extends every subscription to 6 days from now. A subscription therefore survives five missed runs.
- Microsoft's `reauthorizationRequired` event (5.9) triggers the same extension at once.

## 6. Data model

Four tables: `messages`, `folders`, `accounts` and `sync_states`. No other table or column exists without a change to this contract. Indexes beyond the ones named here are the schema session's call. API fields are camelCase; columns are snake_case.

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
| (internal) | `synced` | `boolean`, not null | None: decided by the rule in 5.1 | Recomputed in every folder round. |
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
| `id` | `uuid`, primary key | Generated by the engine, not by the database, because it is part of the data bound into each token's encryption (3.3). |
| `microsoft_user_id` | `text`, not null, unique | The ID token's `oid` claim. The account's identity. |
| `email` | `text`, not null | The lower-cased `email` claim, else `preferred_username`. Used for display and the allowlist only, never as a key. |
| `display_name` | `text`, null | The `name` claim. |
| `status` | `text`, not null | `active` or `reauth_required`. |
| `access_token_ciphertext` | `text`, null | Encrypted access token (3.3). |
| `access_token_expires_at` | `timestamptz`, null | When the access token expires. |
| `refresh_token_ciphertext` | `text`, null | Encrypted refresh token. Null only while the status is `reauth_required`. |
| `granted_scopes` | `text`, not null | The `scope` string from the last token response. |
| `created_at`, `updated_at` | `timestamptz`, not null | Bookkeeping. |

### 6.6 `sync_states`

One row per account, created when mailbox setup starts.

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

### 6.7 Rules for all four tables

- Row Level Security is enabled on every table, with no policies. Supabase exposes tables through a public Data API, and this keeps that API from reading or writing any of them. The engine connects as a server-only database role, which is not bound by Row Level Security. **(A15)**
- The engine uses Supabase as plain PostgreSQL through `DATABASE_URL`. It does not use `supabase-js` or Supabase Auth. **(A15)**
- Every query that touches `messages` or `folders` filters by `account_id`. This is what C-4 tests.

## 7. Two-session sequencing rule

**The rule, as the owner stated it: server logic ships and tests pass before schema is reviewed or merged.**

The owner marked the details of the two-session setup as provisional. Everything below the rule is this contract's proposal for making it work, and can be amended. **(A16)**

### 7.1 The two sessions

| | Server session | Schema session |
|---|---|---|
| Branch | `feat/server-logic` | `feat/db-schema` |
| Builds | All server logic: routes, controllers, schemas, auth, the provider interface and its Graph implementation (7.6), sync, encryption, errors, the daily run's logic. | The database schema, the code that talks to it, and the two entry points Vercel runs. |
| Owns | Everything under `src/` except `src/index.ts` and `src/stores/postgres/`. Everything under `tests/` except `tests/db/`. `package.json`, `tsconfig.json`, `.gitignore`, the lint configuration and the API documentation. | `supabase/migrations/`, `src/stores/postgres/`, `src/index.ts`, `api/maintenance.ts`, `vercel.json`, `tests/db/`. It may add its own dependencies and the `test:db` script to `package.json`, and nothing else outside its paths. |
| Tests | Need no database and no network. Graph and the token endpoint are faked at the HTTP boundary. | Run against a Supabase instance kept for tests, reached through `TEST_DATABASE_URL` (8.3). |

Both sessions start from the same commit, the only one on `main`. It holds this contract, `build_sequence.md`, and a `.gitignore` that covers `.env*`, `.vercel/` and `node_modules/`.

They work in one local repository, each in its own working tree, so each can read the other's branch without a push. A session pushes a branch only when the owner asks. Whether the schema is reviewed as a pull request or locally is the owner's choice.

### 7.2 The seam between them

- Server code reaches storage only through store interfaces defined in `src/stores/`. Nothing else in `src/` imports a database driver or writes SQL.
- The server session defines those interfaces from section 6 and commits them first, as part of unit 1 (7.7), so the schema session can read them from the server branch while both work. The schema session implements them and never edits them.
- The server session ships in-memory implementations of the interfaces, and a store test suite written against the interfaces alone. Its own tests run that suite on the in-memory stores.
- The server session exposes two functions that take a set of stores: one builds the Express app, the other performs the daily run (5.13). Its tests call both with the in-memory stores.
- The schema session's two entry points call those functions with the PostgreSQL stores. `src/index.ts` default-exports the Express app, which is how Vercel runs it. `api/maintenance.ts` is the scheduled function (8.2). `npm run test:db` runs the same store test suite against PostgreSQL.
- Table and column names come from section 6, so the schema session can write its migrations without waiting for anything.

### 7.3 The gates, in order

1. **Server logic ships.** The checks of units 1 to 6 are confirmed (7.7); the server branch is complete; `npm test`, the linter and the type check pass with no skipped tests; and the branch is merged into `main` by fast-forward. "Ships" means exactly this merge.
2. **Only then is the schema reviewed and merged.** The schema branch is rebased onto `main` and opened for review. It is merged, by fast-forward, when all of this holds: the checks of units 7 and 8 are confirmed (7.7); its migrations apply to an empty database; `npm run test:db` passes; `npm test`, the linter and the type check still pass; and the local live check (2.3) has passed on the branch.
3. **Then the engine is deployed** to Vercel, and the deployed check (2.4) is run.

Each gate needs the owner's approval (8.4).

Until gate 1 is passed:

- The schema branch stays a draft. Nobody reviews it, and it is not merged. The unit checks run it (7.7), and running it is not reviewing it.
- No server test may depend on the schema, on a migration, or on a running database.
- If the schema session finds that section 6 cannot be built as written, it stops and tells the owner. It does not change the contract or the interfaces.

Defects found along the way:

- **In the server session's paths, before gate 1.** Fixed on the server branch, with a test that fails without the fix. The schema branch is rebased again, and the unit's check is repeated.
- **In the schema session's paths, before gate 2.** Fixed on the schema branch before it is merged.
- **In the server session's paths, after gate 1.** Fixed by the server session on a short branch from `main`, with a test that fails without the fix, and merged by fast-forward. The schema branch is then rebased again, so server commits still come before schema commits.
- **After gate 2,** by the deployed check or later. Fixed the same way, by the session that owns the affected paths. These commits follow the schema commits. They do not break the order in 7.4, which is about the two build branches.
- **When a fix needs this contract to change,** the owner amends the contract first, in a commit of its own.

### 7.4 Git history

AC-9 says history is clean and sequential. This contract reads that as: **(A17)**

- `main` is a single line with no merge commits. Branches are rebased and merged by fast-forward.
- The order on `main` is: the first commit (7.1), then the server branch's commits, then the schema branch's commits, then any fix made after gate 2 (7.3).
- Each commit builds, and passes the tests that exist at that commit.
- Commit messages follow Conventional Commits (`feat:`, `fix:`, `test:`, `docs:`, `chore:`).
- No fixup, squash-me or work-in-progress commits reach `main`. They are folded in before the merge.
- No commit contains a secret. `.env*` files are ignored from the first commit.

### 7.5 Left to the builders

This contract does not choose, and the sessions decide for themselves: the test runner, the validation library, the HTTP client, the PostgreSQL driver, how cookies are signed, the logger, file names inside each session's own paths, the names and signatures of the store interfaces and of the provider interface, the page size of delta requests, how many Graph requests run at once (never more than four for one mailbox), and whether to add CI.

### 7.6 The provider interface

Unit 1 of `build_sequence.md` is a provider abstraction interface: the one place through which server code reaches the mail provider. Microsoft Graph is the only provider this contract builds. **(A27)**

- Server code sends requests to Microsoft only through this interface. Nothing else in `src/` builds a request to Graph or to the token endpoint.
- The interface has a method for each of the fourteen operations in the table. These are the "required methods" in unit 1's check.
- Its methods take and return the engine's own shapes (section 6), and plain strings for delta links and subscription ids. Graph's JSON does not cross it, so the code that calls it does not depend on Graph's request and response formats.
- The Graph implementation applies the calling rules of 3.4. It reports Microsoft's answers in the engine's terms, such as a message that is gone, a delta link that is no longer valid, or a subscription that already exists, so no caller reads a Graph status code.
- The tests still fake Microsoft at the HTTP boundary (2.2), which is below this interface. The Graph implementation is therefore under test as well.
- The names and signatures of the methods are left to the server session (7.5).

| Operation | Request to Microsoft | Defined in |
|---|---|---|
| Build the sign-in URL | None. The result is the authorize URL that the login route redirects to. | 3.3, 4.5 |
| Redeem an authorization code | `POST` to the token endpoint with `grant_type=authorization_code` | 4.1, steps 3 to 5 |
| Refresh the tokens | `POST` to the token endpoint with `grant_type=refresh_token` | 3.3 |
| Find a well-known folder | `GET /me/mailFolders/{name}` | 5.1 |
| Read folder changes | `GET /me/mailFolders/delta`, or a stored link | 5.5 |
| Read a folder's newest messages | `GET /me/mailFolders/{folderId}/messages` | 5.6 |
| Read message changes in a folder | `GET /me/mailFolders/{folderId}/messages/delta`, or a stored link | 5.6, 5.10 |
| Read one message | `GET /me/messages/{id}` | 5.7 |
| Send a message | `POST /me/sendMail` | 4.3 |
| Set a message's read state | `PATCH /me/messages/{id}` | 4.4 |
| Create a subscription | `POST /subscriptions` | 5.4 |
| Renew a subscription | `PATCH /subscriptions/{id}` | 5.9, 5.13 |
| List subscriptions | `GET /subscriptions` | 5.4 |
| Delete a subscription | `DELETE /subscriptions/{id}` | 5.4 |

The two webhook endpoints are the exception. They receive Graph's own payloads, which 4.8 and 4.9 specify, and they read them outside this interface.

### 7.7 Build order and unit checks

The owner's decision (D9, D10): the engine is built in the eight units of [build_sequence.md](build_sequence.md), in that order. Each unit has one check there. The owner confirms it, and only then does the next unit start. If `build_sequence.md` and this contract disagree, a session stops and tells the owner.

The order binds the server session's units and the order in which the checks are confirmed. It does not bind the schema session's preparation. The checks of units 2 to 6 cannot run without its tables, its stores and its entry points, so it writes them ahead of the order (see the rules below). Units 7 and 8 therefore confirm work that largely exists by the time they are reached.

| Unit | Built by | Its check is run |
|---|---|---|
| 1 | Server session | On the server branch. It needs no database. |
| 2 to 6 | Server session | From the schema branch, in the four steps below. |
| 7 and 8 | Schema session | On the schema branch, after gate 1 and before gate 2 (7.3). |

What each unit brings: **(A28)**

- **Unit 1.** The provider interface (7.6), and with it the store interfaces (7.2).
- **Unit 2.** Sessions, sign-in and token handling (3.2, 3.3), the login route (4.5), and the callback (4.1) without its steps 8 and 10.
- **Unit 3.** The sync of folders and messages (5.1, 5.2, 5.5 to 5.7, 5.10, 5.12). "Read" covers the message list, one message, the folder list and mark-as-read (4.2, 4.4, 4.6, 4.7). The callback gains steps 8 and 10, with mailbox setup (5.3) still lacking its subscription step.
- **Unit 4.** The subscription (5.4), both webhook endpoints (4.8, 4.9), the processing of notifications and lifecycle events (5.8, 5.9), and repair at sign-in (5.11). Mailbox setup gains its subscription step, in the order 5.3 gives.
- **Unit 5.** The daily run (5.13).
- **Unit 6.** Send (4.3).
- **Unit 7.** The schema session's two entry points and `vercel.json` (7.2, 8.2). The earlier checks already use them. Unit 7 confirms the four core endpoints (4.1 to 4.4) together under `vercel dev`, on the merged server logic. All four are served by the one Express entry point.
- **Unit 8.** The whole suite on the finished engine: `npm test` and `npm run test:db` with nothing skipped, which is AC-7 (2.2). The database tests run on the Supabase instance kept for tests (8.3). They are written along with the stores, not at unit 8.

The checks of units 2 to 6 need a real sign-in and real tables, so they run in these four steps:

1. The server session finishes the unit. `npm test`, the linter and the type check pass, the work is committed, and the session gives the owner the steps of the check.
2. The owner tells the schema session that the unit is ready. The schema session rebases its branch onto the server branch, and the development database carries the schema branch's draft migrations (8.2).
3. The owner starts the engine with `vercel dev` in the schema session's working tree, or asks the schema session to. It runs against the development database (8.3) with the development app registration. For every check from unit 4 on, the owner's tunnel is running as well.
4. The owner runs the check and confirms it (8.4). The server session then starts the next unit.

Rules for the checks:

- The schema session works alongside from the start, and writes first what the next check needs: the `accounts` table, its store and `src/index.ts` for unit 2; the other three tables and their stores for unit 3; `api/maintenance.ts` and the schedule in `vercel.json` for unit 5. It writes the database tests in `tests/db/` along with each store.
- The checks of units 3 and 4 start by emptying the development database and signing in again (L1). The cookie from the earlier check is still valid, but mailbox setup runs only inside the callback, and only for an account that has not completed it (5.3).
- If the schema branch cannot run a unit's check yet, the server session waits. It does not start the next unit.
- If a check fails, the session that owns the affected paths fixes it (7.3), and the check is run again.
- A check is run with what the engine can do at that unit. Where it asks for something no endpoint does yet, the schema session writes a script for it, because only its branch has both the server logic and the database code. At unit 2 nothing calls Graph, so a script forces a token refresh and reports whether the stored refresh token is the one Microsoft returned. A script like this reads its variables as 8.1 says, prints no token and is never committed.
- The steps of the local live check (2.3) can serve as the steps of a unit's check: L1 and L2 for unit 2; L1, L3 and L4 for unit 3; L1 and L5 to L7 for unit 4; L12 for unit 5; L8 for unit 6; and L1, L4, L8 and L9 for unit 7. For unit 3, also compare one message returned by 4.6 with the shape in 6.3, field by field.
- No step of 2.3 shows a delta round recovering a missed change, which unit 4's check asks for. Stop the tunnel, so that no notification can reach the engine. Change the read state of a mirrored message in Outlook, set `catch_up_requested_at` to now in the account's `sync_states` row, and sign in again. The check passes when the mirror shows the changed read state and the folder's `last_delta_at` is later than before. Then start the tunnel again.

The unit checks are steps of the build. They do not replace the acceptance criteria: section 2 still decides when the project is complete, and the local live check (2.3) is still run once on the finished engine before gate 2.

## 8. Environment and prerequisites

### 8.1 Environment variables

The engine refuses to start if a required variable is missing or malformed.

| Variable | Required | Holds |
|---|---|---|
| `MICROSOFT_CLIENT_ID` | Yes | The app registration's application (client) id. |
| `MICROSOFT_CLIENT_SECRET` | Yes | The app registration's client secret. |
| `PUBLIC_BASE_URL` | Yes | The origin through which browsers reach the API, with no trailing slash. The OAuth redirect URI is built from it. |
| `WEBHOOK_BASE_URL` | No | The origin through which Microsoft reaches the API. Defaults to `PUBLIC_BASE_URL`. Set it to the tunnel's URL in local development. |
| `UI_ORIGIN` | Yes | The UI's origin, the only one allowed for credentialed CORS. |
| `AUTH_SUCCESS_REDIRECT_URL` | Yes | Where the callback sends the browser after a successful sign-in. |
| `AUTH_ERROR_REDIRECT_URL` | Yes | Where the callback sends the browser after a failed one. `error=<CODE>` is added. |
| `SESSION_SECRET` | Yes | At least 32 random bytes. Signs both cookies. |
| `TOKEN_ENCRYPTION_KEY` | Yes | Exactly 32 random bytes, base64. Encrypts the tokens. |
| `DATABASE_URL` | Yes | Supabase's transaction-mode pooler connection string. The driver must have prepared statements turned off. |
| `TEST_DATABASE_URL` | Tests only | The connection string of the Supabase instance kept for tests, for `npm run test:db` (8.3). The engine never reads it. |
| `ALLOWED_EMAILS` | No | Comma-separated email addresses. When set, only these accounts may sign in. **(A1)** |

Where the values come from:

- On Vercel and under `vercel dev`, from the Vercel project's variables (8.2).
- Commands that run outside `vercel dev`, such as a check script (7.7), applying migrations and `npm run test:db`, read a git-ignored `.env.local` in the working tree. The owner creates it, or asks a session to run `vercel env pull .env.local`. It also holds `TEST_DATABASE_URL`. A session never prints its contents.
- Until the UI exists, the development values of `UI_ORIGIN`, `AUTH_SUCCESS_REDIRECT_URL` and `AUTH_ERROR_REDIRECT_URL` are placeholder addresses. The checks look at where the browser is sent, not at what that address shows.

### 8.2 What must exist, and by when

Each item says when it is first needed. The units are those of `build_sequence.md` (7.7), and the gates are those of 7.3.

- **A Microsoft Entra app registration** whose supported account types include personal Microsoft accounts, with a Web platform, a client secret, and a redirect URI of the form `<origin>/api/v1/auth/microsoft/callback`. Microsoft requires an exact match. Use one registration for local development (`http://localhost:<port>`) and another for production. Graph allows only one subscription with the same change types and resource, so two environments that share a registration and a mailbox would take the subscription from each other. The development registration is needed before the check of unit 2, and the production one before gate 3.
- **A database for each environment** (8.3). The development database is needed before the check of unit 2. It carries the schema branch's draft migrations, which are applied before that check and again whenever they change. It holds nothing that must be kept, so it can be emptied and rebuilt. The test database is needed as soon as the schema session writes its first store, which is before the check of unit 2. The production database, with the merged migrations, is needed before gate 3.
- **A Vercel project** with the variables above. Browsers and Microsoft must be able to reach `PUBLIC_BASE_URL` without signing in to Vercel. The project is needed from the schema session's first task, the build check below, and the folder that `vercel build` and `vercel dev` run in is linked to it. Its Development variables hold the development values and are needed before the check of unit 2: `vercel dev` downloads them by itself. Its Production variables are needed before gate 3.
- **The daily schedule**, in `vercel.json`, needed before the check of unit 5. **(A24)**

  ```json
  {
    "$schema": "https://openapi.vercel.sh/vercel.json",
    "functions": {
      "api/maintenance.ts": {
        "experimentalTriggers": [{ "type": "schedule/v1beta" }]
      }
    },
    "schedules": {
      "maintenance": {
        "schedule": "0 3 * * *",
        "function": "api/maintenance"
      }
    }
  }
  ```

  `api/maintenance.ts` wraps the daily run (5.13) in `handleSchedule` from `@vercel/schedules`. The trigger makes the function private: it has no URL and only Vercel's scheduler can call it, so there is no secret to keep. The schedule name stays `maintenance`; renaming it resets its history.

  This contract has not confirmed that a Vercel deployment whose entry is an Express app also builds a second function from `api/`. Checking it is the schema session's first task, because one of the fallbacks adds work for the server session. The check: build a stub of both entry points with `vercel build` and look for both functions in `.vercel/output/functions`. Then start the stub under `vercel dev`, and make sure that the Express stub answers a request and that `vercel schedules invoke maintenance --local` reaches the scheduled stub, because every unit check runs this way. The stub is a throwaway and is not committed. `vercel build` works from the `.vercel/` folder, which `vercel pull` fills from the linked project, variables included. A session runs `vercel pull` only when the owner asks, and `.vercel/` stays out of git. If the scheduled function is missing, or the stub does not run under `vercel dev`, the session stops and tells the owner, who picks a fallback and amends this section:

  1. Serve the Express app from a function in `api/` as well, with a rewrite that sends every path to it. The schedule stays private, and only the schema session's files change.
  2. Add a route to the Express app that the schedule calls by path, guarded by a `CRON_SECRET` bearer token. The server session adds the route.

- **A public HTTPS tunnel** to the local server, running for every check from unit 4 on and for the local live check. Microsoft only delivers notifications to a public HTTPS URL. Use a tunnel whose address stays the same. If the address changes, update `WEBHOOK_BASE_URL`, empty the development database and sign in again, because the stored subscription still points at the old address and the engine keeps it until it expires (5.4).
- **A test mailbox**, needed before the check of unit 2. From unit 3 on it needs at least one folder nested two levels deep, with mail in it.

### 8.3 One database per environment

Environments never share a database. **(A25)**

| Environment | Database | Used by |
|---|---|---|
| Production | A Supabase project | The Vercel deployment |
| Development | A second Supabase project, or the Supabase CLI's local stack | Local runs, the unit checks (7.7) and the local live check (2.3) |
| Test | A Supabase instance of its own, which the tests may empty: another hosted project, or the Supabase CLI's local stack when development does not use it | `npm run test:db` |

- Production and development also have their own app registration (8.2), `SESSION_SECRET` and `TOKEN_ENCRYPTION_KEY`.
- The engine needs this to work. A refresh token works only with the app registration that obtained it, and a stored token decrypts only with the key that encrypted it. On a shared database, production's daily run would fail to refresh the development account's tokens and mark that account `reauth_required`.
- `npm run test:db` connects with `TEST_DATABASE_URL` and nothing else. It never connects with `DATABASE_URL`, and it refuses to run when `TEST_DATABASE_URL` is missing or equal to `DATABASE_URL`.
- The test database is a Supabase instance and not a plain PostgreSQL server, because unit 8 of `build_sequence.md` asks for a live Supabase instance (D11). "Live" is read as real and running, so the database tests meet the same kind of database as production.

### 8.4 Who does what

Some steps need a person, or the owner's accounts. **(A26)**

| Step | Who |
|---|---|
| Create the repository, with the first commit described in 7.1 | The owner, or a session the owner asks |
| Create the app registrations, the databases and the Vercel project, and enter their secrets | The owner. A session may prepare the commands and list the values that are needed. It never types, prints or commits a secret. |
| Apply the schema branch's draft migrations to the development and test databases, and empty the development database when a check needs it (7.7, 8.2) | The owner, or the schema session when the owner asks |
| Link a working tree to the Vercel project with `vercel link`, and run `vercel pull` or `vercel env pull` where a step needs it (8.1, 8.2) | The owner, or a session when the owner asks |
| Start the engine with `vercel dev` for a check, and run the tunnel (7.7) | The owner. The schema session may start `vercel dev` when the owner asks. |
| Run and confirm the check of each unit (7.7) | The owner. A session may run the parts that need no Microsoft sign-in when the owner asks, and the owner still confirms the check. |
| Approve each gate in 7.3: the merge of the server branch, the review and merge of the schema branch, the migration of the production database, and the production deployment | The owner. A session merges into `main`, migrates the production database or deploys to production only after that approval. |
| Sign in to Microsoft, and act inside Outlook during the live check (2.3) | The owner. A session never enters a Microsoft password. |
| The other steps of the live check, and the deployed check (2.4) | The owner, or a session the owner asks, with 2.3 and 2.4 as the script |

A build plan made from this contract therefore stops and waits for the owner at each unit's check and at each gate. The live check is something the owner does, not something a session can finish alone.

## 9. Out of scope

None of these is built, and none is needed for the acceptance criteria.

- Sent Items, Drafts, Deleted Items, Junk Email and the other excluded folders in 5.1. Mail sent from VibeMail is therefore not visible in VibeMail.
- Choosing folder by folder what is synced.
- Unread and total counts for folders.
- Creating, renaming, moving or deleting folders from VibeMail, and moving messages between folders from VibeMail.
- A way for the UI to refresh the folder tree on demand. A folder renamed, moved or deleted in Outlook can take up to a day to show (5.5).
- Mail older than each folder's first 50 messages. There is no backfill.
- Search, filters and conversation views.
- Attachments, whether reading or sending.
- Replies and forwards that thread correctly in Outlook.
- Drafts.
- Deleting, flagging or categorising messages from VibeMail.
- Sign-out and disconnecting an account. A connected mailbox keeps syncing until its Microsoft grant ends.
- Work or school accounts.
- Rate limiting of the engine's own API.
- Idempotency keys for send. A client that retries after `504 PROVIDER_TIMEOUT` may send the message twice.
- A message whose body is larger than Vercel's 4.5 MB response cap. It is stored but cannot be returned by 4.6.
- More accounts than one daily run can cover within Vercel's time limit for a function.
- Rotating `TOKEN_ENCRYPTION_KEY`. The `v1` prefix leaves room for it.
- The UI.

## 10. Assumptions and decisions

### 10.1 Decided by the owner

| | Decision |
|---|---|
| D1 | The engine is the backend for the owner's own web UI. The callback hands a browser session to that UI. |
| D2 | The stack is Node.js, Express, TypeScript and PostgreSQL, with Supabase as the database and Vercel as the host. |
| D3 | The nine acceptance criteria in 2.1, and "tests green plus a live check locally". |
| D4 | The sequencing rule in section 7. "Schema" means the database schema, and the sessions run in parallel. The owner marked this as provisional. |
| D5 | The list reads from the synced store, and a separate endpoint returns one message with its body. This replaced two earlier answers (fetch the list live from Graph; put full bodies in the list) once the criteria required a synced store and Vercel's 4.5 MB response cap applied. |
| D6 | `pageSize` defaults to 20 and is at most 50. |
| D7 | The synced folders are the Inbox, Archive, and every folder the owner created, with subfolders at any depth. Sent Items, Drafts, Deleted Items and Junk Email are not synced. Each synced folder starts with its own 50 most recent messages and its own delta baseline, and one mailbox-wide subscription covers them all. |
| D8 | The first sign-in waits for the Inbox and the subscription only. The other folders are synced in the background, and the folder list tells the UI which ones are still loading. |
| D9 | The engine is built in the eight units of `build_sequence.md`, in that order, and the owner confirms each unit's check before the next unit starts. (7.7) |
| D10 | The checks of units 2 to 6 are made against real services while the build is under way: the owner's Microsoft account and the development database. They run from the draft schema branch, rebased onto the server branch. The schema is still reviewed and merged only after server logic has shipped. (7.3, 7.7) |
| D11 | The database tests run against a Supabase instance kept for tests. This is how unit 8's "live Supabase instance" is read. (8.3) |
| D12 | A notification is handled by fetching the notified message by id, and delta is used for catch-up (5.8, 5.10). The owner kept this default (A10) on 2026-12-15, and the check of unit 4 was reworded to say so. |

### 10.2 Defaults chosen while drafting

| | Default | Alternative considered | Why this one | Where |
|---|---|---|---|---|
| A1 | Any personal Microsoft account may sign in. `ALLOWED_EMAILS` can restrict it. | Hard-wire one account. | AC-1 says "users". The allowlist keeps a public deployment closed while there is one user. | 4.1, 8.1 |
| A2 | Stateless signed session cookie; the UI reaches the API same-site. | A bearer token handed to the UI's JavaScript; a sessions table. | A cookie the page's scripts cannot read is safer than a token they hold, and a stateless one needs no table. | 3.2 |
| A3 | Tokens are encrypted in the engine with AES-256-GCM before they are stored. | Supabase Vault. | The key never enters the database, and the server session can test encryption before any schema exists. Vault would move decryption into SQL. | 3.3 |
| A4 | The engine calls the token endpoint directly. | MSAL Node. | MSAL keeps tokens in its own cache, which makes "the rotated refresh token is persisted on every refresh" hard to prove. | 3.3 |
| A5 | ID token claims are checked; the signature is not. | Verify the signature against Microsoft's published keys. | The token arrives directly from the token endpoint over TLS, which OpenID Connect permits as validation. It removes a network dependency from sign-in. | 4.1 |
| A6 | `Mail.Read` is requested alongside `Mail.ReadWrite`. | Request `Mail.ReadWrite` only. | Microsoft's subscription documentation names `Mail.Read`. Asking for it keeps the engine on the documented path. | 3.3 |
| A7 | The background work after sign-in is a catch-up. A claim in the store keeps two from running at once, and an interrupted one is finished by the next notification, sign-in or daily run. | A job queue; one long request that loads everything. | It reuses the routine that gap recovery needs anyway and adds two columns, with no new infrastructure. | 5.3, 5.10 |
| A8 | Webhooks answer `202` first and process afterwards. | Process before answering. | Microsoft allows 3 seconds, and slow endpoints lose notifications. A failed fetch is recovered by a catch-up. | 4.8, 5.8 |
| A9 | Each folder's mirror starts at its `syncedFrom`. Deleted messages leave it. A mirrored message that moves to another synced folder stays, even if it is older than that folder's window. | Keep everything ever seen; drop any moved message that falls outside the destination's window. | The list keeps one clear meaning, and filing a message you can see never makes it disappear. | 5.2 |
| A10 | Every notification and every delta entry ends in the same step: fetch the message by id, then store or remove it. Delta asks for ids only. | Take full messages from delta responses; treat `deleted` notifications without a fetch. | One write path that is right for moves between folders, whatever change type Graph reports. | 5.6, 5.7, 5.10 |
| A11 | One subscription per mailbox on `me/messages`. It lasts 6 days, is renewed daily, and is never reauthorised with `/reauthorize`. | One subscription per folder; renew only near expiry. | New folders are covered without any work, there is one thing to renew, and it survives five missed runs. The cost is that changes in folders that are not synced also arrive and are fetched once before being discarded. | 5.4, 5.9, 5.13 |
| A12 | Send covers new messages only, answers `202`, and is never retried by the engine. | Replies, attachments, draft-then-send to obtain an id. | It is what AC-4 asks for. Graph's `sendMail` returns no id, and a retry could send twice. | 4.3 |
| A13 | Mark-as-read accepts `isRead` `true` or `false` and returns the message without its body. | Accept `true` only; return the full message. | It is the natural shape of the update. Leaving the body out keeps the response small and well under Vercel's cap. | 4.4 |
| A14 | While an account is `reauth_required`, every authenticated endpoint answers `401 REAUTH_REQUIRED`. | Keep serving the stored list with a warning flag. | One rule, and the user learns at once that new mail has stopped arriving. | 3.2 |
| A15 | Supabase is used as plain PostgreSQL, with Row Level Security on and no policies. | `supabase-js` over the Data API. | Replacing a folder's messages needs a transaction, and the engine needs nothing else Supabase offers. | 6.7 |
| A16 | The ownership split, the seam and the gates in section 7. The local live check runs on the schema branch before that branch is merged. | One session after the other; the live check after everything is merged. | The owner said the sessions run in parallel. The seam is what lets server tests pass with no schema. A live check before the merge means that what it finds is fixed before the merge. | 7 |
| A17 | "Clean and sequential" means linear history, the server branch before the schema branch, later fixes last, Conventional Commits. | Squash each branch into one commit. | It keeps each step reviewable and makes the sequencing rule visible in the log. | 7.4 |
| A18 | The local live check runs under `vercel dev` with a tunnel; the deployed check proves reachability and the schedule only. | Run the whole live check against the deployment. | The owner asked for a local live check, and for the deployment to be reachable. | 2.3, 2.4 |
| A19 | Statuses `413`, `429`, `502` and `504` are used for provider failures. | Fold them into `400` and `500`. | The UI needs to tell "wait and retry" from "broken". | 3.5 |
| A20 | Limits: 10-second timeouts, 3 attempts for background requests, subject 255 characters, 500 recipients, 1 MB send body. | Other values. | 500 recipients is Exchange Online's per-message limit. The rest are conservative starting points. | 3.4, 4.3 |
| A21 | The folder tree is refreshed during setup, in every catch-up, when a notification names an unknown folder, and once a day. | A refresh endpoint for the UI; refreshing every few minutes. | Graph cannot push folder changes. These triggers catch new folders as soon as mail lands in them, and the daily run already exists. A rename can take up to a day to show. | 5.5 |
| A22 | Folders reach the UI as one flat list of the synced folders, with `syncedAt` and without counts. The message list takes an optional `folderId`. | A nested tree; counts from Graph; one list endpoint per folder. | A flat list with parent ids is the simplest thing a tree can be built from. Graph's counts would go stale, because folders have no notifications. | 4.2, 4.7 |
| A23 | "The owner's own folders" means: every folder under the root that is not hidden and is not one of 14 named system folders or inside one. | List the user's folders by hand; a pick list. | It needs no configuration and follows the folder tree as it changes. | 5.1 |
| A24 | The daily run is a private scheduled function, not a route. | A route that the schedule calls by path with a `CRON_SECRET` bearer token. | It is the form Vercel recommends for new schedules: no public URL and no secret. The path form is one of two fallbacks (8.2). | 5.13, 8.2 |
| A25 | Production, development and test each have their own database. The database tests use `TEST_DATABASE_URL`. | One Supabase project for everything. | A refresh token works only with the app registration that obtained it, so on a shared database production's daily run would break the development account. The tests need a database they may empty. | 8.3 |
| A26 | The owner creates the accounts, approves every gate, and does the sign-in and Outlook steps of the live check. | Sessions merge, migrate and deploy on their own once the checks pass. | Those steps are hard to undo, are visible outside the repository, or need the owner's password. | 8.4 |
| A27 | The provider interface covers the fourteen operations the engine asks of Microsoft, in the engine's own shapes. Webhook payloads are read outside it, and only the Graph implementation is built. | An interface that also reads webhook deliveries; an interface with no fixed list of operations. | Unit 1's check asks for "all required methods", which needs a list to count against. The webhook payloads are already specified as Graph's own. | 7.6 |
| A28 | How two sessions carry out the build sequence. Mark-as-read and the read endpoints belong to unit 3, and the callback grows across units 2 to 4. The schema session writes its files ahead of the order, so units 7 and 8 confirm work that largely exists. Unit 7's four endpoints are the four core endpoints behind the one Express entry point. Every check runs under `vercel dev`, the checks of units 3 and 4 start from an emptied development database, and helper scripts are never committed. | Leave the division to the sessions; start the engine with Node until unit 7; hold the schema session's work back until unit 7. | The build sequence names layers, not endpoints or sessions, and both sessions need the same answer. The checks of units 2 to 6 cannot run without the schema session's files. One way of running the engine locally keeps the unit checks and the live check alike. | 7.7 |

### 10.3 Facts this contract relies on

Checked against Microsoft Learn, Supabase and Vercel documentation on 2026-12-14.

- Graph `message` has 31 properties. Its `id` stays the same across folder moves only with `Prefer: IdType="ImmutableId"`, which also works on subscription creation and delta. Folder ids are constant without it.
- `POST /me/sendMail` answers `202` with an empty body. `PATCH /me/messages/{id}` answers `200` with the message.
- Message delta works on one folder at a time. It supports `$select` and `$filter=receivedDateTime ge`, reports read-state changes and removals even for messages outside the filter, can replay changes, and can lose its token (`syncStateNotFound`, `410 Gone`). A filtered delta returns at most 5,000 messages; a baseline here returns about 50.
- Graph `mailFolder` has seven properties in v1.0, and none of them names a well-known folder. A well-known name can be used in place of a folder id. `GET /me/mailFolders` returns only the root's children. Microsoft's guidance for syncing a mailbox is the folder delta at the root, then the message delta for each folder. The folder delta supports `$select` and personal accounts. It can answer `403 ErrorQuotaExceeded` when the mailbox is full, which sign-in reports as `SYNC_SETUP_FAILED`.
- Among Outlook resources only messages, events and contacts have change notifications. Folders do not.
- A subscription on `me/messages` covers all messages in the mailbox and works for personal accounts with `Mail.Read`. It lasts at most 10,080 minutes and is renewed with `PATCH`. A second subscription with the same change types and resource answers `409`. With a delegated token, `GET /subscriptions` lists only this app's subscriptions for the signed-in user.
- The validation handshake must be answered within 10 seconds and a notification within 3 seconds. Non-`2xx` deliveries are retried for up to 4 hours.
- Lifecycle events are `reauthorizationRequired`, `subscriptionRemoved` and `missed`.
- A refresh returns a new refresh token, and the previous one is not revoked by use.
- Graph throttles per app and mailbox with `429` and `Retry-After`, and allows four concurrent requests.
- Supabase's transaction-mode pooler does not support prepared statements. Its secret key's role bypasses Row Level Security; its public roles do not.
- Vercel runs an Express app that is the default export of its entry file, and keeps `waitUntil` work alive after the response, up to the function's time limit (300 seconds by default). A schedule can target a private function declared with the `schedule/v1beta` trigger. Scheduled runs are not retried and can be delivered more than once.
- Checked on 2026-12-15: `vercel dev` downloads the linked project's Development variables by itself, and its `--local` option runs it in a folder that is not linked to a project. `vercel pull` stores project settings and variables under `.vercel/` for `vercel build`.

Not confirmed:

- Vercel's 4.5 MB response cap is taken from Vercel's own plugin notes, because the documentation search did not return that page.
- That the folder delta at the root returns nested subfolders in one list. Microsoft's guide says it synchronises all mail folders, and live check L3 proves it. If it does not, Graph's per-folder form (`/me/mailFolders/{id}/childFolders/delta`) is the alternative, and the owner amends 5.5. The owner can settle this before the build starts: sign in to Microsoft's Graph Explorer with the mailbox's account, run the request in step 1 of 5.5, and look for a folder that sits inside another folder.
- That an Express deployment on Vercel also builds `api/maintenance.ts` as a second function. Section 8.2 gives the check and the fallback.
- Which change type Graph reports when a message moves between folders. The engine does not depend on it (5.8).
- That Graph applies its duplicate-subscription rule per app registration. The documentation does not say so. Section 8.2 relies on it when it asks for a separate registration for local development.
