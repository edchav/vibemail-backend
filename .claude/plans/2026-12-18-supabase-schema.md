# Supabase Schema Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:executing-plans to implement this plan task-by-task, in this session. Steps use checkbox (`- [ ]`) syntax for tracking. Do not use superpowers:subagent-driven-development, and do not ask for a code review at the end: CONTRACT.md 7.3 says nobody reviews the `schema` branch before gate 1.

**Status:** Approved by the owner on 2026-12-18, and not carried out. The owner's words were "we are not implementing". No task below is started without the owner's word.

**Goal:** Give the VibeMail Engine its database: the five tables, their rights and the three SQL functions of CONTRACT.md section 6, as idempotent migrations in `supabase/migrations/`, and the types generated from them in `src/types/database.ts`.

**Architecture:** Four migration files, in the order the unit checks need them. Every statement is guarded, so each file can run any number of times. Row Level Security is on for every table with no policies, and `service_role` is the only role with rights. The SQL is already written and sits next to this plan. On 2026-12-18 it passed a full trial on the development database, inside a transaction that was rolled back.

**Tech Stack:** PostgreSQL 17.12 on Supabase, PL/pgSQL, Supabase CLI 3.7.0 (installed globally), Node 26, TypeScript 7.

**Spec:** [CONTRACT.md](../../CONTRACT.md), version 1.3. Section 6 is the data model. Also 5.1 (the well-known folder names), 5.12 (the write rule), 7.1 to 7.3 and 7.7 (the sessions, the gates, the build order) and 8.2 to 8.4 (the databases, who does what). [build_sequence.md](../../build_sequence.md) gives the order of the units.

## Global Constraints

- Section 6: "Five tables, `messages`, `folders`, `accounts`, `sync_states` and `webhook_deliveries`, and three SQL functions (6.8). No other table, column or function exists without a change to this contract."
- 7.1: the schema session owns "`supabase/`, with the migrations in `supabase/migrations/` (D26), and the file `src/types/database.ts` (D28). Nothing else. It never writes to `src/db/`." It writes no tests.
- 6.7: "Row Level Security is enabled on every table, with no policies." "The migrations grant `service_role` the rights it needs on the five tables, and take every right on them away from `anon` and `authenticated`."
- 6.7: "The columns that hold a Graph id (`id` and `parent_folder_id` in `messages` and `folders`) are declared `collate "C"`." "The engine sets the timestamps, `created_at` and `updated_at` included. The database has no triggers."
- 6.8: "All three are in the schema `public`, like the tables, with `security invoker` and an empty `search_path`." The right to execute them is taken from `public`, `anon` and `authenticated`, and granted to `service_role`.
- The owner's brief: every migration is idempotent.
- 8.2: only the development project is ever linked. Any other database is named with `--remote=<ref>`, and production needs the owner's approval.
- 7.1: "A session pushes a branch only when the owner asks."
- 7.3: the `schema` branch is not reviewed and not merged before gate 1.
- 8.4: a session never types, prints or commits a secret. The contents of `.env` and `.env.local` are never printed. If the CLI asks for the database password, stop and ask the owner.
- 7.4: commit messages follow Conventional Commits, and there are no fixup or work-in-progress commits. Each message ends with the line `Co-Authored-By: Claude Fable 5.2 <noreply@anthropic.com>`.
- The owner, 2026-12-18: the development database may be used to prove the drafts. Before anything that empties it once it holds a signed-in account, ask the owner.
- 7.3: if section 6 cannot be built as written, stop and tell the owner.
- All commands below are for Git Bash, run from the root of the working tree.

## Review Focus

1. **Two calls at the same moment.** A folder round takes a folder out of the sync while a message is being written into it. Expected: the round waits, and removes the new message too (6.8). Pinned by Task 4, in both directions.
2. **An edited draft meets a database that has the old table.** `create table if not exists` skips the table without a word. Expected: the difference is seen. Pinned by the structure check, which ends every apply (Task 2 step 4, Task 3 step 5, and "Changing a draft" at the end).
3. **Ids that differ only in upper and lower case, and the order of ids.** Expected: separate rows, ordered as JavaScript orders them (6.7). Pinned in `verify_behaviour.sql` with the ids `A1`, `B1` and `a1`.
4. **A message that holds the character U+0000.** A person would expect it to be stored. Postgres cannot store that character, so the whole call fails, and none of its messages is stored. The cure is in the engine, which is the server session's (see the notes at the end). Pinned in `verify_behaviour.sql` as far as the database goes: the call fails and stores nothing.
5. **A second database that was set up differently.** The test or the production project may lack `rls_auto_enable()`, or hand out other default rights. Expected: the same schema and the same rights. The migrations state every right themselves and rely on no default. Pinned by running the structure and the behaviour check on every database after its first apply.

---

## What the brief asked for, and where it is in the contract

| The brief | In this project |
|---|---|
| A users table with OAuth state | `accounts` (6.5): who the user is (`microsoft_user_id`), `status`, the encrypted MSAL token cache, `granted_scopes`. The values of one sign-in (`state`, `code_verifier`, `nonce`) are not in the database. They travel in the `vm_oauth` cookie (4.5). |
| Watch metadata | `sync_states` (6.6): the Graph subscription (`subscription_id`, `subscription_expires_at`, `client_state_hash`), the delta link of the folder tree, and the bookkeeping of the catch-up. Each folder's own delta link is in `folders`. |
| A messages table that matches CONTRACT.md §3 exactly | `messages` (6.1), all 26 columns. In this contract the data model is section 6. Section 3 holds the conventions. |
| Support structures | `folders` (6.4), `webhook_deliveries` (6.6), the three SQL functions (6.8), the two list indexes (6.1) and the rights (6.7). |
| RLS: users can only access their own data | Row Level Security on all five tables, no policies, and no rights at all for `anon` and `authenticated`. The engine's own filters on `account_id` keep the accounts apart (6.7). |
| Idempotent migrations | Every statement is guarded. Proven by running all four files twice and comparing a fingerprint of the catalog (Task 3). |

## Decisions

**Settled by the owner, 2026-12-18**

1. Row Level Security follows the contract: on for every table, no policies. The engine does not use Supabase Auth, so a policy on `auth.uid()` would never match anyone.
2. `CHECK` constraints only where the engine alone decides the value: `accounts.status` (`active`, `reauth_required`) and `folders.well_known_name` (the 17 names in 5.1, or null).
3. `vibemail-database` is the development database, and the schema session may apply the drafts there.

**The schema session's calls, where section 6 is silent.** Approving this plan confirms them.

- **a.** `store_folder_tree` stamps `folders.updated_at` and `sync_states.updated_at` with the database's current time. The tree it is given carries no time, and the column cannot be null. 6.8 asks the same of `replace_folder_messages`.
- **b.** `store_folder_tree` for an account that has no row in `sync_states` is an error (`P0002`), not `false`. To the engine `false` means that another round was faster and that it should start again (5.5). Here it would start again without end.
- **c.** Input that 6.8 rules out is an error (`22023`) and stores nothing: a list that is null or not a JSON array, and a message without `id`, `parent_folder_id` or `fetched_at`. A message with camelCase keys is caught this way.
- **d.** If one call names the same message twice, the copy fetched last counts. Of two fetched at the same moment, the later one in the list counts.
- **e.** `replace_folder_messages` is built as 6.8 words it. It deletes the folder's other messages without comparing `fetched_at`, and it sets `synced_from` whether or not the folder is synced. Both are harmless. The baseline that follows lists every message in the folder's window and fetches one that was deleted too early (5.10, and 5.6 step 2). The next folder round clears `synced_from` in a folder that is not synced, and folder setup sets it afresh (5.6).
- **f.** One index beyond those in 6.1: `webhook_deliveries (account_id, received_at)`. It serves the look for deliveries older than 5 minutes (5.10) and the cascade from `accounts`.
- **g.** Layout: four files in unit order, named constraints, a hand-written `supabase/.gitignore`, and no `supabase init`. The CLI needs no config file for a hosted project. `supabase init` adds one if the local stack is ever wanted. It writes no `.gitignore` in this CLI version. Its README asks that `.temp/` and files of secrets stay out of git, and the hand-written file does that.
- **h.** The check scripts next to this plan are not tests of the project, because the schema session writes no tests (7.1). Nothing in `tests/` and no npm script runs them, and the server session's `tests/integration/` remain the lasting proof. They are in git only as part of this plan, which was committed on 2026-12-18 because the owner asked for it.
- **i.** `rls_auto_enable()` is left alone (see below).

**Where this differs from the course's repository** (D29)

- The course keeps its migrations in `migrations/`, as `001_initial_schema.sql` and `002_add_status_and_draft_id.sql`. The Supabase CLI does not read that folder. Here the files are `supabase/migrations/<timestamp>_<name>.sql`, because the CLI applies them from there and orders them by the number in front (D26).
- The course has one `users` table with token columns and `watch_*` columns. Here that is `accounts` and `sync_states`: MSAL's cache is stored whole (3.3), and the subscription and the sync bookkeeping have a row of their own (6.6).
- The course has the policies `users_self` and `messages_own` on `auth.uid()`. Here there are none (6.7, A15).
- The course has an `updated_at` trigger. Here the database has no triggers (6.7).

## Found on the way

1. **The trial.** All four files ran twice, with every check below, in one transaction on `vibemail-database` that ended in a deliberate error. The result: no difference from section 6; the second run changed nothing; every behaviour check passed; `plpgsql_check` found nothing in the three functions; and `public` was as empty afterwards as before. The trial could not show two things. One is two sessions at once, which is Task 4. The other is a call that arrives through the Data API, which is how the engine calls. The checks here reach the database through the CLI, as `service_role` but not through the Data API. The server session's tests in `tests/integration/` make those calls first.
2. **`public.rls_auto_enable()` already exists** in `vibemail-database`. Supabase put it there when the project was created. An event trigger runs it after every `create table` in `public`, and it switches Row Level Security on. A direct call fails with an error. Supabase's advisor still lists two warnings for it, because `anon` and `authenticated` hold the right to execute it. The migrations neither create it, nor change it, nor need it. Section 6 does not list it, so the owner should know. Recommendation: leave it.
3. **There is no test database yet** (8.3), as far as the working tree shows: `.env` has no `TEST_SUPABASE_…` variables. The server session needs one for `npm run test:db`. Docker is not installed on this machine, so the local stack is not an option here. Once the owner has created the project, the drafts go there with `supabase db push --remote=<ref> --yes`, followed by the two checks.
4. **The CLI prints "· production"** after the project's name. That is its word for a project's main branch. It says nothing about which environment the project is.
5. **The CLI has a database role of its own**, `cli_login_postgres`. Supabase creates it when the CLI first connects to the database, which is how the CLI signs in without the database password. It exists in `vibemail-database` now. It is not part of the schema, and no migration touches it.

## File Structure

| Path | What it holds |
|---|---|
| `supabase/.gitignore` | Keeps the CLI's local state (`.temp/`) and files of secrets out of git. |
| `supabase/migrations/20261218200000_accounts.sql` | `accounts`, for the check of unit 2. |
| `supabase/migrations/20261218200100_folders_sync_states_messages.sql` | `folders`, `sync_states`, `messages` and the two list indexes, for unit 3. |
| `supabase/migrations/20261218200200_sync_functions.sql` | `upsert_messages`, `replace_folder_messages`, `store_folder_tree`, for unit 3. |
| `supabase/migrations/20261218200300_webhook_deliveries.sql` | `webhook_deliveries` and its index, for unit 4. |
| `src/types/database.ts` | Generated by `npm run db:types`. Never edited by hand. |

Each table file follows one pattern: `create table if not exists` with its named constraints inside, `create index if not exists`, `enable row level security`, `revoke all … from anon, authenticated, service_role`, then `grant select, insert, update, delete … to service_role`.

Next to this plan in `.claude/plans/2026-12-18-supabase-schema/`, and committed with it:

| Path | What it is |
|---|---|
| [migrations/](2026-12-18-supabase-schema/migrations/) | The four drafts that passed the trial. Task 1 copies them unchanged. From then on the files in `supabase/migrations/` are the ones that count, and these stay as the record of what passed. |
| [checks/verify_structure.sql](2026-12-18-supabase-schema/checks/verify_structure.sql) | Read-only. One row for every difference between section 6 and the database. No rows means they agree. |
| [checks/verify_behaviour.sql](2026-12-18-supabase-schema/checks/verify_behaviour.sql) | Works as `service_role` on two throwaway accounts: the write rule, the three functions, the constraints, the cascade, and that `anon` and `authenticated` can do nothing. It removes its accounts, and a failure leaves nothing behind. |
| [checks/fingerprint.sql](2026-12-18-supabase-schema/checks/fingerprint.sql) | Read-only. One hash over the columns, constraints, indexes, rights, policies, triggers and functions in `public`. |
| `checks/race_*.sql` | The two-session check of Task 4. |
| [checks/teardown.sql](2026-12-18-supabase-schema/checks/teardown.sql) | Drops the five tables and three functions. Used only for "Changing a draft", and only when the owner asks. |
| `checks/show.js` | Prints the rows or the error of a `supabase db query` call. |

---

### Task 1: Put the migrations in place

**Files:**
- Create: `supabase/.gitignore`
- Create: the four files in `supabase/migrations/` named above

**Interfaces:**
- Consumes: the drafts in `.claude/plans/2026-12-18-supabase-schema/migrations/`.
- Produces: four files in `supabase/migrations/`. Task 2 applies them in the order of their names.

- [ ] **Step 1: Check the starting point**

```bash
git status --short --branch
git log --oneline schema..main
supabase migration list --remote </dev/null 2>&1 | tail -1
```

Expected: the branch is `schema`, and the only entry is `?? supabase/`. The second command prints nothing. The last line contains `"migrations":[]`. If the second command lists commits, `main` has moved on: carry on, and tell the owner at the end.

- [ ] **Step 2: Run the structure check and see it fail**

```bash
P=.claude/plans/2026-12-18-supabase-schema
supabase db query --remote --read-only -f $P/checks/verify_structure.sql </dev/null 2>&1 | node $P/checks/show.js | wc -l
```

Expected: `92`. The database lacks 60 columns, 14 constraints, 10 indexes, 5 tables and 3 functions.

- [ ] **Step 3: Create `supabase/.gitignore`**

```gitignore
# Local state of the Supabase CLI, such as which project this working tree is linked to.
.temp/

# Files of secrets (CONTRACT.md 7.4).
.env
.env.*
!.env.example
```

- [ ] **Step 4: Copy the drafts, unchanged**

```bash
P=.claude/plans/2026-12-18-supabase-schema
mkdir -p supabase/migrations
cp $P/migrations/*.sql supabase/migrations/
diff -r $P/migrations supabase/migrations && echo identical
git status --short --untracked-files=all supabase/
```

Expected: `identical`, then five untracked files: the `.gitignore` and the four migrations. Nothing under `supabase/.temp/` is listed.

### Task 2: Apply the migrations to the development database

**Files:** none. This task changes the database `vibemail-database`.

**Interfaces:**
- Consumes: the four files from Task 1.
- Produces, in `public`: the tables `accounts`, `folders`, `sync_states`, `messages` and `webhook_deliveries`, and the functions
  - `upsert_messages(p_account_id uuid, p_messages jsonb) returns void`
  - `replace_folder_messages(p_account_id uuid, p_folder_id text, p_synced_from timestamptz, p_messages jsonb) returns void`
  - `store_folder_tree(p_account_id uuid, p_old_link text, p_new_link text, p_root_folder_id text, p_folders jsonb) returns boolean`

- [ ] **Step 1: See what would be pushed**

Run: `supabase db push --remote --dry-run </dev/null 2>&1 | tail -6`
Expected: the line `Would push these migrations:`, the four file names in the order of their names, and a last line that contains `"dryRun":true`. Nothing is applied.

- [ ] **Step 2: Push**

Run: `supabase db push --remote --yes </dev/null 2>&1 | tail -3`
Expected: no line that contains `"_tag":"Error"`. The CLI applies each file in one transaction and records its version only when every statement succeeded. This is the same as `npm run db:push -- --yes`.

- [ ] **Step 3: Compare the history**

Run: `supabase migration list --remote </dev/null 2>&1 | tail -1`
Expected: four entries, and in each one `local` and `remote` hold the same number: `20261218200000`, `20261218200100`, `20261218200200` and `20261218200300`.

- [ ] **Step 4: Run the structure check and see it pass**

```bash
P=.claude/plans/2026-12-18-supabase-schema
supabase db query --remote --read-only -f $P/checks/verify_structure.sql </dev/null 2>&1 | node $P/checks/show.js
```

Expected: `(no rows)`

- [ ] **Step 5: Run the behaviour check**

```bash
P=.claude/plans/2026-12-18-supabase-schema
supabase db query --remote --yes -f $P/checks/verify_behaviour.sql </dev/null 2>&1 | node $P/checks/show.js
```

Expected: `{"result":"behaviour: all checks passed"}`. A line that starts with `ERROR` names the check that failed. In that case nothing was stored.

### Task 3: Prove that the migrations are idempotent

**Files:** none.

**Interfaces:**
- Consumes: the applied schema from Task 2.
- Produces: nothing. This task must leave the database exactly as it found it.

- [ ] **Step 1: Take the fingerprint**

```bash
P=.claude/plans/2026-12-18-supabase-schema
supabase db query --remote --read-only -f $P/checks/fingerprint.sql </dev/null 2>&1 | node $P/checks/show.js
```

Expected: `{"catalog_md5":"…"}`. Keep the value.

- [ ] **Step 2: Run every file a second time, directly**

```bash
P=.claude/plans/2026-12-18-supabase-schema
for f in supabase/migrations/*.sql; do echo "$f"; supabase db query --remote --yes -f "$f" </dev/null 2>&1 | node $P/checks/show.js; done
```

Expected: `(no rows)` after each of the four names, and no line that starts with `ERROR`.

- [ ] **Step 3: Take the fingerprint again**

Run the command of step 1.
Expected: the same value as in step 1.

- [ ] **Step 4: Ask the CLI what is left to push**

Run: `supabase db push --remote --dry-run </dev/null 2>&1 | tail -1`
Expected: the line contains `"upToDate":true` and `"migrations":[]`.

- [ ] **Step 5: Run both checks again**

Run the commands of Task 2, steps 4 and 5.
Expected: `(no rows)`, then `{"result":"behaviour: all checks passed"}`.

### Task 4: Prove the locking with two sessions

**Files:** none. The task creates one throwaway account, `00000000-0000-4000-8000-0000000000a1`, and removes it.

Each `supabase db query` call is a session of its own, so two calls at once are two sessions. This way of running them was rehearsed on 2026-12-18 with a lock that stores nothing, and the second call waited 5 seconds.

**Interfaces:**
- Consumes: `upsert_messages` and `store_folder_tree` from Task 2.
- Produces: nothing.

- [ ] **Step 1: Set up**

```bash
P=.claude/plans/2026-12-18-supabase-schema
supabase db query --remote --yes -f $P/checks/race_setup.sql </dev/null 2>&1 | node $P/checks/show.js
```

Expected: `{"stored":true}`

- [ ] **Step 2: A message is being written, and a folder round arrives**

```bash
P=.claude/plans/2026-12-18-supabase-schema
(supabase db query --remote --yes -f $P/checks/race_1_writer_holds.sql </dev/null 2>&1 | node $P/checks/show.js > $P/checks/race.out) &
sleep 3
supabase db query --remote --yes -f $P/checks/race_1_round_waits.sql </dev/null 2>&1 | node $P/checks/show.js
wait; cat $P/checks/race.out
```

Expected: first `{"folder_synced":false,"messages_left":0,"stored":true,"waited_seconds":5}`, then `{"result":"writer: committed"}`. `waited_seconds` is about 5 and must be 2 or more: the round waited for the writer. `messages_left` is 0: it then removed the message the writer had stored.

- [ ] **Step 3: Make the Inbox synced again**

```bash
P=.claude/plans/2026-12-18-supabase-schema
supabase db query --remote --yes -f $P/checks/race_2_reset.sql </dev/null 2>&1 | node $P/checks/show.js
```

Expected: `{"stored":true}`

- [ ] **Step 4: A folder round is running, and a message arrives**

```bash
P=.claude/plans/2026-12-18-supabase-schema
(supabase db query --remote --yes -f $P/checks/race_2_round_holds.sql </dev/null 2>&1 | node $P/checks/show.js > $P/checks/race.out) &
sleep 3
supabase db query --remote --yes -f $P/checks/race_2_writer_waits.sql </dev/null 2>&1 | node $P/checks/show.js
wait; cat $P/checks/race.out
```

Expected: first `{"folder_synced":false,"messages_left":0,"waited_seconds":5}`, then `{"result":"round: committed"}`. The writer waited, 2 seconds or more, then found the folder no longer synced and stored nothing.

- [ ] **Step 5: Clean up**

```bash
P=.claude/plans/2026-12-18-supabase-schema
supabase db query --remote --yes -f $P/checks/race_cleanup.sql </dev/null 2>&1 | node $P/checks/show.js
rm -f $P/checks/race.out
```

Expected: `{"rows_left":0}`

If `waited_seconds` is 0 or 1 in step 2 or 4, the second session did not wait, and the check has failed. Run step 5, then find the cause before going on. The first session's call may simply have reached the database too late. In that case repeat from step 1 with `sleep 5`.

### Task 5: Lint and advisors

**Files:** none.

**Interfaces:**
- Consumes: the applied schema from Task 2.
- Produces: nothing.

- [ ] **Step 1: Lint the functions**

```bash
supabase db lint --remote --schema public --fail-on warning </dev/null 2>&1 | tail -3; echo "exit ${PIPESTATUS[0]}"
```

Expected: the line `No schema errors found`, and `exit 0`. The command works in a transaction that it always rolls back.

- [ ] **Step 2: Read the security advisor**

```bash
supabase db advisors --remote --type security --level info </dev/null 2>&1 | tail -1 \
  | node -e "for (const x of JSON.parse(require('node:fs').readFileSync(0, 'utf8')).results) console.log(x.level, x.name, x.metadata && x.metadata.name)"
```

Expected, in any order: `INFO rls_enabled_no_policy` once for each of the five tables, which is the design (6.7), and the two lines that are there today, `WARN anon_security_definer_function_executable rls_auto_enable` and `WARN authenticated_security_definer_function_executable rls_auto_enable`. Nothing else.

- [ ] **Step 3: Read the performance advisor**

```bash
supabase db advisors --remote --type performance --level info </dev/null 2>&1 | tail -1 \
  | node -e "const r = JSON.parse(require('node:fs').readFileSync(0, 'utf8')).results; for (const x of r) console.log(x.level, x.name, x.metadata && x.metadata.name); console.log(r.length + ' in all')"
```

Expected: `0 in all`, as today, or only lines that start with `INFO unused_index`, for indexes that no query has used yet. No `unindexed_foreign_keys`.

Anything beyond what is expected goes to the owner in the final report, with what it means.

### Task 6: Generate the types

**Files:**
- Create: `src/types/database.ts` (generated)

**Interfaces:**
- Consumes: the applied schema from Task 2.
- Produces: `src/types/database.ts`, which exports the type `Database`. `Database['public']['Tables']` has the five tables, and `Database['public']['Functions']` the three functions. The server session uses it after gate 2 (7.2).

- [ ] **Step 1: Install the project's tools**

Run: `npm ci`
Expected: it ends without an error. `node_modules/` is git-ignored. This working tree has none yet, and the type check needs it.

- [ ] **Step 2: Generate**

```bash
mkdir -p src/types
npm run db:types
```

Expected: no error, and `src/types/database.ts` exists. The script is `supabase gen types typescript --remote > src/types/database.ts`.

- [ ] **Step 3: Check the file**

```bash
head -c 3 src/types/database.ts | od -An -tx1
grep -c -P '^\s+(accounts|folders|messages|sync_states|webhook_deliveries): \{\r?$' src/types/database.ts
grep -c -P '^\s+(upsert_messages|replace_folder_messages|store_folder_tree): \{\r?$' src/types/database.ts
grep -c 'rls_auto_enable' src/types/database.ts
```

Expected: the first three bytes are neither `ef bb bf` nor `ff fe`, so the file is plain UTF-8. Then `5`, then `3`, then `0`.

- [ ] **Step 4: Type-check**

Run: `npx tsc --noEmit; echo "exit $?"`
Expected: `exit 0`

### Task 7: Commit

Only now, after every check has passed, so that no fixup commit is ever needed (7.4). Nothing is pushed.

**Files:** the six files of Tasks 1 and 6, and nothing else.

- [ ] **Step 1: Make six commits, each by its own path**

| Order | Path | Message |
|---|---|---|
| 1 | `supabase/.gitignore` | `chore: ignore the Supabase CLI's local state` |
| 2 | `supabase/migrations/20261218200000_accounts.sql` | `feat: add the accounts table` |
| 3 | `supabase/migrations/20261218200100_folders_sync_states_messages.sql` | `feat: add the folders, sync_states and messages tables` |
| 4 | `supabase/migrations/20261218200200_sync_functions.sql` | `feat: add the three SQL functions for folder and message writes` |
| 5 | `supabase/migrations/20261218200300_webhook_deliveries.sql` | `feat: add the webhook_deliveries table` |
| 6 | `src/types/database.ts` | `feat: add the generated database types` |

Each one in this form:

```bash
git add -- supabase/.gitignore
git commit -m "$(cat <<'EOF'
chore: ignore the Supabase CLI's local state

Co-Authored-By: Claude Fable 5.2 <noreply@anthropic.com>
EOF
)" -- supabase/.gitignore
```

Git warns that LF will be replaced by CRLF. That is this repository's `core.autocrlf` setting. The files are stored with LF, and the warning is no reason to stop.

- [ ] **Step 2: Look at the result**

```bash
git log --oneline main..schema
git status --short
```

Expected: the six commits above, newest first, and below them the commit that added this plan. The status shows nothing.

- [ ] **Step 3: Report to the owner**

Say what was applied and where, the output of each check, any advisor finding beyond the expected ones, whether `main` has moved on, and that nothing was pushed.

---

## After this plan

**Still open, and whose it is**

- The test database (8.3): the owner creates it. The drafts then go there with `supabase db push --remote=<ref> --yes`, and both checks run with the same `--remote=<ref>`.
- Pushing `schema`: when the owner asks.
- Gate 2 (7.3): the rebase onto `main`, the review, `npm run test:db` and the merge by fast-forward. All of it comes after gate 1 and needs the owner's approval.

**Changing a draft before gate 2** (7.3: "Fixed in the draft migration itself. The development and test databases are then rebuilt from it.")

- A change inside a function: edit the file, then run it directly with `supabase db query --remote --yes -f <file>`, and run both checks. `create or replace` puts the new body in place. It cannot rename a parameter or change the return type. That needs a rebuild.
- A change to a table: a rebuild, because `create table if not exists` leaves an existing table as it is. Ask the owner first if the database holds a signed-in account. Then run `checks/teardown.sql`, then `supabase migration repair --remote --yes --status reverted 20261218200000 20261218200100 20261218200200 20261218200300`, then `supabase db push --remote --yes`, then both checks. This is narrower than `supabase db reset --remote`. By the CLI's documentation that command drops every object a user created and empties Supabase's own sign-in tables. `rls_auto_enable()` would count as such an object.

**Emptying the development database for a check** (7.7, units 3 and 4): `delete from public.accounts` removes every account and, through the cascades, everything that belongs to it. The tables stay. Only when the owner asks (8.4).

**Notes for the server session.** All of this was seen on `vibemail-database`.

- Call each function with exactly its parameter names, and send every one of them, with `null` where there is no value. PostgREST finds a function by the names in the request. A name that is left out, which is what `undefined` becomes in JSON, makes it answer `PGRST202`.
- The functions raise two errors of their own: `22023` for input that 6.8 rules out, and `P0002` when `store_folder_tree` finds no row in `sync_states`. Postgres adds `23502` and `23514` for a missing required field or a value outside a check, and `40P01` if it has to end a deadlock. In every case the call has stored nothing.
- Postgres cannot store the character U+0000, in `text` or in `jsonb`. One message that holds it makes the whole `upsert_messages` call fail with `22P05`. Remove the character before the call.
- The role the Data API connects as, `authenticator`, has `statement_timeout=8s` and `lock_timeout=8s`. A call that waits or runs longer fails with `55P03` or `57014`, and has stored nothing.
- That role also loads `safeupdate`, which refuses an `update` or `delete` that has no filter. Every `update` and `delete` inside the three functions has one. The CLI's sessions cannot load `safeupdate`, so the checks in this plan ran without it.
- The database tells PostgREST about new tables and functions by itself, through the event trigger `pgrst_ddl_watch`. No reload is needed after a push.
- `.env` in this working tree names the key `SUPABASE_SECRET_KEY`. Section 8.1 names it `SUPABASE_SERVICE_ROLE_KEY`. Only the names were read.
