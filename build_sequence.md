# VibeMail Engine: Build sequence

Dictated by the project owner, 2026-12-15. The checks for units 3 and 4 were reworded the same day, with the owner's approval, so that they match the contract.

This is the atomic build sequence for the mail engine, which uses Microsoft Graph for a personal Outlook.com account. The engine is built one unit at a time, in the order below. Each unit has one check, and the owner confirms it before the next unit starts.

[CONTRACT.md](CONTRACT.md) defines what the engine must do. This file gives the order in which it is built and the check for each unit. Section 7.7 of the contract says which session builds each unit, how its check is run, and what the schema session writes ahead of this order so that the checks can run.

| # | Unit | Verify |
|---|---|---|
| 1 | Provider abstraction interface | TypeScript compiles clean and the interface defines all required methods. |
| 2 | Microsoft OAuth layer with token persistence | The OAuth flow completes, tokens are stored in Supabase, and refresh works with the rotated refresh token persisted and no token mismatch. |
| 3 | Sync and read layer | Initial sync fetches the newest 50 messages of the Inbox and then of every other synced folder (fewer where a folder holds fewer), stores a `deltaLink` for each folder, and message objects match the CONTRACT.md data model exactly. |
| 4 | Graph webhook receiver | The validation handshake succeeds, `clientState` is verified, a notification fetches the correct changed message by id, and a catch-up recovers a missed change via delta. |
| 5 | Subscription renewal | A subscription is renewed before it expires. |
| 6 | Send layer | A message is sent successfully via Graph `sendMail` on behalf of an authenticated user. |
| 7 | Vercel API | Function entry points for all four endpoints respond correctly in a local preview. |
| 8 | Integration test | The full test suite passes with no skipped tests against a live Supabase instance. |
