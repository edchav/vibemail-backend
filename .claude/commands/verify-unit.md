---
description: Verify the current build unit with the type check, the tests and the list of changed files. Reports only and changes nothing.
argument-hint: "[unit number]"
disallowed-tools: Edit, Write, NotebookEdit
---

Run the three checks below for one build unit and report the results. This command only reports. It must not fix anything.

The unit to verify: $ARGUMENTS

If no number from 1 to 8 stands there, take the unit that this conversation is plainly working on. If the conversation does not make the unit plain, ask the owner which unit to verify, and run nothing until you have the answer.

Run every command from the root of the working tree, and note its exit code.

## Change nothing

Leave the working tree, the git index and the installed packages exactly as you found them.

- Do not edit, create, move or delete any file, with any tool. That includes the shell.
- Do not run `git add`, `commit`, `stash`, `restore`, `checkout`, `reset` or `clean`.
- Do not install, update or remove a package.
- Run the commands as they are written below. Do not add an option, a setting or a second attempt to make a check pass.

A failed check is a result, and reporting it is the whole job. If a check cannot run at all, for example because the packages are not installed, it has failed: report the error as it stands. Do not repair anything, even if the repair is a single character. The owner decides what happens after the report.

---

## Check 1: type check

Run:

```
npx --yes=false tsc --noEmit
```

If the file `tsconfig.test.json` exists, also run:

```
npx --yes=false tsc --noEmit -p tsconfig.test.json
```

The second run is the one that covers `tests/`. The test runner compiles the tests without checking their types, so a type error in a test shows up only there (D30 in `CONTRACT.md`). `--yes=false` keeps npx from downloading anything: where TypeScript is not installed, npx would otherwise fetch an unrelated old package named `tsc`.

- PASS if every run exits 0.
- FAIL otherwise. List each error once, with its file, line, code and message.

---

## Check 2: tests

Run:

```
npm test
```

Report, from Jest's summary:

- how many tests passed, how many failed, and how many were skipped or marked todo;
- how many test suites failed. A suite that cannot be compiled or loaded fails without any failed test;
- for each failed test or suite, its file, its name and the full failure message.

Then:

- PASS if the exit code is 0, nothing failed, and nothing was skipped or marked todo. The contract allows no skipped tests (2.2).
- FAIL otherwise.

---

## Check 3: changed files

Run:

```
git branch --show-current
git diff --name-only HEAD
git ls-files --others --exclude-standard
```

`git diff --name-only HEAD` lists the tracked files that differ from the last commit, staged or not. `git ls-files --others --exclude-standard` lists the new files that git does not track yet. List every file from both.

Then decide for each file whether this unit is expected to touch it. The scope of a unit is in the unit's row in `build_sequence.md`, and in `CONTRACT.md`: the unit's entry in 7.7, the "Arrives with" column of the table in 8.5, and the "Owns" row of the table in 7.1.

A file is unexpected if one of these is true:

- It belongs to the other session (7.1). On the branch `main`, that is everything in `supabase/` and the file `src/types/database.ts`. On the branch `schema`, that is every other file.
- It is `CONTRACT.md` or `build_sequence.md`. Only the owner changes these, in a commit of their own.
- The contract gives it to a later unit. An example is a function file that 8.5 lists for a later unit.
- You cannot name what this unit needs it for.

Tests, fixtures and configuration that the unit's own code needs are expected. So is `CLAUDE.md`, when the change only removes or updates lines under "State of the repository" that this unit settled.

Then:

- PASS if no file is unexpected. An empty list passes.
- FAIL otherwise.

---

## Report

Give the report in this form, and end your turn with it:

```
Unit <number>: <its name in build_sequence.md>, on branch <branch>

Check 1, type check: <PASS or FAIL>
<each type error, if any>

Check 2, tests: <PASS or FAIL>
<passed>, <failed>, <skipped or todo>, <failed suites>
<each failure, if any>

Check 3, changed files: <PASS or FAIL>
<each changed file on its own line; after an unexpected one: UNEXPECTED, and the reason>

<UNIT VERIFIED or UNIT FAILED>
<under UNIT FAILED: one line for each failed check, naming the check and what failed>
```

If the unit number came from the conversation and not from the command, add `(unit taken from the conversation)` to the first line.

The verdict is `UNIT VERIFIED` only if all three checks passed. If any check failed, it is `UNIT FAILED`.

`UNIT VERIFIED` covers these three checks and nothing more. It does not start the next unit: the unit's own check in `build_sequence.md` is still the owner's to run and confirm (7.7).
