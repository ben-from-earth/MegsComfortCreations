# LEARNINGS

## Purpose

Capture durable corrections so agents avoid repeating mistakes and preserve long-term code quality.

## Entry Format

- Date:
- Area:
- Issue:
- Correction:
- Rule Going Forward:

## Entries

### 2026-03-04 - TypeScript typing approach

- Area: RBAC / TypeScript patterns
- Issue: Using `as` casts to silence type errors without solving the underlying type design issue.
- Correction: Prefer `satisfies`, explicit existing repo types, or new shared types/interfaces where needed so typing remains accurate and reusable.
- Rule Going Forward: Avoid `as` casting unless there is no safer alternative and the reason is documented inline. Default to modeling the types correctly so TypeScript keeps providing real safety instead of bypassed checks.

### 2026-03-08 - Descriptive naming over abbreviations

- Area: Variable and function naming
- Issue: Ambiguous abbreviations and short names reduce readability and make intent harder to understand during maintenance and review.
- Correction: Use descriptive names that communicate purpose and behavior for both values and functions, even when names are slightly longer.
- Rule Going Forward: Prefer explicit, intent-revealing names over abbreviations or shortcuts so each identifier clearly describes the represented value or action.

### 2026-03-15 - Regression coverage for shipped changes

- Area: Testing discipline
- Issue: Bug fixes and feature updates were not consistently accompanied by tests, allowing regressions to reappear.
- Correction: Modernized stale tests to align with active tRPC routers and added broad mocked regression coverage for current router behavior.
- Rule Going Forward: Any bug fix or feature change must include new or updated automated tests in the same task to lock in expected behavior and prevent regression.

### 2026-07-26 - Windows shell must not wrap Neon connection URLs

- Area: Local DB scripts (`pg_dump` / `psql`) on Windows
- Issue: Spawning Postgres clients with `shell: true` caused cmd.exe to split Neon URLs on `&` in query params (e.g. `channel_binding=require`), breaking snapshot/restore.
- Correction: Resolve the executable via `where.exe`/`which`, then `spawnSync` with `shell: false` so the full URL stays a single argv entry.
- Rule Going Forward: Never pass database connection URLs through a Windows shell. Prefer env-var handoff (as migrate scripts do) or argv with `shell: false`.

### 2026-07-26 - Explicit env files must override shell exports

- Area: `db:snapshot*` / `db:migrate*` env loading
- Issue: `dotenv` defaults to `override: false`, so a leftover `$env:DATABASE_URL` in the shell could make `db:snapshot:prod` dump the wrong Neon branch.
- Correction: Load script env files with `override: true` so the file passed on the CLI always wins.
- Rule Going Forward: Any script that takes an explicit env-file path must load it with `override: true` (or clear prior DB URL keys first).

### 2026-08-08 - Prefer slim business-logic tests

- Area: Testing discipline
- Issue: The suite accumulated long, mock-heavy UI and router tests that were slow, brittle, and hard to maintain.
- Correction: Cleared those suites and kept only fast pure-helper / safety-guard / slim auth-guard coverage until a deliberate testing approach is reintroduced.
- Rule Going Forward: Prefer slim, fast business-logic unit tests. Avoid broad mocked UI/component and heavily mocked router suites unless intentionally designed.

### 2026-08-20 - Do not extract helpers just to test them

- Area: Extraction / testing
- Issue: Tiny one-off field updates (exclusive image select, genre toggle, number coerce) were pulled into `collected-item-field-updates.ts` so they could have unit tests.
- Correction: Inline those operations at the call sites and delete the helper module and its tests.
- Rule Going Forward: Do not extract a helper solely to make it testable. Leave simple UI/form wiring inline. Extract only when the same logic is reused or the name itself is the abstraction.

### 2026-08-22 - No test-only helpers; skip unsolicited aria-labels

- Area: Extraction / testing / a11y
- Issue: Duplicate-book detection was pulled into `is-duplicate-book-error.ts` so it could have a unit test, and pager buttons were given aria-labels that were not requested.
- Correction: Inline the unique-constraint check in the `database.save` catch, delete the helper and its test, and drop the extra aria-labels.
- Rule Going Forward: Do not extract a helper just to test it. Tests stay slim and cover real business logic only — skip tests that exist only because something was extracted. Do not add aria-labels unless the user asks for them.

### 2026-08-25 - Kebab-case filenames

- Area: File naming
- Issue: The repo mixed PascalCase components, camelCase helpers, and kebab-case newer modules, which made imports inconsistent.
- Correction: Renamed source, helper, test-helper, and remaining docs to kebab-case. Left Next.js reserved files, tool configs, Drizzle migrations, route directories, and public image URLs unchanged.
- Rule Going Forward: New files use kebab-case (`media-checkboxes.tsx`) unless the name is required by Next.js, a tool, or a public URL. Exported symbols stay PascalCase/camelCase; only the filename changes.

### 2026-10-21 - PNG order is not collector UX order

- Area: Media collector PNG export
- Issue: A proposal treated “PNG should follow the customer list” as a reason to also stop grouping database items at the bottom of the collector grid.
- Correction: Collector UX stays database-last. Only the PNG is rebuilt in pasted-list order. Those are two lists.
- Rule Going Forward: Do not change collector display order when fixing PNG order. Keep `collectedData` as the UX list. Drive PNG order from a separate encounter-order `blockID` list.

### 2026-10-30 - User handles browser testing

- Area: Validation workflow
- Issue: The agent opened the app in the browser to verify UI changes; the user does that review themselves.
- Correction: Stop at lint, typecheck, and tests, then hand the browser check to the user.
- Rule Going Forward: Do not run browser testing unless the user asks. Validate with lint, typecheck, and unit tests, and list what the user should check by hand.

### 2026-10-30 - Trace new fields through to form state

- Area: Collector data flow
- Issue: A `palette` field added to collected images was dropped on the client because `page.tsx` rebuilds images with `toFormImages`, which copies a fixed list of fields.
- Correction: Carry `palette` through `toFormImages` and add a test for it.
- Rule Going Forward: When adding a field to server responses, follow it through every client mapping into the form state before calling it done.

### 2026-10-31 - Do not slow collector search for a progress bar

- Area: Collector search progress
- Issue: Progress was implemented by searching one title per HTTP request so the modal could update, which added a network round trip between each title.
- Correction: Keep one server-side collect loop and stream progress events from that existing work.
- Rule Going Forward: Do not split a sequential server job into extra client requests just to drive a progress bar. Report progress from the work that is already happening.

### 2026-11-02 - Search results can list deleted files

- Area: Codebase search / scripted edits
- Issue: Search returned stale forward-slash paths for the removed `app/showdatabase/` page, so the agent reported it as still existing and ran a bulk PowerShell edit against it. The failed read left the previous file's text in the variable, and the write created a bogus `are-you-sure.tsx`.
- Correction: Deleted the stray file and confirmed paths with `Test-Path` / `git status`.
- Rule Going Forward: Confirm a file exists on disk before calling it live or editing it. Prefer the edit tool over read/write shell loops; if a script is needed, skip the write when the read fails.

### 2026-11-02 - Pick per-route visuals before paint

- Area: Nav paint-smear brush
- Issue: The brush was picked in `useEffect` on `pathname`, so the newly active tab painted one frame with the previous brush, and lazy, optimizer-served PNGs popped in late.
- Correction: Pick in `useLayoutEffect`, serve the brushes `unoptimized` with eager loading, and `preload` all of them.
- Rule Going Forward: When client-only state must change in step with a route change, update it in `useLayoutEffect` (not `useEffect`) and preload any images it swaps between.

### 2026-11-02 - Key nav visuals on the active tab, not the URL

- Area: Nav paint-smear brush
- Issue: The brush re-picked on every `pathname` change, so moving between shop pages repainted the Shop tab even though it stayed active.
- Correction: Derive the active tab (`'shop'` for any shop page, otherwise the matching link href) and key the pick on that.
- Rule Going Forward: Nav state tied to "the current tab" depends on the active tab, not the raw pathname; several routes can share one tab.

### 2026-11-11 - Tests follow the functions the app calls

- Area: Movie title search
- Issue: `movieTitlesMatch` existed only so a test could assert year matching. Collector search makes that decision in SQL and never called the helper. A second test restated the library filter by calling two helpers itself.
- Correction: Deleted the helper and that test. The remaining tests call `splitMovieTitle`, `toStoredMovieTitle`, `toDisplayMovieTitle`, and `movieTitleWithAnyYearPattern`, which save and search use.
- Rule Going Forward: Do not add a function whose only caller is a test. Test the functions the application calls. If a rule lives in a query, do not invent a twin for the test file.

### 2026-11-12 - Edited migrations do not reach an existing database

- Area: Drizzle migrations / local DB
- Issue: The library proposal said a changed migration hash would fail the next migrate. `drizzle-kit migrate` only compares timestamps, so it reported success and skipped the edited `0000`/`0004`/`0008`, leaving `year` and `console` missing. The local branch also held the old uniques as unique indexes, not constraints, so `DROP CONSTRAINT` failed.
- Correction: Snapshotted, then applied the column, title-split, and constraint changes in one transaction, dropping the old uniques with `DROP INDEX`.
- Rule Going Forward: After editing an applied migration, check the live columns. `db:migrate` succeeding proves nothing. Inspect `pg_indexes` and `pg_constraint` before dropping a unique, and snapshot before any hand-applied change.

### 2026-11-12 - Do not execute an env file

- Area: Local DB scripts on Windows
- Issue: Piping a Node script to `node --input-type=module <env-file>` made Node execute the env file. The parse error printed the database URL, including the password.
- Correction: Load the env file from inside a script file. Pass the path as an argument only when the process entry is that script.
- Rule Going Forward: Never pass an env file as a Node entrypoint. A connection string belongs in the process environment, not in a command line or a stack trace.

### 2026-11-16 - Drizzle generate lags the journal

- Area: Drizzle migrations
- Issue: `drizzle-kit generate` diffs the schema against `app/db/migrations/meta` snapshots, which stop at `0003`, while `0004`–`0010` were hand-written. Generate prompted to rename existing album columns and would have emitted a migration that rebuilds tables already in the database.
- Correction: Wrote `0011_listings.sql` and its journal entry by hand. Did not apply generate's prompt.
- Rule Going Forward: Do not run `drizzle-kit generate` while meta snapshots lag the journal. Add the SQL file and journal entry the way `0004`–`0010` were added. Do not answer generate's rename prompts.

### 2026-11-16 - Do not fold a skipped backend step into a UI step

- Area: Proposal execution
- Issue: Asked for the listings list page (step 6), the agent found the read procedures (step 5) missing and built both in one turn. The plan had been split into backend-only and UI-only steps at the user's request, so the change could not be reviewed or committed as two steps.
- Correction: The user committed both together as "read procedures"; step 6 was already in that commit.
- Rule Going Forward: When a requested step depends on an unbuilt earlier step, stop and say so, or do only the earlier step. Never land a backend step and a UI step in the same turn.

### 2026-11-25 - New S3 uploads must use the cover key prefix

- Area: S3 uploads
- Issue: Order files were written at `order-files/...` on the bucket root. The dev uploader can only `PutObject` under the cover prefix (`media-images/{namespace}/...`), so export failed with AccessDenied.
- Correction: Build order-file keys with `prefixedObjectKey`, the same prefix and upload namespace cover uploads use.
- Rule Going Forward: Any object written by the image uploader must go through `prefixedObjectKey`. A key at the bucket root is outside that user's policy.

### 2026-11-27 - Edited order migrations never reached production

- Area: Drizzle migrations / orders
- Issue: Print-order columns and `order_covers` were written into `0002` and `0005` after those journal timestamps were already recorded. `drizzle-kit migrate` compares `created_at` only, so production reported success and kept the old `orders`, `orders_books`, and `pngs` tables.
- Correction: `0011_print_orders.sql` (`when` 1774400000000, after the dev-only listings row) replaces the empty commerce tables and no-ops when `customer_name` and `order_covers` are already present.
- Rule Going Forward: After a migration timestamp is applied, do not rely on editing that file to change an existing database. Add a newer journal entry, and make it safe for databases that already have the edited SQL.

### 2026-11-27 - Card preview follows a working PDF

- Area: Collector cover preview
- Issue: “Leave the UI alone” was read as “change PDF generation so the print matches the current crop.” The PDF stretch was already the result the client wanted to preview.
- Correction: Restored Sharp `fit: 'fill'` and passed `fit="fill"` through the existing collector frames.
- Rule Going Forward: When a rendered output is already right, change the preview image inside the current layout so it matches that output. Leave the output generator alone, and leave frames, spacing, and chrome alone.

### 2026-11-27 - Order delete removes the print file or it does not finish

- Area: Orders / S3
- Issue: Deleting an order removed the row, then showed “The print file is still in storage” when the dev uploader was denied `s3:DeleteObject`.
- Correction: Delete the print object first. If that fails, leave the order and show the normal delete error. The uploader still needs `s3:DeleteObject` on the same prefix it can already write.
- Rule Going Forward: An order delete removes its print object before the row. Do not report a finished delete while the file remains, and do not explain storage leftovers in the UI.

### 2026-11-30 - Listings migration must follow print orders on main

- Area: Drizzle migrations / shop
- Issue: `0011_listings` is timestamped before `0011_print_orders`. Drizzle applies a migration only when its `when` is newer than the last recorded row, so a database that already applied print orders, including production, would never create the listing tables.
- Correction: Added `0012_listings_if_missing.sql` after print orders. It creates the listing types and tables only when they are absent.
- Rule Going Forward: Keep `0011_listings` for databases that already applied it, and keep a newer idempotent migration so databases that already applied print orders still gain the listing tables.
