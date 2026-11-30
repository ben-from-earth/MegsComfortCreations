# Sign in, create account, profile, and shop dashboard

## Problem

People can sign in, and only as accounts that were created by hand. Sign-up is disabled. The profile page is a placeholder (a random genre and a random “books read” count). The navbar profile control always goes to `/profile`, which sends anonymous visitors to `/login`. There is no create-account screen, no way to change a name or password, and no saved preference for order emails.

The shop owner’s profile is the same placeholder. The design replaces it with a Shop Manager style dashboard. Purchasing, messages, analytics, and expenses do not exist yet, so those panes use typed sample data.

Password reset and changing an email need an email provider. None is installed.

## Outcome

A visitor can create an account, land signed in, and open a customer profile. They can change their name, turn order-update emails on or off, change their password, sign out of other devices, and sign out. The preference is stored. No email is sent.

An admin opening `/profile` sees the shop dashboard: real profile details and password settings, plus placeholder dashboard, messages, orders, finances, and stats that behave as the design describes (filters, date ranges, reply drafts) without writing to the database.

Forgot-password is a finished screen that calls a stub. It does not create a reset token and does not send mail.

The loading popup matches the bookshelf design, including the overlay on the two pages that already have content behind it.

## Investigation

### Auth today

`lib/auth.ts` uses better-auth `1.4.6` with the Drizzle adapter and the admin plugin. `emailAndPassword.enabled` is true and `disableSignUp` is true. Session lifetime is 24 hours (`expiresIn: 60 * 60 * 24`), refreshed hourly. `requireEmailVerification` is unset, so it stays off. There is no `sendResetPassword` and no `user.changeEmail` config.

`lib/auth-client.ts` is `createAuthClient` plus `adminClient()`. It does not infer extra user fields.

The admin plugin’s create hook sets `role` to `"user"` unless the inserted row already has one. New accounts stay non-admin. Existing admin accounts are rows whose `user.role` is `admin`.

Anonymous pages use `requireAuthenticatedPageAccess()` in `lib/auth/page-access.ts`, which redirects to `/login`. Admin pages use `requireAdminPageAccess()`, which redirects non-admins to `/`.

### User table

Better-auth’s account is `user` in `app/db/schema.ts` (text id, name, email, emailVerified, image, timestamps, role, banned, banReason, banExpires). That table was created in `0000_happy_zaran.sql`. Role and ban columns were added in `0001_even_black_bolt.sql`. Both journal entries are applied.

A separate legacy `users` table (uuid, password hash, first and last name) still exists. `customers_users` points at that legacy table, not at better-auth’s `user`. This work does not read or write `users`, `customers`, or `customers_users`.

The journal’s newest entry is `0012_listings_if_missing` (`when` 1774500000000). Meta snapshots stop at `0003`. `drizzle-kit generate` would try to rebuild tables that are already in the database.

`orders` stores `customerName` and print-file fields. It has no user id and no email. Customer “Your orders” cannot be loaded from it.

### Screens today

`app/login/page.tsx` is a client component. It uses Formik and Yup, calls `authClient.signIn.email`, then `router.replace('/profile')` and `router.refresh()`. It does not pass `rememberMe`. A signed-in visitor can still open `/login`.

`app/profile/page.tsx` requires a session and renders `profile-client.tsx`. There is no `/create-account` route.

`app/components/shared/profile-button.tsx` is a server component. It always links to `/profile` with `aria-label="Profile"` and a person icon. `nav-bar.tsx` already loads the session and passes `isAdmin` into the nav links, but it does not pass the user into the profile button.

`app/components/shared/loading-widget.tsx` is a pink card plus MUI `CircularProgress`. Callers pass messages such as `"Loading orders"`. Overlay is needed on `app/mediacollector/page.tsx` (`"Loading order"`) and `app/orders/page.tsx` (`listQuery.isLoading`). Suspense fallbacks in the layouts stay without a backdrop. Listings also uses the widget; it does not get an overlay.

Fonts are already on `<html>` in `app/layout.tsx`: Nunito (`--font-nunito`), DM Serif Display (`--font-dm-serif-display`), and Just Another Hand (the `body` default, also `--font-just-another-hand`). Shop and cart pages opt into Nunito with `font-(family-name:--font-nunito)`. Auth and profile pages have to do the same, because `body` is the handwritten face.

`/listings` exists and is behind `requireAdminPageAccess()`. `/mediacollector` and `/library` exist. `public/home/paper-pink.png` and `public/logo-mark.png` exist.

### Better-auth behavior this plan relies on

- Sign-up rejects an existing email with message `User already exists. Use another email.` The client `error.code` is `USER_ALREADY_EXISTS_USE_ANOTHER_EMAIL` (better-call derives the code from the message).
- A wrong sign-in is `INVALID_EMAIL_OR_PASSWORD`. A wrong current password on change is `INVALID_PASSWORD`.
- `signIn.email({ rememberMe: false })` stores a session cookie that ends when the browser closes. `rememberMe: true` (the library default) uses the configured `expiresIn`. That value stays 24 hours.
- `autoSignIn` defaults to true, so sign-up creates a session.
- `changePassword({ currentPassword, newPassword })` and `revokeOtherSessions()` exist on the client. Both require a session. They do not require a “fresh” session.
- `requestPasswordReset` throws `Reset password isn't enabled` when `sendResetPassword` is missing, and it logs that fact. When a sender is configured, the route writes a real verification row (default lifetime 1 hour) and then calls the sender. This plan does not call that route.
- `changeEmail` throws `Change email is disabled` until `user.changeEmail.enabled` is set, and a confirmation mail needs `sendChangeEmailConfirmation`. Email stays read-only.

### Migrations

Applied journal timestamps are not re-run. Editing `0000` or `0001` would not add `order_updates` on this database or on production. The next change is a new SQL file and a new journal entry, written by hand. Do not run `drizzle-kit generate`.

## Decisions

- **Sign-up turns on.** Remove `disableSignUp`. Leave `minPasswordLength` at the default of 8. Do not set `requireEmailVerification`. Do not set `sendResetPassword` or `user.changeEmail`.
- **Order updates are a real boolean.** `user.additionalFields.orderUpdates` is `{ type: 'boolean', defaultValue: false, input: true }`. The Drizzle column is `orderUpdates: boolean('order_updates').default(false).notNull()`. The client adds `inferAdditionalFields<typeof auth>()` via `import type`, so the auth client does not import the database.
- **New accounts are role `user`.** The admin plugin already does this. Sign-up does not send `role`.
- **The session length stays 24 hours.** “Keep me signed in on this device” maps to `rememberMe`. Checked (the default) keeps the existing 24-hour cookie. Unchecked ends the cookie when the browser closes. This plan does not lengthen `expiresIn`.
- **One name column.** First name is required at sign-up. Last name is optional. Save `name` as the trimmed first name, or first and last joined by one space. When reading, the first whitespace-separated word is the first name and the remainder is the last name (`Mary Ann Smith` → first `Mary`, last `Ann Smith`).
- **Password rules live in one module** used by create-account and change-password: at least 8 characters, and at least one letter and one number. Sign-in only checks that the password is non-empty. Better-auth still enforces its own minimum length on the server.
- **Profile tabs live in the query string.** Customer values: `orders`, `details`, `addresses`, `notifications`, `security`. Default `orders`. Admin values: `dashboard`, `messages`, `orders`, `finances`, `stats`, `templates`, `genres`, `details`, `security`. Default `dashboard`. An unknown value, or a value for the other role, falls back to that role’s default. `orders` is the customer order list for a customer and the shop queue for an admin.
- **Admin vs customer is `session.user.role === 'admin'`.** Any other role, including null, sees the customer profile.
- **Date range is shell state**, shared by Dashboard, Finances, and Stats, defaulting to Last 30 days. It is not a query param. Leaving `/profile` resets it.
- **Placeholder data is typed and local.** Sample modules start with a comment that they are placeholders. Filters, counts, deltas, net profit, and the tax set-aside are computed from that data. Buttons that would write orders, expenses, messages, or files do nothing and do not show a success state.
- **Listings is a real link** to `/listings`. Edit templates and Edit genres are coming-soon panes. The old Profile-admin board is not built.
- **Addresses, phone, shipping-update / restock / blog switches, expenses, CSV export, message send, and shop order actions do not persist.** Phone has no column. The three extra notification switches are component state. Addresses render the sample card and the add button only.
- **Forgot-password still shows the designed “Check your inbox” screen** after the stub returns. A muted line under that body says that email delivery is not connected yet, so the manual check does not look like a lost email. No token is created.
- **Copy for errors the design does not name:**
  - Sign-up failed for another reason: “Couldn’t create the account. Try again.”
  - Current password rejected: “That current password isn’t right.”
  - Password change or name save or order-updates save failed for another reason: “Couldn’t save that. Try again.”
  - Password updated: “Password updated.”
  - Name saved: “Saved.”
  - Other devices signed out: “Signed out of other devices.”
- **Initials** are the uppercase first letters of the first two words of `name`. An empty name uses `?`.
- **Customer order cards and shop order rows stay separate.** The status pill is shared.
- **No new aria-labels** beyond the ones named in the steps below.
- **Validation** for each step is `npm run lint`, `npm run typecheck`, and `npm test`. Browser checks are listed at the end for the user. Do not open a browser while implementing.

## External setup

Nothing in this plan sends email, and nothing new needs to be purchased or configured before the steps below.

Come back to these later. Until then the code keeps a stub and does not call better-auth’s mail routes.

| Later need | Why it is blocked | What this plan does |
|---|---|---|
| Transactional email provider (Resend, Postmark, SES, or similar) | Not installed. No API key. better-auth will not reset a password or confirm an email change without a sender function. | `lib/auth/outbound-email.ts` returns “not configured”. Forgot-password does not call `requestPasswordReset`. |
| `emailAndPassword.sendResetPassword` | The reset route writes a one-hour token, then calls this function. Wiring a no-op would still create tokens. | Leave the option unset. |
| A `/reset-password` page | The mail link lands here so the person can choose a new password. The screen does not exist. | Out of this plan. Change-password on the profile already works for someone who knows the current password. |
| `user.changeEmail` plus `sendChangeEmailConfirmation` | Confirming a new address needs the same provider. | Email stays read-only, with the note from the design. |
| Order, shipping, restock, and blog mail | The order-updates flag can be saved now. Sending those messages needs the provider and, later, real order events. | Save the flag only. |
| Message notifications | No messages table. | Send on the messages pane does nothing. |
| Analytics (Vercel Analytics, Plausible, or similar) | Visits, sources, and conversion are sample numbers. | Render the sample. |
| Card processor | Payment fees are sample numbers. | Render the sample. |
| Expenses table | Materials are sample rows. | Add-expense and CSV do nothing. |
| Order ↔ account link | `orders` has no user id or email. | Customer orders render `sample-orders.ts`. |

Do not log reset links, reset tokens, or message bodies. The stub must not call the reset or change-email endpoints.

## Out of scope

- Linking shop orders to accounts, or adding a customer email on `orders`.
- A messages or threads table, real reply sending, and AI drafting.
- An expenses table, CSV export, and tax-rate settings.
- Site analytics, payment fees from a processor, and checkout.
- The `/reset-password` completion page and any real email send.
- A longer “remember me” lifetime than the current 24 hours.
- Phone, saved addresses, and the three placeholder notification switches.
- The red “needs attention” dot on the navbar.
- The removed dashboard to-do row and “Shop insights” panel.
- Editing an already-applied migration, or running `drizzle-kit generate`.
- New UI or component tests. No helper created only so a test can call it.

## Implementation plan

Each step is one reviewable commit. The user commits. Do not `git add` or `git commit` while implementing. Non-UI steps come first. Do not start a UI step in the same turn as a non-UI step.

### 1. Let people create accounts and store the order-updates flag

Non-UI. Sign-up is rejected today, and there is nowhere to store the checkbox.

**Files**

- `lib/auth.ts`
- `lib/auth-client.ts`
- `app/db/schema.ts` (`user` table only)
- `app/db/migrations/0013_user_order_updates.sql` (new)
- `app/db/migrations/meta/_journal.json` (new entry only)

**Behavior**

- Remove `disableSignUp: true`.
- Add the `orderUpdates` additional field and the matching Drizzle column.
- Hand-write `0013_user_order_updates.sql`:

  ```sql
  ALTER TABLE "user" ADD COLUMN IF NOT EXISTS "order_updates" boolean DEFAULT false NOT NULL;
  ```

- Journal entry: idx 14, `when` 1774600000000, tag `0013_user_order_updates`, after `0012_listings_if_missing`.
- Client plugins: `adminClient()` and `inferAdditionalFields<typeof auth>()` with a type-only import from `lib/auth`.
- Do not add email sender options.

**Afterward:** the sign-up endpoint accepts new users, persists `orderUpdates`, and signs them in. Existing rows read as `false`. Role, ban columns, and the legacy `users` table are unchanged.

**Verify:** `npm run db:migrate`, then confirm the live `user.order_updates` column through the app’s env loader (`override: true` on `.env.development.local`). A migrate success on its own is not enough. Then lint, typecheck, and test. Do not pass the database URL through PowerShell.

### 2. Share password and name rules

Non-UI. Create-account and change-password must agree, and the navbar, greeting, and name form must split the same `name` string.

**Files**

- `lib/auth/account-password.ts`
- `lib/auth/account-name.ts`
- `__tests__/auth/account-password.test.ts`
- `__tests__/auth/account-name.test.ts`

**Behavior**

- Two rules, with the labels “At least 8 characters” and “A letter and a number”.
- A Yup schema built from those rules, so a value passes only when both pass. Sign-in does not use this schema.
- `splitAccountName`, `joinAccountName`, and `accountInitials` follow the decisions above.

**Afterward:** both later forms import these modules. Tests cover: too short, letters only, numbers only, both rules met, a one-word name, a three-word name, empty last name, and initials.

**Verify:** lint, typecheck, and `npm test` for the new files.

### 3. Stub outbound email

Non-UI. The reset screen needs a function to call, and that function must not hit better-auth.

**Files**

- `lib/auth/outbound-email.ts`

**Behavior**

- Export a constant that delivery is not configured, and one function the reset screen will call. It returns `{ delivered: false }` and takes no token, URL, or user.
- A short comment lists the later callers: password reset, change-email confirmation, order and shipping mail, message notices.
- No test. The module has no branching.

**Afterward:** UI can import the stub. `lib/auth.ts` still has no sender.

**Verify:** lint and typecheck.

### 4. Choose the profile tab from the URL

Non-UI. Customer and admin pages must share one allow-list so a bad `tab` cannot open the wrong pane.

**Files**

- `lib/auth/profile-tabs.ts`
- `__tests__/auth/profile-tabs.test.ts`

**Behavior**

- `profileTab(role, raw)` returns the tab for that role, or the role default when `raw` is missing or not allowed.
- Customer and admin lists are the ones in Decisions. Export the labels’ ids only; the visible names stay in the UI.
- A helper builds `?tab=` without dropping other params the caller passes in.

**Afterward:** tests cover each default, each legal tab, a customer `dashboard` value, an admin `addresses` value, and an unknown string.

**Verify:** lint, typecheck, and the new test.

### 5. Replace the loading popup

UI. The current widget is the pink MUI spinner.

**Files**

- `app/components/shared/loading-widget.tsx`
- `app/globals.css`
- `app/mediacollector/page.tsx`
- `app/orders/page.tsx`

**Behavior**

- Props stay `{ message: string; overlay?: boolean }`. The widget shows `${message}…`.
- Card: 300px, padding `28px 28px 24px`, radius 20px, `#fffdf8`, shadow `0 18px 44px rgba(40,35,30,.18)`, fixed and centered, `role="status"`, `aria-live="polite"`.
- Shelf is `aria-hidden`, 58px tall, 5px gap, 10px side padding, `border-bottom: 4px solid #a06c45`. Five spines, radius `3px 3px 1px 1px`:

  | Spine | Size | Color |
  |---|---|---|
  | 1 | 14×44 | `#24493b` |
  | 2 | 11×36 | `#c4452a` |
  | 3 | 15×48 | `#ec7a85` |
  | 4 | 12×40 | `#d98b3a` |
  | 5 | 13×44 | `#3e4a6b` |

- Message is 17px, weight 900. After 8 seconds, a timeout started in `useEffect` and cleared on unmount adds “Still working. Big lists can take a moment.” at 13px, weight 600, `#5b5047`.
- `overlay` adds a full-screen `rgba(43,48,40,.38)` backdrop. Pass it for the collector order load and the orders list load. Do not pass it from layout Suspense fallbacks or from listings.
- Put the spine keyframes from the design on `.loading-spine` in `app/globals.css`, including the reduced-motion rule that stops the animation and leaves the spines visible.
- Remove the MUI import from this file only.

**Afterward:** every current caller still compiles. The two overlay call sites dim the page behind the card.

**Verify:** lint, typecheck, and test. Manual checks are in the list at the end.

### 6. Sign in, and request a reset link

UI. Login is still the old handwritten form, and it does not redirect an existing session.

**Files**

- `app/login/page.tsx` (server component)
- `app/login/sign-in-form.tsx`
- `app/components/shared/auth-card.tsx`

**Behavior**

- The server page redirects to `/profile` when `getSession` returns a user. Otherwise it renders the client form.
- Shared card, also used by create-account:
  - Page cream `#f5eee2`, Nunito, `main` max-width 1040px, centered, padding `56px 32px 80px`.
  - Card `#fffdf8`, radius 20px, overflow hidden, shadow `0 24px 60px rgba(60,40,25,.16)`, flex-wrap.
  - Left column flex `1 1 380px`, min-height 300px, padding `48px 40px`, `url(/home/paper-pink.png) center/cover`.
  - Note card max-width 330px, `#f6efe3`, padding `28px 28px 30px`, shadow `0 10px 24px rgba(60,30,15,.2)`, rotated -2deg. Logo `/logo-mark.png` at 64px, decorative. Heading in Just Another Hand at 46px, line-height 0.9. Body 16px, line-height 1.55, `#3a2f28`.
  - Right column flex `1 1 420px`, padding `48px 48px 44px`, 22px gap.
- Sign-in note: heading “Welcome back!”, body “Track your orders, keep your addresses handy, and pick up where you left off.”
- Forgot note: heading “It happens!”, body “We'll get you back to your bookshelf in a minute.”
- Title “Sign in” in DM Serif Display. No subtitle.
- Error banner `role="alert"` when sign-in returns an error: “That email and password don't match. Try again, or **reset your password**.” The bold words are a button that opens the forgot screen.
- Email: label “Email”, `autocomplete="email"`, placeholder `you@example.com`. Empty submit: “Enter your email address.”
- Password: label row has “Password” and a “Forgot password?” button. Show/Hide inside the input, `aria-pressed`, 72px of right padding. Empty submit: “Enter your password.” `autocomplete="current-password"`.
- Inputs are 48px tall, radius 10px, `1px solid #cfc3b1`, white. Invalid: `border: 1px solid #b0533a` and `box-shadow: 0 0 0 1px #b0533a`.
- Checkbox “Keep me signed in on this device”, checked by default, passed as `rememberMe`.
- Primary button “Sign in”, full width: background `#24493b`, text `#f5eee2`, weight 900, radius 10–12px, shadow `0 4px 0 #17302a`. Success keeps today’s `router.replace('/profile')` and `router.refresh()`.
- Divider “New here?”, then outlined “Create an account” to `/create-account`.
- Guest note, exact: “You can also check out as a guest. Owning an account allows you to track your orders and order history. No notifications or emails will be sent to you without explicitly opting in to receive them!”
- Forgot screen, same route, client state:
  - “Back to sign in”.
  - Title “Reset your password”. Intro “Enter your email and we'll send you a link to choose a new one.”
  - Email field and primary “Send reset link”.
  - The submit handler calls the step 3 stub and does not call better-auth.
  - Then `role="status"`: title “Check your inbox”; body “If an account uses **{email}**, a reset link is on its way. It works for 1 hour.”; the muted delivery line from Decisions; button “Didn't get it? Send again”, which calls the stub again.

**Afterward:** a signed-in visitor cannot stay on `/login`. A bad password shows the banner. Remember-me is sent. The reset screen never creates a token.

**Verify:** lint, typecheck, and test.

### 7. Create an account

UI. Depends on steps 1, 2, and 6.

**Files**

- `app/create-account/page.tsx`
- `app/create-account/create-account-form.tsx`

**Behavior**

- Server page redirects to `/profile` when a session exists.
- Client form uses Formik, Yup, and the shared auth card.
- Notes: details heading “Pull up a chair”, body “An account keeps every order, and how far along it is, in one cozy place.” Done heading “Welcome in!”, body “So glad you're here. Happy reading.”
- Stepper: an `ol` with “1. Your details” and “2. All set”. Each step is a 6px rounded bar and a label. Done or current bars are `#24493b`; upcoming bars are `#e3d8c6`. The current step has `aria-current="step"`.
- Title “Create an account”. Intro “Track your orders and see your order history in one place.”
- Existing-email banner `role="alert"` when `error.code` is `USER_ALREADY_EXISTS_USE_ANOTHER_EMAIL`: “There's already an account for this email. **Sign in** instead, or reset your password from there.” “Sign in” links to `/login`. Any other error uses the generic create-account line from Decisions.
- First and last name sit side by side and wrap. First name required: “Add your first name.” Last name label includes a muted “(optional)”.
- Email required: “Add your email.” and “That doesn't look like an email address.” Hint: “Use the email you order with, so past and future orders show up in your account.”
- Password `autocomplete="new-password"`, same Show/Hide control. Live list `ul#pw-rules`, referenced by `aria-describedby`. Each rule from step 2 shows `○` in muted text, then `✓` in `#24493b` when met. After a failed submit, unmet rules show `✕` in `#c4452a`.
- Checkbox unchecked by default. Bold “Get order updates”. Under it: “An email when your order is confirmed, ships and is delivered. You can change this anytime.”
- Primary “Create account”. Under it: “We won't email you unless you tick the box above.”
- Footer: “Already have an account? **Sign in**” to `/login`.
- Submit `authClient.signUp.email({ name, email, password, orderUpdates })` with `name` from `joinAccountName`.
- Done step at `/create-account?step=done`, after success (the session already exists). The page renders it from the session instead of redirecting, because `router.refresh()` would otherwise send a signed-in visitor straight to `/profile`:
  - Green check badge.
  - Title “You're all set, {first name}!” or “You're all set, friend!” when the first name is empty. Subtitle “Your account is ready and you're signed in.”
  - “Your orders and their progress live under **Your orders**.”
  - “Save an address now or at your first checkout.”
  - Opted in: “Order update emails are on. Turn them off anytime in Notification preferences.”
  - Not opted in: “No emails. Turn on order updates anytime in Notification preferences.”
  - “Browse the shop” to `/shop`, outlined “Go to your profile” to `/profile`.
  - `router.refresh()` so the navbar sees the session.

**Afterward:** a new person is role `user`, signed in, and `order_updates` matches the checkbox.

**Verify:** lint, typecheck, and test.

### 8. Navbar account button

UI. Depends on step 2. The button still ignores the session.

**Files**

- `app/components/shared/nav-bar.tsx`
- `app/components/shared/profile-button.tsx`

**Behavior**

- Pass the session user, or null, into the button. The button is a client component so it can read the pathname.
- Signed out: the current person icon, `aria-label="Sign in"`, href `/login`.
- Signed in: a 44px circle, `#24493b`, text `#f5eee2`, 15px, weight 900, initials from `accountInitials`. `aria-label="Your profile"`, href `/profile`.
- On `/profile`, set `aria-current="page"` and `box-shadow: 0 0 0 3px #f3f6f0, 0 0 0 5px #24493b`.
- No notification dot.

**Afterward:** the signed-out control goes straight to login. The signed-in control shows initials and a ring on the profile page.

**Verify:** lint, typecheck, and test.

### 9. Customer profile shell and the settings that save

UI. Depends on steps 1, 2, and 4. Admins still see this profile until step 11.

**Files**

- `app/profile/page.tsx`
- `app/profile/customer-profile.tsx`
- `app/profile/panes/profile-details-pane.tsx`
- `app/profile/panes/notification-preferences-pane.tsx`
- `app/profile/panes/password-security-pane.tsx`
- Delete `app/profile/profile-client.tsx`

**Behavior**

- Keep `requireAuthenticatedPageAccess()`. Render the customer profile for every signed-in role, including admin, until the dashboard exists.
- Page cream, Nunito, max-width about 1180px, centered.
- Greeting: 56px initials circle, `h1` “Hi, {first name}” in DM Serif Display, email underneath in `#5b5047` / `#6b645d`.
- Two columns that wrap. Left nav `aria-label="Account settings"`, about 260px.
  - Uppercase “Your account”.
  - Links, 44px, icon plus label: Your orders (count badge; `0` until step 10 supplies the sample length), Profile details, Addresses, Notification preferences, Password & security. `href` from the tab helper.
  - Active item: white background, light shadow, 3px `#c4452a` inset bar on the left, clay icon, `aria-current="page"`.
  - Outlined “Sign out” calls `authClient.signOut()`, then `router.replace('/')` and `router.refresh()`.
- Right pane: `h2` and the intro from this table.

  | Pane | Intro |
  |---|---|
  | Your orders | Every order, newest first. Custom pieces show how far along they are. |
  | Profile details | Your name and how to reach you. |
  | Addresses | Saved shipping addresses for a faster checkout. |
  | Notification preferences | Choose which emails you get from Comfort Creations. |
  | Password & security | Change your password or sign out of other devices. |

- Orders and addresses panes, in this step, are the title and intro only. Step 10 fills them.
- Profile details: first and last name load through `splitAccountName` and save with `authClient.updateUser({ name: joinAccountName(...) })`. Show “Saved.” or the generic failure line. Email is read-only, with “Changing your email sends a confirmation link to the new address.” Phone is a field labeled “Phone” with “Optional. Only used if there's a problem with a delivery.” It is not submitted. Primary button “Save changes”.
- Notification preferences: four `button role="switch"` controls, `aria-checked`, 52×30, green `#24493b` when on.

  | Switch | Help | Persistence |
  |---|---|---|
  | Order updates | When your order is confirmed and when Meg starts on a custom piece. | `authClient.updateUser({ orderUpdates })`. On failure, put the switch back and show the generic failure line. |
  | Shipping updates | Tracking links and delivery notices. | Local state, starts off. |
  | New pieces & restocks | A heads-up when new listings go live. At most once a month. | Local state, starts off. |
  | Blog posts | New posts from Meg's blog. | Local state, starts off. |

  Footer: “Order and shipping emails about a purchase always go out, so you never miss a delivery.”
- Password & security:
  - “Current password” with `autocomplete="current-password"`.
  - “New password” with hint “At least 8 characters, with a letter and a number.” and `autocomplete="new-password"`. Validate with the step 2 schema.
  - “Update password” calls `authClient.changePassword({ currentPassword, newPassword })`. `INVALID_PASSWORD` shows “That current password isn't right.” Success shows “Password updated.” and clears the fields.
  - Card: “Signed in on other devices?” / “Sign out everywhere except this browser.” Button “Sign out other devices” calls `authClient.revokeOtherSessions()` and shows “Signed out of other devices.”

**Afterward:** name, order-updates, password, and sign-out work against better-auth. The other switches and phone do not.

**Verify:** lint, typecheck, and test.

### 10. Customer orders and addresses placeholders

UI. Depends on step 9. Orders are still not tied to accounts.

**Files**

- `app/profile/sample-orders.ts`
- `app/profile/order-status-pill.tsx`
- `app/profile/order-card.tsx`
- `app/profile/panes/your-orders-pane.tsx`
- `app/profile/panes/addresses-pane.tsx`
- The customer shell’s orders badge

**Behavior**

- `sample-orders.ts` starts with `// Placeholder until orders are linked to accounts.` Export a `ProfileOrder` type and the three rows below. The orders badge counts this array.
- Status pill, 24px tall, fully rounded, 12px, weight 900:

  | Status | Background / text |
  |---|---|
  | New | `#fbefea` / `#9a3b26` |
  | Being made | `#f6ead6` / `#6b4a14` |
  | Ready to ship | `#e9e6f2` / `#4b3f8a` |
  | Shipped | `#e4ebea` / `#2f5452` |
  | Delivered | `#e3e9df` / `#3f5637` |
  | Question | `#efebe5` / `#4a443f` |

- Card `#fffdf8`, ring `inset 0 0 0 1px #e6dccb`, radius 14px. Header: order number, date, pill, total. Orders that are not Delivered get `ol aria-label="Order progress"`: Ordered → Being made → Shipped → Delivered. Map Being made to the second step and Shipped to the third. Items: 52px thumbnail, title, muted meta. Footer: the note, “Track package” only when Shipped, and “Order details”. Those links do not navigate to a real order.
- Sample rows:

  | Order | Date | Status | Total | Items | Note |
  |---|---|---|---|---|---|
  | #CC-1042 | Nov 24, 2026 | Being made | $50.00 | Custom Book Ornament (Medium · Antique gold bow · 6 books); Starry Night Tassel Bookmark (Gold tassel · Qty 1) | “Meg is binding your tiny books. Ships in about 1–2 weeks.” |
  | #CC-1031 | Nov 3, 2026 | Shipped | $8.00 | Dragon & Book Stack Sticker (Matte · Qty 2) | “On its way. Expected Dec 2.” |
  | #CC-1018 | Oct 12, 2026 | Delivered | $16.00 | Tiny Book Earrings (Gold hooks · Qty 1) | “Delivered Oct 18.” |

- Addresses: one “Default shipping” card with a bracketed sample name and address, plus Edit and Remove buttons that do not change the card. Dashed “+ Add an address” does not open a saver.

**Afterward:** the orders tab shows the three sample cards. Nothing is written to `orders`.

**Verify:** lint, typecheck, and test.

### 11. Shop dashboard shell

UI. Depends on steps 4 and 9. This is the admin’s `/profile`.

**Files**

- `app/profile/page.tsx`
- `app/profile/shop-dashboard/shop-dashboard.tsx`
- `app/profile/shop-dashboard/shop-sidebar.tsx`
- `app/profile/shop-dashboard/coming-soon-pane.tsx`

**Behavior**

- When `role === 'admin'`, render the dashboard. Everyone else still gets step 9.
- Full width under the navbar. Sidebar plus content, wrapping.
- Sidebar `nav aria-label="Shop manager"`: flex `1 1 240px`, max-width 260px, background `#24493b`, text `#f5eee2`, padding `24px 14px 28px`, 18px between groups.
  - 40px cream circle, green “M” in DM Serif Display, “Meg”, and “Shop manager” at 12px in `#b8c4a7`.
  - Group labels 11px uppercase, letter-spacing 1.6px, `#9fb39a`. Items 42px, 18px icon, 14px weight 800, radius 10px.
  - First group: Dashboard, Messages (clay badge `#c4452a`, white text; `0` until step 15), Orders (badge `#f6a27e`, ink text; `0` until step 16), Listings (link to `/listings`), Finances, Stats.
  - Make: Collector → `/mediacollector`, Library → `/library`.
  - Admin tools: Edit templates, Edit genres, each with a “Soon” badge (uppercase 10px, `rgba(245,238,226,.15)`).
  - Settings: Profile details, Password & security. These render the step 9 panes.
  - Active item: background `#f5eee2`, text `#24493b`, `aria-current="page"`.
  - Sign out, outlined, border `rgba(245,238,226,.3)`, same sign-out calls as the customer profile.
- Content flex `999 1 640px`, min-width 0, padding `28px 36px 64px`, 22px gap.
- Title row: `h1` in DM Serif Display at 38px, muted subtitle. Copy:

  | Pane | Title | Subtitle |
  |---|---|---|
  | Dashboard | Good afternoon, Meg | Here's how the shop is doing. |
  | Messages | Messages | Customer conversations, with their order right beside them. |
  | Orders | Orders | What to make next, sorted by ship-by date. |
  | Finances | Finances | Money in, money out, and what's left. |
  | Stats | Stats | Visits, orders and what's selling. |
  | Templates | Edit templates | Manage the print templates the Collector uses. |
  | Genres | Edit genres | Genres used in the Collector and Library. |
  | Details | Profile details | Your name and how to reach you. |
  | Security | Password & security | Change your password or sign out of other devices. |

- The dashboard greeting uses the local hour: “Good morning” before 12:00, “Good afternoon” before 17:00, otherwise “Good evening”, plus the admin’s first name.
- Templates and genres render a card with the tag “Admin tools · Coming soon” and one line:
  - Templates: “Manage the print templates the Collector uses to build PNGs: sizes, bleed and layout per media type.”
  - Genres: “Add, rename, merge or hide genres used in the Collector and Library.”
- Dashboard, messages, orders, finances, and stats render their title and subtitle only. Later steps fill the body.
- Date-range state lives in this shell, default Last 30 days, so steps 12–14 share it. The control itself is added in step 12.

**Afterward:** an admin no longer sees the customer profile. Details, password, sign-out, listings, collector, and library work. Placeholder panes are titled and empty.

**Verify:** lint, typecheck, and test.

### 12. Dashboard numbers and the revenue chart

UI. Depends on step 11.

**Files**

- `app/profile/shop-dashboard/sample-data.ts`
- `app/profile/shop-dashboard/date-range-control.tsx`
- `app/profile/shop-dashboard/dashboard-pane.tsx`
- `app/profile/shop-dashboard/shop-dashboard.tsx` (header slot)

**Behavior**

- `sample-data.ts` starts with `// Placeholder until purchasing, messages and analytics exist.`
- The header shows the date control on Dashboard, Finances, and Stats only. `role="group"` with accessible name “Date range”. Options “Last 30 days”, “Last 90 days”, “This year”, each `aria-pressed`. The track is `#ebe2d3`; the active option is white with a small shadow. Under it: “Compared with the same period last year”.
- KPI grid `repeat(auto-fit, minmax(170px, 1fr))`, 14px gap. Cards `#fffdf8` with the card ring, radius 14px. Label 12px uppercase, value in DM Serif Display at 30px. Up deltas in `#24493b` (“▲ 18% vs last year”). Down deltas in `#c4452a` (“▼ 0.2 pts vs last year”).
- Values:

  | Range | Revenue | Orders | Site visits | Conversion | Avg. order |
  |---|---|---|---|---|---|
  | Last 30 days | $2,480 (▲18%) | 64 (▲12%) | 3,910 (▲31%) | 1.6% (▼0.2 pts) | $38.75 (▲5%) |
  | Last 90 days | $6,920 (▲22%) | 181 (▲15%) | 10,240 (▲27%) | 1.8% (▲0.1 pts) | $38.20 (▲6%) |
  | This year | $21,350 (▲34%) | 566 (▲29%) | 38,700 (▲41%) | 1.5% (▼0.1 pts) | $37.70 (▲4%) |

- “Revenue by month” card. Legend: 2026 `#24493b`, 2025 `#d8ccb9`. Twelve columns, last year then this year, bars up to 14px wide, rounded tops. Chart area 200px, bottom rule `#e3d8c6`, month initials underneath. Container `role="img"` with an `aria-label` that summarizes the series, including November: 2026 is $3,100 and 2025 is $2,390. Divs only. Bar height is value / 3500.

  | Year | Jan | Feb | Mar | Apr | May | Jun | Jul | Aug | Sep | Oct | Nov | Dec |
  |---|---|---|---|---|---|---|---|---|---|---|---|---|
  | 2026 | 980 | 1040 | 1210 | 1180 | 1390 | 1450 | 1520 | 1610 | 1880 | 2650 | 3100 | 0 |
  | 2025 | 720 | 760 | 900 | 880 | 1010 | 1100 | 1150 | 1240 | 1400 | 2010 | 2390 | 3420 |

- No to-do row and no “Shop insights” panel.

**Afterward:** changing the range changes the five cards. The chart is static sample data.

**Verify:** lint, typecheck, and test.

### 13. Finances

UI. Depends on steps 11 and 12.

**Files**

- `app/profile/shop-dashboard/finances-pane.tsx`
- `app/profile/shop-dashboard/sample-data.ts`

**Behavior**

- Same card grid. Net is sales − fees − shipping − materials, computed in the pane. The net card is green, cream text, label `#b8c4a7`, and its line is “{n}% of sales” using that net.

  | Range | Sales | Fees | Shipping | Materials | Shown as |
  |---|---|---|---|---|---|
  | Last 30 days | 2480 | 98 | 214 | 386 | Sales “Before fees”; fees “−$98” and “Card processing”; shipping “Postage you paid”; materials “From expenses below” |
  | Last 90 days | 6920 | 271 | 590 | 1040 | same labels |
  | This year | 21350 | 835 | 1820 | 3210 | same labels |

- Two cards in a row.
- Expenses, with primary “+ Add expense” that does nothing. Table columns Date, What, Category (pill), Amount (right-aligned). The table scrolls horizontally. Rows: Nov 27 · Glass ornament balls (48) · Materials · $62.40; Nov 22 · Velvet ribbon, 3 colors · Materials · $28.15; Nov 19 · Sticker paper & laminate · Materials · $41.00; Nov 12 · Padded gift boxes (50) · Packaging · $54.99; Nov 3 · Printer ink · Supplies · $38.50.
- “Tax time, made easier” on `#fbf6ec`. “Set aside about **{25% of net}** from this period, based on 25% of net profit. Change the rate in settings.” Then “Exports a spreadsheet of every sale, fee and expense for your accountant.” Outlined “Download year as CSV” does nothing.

**Afterward:** the range from the shell changes sales, fees, shipping, materials, net, and the 25% set-aside. Nothing is saved or downloaded.

**Verify:** lint, typecheck, and test.

### 14. Stats

UI. Depends on steps 11 and 12.

**Files**

- `app/profile/shop-dashboard/stats-pane.tsx`
- `app/profile/shop-dashboard/sample-data.ts`

**Behavior**

- The same five KPI cards as the dashboard, for the shell’s range.
- “Where visitors come from”: label, a 12px bar (track `#efe6d6`, fill `#24493b`, largest share fills the track), percentage and a small delta. Instagram 34% ▲12%, TikTok 26% ▲64%, Direct 18% ▲5%, Google 13% ▲9%, Pinterest 9% ▼8%.
- “When people order”: day labels Mon–Sun, columns Morning, Midday, Evening, Night. Cells 26px, radius 6px. Levels 0–4: `#f3ece0`, `#d9e2d6`, `#9fb39a`, `#5f7f63`, `#24493b`. The grid is `role="img"` and its `aria-label` names the busiest slot (Sunday evening, level 4). Caption: “Busiest: Sunday evenings. A good time to post new pieces.”

  | Day | Morning, Midday, Evening, Night |
  |---|---|
  | Mon | 1, 2, 2, 1 |
  | Tue | 1, 1, 2, 1 |
  | Wed | 1, 2, 3, 1 |
  | Thu | 1, 2, 2, 1 |
  | Fri | 1, 1, 2, 2 |
  | Sat | 2, 3, 3, 2 |
  | Sun | 2, 3, 4, 2 |

- Listings table, numbers right-aligned, horizontal scroll. Profit after materials is green. Columns: Listing, Views, Orders, Conversion, Revenue, Profit after materials.

  | Listing | Views | Orders | Conversion | Revenue | Profit after materials |
  |---|---|---|---|---|---|
  | Custom Book Ornament | 4,210 | 96 | 2.3% | $4,416 | $3,310 |
  | Dragon & Book Stack Sticker | 6,880 | 212 | 3.1% | $1,018 | $874 |
  | Floral Cathedral Bookmark | 2,940 | 74 | 2.5% | $888 | $702 |
  | Tiny Library Shelf Ornament | 1,720 | 31 | 1.8% | $1,054 | $790 |
  | Tiny Book Earrings | 1,390 | 22 | 1.6% | $352 | $268 |

**Afterward:** stats follow the shared range. The source bars, heatmap, and listings table are sample data.

**Verify:** lint, typecheck, and test.

### 15. Messages

UI. Depends on step 11. There is no messages table and no send.

**Files**

- `app/profile/shop-dashboard/messages-pane.tsx`
- `app/profile/shop-dashboard/sample-data.ts`
- The sidebar badge in `shop-sidebar.tsx`

**Behavior**

- One card, `#fffdf8`, ring, radius 16px, min-height 620px, three wrapping columns.
- Inbox flex `1 1 280px`, max 320px, right border `#ece3d3`. Chips “Needs reply · {count}” and “All”. Active chip is ink background and cream text. The count is threads whose `needsReply` is true.
- A thread button has a 36px avatar, bold name, time, order line in `#6b4a2a` weight 800, one-line snippet, and a 10px clay dot when it needs a reply. The active row is `#fbf6ec` with a 3px clay inset bar.
- Conversation flex `2 1 380px`. Header: 40px avatar, name, order line. Transcript background `#f9f4ea`. Customer bubbles are white with the ring, on the left. Meg’s bubbles are `#24493b` with cream text, on the right. Radius 14px, tail corner 4px. Meta under each bubble is 11px, for example “Sam · 2h ago”.
- “Saved replies:” chips insert:

  | Chip | Text |
  |---|---|
  | Holiday shipping | Hi! Orders placed by Dec 10 ship in time for Christmas. Yours is in the queue and I'll keep you posted. |
  | Change request | No problem at all! I've updated your order. Thanks for letting me know before I started. |
  | Thank you | Thank you so much for your order! I hope it brings you lots of joy. |

- “✦ Draft a reply” fills the textarea with that thread’s canned draft. It does not call an API.
- Textarea placeholder “Write a reply…”, with a visually hidden label “Reply to {name}”.
- Primary “Send” does nothing: no request, no “sent” message, text stays.
- Switching threads clears the textarea.
- Aside `aria-label="Order details"`, flex `1 1 240px`, max 280px, `#fbf6ec`: “Their order”, order number, status pill from step 10, items, “Ship by {date}”, a white “Book list” box when the thread has one, “Open order” (no real destination), and “Customer since {month} · {n} orders”.
- Threads. Every row needs a reply except Emma’s. Sidebar badge is that count (3).

  | Name (color) | Order line | When | Messages | Aside | Draft |
  |---|---|---|---|---|---|
  | Sam Ortiz (`#c4452a`) | Order #CC-1047 · Tiny Library Shelf Ornament | 2h | Sam: “Hi! Is there any way to get this before Christmas? It's a gift for my sister.” (Sam · 2h ago) | #CC-1047 · New · Tiny Library Shelf Ornament · Personalized · 8 books · Ship by Dec 13 · Book list: Circe / Madeline Miller; The Night Circus / Erin Morgenstern; …6 more · Customer since Nov 2026 · 1 order | Hi Sam! Yes, if you're happy with it, I can bump your ornament up so it ships by Dec 13 and arrives before Christmas. I'll message you as soon as it's on its way! |
  | Hannah Lee (`#3e4a6b`) | Order #CC-1036 · Floral Cathedral Bookmark | 5h | Hannah: “Could I change one tassel to gold? Sorry for the late change!” (Hannah · 5h ago) | #CC-1036 · Ready to ship · Floral Cathedral Bookmark · Green tassel · Qty 2 · Ship by Dec 2 · Customer since Aug 2026 · 3 orders | Hi Hannah! Of course, I've switched one tassel to gold. Your bookmarks are packed and ship tomorrow. |
  | Priya N. (`#d98b3a`) | Question · Custom ornament | Yesterday | Priya: “Do you do ornaments with more than 10 books? I read a lot this year 😅” (Priya · yesterday) | No order yet · Question · Asking about a 12-book ornament · Ship by — · Customer since new · no orders yet | Hi Priya! I love that you read so much! I can make a larger ornament for up to 14 books. Want me to set up a custom listing for you? |
  | Emma Reyes (`#24493b`) | Order #CC-1042 · Custom Book Ornament | Nov 26 | Emma: “Just sent my list! So excited.” (Emma · Nov 24); You: “Got it, thank you! I'll send a photo once it's done.” (You · Nov 26) | #CC-1042 · Being made · Custom Book Ornament · Medium · Antique gold bow · Ship by Dec 8 · Book list: The Hobbit / J. R. R. Tolkien; Circe / Madeline Miller; …4 more · Customer since Oct 2026 · 3 orders | Hi Emma! Your ornament is coming along nicely. I'll send a photo before it ships on Dec 8. |

**Afterward:** inbox filters, thread switching, saved replies, and the canned draft work in the browser. Send is inert. The sidebar badge reads 3.

**Verify:** lint, typecheck, and test.

### 16. Shop orders queue

UI. Depends on steps 10 and 11.

**Files**

- `app/profile/shop-dashboard/orders-pane.tsx`
- `app/profile/shop-dashboard/sample-data.ts`
- The sidebar badge in `shop-sidebar.tsx`

**Behavior**

- Status chips with `aria-pressed`. The active chip is ink. Tabs are “To make”, “Ready to ship”, “Shipped”, and “All open”, each followed by the count of matching rows. “All open” is every sample row. On the right, “Open the full Orders page →” goes to `/orders`.
- One card per order, soonest ship-by first. A shipped row with no days-left sorts last. Each row: 56px thumbnail; order number, customer, status pill; bold title and muted detail; “Ship by” and the date, in `#c4452a` when days left is 2 or less; total in DM Serif Display at 22px.
- Custom rows link “Start in Collector” to `/mediacollector`. Every row also has an outlined next-step button. Those buttons do nothing.
- Sample:

  | Order | Customer | Status | Tab | Item | Detail | Ship by | Days left | Total | Custom | Next step |
  |---|---|---|---|---|---|---|---|---|---|---|
  | #CC-1047 | Sam Ortiz | New | To make | Tiny Library Shelf Ornament | Personalized · 8 books · 5 of 8 covers already in your Library | Dec 13 | 13 | $34.00 | yes | Mark as started |
  | #CC-1042 | Emma Reyes | Being made | To make | Custom Book Ornament | Medium · Antique gold bow · 6 books · all covers ready | Dec 8 | 8 | $50.00 | yes | Mark as made |
  | #CC-1036 | Hannah Lee | Ready to ship | Ready to ship | Floral Cathedral Bookmark ×2 | Green tassel · customer asked to change one to gold | Tomorrow | 1 | $24.00 | no | Buy shipping label |
  | #CC-1044 | Jo Kim | New | To make | Dragon & Book Stack Sticker ×3 | Matte | Dec 4 | 4 | $12.00 | no | Mark as packed |
  | #CC-1029 | Olivia Park | Shipped | Shipped | Dragon & Book Stack Sticker ×6 | Tracking: in transit | Shipped Nov 6 | none | $24.00 | no | Track package |

- Sidebar orders badge is the length of this list (5). Hannah’s “Tomorrow” and any row with 2 days or fewer render the date in clay.

**Afterward:** tab counts match the filtered rows. Collector and `/orders` navigate. Next-step buttons do not change status.

**Verify:** lint, typecheck, and test.

## Manual checks

1. **Loading popup**
   - Books fill the shelf one by one, then reset.
   - The slow line appears after about 8 seconds.
   - The overlay dims the page while one order loads in the Collector, and while the orders list loads.
   - Layout Suspense fallbacks do not dim the page.
   - With reduced motion on, the spines sit still and stay visible.
2. **/login**
   - A signed-in visitor is redirected to `/profile`.
   - Empty submit shows the inline errors.
   - A wrong password shows the banner, and “reset your password” opens the forgot screen.
   - “Keep me signed in” checked survives a browser restart within 24 hours. Unchecked ends when the browser closes.
   - “Send reset link” shows “Check your inbox” and the line that delivery is not connected. No email arrives.
3. **/create-account**
   - The password rules update while typing. A bad submit marks the unmet ones with ✕.
   - An existing email shows the banner.
   - Success shows “You're all set”, the order-updates line that matches the checkbox, and the navbar initials after refresh.
4. **Navbar**
   - Signed out: person icon, goes to `/login`.
   - Signed in: initials, goes to `/profile`, with a ring on that page.
5. **Customer /profile**
   - Tabs change `?tab=` and Back returns to the previous tab.
   - Saving the name sticks after refresh. Email and phone do not change.
   - The order-updates switch matches the sign-up checkbox and sticks after refresh. The other three switches reset on refresh.
   - Changing the password works, and the old password stops working.
   - “Sign out other devices” ends a second browser’s session and keeps this one.
   - Sign out returns home and the navbar shows the person icon.
   - Orders show the three samples. Addresses do not save.
6. **Admin /profile**
   - The shop dashboard shows, not the customer profile.
   - Sidebar links, including Listings, Collector, and Library, go to the right pages.
   - The date range changes the numbers on Dashboard, Finances, and Stats, and stays put while moving among those tabs.
   - Messages: thread switching clears the box; saved replies and “Draft a reply” fill it; Send does nothing.
   - Order tabs filter and the counts match. Dates two days out or sooner are clay.
   - Profile details and password behave as they do for a customer.
7. **Narrow screens**
   - Auth columns, profile columns, and the shop sidebar wrap.
   - Finance, stats, and any wide table scroll sideways.
