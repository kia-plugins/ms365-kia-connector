# Microsoft 365 connector for KIAgent

Indexes your Outlook mail and calendars (Microsoft 365 / Outlook.com) into
your local [KIAgent](https://localkiagent.com/) digital memory via the Microsoft Graph API: each
conversation becomes one searchable email thread document and each calendar
occurrence one `calendar.event` document, kept in sync automatically.
[Connect KIAgent to Claude or ChatGPT](https://localkiagent.com/connect).

## Install

Install **Microsoft 365** from the KIAgent marketplace (Settings →
Extensions → Marketplace → Microsoft 365 → Install). KIAgent will ask for the
one grant this connector needs before it activates:

- `net` — to talk to `graph.microsoft.com`.

## Connect your account

1. Add a Microsoft 365 account. A Microsoft sign-in window opens — the OAuth
   flow (and the app registration behind it) is owned entirely by the
   platform. The connector requests only `Mail.ReadWrite` (Kia's Outbox drafts live in your
   Outlook Drafts), `Mail.Send`, `Calendars.ReadWrite` (add events), `MailboxSettings.ReadWrite`
   (Work/Personal/Kids categories) and `User.Read`, and
   never sees your Microsoft password; tokens live in KIAgent's encrypted
   vault and are refreshed by the platform. This extension ships **no**
   Microsoft client credentials of its own.
2. The account shows up under your Microsoft 365 mail address (or, if none
   is published, your sign-in name) and backfills your Inbox, Sent Items and
   Archive (see [Choosing folders](#choosing-folders)), then checks for
   changes every 15 minutes.

You can connect multiple Microsoft 365 accounts side by side — both personal
(Outlook.com/Hotmail) and work-or-school tenants.

## What gets indexed

- **Every conversation** with a message in a **tracked folder** — each becomes
  one `email.thread` document (the same document type the built-in Gmail
  source uses, so Outlook mail and Gmail mail render identically in the
  app), with all of the conversation's messages stacked into one markdown
  body, newest activity last.
- A conversation that no longer has a message in any tracked folder (moved
  to Deleted Items, or to a folder you did not select, or deleted upstream)
  is removed from the local index on a later sync.

## Choosing folders

Open the account's **Tracked folders** card and choose **Manage** to tick
the Outlook folders you want indexed — Inbox, Sent Items, Archive, Drafts,
Deleted Items, Junk Email, and any folder you created.

- A new account starts with **Inbox, Sent Items and Archive** (Archive only
  if your mailbox has one).
- A selected folder includes **all its subfolders**, including ones you add
  later.
- **Junk Email** is marked "may contain phishing": indexed junk mail becomes
  searchable, and an assistant may read it.
- When you save, the picker notes "Mail outside the selected folders will
  be removed from the index": conversations that only live in folders you
  unticked leave the index. A conversation that also has a message in a
  folder you kept (a thread in Inbox *and* Sent Items) stays.
- **Accounts connected before this version** keep indexing Inbox and Sent
  Items (now including their subfolders) and keep everything already
  indexed until you first save a selection. The card shows "Default
  folders — Manage to change" until then.

## Calendar

- Events from the calendars you pick sync with your mail and show in the
  app's **Calendar** beside any Google calendar (Settings → Calendar shows
  or hides that page; syncing is this account's business).
- Scope: `Calendars.ReadWrite` (since 3.4.0; reading needs only `Calendars.Read`,
  adding and changing events needs write). **Accounts connected before 3.0.0** keep
  syncing mail only, and before 3.4.0 cannot add events, until you open the
  account's **···** menu → **Reconnect**.
- The **Tracked folders** picker has a **Calendars** tab: your default
  calendar and the ones you own start ticked. Unticking a calendar removes
  its events from the index; unticking every calendar turns the calendar
  off for this account.
- The first sync reaches one year back and about 13 months ahead. After
  that, events older than 35 days are kept: deleting one in Outlook does
  not remove it.

## What does NOT get indexed (and why)

- **Attachments.** The legacy (v1) connector's Graph queries never actually
  requested the `attachments` field on a conversation's messages — its
  attachment-ingestion code path existed but was unreachable in production.
  This port preserves that OBSERVED behavior (no attachment sub-documents)
  rather than the apparently-intended-but-broken design; see the porting
  report for the full writeup. A future version could add real attachment
  support (Graph does expose attachment metadata and bytes cheaply) but that
  is new functionality, out of scope for a faithful v1→v2 port.
- **HTML-only message bodies** render with an empty body in the thread
  markdown. The legacy connector ran HTML through a local converter to
  markdown at ingest time; this pure `toDocument` mapping has no converter
  to call (the same simplification already made in the built-in Gmail v2
  port).
- Threads that legacy would have filtered as "automated" (auto-responders,
  mailing lists, bounce/DSN messages, `no-reply@…` senders, etc.) are **no
  longer filtered** — every conversation is indexed, matching the built-in
  Gmail source's v2 behavior.

## Privacy

- Mail is read-only apart from drafts and sending you confirm. Calendar events
  are written only when you confirm creating or changing one in KIAgent (their
  title, time and location; descriptions are never touched).
- All content stays on your machine.
- This extension ships no Microsoft OAuth client credentials and stores no
  tokens itself — the platform's Microsoft OAuth provider owns the whole
  flow, including token refresh.

## Limitations

- Microsoft Graph's change tracking works per folder and not recursively,
  so each tracked folder (subfolders included) is followed on its own; a
  large tree means more requests per sync.
- Mail moved *into* a tracked folder during a long offline gap (more than
  about two weeks) may not be picked up until the conversation changes
  again.
- No attachment ingestion (see above).
