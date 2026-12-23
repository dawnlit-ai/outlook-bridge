# @dawnlit/outlook-bridge

Drive a real, locally installed Outlook client from Node — read and search mail, send and reply, manage drafts, save
attachments, work with signatures and template emails, file and delete messages. No Graph API, no app registration, no
cloud permissions: this automates the desktop client itself, the way a person would.

A [Gmail](#gmail) mailbox takes the same operations through Google's API instead, with no Outlook installed. That does
need a Google Cloud client of your own.

- **Windows** — PowerShell and Outlook's COM object model.
- **macOS** — AppleScript. Requires **legacy** Outlook for Mac: New Outlook implements only a slice of the AppleScript
  dictionary (accounts don't enumerate, the inbox reports no messages), so every call fails with `ACCOUNT_NOT_FOUND`
  there rather than quietly doing the wrong thing. A Microsoft 365 mailbox Outlook syncs through Microsoft's cloud is
  listed only in Outlook's profile, which macOS lets an app read once it has **Full Disk Access** — the app running
  this package, or the terminal or editor it was started from. Without it, calls about such a mailbox fail with
  `PERMISSION_DENIED`, naming the app to turn on. Mail from such a mailbox can be filed as a draft
  (`openDraftWindow: false`) but not sent or shown as it is composed: Outlook offers no way to set the mailbox it sends
  from, so the draft is filed through its compose window, which opens for a moment, and only once that window names
  the mailbox. A reply to mail in the mailbox is from it; a new email is from Outlook's default mailbox, and from any
  other it fails with `INVALID_REQUEST`, leaving nothing behind. With
  `allowOtherSender`, a new email is shown all the same, and `sendsFrom` names the mailbox it is from, for the person to
  change in the window. Into such a mailbox's folders Outlook ignores a
  scripted move, so `moveOutlookEmails` files each email it ignored through Outlook's own *Message → Move → Choose
  Folder…* instead. Outlook comes to the front for a moment, and the app that was in front is put back. The email is
  opened, and so marked read. The app running this package needs **Accessibility** access (*Device Control and Data
  Access* on macOS 27) to use the menu: without it, that email fails, naming the setting. The dialog's search matches
  folder names only and doesn't say which match it would file into. So the dialog is used only when its search finds
  that one folder, and an email bound for a folder that shares a name with another (`Inbox` shares one with *On My
  Computer*'s) fails, naming the folders it found.
- **Anywhere else** — Gmail only. For Outlook, `capabilities()` reports nothing supported and every call rejects with
  `UNSUPPORTED_PLATFORM`.

## Install

```bash
npm install @dawnlit/outlook-bridge
```

Requires Node 24+ and, for all but Gmail, a real Outlook on the machine running it — this is desktop automation, not a
hosted API client.

## Usage

```ts
import { getOutlookAccounts, readInboxEmails, readEmailBody, replyOutlookEmail } from '@dawnlit/outlook-bridge';

const [account] = await getOutlookAccounts();

const recent = await readInboxEmails(account, { daysBack: 7, limit: 20 });

// A listing row can be passed straight back in as the email to act on.
const email = recent[0];
const { body } = await readEmailBody(email);

await replyOutlookEmail({
    emailAccount: account,
    entryId: email.entryId,
    storeId: email.storeId,
    htmlBody: '<p>Thanks — received.</p>',
    openDraftWindow: false, // file the reply in Drafts without opening a window
});
```

Every operation takes its required arguments positionally and everything optional as one options object, with the
same defaults and the same validation on both platforms.

### Operations

| Area                   | Operations                                                                                                                                                                                                                                                                                                                                                                                       |
|------------------------|--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------|
| Accounts               | `getOutlookAccounts`                                                                                                                                                                                                                                                                                                                                                                             |
| Reading                | `readInboxEmails` (the Inbox root, or any folder by name or path), `searchInboxByFilter` (walks the whole Inbox tree by subject glob or pattern, date window, attachments, folders), `readEmailBody` (the sender's own text, split from the quoted thread), `readSelectedEmail`, `openOutlookEmail`, `locateEmail` (finds an email again by subject, sender and time once its id has gone stale) |
| Folders                | `listInboxFolders` (the Inbox's folders, or with `from: 'mailbox'` every mail folder from the top of the mailbox), `moveOutlookEmails` (under the Inbox, a well-known folder, or beside the Inbox by full path, `\\mailbox\Processed`; creates a missing destination chain on request)                                                                                                          |
| Composing              | `sendOutlookEmail` (to/cc/bcc, several attachments, a named signature, from HTML or a saved template, send or draft; a draft filed without a window returns its id, so a caller can later send exactly the drafts it made), `replyOutlookEmail` (reply or reply-all, from HTML or a saved template; a reply filed without a window returns its draft's id too)                                                                                                                             |
| Drafts                 | `listOutlookDrafts`, `sendDrafts` (a chosen subset), `sendAllDrafts`, `deleteOutlookDrafts`                                                                                                                                                                                                                                                                                                      |
| Attachments            | `saveEmailAttachment`, `saveEmailAttachments`                                                                                                                                                                                                                                                                                                                                                    |
| Cleanup                | `deleteOutlookEmails` (refuses received and sent mail unless allowed; dry-run first), `purgeDeletedItems`                                                                                                                                                                                                                                                                                        |
| Bounces                | `cleanUndeliverableEmails`, `readBounceReport` (which sent messages bounced, and for which recipients), `collectBouncedRecipients`, `readSentRecipientGroups`                                                                                                                                                                                                                                    |
| Signatures & templates | `listOutlookSignatures`, `readOutlookSignatureHtml`, `readTemplateEmails`, `saveTemplateEmail`, `editEmailTemplate`                                                                                                                                                                                                                                                                              |

Each is documented where it is declared, in `OutlookBridge` (see `dist/types.d.ts`), with every option and default.

A few pure helpers need no Outlook: `threadSubject` (a subject with every stacked reply and forward prefix stripped, in
any of the languages `RE:`, `AW:` or `回复:` come in — the subject a whole thread shares), `hasReplyPrefix`,
`splitQuotedOriginal` (the sender's new text apart from the quoted thread) and `mailFolderRef`.

### Identifying an email

Listings return an `entryId` and a `storeId`. Operations on one email accept an `EmailRef`: the entry id alone, or any
object carrying `{ entryId, storeId? }` — so the row itself can be passed back. Passing the row is also the reliable way
to keep a `storeId` with its own `entryId`; the store id is what lets an email resolve in a mailbox other than the
default one.

**Ids are not portable between platforms.** Windows returns MAPI EntryIDs; macOS returns Outlook for macOS small integer
message ids, and has no store id (it reports `''` and ignores one passed in). macOS refuses a Windows EntryID outright,
with `INVALID_REQUEST`; on Windows a macOS id simply resolves to nothing and fails as `NOT_FOUND`. A batch reports
either as that item's failure. **Moving an email rewrites its id** on both, so ids saved before a move are stale
afterward; `moveOutlookEmails` gives each email's new id in `movedEmails`. Keep the subject, sender and received time beside a saved id, and `locateEmail` finds the email again from
them wherever it has moved under the Inbox, on either platform.

Timestamps are local time as `yyyy-MM-dd HH:mm`, which sorts correctly as a string.

### Templates

A template email is an ordinary email saved in a mailbox folder (default `Templates`) and edited in Outlook. One template
can hold several variants of a reply between `[[SECTION]] ... [[/SECTION]]` markers around a shared greeting and
closing, with `{{PLACEHOLDER}}` tokens:

```ts
await replyOutlookEmail({
    emailAccount: account,
    entryId: email.entryId,
    storeId: email.storeId,
    templateSubject: 'Standard reply',
    templateSection: 'ACCEPT',
    templatePlaceholders: { NOTE: 'We will confirm by Friday.' },
    signatureName: 'Work', // fills {{SIGNATURE}}
});
```

The template, the section, the placeholders and the signature are all resolved inside the package, so a large
Word-generated template never has to pass through the caller. Composition refuses rather than guesses: a missing section,
an unknown placeholder, or a marker left unresolved fails with `INVALID_REQUEST` before anything is created.

The same toolkit works on any HTML string: `composeTemplateBody`, `findTemplateMarkers`, and for `{Token}`-style fills,
`replaceToken`, `removeTokenLine` (removes a token together with its table row or paragraph), `findTokens` and
`findUnfilledTokens`.

## Gmail

A mailbox kept on Google can be reached through the Gmail API instead, on any platform and with no Outlook installed, by
the same operations with the same results. `createGmailBridge` takes the addresses signed in to and a token for each;
signing in, and keeping what it gives, is the caller's:

```ts
import { createGmailBridge } from '@dawnlit/outlook-bridge';

const gmail = createGmailBridge({
    accounts: () => ['me@example.com'],
    // `rejected` is a token Google has just refused: get another rather than the same one again.
    accessToken: (account, rejected) => myTokens.get(account, { not: rejected }),
    // Opens a page in the browser, for what Outlook would show in a window.
    open: url => openInBrowser(url),
});
const recent = await gmail.readInboxEmails('me@example.com', { daysBack: 7 });
```

- **Signing in.** `createGmailSignIn` does it for a desktop app, and is itself what `createGmailBridge` takes. It opens
  Google's page in the browser; the app brings the Google Cloud client (`parseGoogleClient` reads the file Google gives,
  for one of type *Desktop app*) and a `store` to keep each mailbox's sign-in in, as a secret:

  ```ts
  const google = createGmailSignIn({ appName: 'My app', client: () => client, store, open: openInBrowser });
  await google.signIn();
  const gmail = createGmailBridge(google);
  ```

- **A sign-in can last only 7 days.** Google ends it that soon while the client's project is *External* and in
  *Testing*, under *Google Auth Platform → Audience*. *Internal* has no such limit and needs no verification, but only
  people in your own Google Workspace organization can sign in. Publishing an *External* one takes Google's
  verification, as `gmail.modify` is a restricted scope.
- **What it needs.** The scope `gmail.modify`; `gmail.readonly` is enough for reading. Every operation works but
  `readSelectedEmail`, `editEmailTemplate` and `purgeDeletedItems`, which reject with `NOT_IMPLEMENTED`;
  `gmail.supports(…)` says so first.
- **A send is never repeated on a guess.** When one ends with no clear answer, cut off by a timeout or an abort included,
  it fails, saying the email may have gone. Only what Google said it turned away is tried again.
- **Windows are browser tabs.** A draft to review, or an email to open, opens in Gmail through `open`.
- **A draft's id is Gmail's draft id**, which stays the same while it's edited.
- **Signatures** are Gmail's, named by the address each signs for.
- **Labels are folders.** One named `INBOX/Carriers/CMA` is `\\me@example.com\Inbox\Carriers\CMA`, and any other sits
  beside the Inbox. Gmail's Sent, Drafts, Spam and Trash are the folders of those roles. An email with two labels is
  returned once.
- **A body is made from the email's HTML**, as Outlook makes it, and not from the plain-text version beside it, which can
  differ: it leaves out the rule above a signature.
- **Ids are Gmail's message ids.** They stay the same when an email is filed elsewhere. `storeId` is the mailbox's address.
- **A search is exact, so it reads every subject in its window.** Gmail's own search matches whole words, and would miss
  `Prealerts` for `*pre*alert*`. Google allows a user 6,000 quota units a minute: about 300 subjects, or 100 whole
  emails. Requests are paced to stay within it, so the first search of a wide window over a busy Inbox takes minutes:
  narrow it with `daysBack` or `includeFolders`. What was read is remembered while the process runs, so the next search
  reads only what is new.

## Configuration

Every call generates a script and runs it under an interpreter. The settings are how long a run may take, how much it may
print, how to call it off, and what the script said:

```ts
import { createOutlookBridge } from '@dawnlit/outlook-bridge';

const outlook = createOutlookBridge({
    timeoutMs: 120_000,               // ceiling on every run (default: a budget sized for each operation)
    maxBufferBytes: 32 * 1024 * 1024, // output cap; searches returning bodies push against it (default 8 MiB)
    tempDir: '/var/tmp/outlook',      // generated scripts, and attachments saved without a destination
    debug: event => log(event.script),// every generated script, its duration, and any error
});
```

- **Timeouts.** Unless `timeoutMs` is set, each run gets a budget sized for its work — a minute for a lookup, two for
  composing or reading a folder, five for a mailbox walk or a batch, ten for purging. `timeoutMs` replaces all of them;
  `0` disables timeouts; `null` goes back to the budgets. `editEmailTemplate` waits on a person and is never timed —
  cancel it with a signal. On Gmail a budget starts again with each request, so waiting for Google's quota never uses it
  up; a `timeoutMs` covers the whole call, that waiting included.
- **Instances.** A bridge's settings apply to its own calls only, even when several bridges run at once.
  `outlook.withOptions({ ... })` derives a bridge with some settings changed — which is how a single call gets its own
  budget or cancellation:

  ```ts
  const controller = new AbortController();
  cancelButton.onclick = () => controller.abort();
  await outlook.withOptions({ signal: controller.signal }).searchInboxByFilter(account, { daysBack: 365 });
  // → rejects with ABORTED, interpreter killed
  ```

- **Process-wide.** The exported functions run under process-wide settings that `configure()` changes. That is the
  simpler choice for a program that owns its process; prefer `createOutlookBridge` in anything sharing one.
- **Debugging.** `OUTLOOK_BRIDGE_DEBUG=1` logs every script to stderr without a code change.

Capability discovery answers for the machine you are on: `capabilities()` returns a map of every operation to
`true`/`false`, and `supports('searchInboxByFilter')` asks about one.

## Errors

Every deliberate failure is an `OutlookError` with a stable `code`. **The codes are the API; the messages are not** —
branch on `code`, never on message text.

```ts
import { OutlookError } from '@dawnlit/outlook-bridge';

try {
    await outlook.readInboxEmails(account, { folder: 'Invoices\\2026' });
} catch (error) {
    if (!(error instanceof OutlookError)) throw error; // a bug
    switch (error.code) {
        case 'ACCOUNT_NOT_FOUND': return askForAccount(error.account);
        case 'NOT_FOUND':         return report(`${error.kind} missing: ${error.message}`);
        case 'OUTPUT_TOO_LARGE':  return retryWithNarrowerWindow();
        case 'SCRIPT_FAILED':     return logFailure(error.script, error.line, error.stderr);
    }
}
```

| code                   | class                      | meaning                                                                                                                                                        |
|------------------------|----------------------------|----------------------------------------------------------------------------------------------------------------------------------------------------------------|
| `UNSUPPORTED_PLATFORM` | `UnsupportedPlatformError` | No Outlook automation exists on this OS.                                                                                                                       |
| `NOT_IMPLEMENTED`      | `NotImplementedError`      | The platform could do this, but this corner isn't written (a folder root macOS has no term for).                                                               |
| `ACCOUNT_NOT_FOUND`    | `AccountNotFoundError`     | No mailbox in the profile matches the address. Carries `account`.                                                                                              |
| `NOT_FOUND`            | `NotFoundError`            | A `folder`, `email`, `attachment`, `template`, `signature` or `file` didn't resolve. Carries `kind`.                                                           |
| `INVALID_REQUEST`      | `InvalidRequestError`      | The arguments can't produce a call — a wrong type, a missing value, a template edited into an unusable state, or a mailbox that can be read but not sent from. |
| `PERMISSION_DENIED`    | `PermissionDeniedError`    | macOS refused Outlook's profile, so a mailbox only it lists could not be seen. The message names the app to give Full Disk Access. For Gmail, Google refused.  |
| `SCRIPT_FAILED`        | `ScriptError`              | The script ran and failed. Carries `script`, `line`, `stderr`, `runner`, `durationMs`.                                                                         |
| `API_FAILED`           | `GmailApiError`            | The Gmail API, or Google's sign-in, refused a request or couldn't be reached. Carries `status`, `reason`, `request`.                                           |
| `OUTPUT_TOO_LARGE`     | `OutputTooLargeError`      | The script printed more than `maxBufferBytes`.                                                                                                                 |
| `TIMEOUT`              | `TimeoutError`             | The run exceeded its time budget and was killed. Carries `timeoutMs`.                                                                                          |
| `ABORTED`              | `AbortedError`             | The caller's `AbortSignal` fired.                                                                                                                              |

Batch operations (moving, deleting, sending drafts, cleaning bounces) don't throw for one bad item: they report each
failure in `failed` beside the items that worked.

## Security

Caller text ends up inside generated scripts, so the package treats every argument as untrusted:

- Arguments are checked for type at run time — a count must be a finite number, a flag a boolean — before any script
  is generated, whatever TypeScript believed at compile time.
- On Windows, caller text only ever appears in single-quoted PowerShell literals, with every quote character PowerShell
  accepts (including the typographic `‘ ’ ‚ ‛`) escaped. Text that has to appear in a message is referenced through a
  variable, never interpolated into a double-quoted string where `$(...)` would run. Scripts run from UTF-8 files with a
  byte-order mark, so non-ASCII text arrives intact.
- Attachment names come from the sender, so a saved file's name is sanitized — no path separators, reserved device
  names or characters the file system rejects — and never overwrites an existing file.

## Module format

Published as CommonJS; ESM consumers can use named imports normally. There is deliberately no dual build: the package
identifies its errors with `instanceof`, and a dual-format package can load two copies of itself into one process.

## Development

```bash
npm run build   # tsc → dist/
npm test        # build, then node:test
```

The tests need no Outlook. They cover every operation's validation and defaults against a fake backend, the pure
helpers, the error taxonomy, and the generated scripts themselves:

- **On Windows**, every PowerShell script every operation generates is put through PowerShell's own parser, with
  arguments built to break out of a badly escaped literal. The test fails on a syntax error, and on any caller text
  inside a double-quoted string.
- **Everywhere**, the AppleScript counterpart: every macOS script is checked for caller text outside its string
  literals and for the two mistakes compiling can't catch — an assignment to a reserved AppleScript word, a record
  field read through a nested accessor — and canned script output is decoded into the result shapes Windows returns.
- **On a Mac**, the hostile argument is also round-tripped through `osascript`, and with Outlook installed every
  AppleScript is compiled with `osacompile`, which resolves dictionary terms without opening a session.

What no test covers is the automation itself: that a move really filed the mail, or a reply threaded correctly, is
verified against a live mailbox. For Gmail there is a script to do it with, in a mailbox you don't mind testing on:

```bash
npm run smoke:gmail -- test@example.com --client client_secret_….json
```

It signs in through the browser, sends the mailbox two emails from itself, and replies, drafts, files and deletes there.
Twice it asks what the browser shows. It changes only what it makes, and puts that in Trash at the end.

## License

Apache-2.0 © Dawnlit
