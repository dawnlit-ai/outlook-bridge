# @dawnlit/outlook-bridge

Read, search, write and file email from Node, through the Outlook app on the same computer or through Gmail.

- **Outlook** on Windows, or *legacy* Outlook on a Mac. This works the app itself, so there is nothing to register and
  no cloud permission to ask for. On a Mac, read [Outlook for Mac](docs/macos.md) first.
- **Gmail** on any computer, with no Outlook. This needs a Google Cloud client of your own: see [Gmail](docs/gmail.md).

## Install

```bash
npm install @dawnlit/outlook-bridge
```

Needs Node 24 or later.

## Use

```ts
import { createOutlookBridge } from '@dawnlit/outlook-bridge';

const outlook = createOutlookBridge();
const [account] = await outlook.getAccounts();

const [email] = await outlook.listEmails(account, { daysBack: 7 });
console.log(email.subject, email.body);

await outlook.replyToEmail(account, email, {
    htmlBody: '<p>Thanks, received.</p>',
    as: 'draft',
});
```

A call about a mailbox takes its address first, and a call about one email takes that email. Options go in one object at
the end. Your editor shows what each call does, with every option and its default.

| To                           | Call                                                                                      |
|------------------------------|-------------------------------------------------------------------------------------------|
| See mailboxes and folders    | `getAccounts`, `listFolders`                                                              |
| Read                         | `listEmails`, `searchInbox`, `readEmail`, `readSelectedEmail`, `openEmail`, `locateEmail` |
| Write                        | `sendEmail`, `replyToEmail`                                                               |
| Work with drafts             | `listDrafts`, `sendDrafts`, `deleteDrafts`                                                |
| File                         | `moveEmails`, `deleteEmails`                                                              |
| Save attachments             | `saveEmailAttachments`                                                                    |
| Find bounced mail            | `listBounces`, `readBounceReport`                                                         |
| Use signatures and templates | `listSignatures`, `readSignatureHtml`, `listTemplates`, `saveTemplate`                    |

### Good to know

- **`as` decides what happens to an email you write.** `'window'`, the default, opens it for a person to review.
  `'draft'` saves it in Drafts. `'send'` sends it.
- **A folder goes by its path** from the Inbox, such as `Invoices\2026`. `Sent Items` and the like go by name, and the
  full path that `listFolders` gives reaches any folder.
- **`body` is the sender's own text**, and `quoted` is the thread below it. A listing or search that needs neither is
  lighter with `includeBody: false`.
- **Outlook gives an email a new id when it moves.** `moveEmails` returns the new ones. To find an email again later,
  keep its subject, sender and time too, and give them to `locateEmail`.
- **Ids don't carry over** between Windows, Mac and Gmail.
- **Times are local**, as `yyyy-MM-dd HH:mm`.
- **One bad email doesn't stop a batch.** Moving, deleting and sending drafts list what didn't work in `failed`.
- **What you pass in is treated as untrusted.** It is checked, and escaped before it goes into a script. A saved
  attachment gets a safe file name and never replaces a file.

### Templates

A template is an ordinary email saved in a mailbox folder named `Templates`. It can hold several versions of a reply,
each between `[[NAME]]` and `[[/NAME]]`, and blanks to fill in, such as `{{NOTE}}`:

```ts
await outlook.replyToEmail(account, email, {
    template: {
        subject: 'Standard reply',
        section: 'ACCEPT',
        placeholders: { NOTE: 'We will confirm by Friday.' },
    },
    signatureName: 'Work', // fills {{SIGNATURE}}
});
```

If a version or a blank doesn't match, the call fails and nothing is created. To fill in HTML of your own, use
`replaceToken` and `removeTokenLine`.

## Gmail

```ts
import { createGmailBridge } from '@dawnlit/outlook-bridge';

const gmail = createGmailBridge({ appName: 'My app', client: () => client, store, open: openInBrowser });
const account = await gmail.signIn(); // in the browser, once for each mailbox
```

From there the calls are the same. [Gmail](docs/gmail.md) explains what to pass in and what works differently.

## Settings

```ts
const outlook = createOutlookBridge({ timeoutMs: 120_000, signal });
```

- **`timeoutMs`** is the longest a script may run. Without it, each gets one to five minutes, depending on its work. `0`
  means no limit.
- **`signal`**, an `AbortSignal`, stops whatever is running.

`createGmailBridge` takes both too. To change either for one call, use
`outlook.withOptions({ signal }).searchInbox(account)`. To log every script, set the environment variable
`OUTLOOK_BRIDGE_DEBUG=1`.

## Errors

An expected failure is an `OutlookError`. Go by its `code`, not its message: the codes are stable, and the wording
isn't.

```ts
import { OutlookError } from '@dawnlit/outlook-bridge';

try {
    await outlook.listEmails(account, { folder: 'Invoices\\2026' });
} catch (error) {
    if (!(error instanceof OutlookError) || error.code !== 'NOT_FOUND') throw error;
    console.log(`No such ${error.kind}`);
}
```

| Code                   | What happened                                                                                 |
|------------------------|-----------------------------------------------------------------------------------------------|
| `ACCOUNT_NOT_FOUND`    | No mailbox has that address.                                                                  |
| `NOT_FOUND`            | There is no such folder, email, attachment, template, signature or file. `kind` says which.   |
| `INVALID_REQUEST`      | The call can't be made as asked.                                                              |
| `PERMISSION_DENIED`    | macOS or Google refused access. On a Mac, the message names the app to give Full Disk Access. |
| `TIMEOUT`              | It ran out of time.                                                                           |
| `ABORTED`              | Your `signal` stopped it.                                                                     |
| `SCRIPT_FAILED`        | The script failed. `script`, `line` and `stderr` say where and why.                           |
| `API_FAILED`           | Google refused a request or couldn't be reached. `status` and `reason` say why.               |
| `NOT_IMPLEMENTED`      | Gmail has nothing like it (`readSelectedEmail`).                                              |
| `UNSUPPORTED_PLATFORM` | There is no Outlook to work with on this system.                                              |

## Development

```bash
npm test
```

This builds the package and tests it without Outlook. Some tests run only on Windows, or on a Mac with Outlook
installed. They check the scripts, not what Outlook does with them, so try a change on a real mailbox too.

The package is CommonJS only, and `import` works with it. Publishing it as ES modules too could load it twice, and then
`instanceof OutlookError` would miss errors.

## License

Apache-2.0 © Dawnlit
